# -*- coding: utf-8 -*-
"""Image extraction utilities.

仕様書参照: §8 画像抽出規約
"""

from pathlib import Path
from typing import Dict, Iterator, List, Optional, Tuple, Union

from .drawing_index import WorkbookDrawingIndex
from .drawing_shapes import DrawingItem
from .output import warn, info

ImagePaths = Union[str, List[str]]

# 拡張子がこの一覧にない場合だけ、内容の先頭バイトから形式を判定する
_IMAGE_EXTENSIONS = ("png", "jpg", "jpeg", "gif", "bmp", "tif", "tiff", "webp", "svg", "emf", "wmf")


def find_image_cells(ws, drawing_index: Optional[WorkbookDrawingIndex]) -> List[Tuple[int, int]]:
    """画像の左上があるセル (1-based の行・列) を、画像を書き出さずに列挙する。"""
    cells = []
    if drawing_index is not None:
        cells = [p.cell for p in drawing_index.drawing(ws.title).of("picture") if p.cell]
    if cells:
        return cells
    for img in getattr(ws, "_images", None) or []:
        origin = getattr(getattr(img, "anchor", None), "_from", None)
        if origin is not None:
            cells.append((origin.row + 1, origin.col + 1))
    return cells


def _add_image(cell_to_image: Dict[Tuple[int, int], ImagePaths], cell: Tuple[int, int], path: str) -> None:
    """セルに画像を対応付ける。同じセルに複数ある場合だけリストにする。"""
    current = cell_to_image.get(cell)
    if current is None:
        cell_to_image[cell] = path
    elif isinstance(current, list):
        current.append(path)
    else:
        cell_to_image[cell] = [current, path]


def _image_extension(data: bytes, declared: str = "") -> str:
    if declared.lower() in _IMAGE_EXTENSIONS:
        return declared.lower()
    if data.startswith(b"\xff\xd8\xff"):
        return "jpg"
    if data.startswith(b"GIF"):
        return "gif"
    return "png"


def _pictures(ws, index: WorkbookDrawingIndex) -> List[DrawingItem]:
    rels = index.image_rels(ws.title)
    return [p for p in index.drawing(ws.title).of("picture") if p.cell and p.rel_id in rels]


def _iter_embedded(ws, index: Optional[WorkbookDrawingIndex]) -> Iterator[Tuple[int, Tuple[int, int], bytes, str]]:
    """DrawingML が参照する画像を (番号, セル, 内容, 拡張子) で返す。"""
    if index is None:
        return
    rels = index.image_rels(ws.title)
    for number, picture in enumerate(_pictures(ws, index), start=1):
        cell, member = picture.cell or (1, 1), rels[picture.rel_id]
        if not index.exists(member):
            warn(f"Image file not found in xlsx: {member}")
            continue
        try:
            data = index.read(member)
        except Exception as e:
            warn(f"Failed to extract image from {member}: {e}")
            continue
        yield number, cell, data, _image_extension(data, member.rsplit(".", 1)[-1])


def _iter_openpyxl(ws) -> Iterator[Tuple[int, Tuple[int, int], bytes, str]]:
    """openpyxl が読み込んだ画像を返す。DrawingML から得られないときの代替。"""
    for number, img in enumerate(getattr(ws, "_images", None) or [], start=1):
        try:
            anchor = img.anchor
            position = anchor._from if hasattr(anchor, "_from") else anchor
            if not (hasattr(position, "row") and hasattr(position, "col")):
                warn(f"Unknown anchor type for image {number}, skipping position detection")
                continue
            data = img._data()
            yield number, (position.row + 1, position.col + 1), data, _image_extension(data, getattr(img, "format", ""))
        except Exception as e:
            warn(f"Failed to extract image {number}: {e}")


def image_descriptions(
    ws, sheet_label: str, basename: str, index: WorkbookDrawingIndex, files: Dict[str, bytes],
) -> Dict[str, str]:
    """load_images が返した画像のパス → Excel で設定された代替テキスト。"""
    pictures = _pictures(ws, index)
    label = sanitize_sheet_name(sheet_label)
    names = {f"{basename}_images/{label}_img_{n}": item.description for n, item in enumerate(pictures, start=1)}
    return {path: names[path.rsplit(".", 1)[0]] for path in files if names.get(path.rsplit(".", 1)[0])}


def load_images(
    ws, sheet_label: str, basename: str, index: Optional[WorkbookDrawingIndex]
) -> Tuple[Dict[Tuple[int, int], ImagePaths], Dict[str, bytes]]:
    """シートの画像をファイルに書き出さずに読み込む。

    Args:
        ws: openpyxl のワークシート
        sheet_label: 画像のファイル名に使うシート名
        basename: 画像フォルダー名 ({basename}_images) に使う名前
        index: ブックの描画オブジェクトの索引

    Returns:
        (セル (1-based の行・列) → 画像の相対パス, 相対パス → 画像の内容)。
        同じセルに複数の画像がある場合、前者の値はパスのリストになる。
    """
    cell_to_image: Dict[Tuple[int, int], ImagePaths] = {}
    files: Dict[str, bytes] = {}
    label = sanitize_sheet_name(sheet_label)
    images = list(_iter_embedded(ws, index)) or _iter_openpyxl(ws)
    for number, cell, data, extension in images:
        path = f"{basename}_images/{label}_img_{number}.{extension}"
        files[path] = data
        _add_image(cell_to_image, cell, path)
        info(f"Extracted image to {path} at cell {cell}")
    return cell_to_image, files


def extract_images_from_sheet(
    ws, output_dir: Path, sheet_name: str, md_basename: str, opts,
    xlsx_path: Optional[str] = None, drawing_index: Optional[WorkbookDrawingIndex] = None,
) -> Dict[Tuple[int, int], ImagePaths]:
    """シートの画像を output_dir/{md_basename}_images/ へ書き出し、セルとの対応を返す。

    戻り値は load_images の1つ目の値と同じ。opts は互換性のために残している。
    """
    index = drawing_index
    if index is None and xlsx_path:
        index = WorkbookDrawingIndex(xlsx_path)
    try:
        cell_to_image, files = load_images(ws, sheet_name, md_basename, index)
    finally:
        if index is not None and drawing_index is None:
            index.close()
    for path, data in files.items():
        target = Path(output_dir) / path
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_bytes(data)
    return cell_to_image


def extract_images_from_xlsx_drawing(
    xlsx_path: str, ws, output_dir: Path, sheet_name: str, md_basename: str, opts,
    drawing_index: Optional[WorkbookDrawingIndex] = None,
) -> Dict[Tuple[int, int], ImagePaths]:
    """extract_images_from_sheet の旧名。互換性のために残している。"""
    return extract_images_from_sheet(
        ws, output_dir, sheet_name, md_basename, opts, xlsx_path=xlsx_path, drawing_index=drawing_index
    )


def sanitize_sheet_name(sheet_name: str) -> str:
    """Sanitize sheet name for use in filenames."""
    # Replace filesystem-unsafe characters with underscore
    unsafe_chars = ['/', '\\', ':', '*', '?', '"', '<', '>', '|']
    sanitized = sheet_name
    for ch in unsafe_chars:
        sanitized = sanitized.replace(ch, '_')
    return sanitized
