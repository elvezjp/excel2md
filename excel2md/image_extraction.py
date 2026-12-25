# -*- coding: utf-8 -*-
"""Image extraction utilities.

仕様書参照: §8 画像抽出規約
"""

import unicodedata
from pathlib import Path
from typing import Callable, Dict, List, Optional, Tuple, Union

from defusedxml.ElementTree import fromstring

from .drawing_index import WorkbookDrawingIndex
from .output import warn, info

# DrawingML名前空間
_DRAWINGML_NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "xdr": "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
}

# 1つのセルの画像の相対パス。複数ある場合はリスト
ImagePaths = Union[str, List[str]]


def _add_image(cell_to_image: Dict[Tuple[int, int], ImagePaths], cell: Tuple[int, int], path: str) -> None:
    """同じセルに画像が複数ある場合は、すべてのパスをリストで残す。"""
    current = cell_to_image.get(cell)
    if current is None:
        cell_to_image[cell] = path
    else:
        cell_to_image[cell] = ([current] if isinstance(current, str) else current) + [path]


def extract_images_from_xlsx_drawing(xlsx_path: str, ws, output_dir: Path, sheet_name: str, md_basename: str, opts, drawing_index: Optional[WorkbookDrawingIndex] = None) -> Dict[Tuple[int, int], ImagePaths]:
    """Extract images directly from xlsx ZIP archive using DrawingML.

    This function reads the xlsx file as a ZIP archive and extracts embedded images
    by parsing DrawingML files. This approach works even when openpyxl's ws._images
    is empty, which can happen with certain Excel file types or loading modes.

    Args:
        xlsx_path: Path to the Excel (.xlsx) file
        ws: openpyxl worksheet object (used to get sheet title)
        output_dir: Base directory where images will be saved
        sheet_name: Name of the current sheet (used in filename generation)
        md_basename: Base name of the markdown file (used as subdirectory name)
        opts: Options dictionary
        drawing_index: Optional pre-built WorkbookDrawingIndex. Pass it in to reuse
                       the workbook-level DrawingML parse across sheets and across
                       image/Mermaid extraction (Issue #26); built (and closed)
                       internally when omitted.

    Returns:
        Dict mapping (row, col) tuples to relative image paths.
        Keys are 1-based Excel coordinates. The value is a list when a cell holds several images.

    Note:
        - Images are saved in a subdirectory named {md_basename}_images
        - Filename format: {sanitized_sheet_name}_img_{index}.{extension}
    """
    cell_to_image = {}

    index = drawing_index if drawing_index is not None else WorkbookDrawingIndex(xlsx_path)
    try:
        drawing_path = index.drawing_path(ws.title)
        if not drawing_path:
            return cell_to_image

        image_rels = index.image_rels(ws.title)  # rId -> image path in zip
        if not image_rels:
            return cell_to_image

        # Parse drawing XML to get image positions
        drawing_root = fromstring(index.read(drawing_path))

        ns = {
            'xdr': 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing',
            'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
            'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
        }

        # Create output directory
        images_dir = output_dir / f"{md_basename}_images"
        images_dir.mkdir(parents=True, exist_ok=True)
        sanitized_sheet = sanitize_sheet_name(sheet_name)

        img_idx = 0
        # Find all picture elements (xdr:pic)
        for anchor in drawing_root.findall('.//xdr:twoCellAnchor', ns) + drawing_root.findall('.//xdr:oneCellAnchor', ns):
            # A grouped anchor holds several pictures. The same picture may be listed twice
            # (mc:Choice / mc:Fallback), so repeated references are dropped.
            embed_ids = []
            for blip in anchor.findall('.//xdr:pic//a:blip', ns):
                embed_id = blip.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed')
                if embed_id in image_rels and embed_id not in embed_ids:
                    embed_ids.append(embed_id)
            if not embed_ids:
                continue

            # Get cell position from anchor
            from_elem = anchor.find('xdr:from', ns)
            if from_elem is not None:
                col_elem = from_elem.find('xdr:col', ns)
                row_elem = from_elem.find('xdr:row', ns)
                if col_elem is not None and row_elem is not None:
                    try:
                        cell_col = int(col_elem.text) + 1  # Convert 0-based to 1-based
                        cell_row = int(row_elem.text) + 1
                    except ValueError:
                        continue
                else:
                    continue
            else:
                continue

            # Extract and save images
            for embed_id in embed_ids:
                img_idx += 1
                image_zip_path = image_rels[embed_id]
                if not index.exists(image_zip_path):
                    warn(f"Image file not found in xlsx: {image_zip_path}")
                    continue

                try:
                    img_data = index.read(image_zip_path)

                    # Determine extension from path or magic bytes
                    file_extension = image_zip_path.split('.')[-1].lower()
                    if file_extension not in ('png', 'jpg', 'jpeg', 'gif', 'bmp', 'tiff', 'webp'):
                        if img_data.startswith(b'\x89PNG'):
                            file_extension = "png"
                        elif img_data.startswith(b'\xff\xd8\xff'):
                            file_extension = "jpg"
                        elif img_data.startswith(b'GIF'):
                            file_extension = "gif"
                        else:
                            file_extension = "png"  # default

                    img_filename = f"{sanitized_sheet}_img_{img_idx}.{file_extension}"
                    img_path = images_dir / img_filename

                    with open(img_path, 'wb') as f:
                        f.write(img_data)

                    relative_path = f"{md_basename}_images/{img_filename}"
                    _add_image(cell_to_image, (cell_row, cell_col), relative_path)

                    info(f"Extracted image to {relative_path} at cell ({cell_row}, {cell_col})")

                except Exception as e:
                    warn(f"Failed to extract image from {image_zip_path}: {e}")
                    continue

    finally:
        if drawing_index is None:
            index.close()

    return cell_to_image


def extract_images_from_sheet(ws, output_dir: Path, sheet_name: str, md_basename: str, opts, xlsx_path: str = None, drawing_index: Optional[WorkbookDrawingIndex] = None) -> Dict[Tuple[int, int], ImagePaths]:
    """Extract images from worksheet and save to external files.

    This function first tries to use the new DrawingML-based extraction (which works
    with all Excel files), then falls back to openpyxl's ws._images if needed.

    This function processes all images in the worksheet, saves them to a subdirectory,
    and returns a mapping of cell coordinates to image paths for Markdown link generation.

    Args:
        ws: openpyxl worksheet object containing images
        output_dir: Base directory where images will be saved
        sheet_name: Name of the current sheet (used in filename generation)
        md_basename: Base name of the markdown file (used as subdirectory name)
        opts: Options dictionary (for future extensibility)
        xlsx_path: Path to the Excel file (required for DrawingML extraction)
        drawing_index: Optional pre-built WorkbookDrawingIndex (see
                       extract_images_from_xlsx_drawing)

    Returns:
        Dict mapping (row, col) tuples to relative image paths.
        Keys are 1-based Excel coordinates, values are paths relative to output_dir
        (a list when a cell holds several images).

    Note:
        - Images are saved in a subdirectory named {md_basename}_images
        - Filename format: {sanitized_sheet_name}_img_{index}.{extension}
        - Supports PNG, JPG, GIF, and other common image formats
    """
    cell_to_image = {}

    # Try DrawingML-based extraction first (works with all Excel files)
    if xlsx_path:
        cell_to_image = extract_images_from_xlsx_drawing(
            xlsx_path, ws, output_dir, sheet_name, md_basename, opts,
            drawing_index=drawing_index,
        )
        if cell_to_image:
            return cell_to_image

    # Fallback to openpyxl's ws._images (may be empty depending on load mode)
    if not hasattr(ws, '_images') or not ws._images:
        return cell_to_image

    # Create subdirectory for images (named after markdown file with _images suffix)
    images_dir = output_dir / f"{md_basename}_images"
    images_dir.mkdir(parents=True, exist_ok=True)

    sanitized_sheet = sanitize_sheet_name(sheet_name)

    for img_idx, img in enumerate(ws._images, start=1):
        try:
            # Extract raw image data from openpyxl image object
            img_data = img._data()

            # Determine file extension from image format
            # Priority: 1) format attribute, 2) magic bytes detection
            file_extension = "png"  # default fallback
            if hasattr(img, 'format'):
                file_extension = img.format.lower()
            elif hasattr(img, '_data'):
                # Detect format from magic bytes (file signatures)
                # PNG: 89 50 4E 47 (\x89PNG)
                # JPEG: FF D8 FF
                # GIF: 47 49 46 (GIF)
                if img_data.startswith(b'\x89PNG'):
                    file_extension = "png"
                elif img_data.startswith(b'\xff\xd8\xff'):
                    file_extension = "jpg"
                elif img_data.startswith(b'GIF'):
                    file_extension = "gif"

            # Generate unique filename for this image
            img_filename = f"{sanitized_sheet}_img_{img_idx}.{file_extension}"
            img_path = images_dir / img_filename

            # Write image data to file
            with open(img_path, 'wb') as f:
                f.write(img_data)

            # Extract cell position from image anchor
            # Different anchor types store position information differently
            if hasattr(img, 'anchor'):
                anchor = img.anchor
                cell_row = None
                cell_col = None

                # TwoCellAnchor: has _from attribute with row/col
                if hasattr(anchor, '_from'):
                    cell_ref = anchor._from
                    # Convert from 0-based (openpyxl) to 1-based (Excel)
                    cell_row = cell_ref.row + 1
                    cell_col = cell_ref.col + 1
                # OneCellAnchor or other types: may have direct row/col
                elif hasattr(anchor, 'row') and hasattr(anchor, 'col'):
                    # Convert from 0-based to 1-based
                    cell_row = anchor.row + 1
                    cell_col = anchor.col + 1
                else:
                    # Unknown anchor type - skip this image
                    warn(f"Unknown anchor type for image {img_idx}, skipping position detection")
                    continue

                # Store mapping with relative path (for portability)
                relative_path = f"{md_basename}_images/{img_filename}"
                _add_image(cell_to_image, (cell_row, cell_col), relative_path)

                info(f"Extracted image to {relative_path} at cell ({cell_row}, {cell_col})")

        except Exception as e:
            warn(f"Failed to extract image {img_idx}: {e}")
            continue

    return cell_to_image
def sanitize_sheet_name(sheet_name: str) -> str:
    """Sanitize sheet name for use in filenames."""
    # Replace filesystem-unsafe characters with underscore
    unsafe_chars = ['/', '\\', ':', '*', '?', '"', '<', '>', '|']
    sanitized = sheet_name
    for ch in unsafe_chars:
        sanitized = sanitized.replace(ch, '_')
    return sanitized


def unique_file_names(titles: List[str], sanitize: Callable[[str], str] = sanitize_sheet_name) -> Dict[str, str]:
    """シート名ごとのファイル名。使えない文字の置き換えで重なる場合は、番号で分ける。"""
    # 置き換えの要らないシート名を先に確保し、番号を付けた名前がそれと重ならないようにする
    names = {t: t for t in titles if sanitize(t) == t}
    def key(name):
        # 大文字と小文字、合成済みと分解済みの文字を区別しないファイルシステムがある
        return unicodedata.normalize("NFC", name).lower()

    used = {key(t) for t in names}
    for title in titles:
        if title in names:
            continue
        base = name = sanitize(title)
        number = 2
        while key(name) in used:
            name = f"{base}_{number}"
            number += 1
        names[title] = name
        used.add(key(name))
    return names
