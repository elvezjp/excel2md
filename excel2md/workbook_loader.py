# -*- coding: utf-8 -*-
"""Workbook loading and coordinate utilities.

仕様書参照: §3.1 入力、§4.1 全体処理フロー
"""

import re
import warnings
import zipfile
from io import BytesIO
from typing import List, Tuple

from openpyxl.cell.cell import MergedCell
from openpyxl.reader.excel import ExcelReader
from openpyxl.utils import quote_sheetname, range_boundaries
from openpyxl.utils.cell import range_to_tuple

from .cell_utils import cell_display_value
from .exceptions import WorkbookOpenError
from .output import warn, info
from .package_check import check_package

# 参照先として読むセルの最大数
_MAX_REFERENCED_CELLS = 100000


def load_workbook_safe(path, read_only=False, max_uncompressed_mb=0):
    check_package(path, max_uncompressed_mb)
    return open_workbook(path, read_only=read_only, data_only=True)


def open_workbook(source, **options):
    """検査済みのブックを開く。options は openpyxl の load_workbook と同じ。"""
    try:
        return _read(source, options)
    except Exception as e:
        # openpyxl は、対応していないグラフなどが1つあるだけでブック全体の読み込みに失敗する
        # ことがある。描画オブジェクトは自前で解析しているため、除いて読み込み直す。
        try:
            return _read(_without_drawings(source), options)
        except Exception:
            raise WorkbookOpenError(f"Failed to open workbook: {e}") from e


class _Reader(ExcelReader):
    """結合セルの罫線を作り直さない ExcelReader。

    openpyxl は、結合セルごとに外周のすべてのセルへ罫線を設定し直す。升目を結合した方眼紙では
    読み込み時間の大半を占めるが、罫線はファイルに保存されたもので足りる。
    """

    def read_worksheets(self):
        create = self.wb.create_sheet

        def create_sheet(*args, **kwargs):
            ws = create(*args, **kwargs)
            ws._clean_merge_range = lambda merged: _clean_merge_range(ws, merged)
            return ws

        self.wb.create_sheet = create_sheet
        try:
            super().read_worksheets()
        finally:
            del self.wb.create_sheet


def _clean_merge_range(ws, merged) -> None:
    """結合範囲の左上以外を、値を持たないセルにする。書式は残す。"""
    cells = ws._cells
    for row, col in merged.cells:
        if (row, col) == (merged.min_row, merged.min_col):
            continue
        cell = MergedCell(ws, row, col)
        if (row, col) in cells:
            cell._style = cells[row, col]._style
        cells[row, col] = cell


def _read(source, options):
    with warnings.catch_warnings():
        # 入力規則の拡張やヘッダーなど、openpyxl が対応していないものは自前で読む
        warnings.filterwarnings("ignore", module="openpyxl")
        reader = _Reader(source, **options)
        reader.read()
    return reader.wb


def _without_drawings(source) -> BytesIO:
    """シートから描画オブジェクトへの参照を除いたブックを作る。"""
    copy = BytesIO()
    if hasattr(source, "seek"):
        source.seek(0)
    with zipfile.ZipFile(source) as original, zipfile.ZipFile(copy, "w", zipfile.ZIP_STORED) as target:
        for member in original.infolist():
            data = original.read(member)
            if re.fullmatch(r"xl/(?:worksheets|chartsheets)/_rels/[^/]+\.rels", member.filename):
                data = re.sub(rb"<Relationship\s[^>]*/relationships/drawing[\"'][^>]*/>", b"", data)
            target.writestr(member.filename, data)
    copy.seek(0)
    return copy


def a1_from_rc(r: int, c: int) -> str:
    from openpyxl.utils import get_column_letter
    return f"{get_column_letter(c)}{r}"


def coords_to_excel_range(min_row, min_col, max_row, max_col):
    """Convert cell coordinates (1-based) to an Excel range string (e.g., A1:D10)."""
    return f"{a1_from_rc(min_row, min_col)}:{a1_from_rc(max_row, max_col)}"


def parse_dimension(ws):
    dim = ws.calculate_dimension()
    try:
        min_col, min_row, max_col, max_row = range_boundaries(dim)
        return (min_row, min_col, max_row, max_col)
    except Exception:
        return (1, 1, ws.max_row, ws.max_column)


def referenced_values(workbook, formula: str, opts, sheet: str = "") -> List[str]:
    """セル範囲か、範囲に付けた名前が指すセルの表示値。読めなければ空。sheet はシート名の省略時に使う。"""
    formula = formula.lstrip("=")
    try:
        name = getattr(workbook[sheet], "defined_names", {}).get(formula) if sheet else None
        name = name or workbook.defined_names.get(formula)
        formula = name.attr_text if name else formula
        if "!" not in formula:
            formula = f"{quote_sheetname(sheet)}!{formula}"
        sheet, (left, top, right, bottom) = range_to_tuple(formula)
        if (right - left + 1) * (bottom - top + 1) > _MAX_REFERENCED_CELLS:
            return []
        rows = workbook[sheet.replace("''", "'")].iter_rows(min_row=top, min_col=left, max_row=bottom, max_col=right)
        return [cell_display_value(cell, opts) for row in rows for cell in row]
    except (ValueError, KeyError, TypeError, AttributeError):
        return []


def _split_print_area(value: str):
    """カンマ区切りの印刷領域を分割する。引用符内 (シート名) のカンマでは分割しない。"""
    parts, current, quoted = [], "", False
    for ch in value:
        if ch == "'":
            quoted = not quoted
        if ch == "," and not quoted:
            parts.append(current)
            current = ""
        else:
            current += ch
    parts.append(current)
    return [p.strip() for p in parts if p.strip()]


def print_area_of(ws):
    """シートに設定された印刷領域。未設定なら空。"""
    area = getattr(ws, "print_area", None)
    if area is None:  # read_only のシートは、読み取った値を公開していない
        area = str(getattr(ws, "_print_area", None) or "")
    return area


def visible_areas(ws) -> List[Tuple[int, int, int, int]]:
    """印刷領域。値のある範囲には合わせない。未設定か、解釈できなければシート全体。"""
    areas = []
    try:
        for part in _split_print_area(str(print_area_of(ws))):
            left, top, right, bottom = range_boundaries(part.rsplit("!", 1)[-1])
            areas.append((top or 1, left or 1, bottom or 1048576, right or 16384))
    except (TypeError, ValueError):
        pass
    return areas or [(1, 1, 1048576, 16384)]


def get_print_areas(ws, mode: str, image_cells=()):
    """Get print areas from worksheet, with validation.

    Args:
        ws: Worksheet object
        mode: no_print_area_mode (used_range / entire_sheet_range / skip_sheet)
        image_cells: Optional (row, col) positions of images. The used range only
            covers cells with content, so these positions are counted as used
            too; otherwise images placed beside or below the text would be lost.
            A print area set by the user is never expanded beyond itself.
    """

    areas = []
    image_cells = list(image_cells)
    sheet_max_row = max([ws.max_row] + [r for r, _ in image_cells])
    sheet_max_col = max([ws.max_column] + [c for _, c in image_cells])

    try:
        pa = print_area_of(ws)
        if pa:
            if isinstance(pa, str):
                rngs = _split_print_area(pa)
            else:
                try:
                    rngs = [part for r in pa for part in _split_print_area(str(r))]
                except TypeError:
                    rngs = _split_print_area(str(pa))
            for r in rngs:
                try:
                    range_str = r.rsplit("!", 1)[-1]
                    (min_col, min_row, max_col, max_row) = range_boundaries(range_str)
                    if min_row > max_row or min_col > max_col:
                        warn(f"Invalid print area range (min > max): {r} in sheet '{ws.title}'")
                        continue
                    if min_row < 1 or min_col < 1 or max_row < 1 or max_col < 1:
                        warn(f"Invalid print area range (negative or zero): {r} in sheet '{ws.title}'")
                        continue
                    if max_row > sheet_max_row:
                        warn(f"Print area max_row ({max_row}) exceeds sheet max_row ({sheet_max_row}), limiting to {sheet_max_row} in sheet '{ws.title}'")
                        max_row = sheet_max_row
                    if max_col > sheet_max_col:
                        warn(f"Print area max_col ({max_col}) exceeds sheet max_col ({sheet_max_col}), limiting to {sheet_max_col} in sheet '{ws.title}'")
                        max_col = sheet_max_col
                    if min_row > sheet_max_row or min_col > sheet_max_col:
                        warn(f"Print area min_row/min_col exceeds sheet maximum, skipping range {r} in sheet '{ws.title}'")
                        continue
                    min_row = min(min_row, sheet_max_row)
                    min_col = min(min_col, sheet_max_col)
                    areas.append((min_row, min_col, max_row, max_col))
                except Exception as e:
                    warn(f"Failed to parse print area range '{r}' in sheet '{ws.title}': {e}")
                    continue
    except Exception as e:
        warn(f"Failed to get print area from sheet '{ws.title}': {e}")

    if areas:
        area_str = ", ".join([f"({r0},{c0},{r1},{c1})" for r0, c0, r1, c1 in areas])
        info(f"Print area for sheet '{ws.title}': [{area_str}]")
        return areas

    if mode == "skip_sheet":
        warn(f"No print area set for sheet '{ws.title}', skipping sheet (no_print_area_mode=skip_sheet)")
        return []
    if mode == "entire_sheet_range":
        fallback_area = (1, 1, sheet_max_row, sheet_max_col)
        info(f"No print area set for sheet '{ws.title}', using entire sheet range: {fallback_area}")
        return [fallback_area]
    mr, mc, MR, MC = parse_dimension(ws)
    mr, mc = min([mr] + [r for r, _ in image_cells]), min([mc] + [c for _, c in image_cells])
    MR, MC = max([MR] + [r for r, _ in image_cells]), max([MC] + [c for _, c in image_cells])
    fallback_area = (mr, mc, MR, MC)
    info(f"No print area set for sheet '{ws.title}', using used range: {fallback_area}")
    return [fallback_area]


def fit_areas(ws, areas, image_cells=(), max_cells: int = 0):
    """範囲が上限を超えるときに、処理できる大きさまで縮める (Issue #54)。

    離れた1セルや書式だけで範囲が巨大になったシートでは、まず値のある範囲へ縮める。
    それでも超える場合だけ、上限に収まる行数で打ち切る。

    Returns:
        (範囲のリスト, 打ち切って内容を失ったか)
    """
    def size(rects):
        r0, c0, r1, c1 = bounding_area(rects)
        return (r1 - r0 + 1) * (c1 - c0 + 1)

    if not areas or not max_cells or size(areas) <= max_cells:
        return areas, False

    cells = getattr(ws, "_cells", None)  # read_only では得られない
    if cells is not None:
        used = [pos for pos, cell in cells.items() if cell.value is not None] + list(image_cells)
        fitted = []
        for r0, c0, r1, c1 in areas:
            inside = [(r, c) for r, c in used if r0 <= r <= r1 and c0 <= c <= c1]
            if inside:
                rows, cols = [r for r, _ in inside], [c for _, c in inside]
                fitted.append((min(rows), min(cols), max(rows), max(cols)))
        r0, c0 = areas[0][:2]
        areas = fitted or [(r0, c0, r0, c0)]
        if size(areas) <= max_cells:
            info(f"Range of sheet '{ws.title}' was reduced to the cells that have values")
            return areas, False

    top, left, _, right = bounding_area(areas)
    last_row = top + max(1, max_cells // (right - left + 1)) - 1
    warn(f"Sheet '{ws.title}' exceeds {max_cells:,} cells; rows after {last_row} were dropped "
         "(change the limit with --max-cells-per-sheet)")
    return [(r0, c0, min(r1, last_row), c1) for r0, c0, r1, c1 in areas if r0 <= last_row], True


def bounding_area(areas):
    """複数の矩形の外接矩形を返す。"""
    return (
        min(a[0] for a in areas), min(a[1] for a in areas),
        max(a[2] for a in areas), max(a[3] for a in areas),
    )
