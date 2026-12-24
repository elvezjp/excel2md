# -*- coding: utf-8 -*-
"""Workbook loading and coordinate utilities.

仕様書参照: §3.1 入力、§4.1 全体処理フロー
"""

from .exceptions import WorkbookOpenError
from .output import warn, info


def load_workbook_safe(path, read_only=False):
    try:
        from openpyxl import load_workbook
        # read_only=False で fill 等のスタイル参照を確実化
        wb = load_workbook(filename=path, read_only=read_only, data_only=True)
        return wb
    except Exception as e:
        # Issue #36: ライブラリ利用者のプロセスを sys.exit で落とさず、例外で伝播する。
        # CLI 経路では cli.main() がこの例外を catch して exit code 2 に翻訳する。
        raise WorkbookOpenError(f"Failed to open workbook: {e}") from e


def a1_from_rc(r: int, c: int) -> str:
    from openpyxl.utils import get_column_letter
    return f"{get_column_letter(c)}{r}"


def parse_dimension(ws):
    dim = ws.calculate_dimension()
    from openpyxl.utils import range_boundaries
    try:
        min_col, min_row, max_col, max_row = range_boundaries(dim)
        return (min_row, min_col, max_row, max_col)
    except Exception:
        return (1, 1, ws.max_row, ws.max_column)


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
    from openpyxl.utils import range_boundaries

    areas = []
    image_cells = list(image_cells)
    sheet_max_row = max([ws.max_row] + [r for r, _ in image_cells])
    sheet_max_col = max([ws.max_column] + [c for _, c in image_cells])

    try:
        pa = ws.print_area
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


def bounding_area(areas):
    """複数の矩形の外接矩形を返す。"""
    return (
        min(a[0] for a in areas), min(a[1] for a in areas),
        max(a[2] for a in areas), max(a[3] for a in areas),
    )
