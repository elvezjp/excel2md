# -*- coding: utf-8 -*-
"""Workbook loading and coordinate utilities.

仕様書参照: §3.1 入力、§4.1 全体処理フロー
"""

import re
import warnings
import zipfile
from xml.parsers import expat

from defusedxml.common import DefusedXmlException
from defusedxml.ElementTree import fromstring

from .exceptions import WorkbookOpenError
from .output import warn, info

_MAX_ROW = 1048576
_MAX_COL = 16384
_PRINT_AREA_SEPARATOR = re.compile(r",(?=(?:[^']*'[^']*')*[^']*$)")
# セル範囲 ($A$1:$C$9、$A$1)、列全体 ($A:$C)、行全体 ($1:$5)
_PRINT_AREA_RANGE = re.compile(
    r"\$?[A-Z]{1,3}\$?\d+(:\$?[A-Z]{1,3}\$?\d+)?|(?P<columns>\$?[A-Z]{1,3}:\$?[A-Z]{1,3})|(?P<rows>\$?\d+:\$?\d+)")


class _EntityDeclared(Exception):
    """XMLの読み取りを、エンティティの宣言で打ち切ったことを示す。"""


def count_range_cells(path) -> int:
    """結合とリンクの範囲にあるセルの数。同じセルを含む範囲が複数あれば、その数だけ数える。

    openpyxl は、空のセルでも、範囲にあるすべてのセルを読み込みのときに作る。数バイトの指定で
    メモリを使い切れるため、読み込む前に数える。
    """
    from openpyxl.utils import range_boundaries

    total = 0

    def start(name, attributes):
        nonlocal total
        if name.rpartition(":")[2] not in ("mergeCell", "hyperlink") or "ref" not in attributes:
            return
        try:
            left, top, right, bottom = range_boundaries(attributes["ref"])
        except (TypeError, ValueError):
            return  # 読めない範囲は、openpyxl の扱いに任せる
        columns, rows = (right or _MAX_COL) - (left or 1) + 1, (bottom or _MAX_ROW) - (top or 1) + 1
        total += max(columns, 0) * max(rows, 0)  # 始点と終点が逆の範囲で、合計が減らないようにする

    def refuse_entity(*_):
        raise _EntityDeclared

    with zipfile.ZipFile(path) as archive:
        # シートのXMLの場所はブックの中で自由に決められるため、名前では選ばない
        for member in archive.infolist():
            parser = expat.ParserCreate()
            parser.StartElementHandler = start
            parser.EntityDeclHandler = refuse_entity
            try:
                with archive.open(member) as stream:
                    while chunk := stream.read(1 << 14):
                        parser.Parse(chunk)
            except Exception:
                continue  # XMLではない (画像など) か、このあとの読み込みで同じエラーになる
    return total


def _open_error_message(error) -> str:
    cause = error
    while cause is not None:
        if isinstance(cause, DefusedXmlException):
            return "the XML in the workbook declares entities, which are refused because they can exhaust memory"
        cause = cause.__cause__ or cause.__context__
    return str(error)


def load_workbook_safe(path, read_only=False, data_only=True, max_cells=0):
    """ブックを開く。max_cells は、結合とリンクの範囲にあるセルの数の上限 (0 なら制限しない)。"""
    if max_cells:
        try:
            count = count_range_cells(path)
        except (OSError, zipfile.BadZipFile):
            count = 0  # 開けないファイル。エラーは openpyxl に任せる
        if count > max_cells:
            raise WorkbookOpenError(f"Failed to open workbook: merged cells and hyperlinks cover {count} cells, "
                                    f"more than --max-total-cells ({max_cells})")
    try:
        from openpyxl import load_workbook
        # read_only=False で fill 等のスタイル参照を確実化
        with warnings.catch_warnings():
            # 列全体などの印刷領域は _restore_print_areas() で読む
            warnings.filterwarnings("ignore", message="Print area cannot be set")
            wb = load_workbook(filename=path, read_only=read_only, data_only=data_only)
    except Exception as e:
        # Issue #36: ライブラリ利用者のプロセスを sys.exit で落とさず、例外で伝播する。
        # CLI 経路では cli.main() がこの例外を catch して exit code 2 に翻訳する。
        raise WorkbookOpenError(f"Failed to open workbook: {_open_error_message(e)}") from e
    try:
        _restore_print_areas(wb, path)
    except Exception as e:
        warn(f"Failed to read the print area settings: {e}")
    if not read_only:
        try:
            _restore_replaced_values(wb, path)
        except Exception as e:
            warn(f"Failed to restore the values replaced while loading: {e}")
    else:
        # 読み取り専用のセルは書き換えられないため、値を使うときに原本から読む (cell_utils.format_value)
        wb._excel2md_source = path
    return wb


def _restore_replaced_values(wb, path):
    """openpyxl が別の値に置き換えたセルを、原本の値に戻す。

    日付の形式で、日付にできない大きな数値は #VALUE! に、リンクのある空のセルはリンク先の文字になる。
    """
    from openpyxl.styles import is_date_format

    from .original_cells import OriginalWorkbook

    replaced = {}
    for ws in wb.worksheets:
        for cell in ws._cells.values():  # iter_rows() は、無かったセルまで作ってしまう
            link = cell.hyperlink
            if (cell.data_type == "e" and cell.value == "#VALUE!" and is_date_format(cell.number_format)) or (
                    link and cell.value and cell.value in (link.target, link.location)):
                replaced.setdefault(ws.title, []).append(cell)
    if not replaced:
        return
    with OriginalWorkbook(path) as original:
        for name, cells in replaced.items():
            values = original.sheet(name).values
            for cell in cells:
                value = values.get((cell.row, cell.column))
                if value is None:
                    cell.value = None
                elif cell.data_type == "e" and value.kind == "date" and not value.is_iso:
                    number = float(value.text)
                    cell.value = int(number) if number.is_integer() else number


def print_area_ranges(print_area: str):
    """印刷領域の設定をセル範囲のリストにする。数式など、範囲だけで書かれていない設定は None。"""
    ranges = []
    for part in _PRINT_AREA_SEPARATOR.split(print_area):
        match = _PRINT_AREA_RANGE.fullmatch(part.rsplit("!", 1)[-1])
        if match is None:
            return None
        text = match[0].replace("$", "")
        first, _, last = text.partition(":")
        if match["columns"]:
            text = f"{first}1:{last}{_MAX_ROW}"
        elif match["rows"]:
            text = f"A{first}:XFD{last}"
        ranges.append(text)
    return ranges


def _restore_print_areas(wb, path):
    """openpyxl が読まない印刷領域を設定する (列全体と行全体、read_only のときはすべて)。"""
    with zipfile.ZipFile(path) as archive:
        root = fromstring(archive.read("xl/workbook.xml"))
    names = [sheet.get("name") for sheet in root.iterfind("{*}sheets/{*}sheet")]
    for defined in root.iterfind("{*}definedNames/{*}definedName"):
        if defined.get("name") != "_xlnm.Print_Area" or defined.get("localSheetId") is None or not defined.text:
            continue
        ws = wb[names[int(defined.get("localSheetId"))]]
        if getattr(ws, "print_area", None):
            continue
        ranges = print_area_ranges(defined.text)
        if ranges is None:
            warn(f"Print area '{defined.text}' of sheet '{ws.title}' cannot be read")
        else:
            ws.print_area = ",".join(ranges)


def a1_from_rc(r: int, c: int) -> str:
    from openpyxl.utils import get_column_letter
    return f"{get_column_letter(c)}{r}"


def csv_origin_note(area) -> str:
    """CSVがA1から始まらない場合に、セルの番地とCSVの位置を対応させるための説明。"""
    return "" if tuple(area[:2]) == (1, 1) else f"（CSVの左上は{a1_from_rc(*area[:2])}）"


def parse_dimension(ws):
    dim = ws.calculate_dimension()
    from openpyxl.utils import range_boundaries
    try:
        min_col, min_row, max_col, max_row = range_boundaries(dim)
        return (min_row, min_col, max_row, max_col)
    except Exception:
        return (1, 1, ws.max_row, ws.max_column)


def cell_count(areas) -> int:
    """範囲にあるセルの数。空のセルも数える。"""
    return sum((bottom - top + 1) * (right - left + 1) for top, left, bottom, right in areas)


def bounding_area(areas):
    """複数の印刷領域の外接矩形。"""
    min_rows, min_cols, max_rows, max_cols = zip(*areas)
    return (min(min_rows), min(min_cols), max(max_rows), max(max_cols))


# 画像によって出力範囲がこれより広がったら、警告する
_FAR_IMAGE_ROWS, _FAR_IMAGE_COLUMNS = 200, 50


def get_print_areas(ws, mode: str, image_cells=()):
    """Get print areas from worksheet, with validation.

    Args:
        ws: Worksheet object
        mode: Behavior when no print area is set (no_print_area_mode)
        image_cells: 1-based (row, col) of cells holding images. They count as
                     part of the sheet, like cells with values.
    """
    areas = []
    image_cells = list(image_cells)
    if ws.max_row is None or ws.max_column is None:
        # read_only で、シートの大きさが書かれていないブック
        ws.calculate_dimension(force=True)
    # 画像はセルの値が無い場所にも置かれるため、シートの大きさに含める
    sheet_max_row = max([ws.max_row] + [r for r, _ in image_cells])
    sheet_max_col = max([ws.max_column] + [c for _, c in image_cells])

    try:
        pa = getattr(ws, "print_area", None)  # read_only のシートには、設定がなければこの属性がない
        if pa:
            if isinstance(pa, str):
                # シート名にもカンマを使えるため、引用符の外のカンマだけで分ける
                rngs = _PRINT_AREA_SEPARATOR.split(pa)
            else:
                try:
                    rngs = list(pa)
                except (TypeError, AttributeError):
                    rngs = [pa]
            for r in rngs:
                try:
                    from openpyxl.utils import range_boundaries
                    range_str = str(r)
                    if '!' in range_str:
                        range_str = range_str.rsplit('!', 1)[1]
                    (min_col, min_row, max_col, max_row) = range_boundaries(range_str)
                    if min_row > max_row or min_col > max_col:
                        warn(f"Invalid print area range (min > max): {r} in sheet '{ws.title}'")
                        continue
                    if min_row < 1 or min_col < 1 or max_row < 1 or max_col < 1:
                        warn(f"Invalid print area range (negative or zero): {r} in sheet '{ws.title}'")
                        continue
                    if max_row > sheet_max_row:
                        if max_row < _MAX_ROW:  # 列全体の指定では、シートの最後の行までとするのが正しい
                            warn(f"Print area max_row ({max_row}) exceeds sheet max_row ({sheet_max_row}), limiting to {sheet_max_row} in sheet '{ws.title}'")
                        max_row = sheet_max_row
                    if max_col > sheet_max_col:
                        if max_col < _MAX_COL:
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
    values_area = parse_dimension(ws)
    fallback_area = bounding_area([values_area] + [(r, c, r, c) for r, c in image_cells])
    if (fallback_area[2] - values_area[2] > _FAR_IMAGE_ROWS or fallback_area[3] - values_area[3] > _FAR_IMAGE_COLUMNS):
        # 離れた場所に残った画像が1つあるだけで、空の行と列が大量に出力される
        warn(f"Images far from the values extend the output of sheet '{ws.title}' from "
             f"{a1_from_rc(values_area[2], values_area[3])} to {a1_from_rc(fallback_area[2], fallback_area[3])}; "
             "set a print area to limit the output")
    info(f"No print area set for sheet '{ws.title}', using used range: {fallback_area}")
    return [fallback_area]
