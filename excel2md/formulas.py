# -*- coding: utf-8 -*-
"""数式の出力。

仕様書参照: §5.1.2 数式

値を読み込むモードの openpyxl は数式を保持しないため、数式が必要なシートがある場合だけ、
数式を読み込むモードでもう一度ブックを開き、対象のセルの値を数式の文字列に置き換える。
"""

import re
from typing import BinaryIO, Callable, Iterable, List, Set, Union

from .cell_utils import cell_display_value
from .drawing_index import WorkbookDrawingIndex
from .output import warn
from .workbook_loader import open_workbook

# 数式を持つセル。末尾の <v> に内容がなければ計算結果が保存されていない
_FORMULA_CELL = re.compile(
    rb"<(?:\w+:)?c\s([^>]*)>\s*<(?:\w+:)?f\b(?:[^>]*/>|[^>]*>[^<]*</(?:\w+:)?f>)"
    rb"\s*(?:<(?:\w+:)?v\s*/>|<(?:\w+:)?v>\s*</(?:\w+:)?v>)?\s*</(?:\w+:)?c>"
)
_REFERENCE = re.compile(rb"\br=[\"']([A-Z]+[0-9]+)[\"']")
_TYPE = re.compile(rb"\bt=[\"'](\w+)[\"']")

# 1つの警告に位置を挙げる最大件数
_MAX_CELLS = 5


def find_uncalculated(sheet_xml: bytes) -> Set[str]:
    """計算結果が保存されていない数式のセルを A1 形式で返す。

    openpyxl などのプログラムが作り、Excel で一度も開いていないブックに現れる。
    計算結果が空文字列のセル (t="str") は含めない。
    """
    cells = set()
    for match in _FORMULA_CELL.finditer(sheet_xml):
        attributes = match.group(1)
        kind = _TYPE.search(attributes)
        reference = _REFERENCE.search(attributes)
        if reference and not (kind and kind.group(1) == b"str"):
            cells.add(reference.group(1).decode())
    return cells


def _formula_text(value) -> str:
    """セルの値が数式ならその文字列を、数式でなければ空文字列を返す。"""
    text = getattr(value, "text", value)  # 配列数式は ArrayFormula で表される
    if not isinstance(text, str) or not text.startswith("="):
        return ""
    # Excel が新しい関数に付ける内部用の接頭辞は画面には表示されない
    return re.sub(r"_xlfn\.(?:_xlws\.)?|_xlpm\.", "", text)


def apply_formulas(
    workbook, sheet_names: Iterable[str], index: WorkbookDrawingIndex,
    open_source: Callable[[], Union[str, BinaryIO]], opts,
) -> None:
    """value_mode に従い、数式を出力するセルの値を数式の文字列に置き換える。

    display でも、計算結果が保存されていないセルは空欄にせず数式を出力する。
    """
    mode = opts["value_mode"]
    uncalculated = {}
    for name in sheet_names:
        cells = find_uncalculated(index.sheet_xml(name))
        if cells:
            uncalculated[name] = cells
    if mode == "display" and not uncalculated:
        return

    formulas = open_workbook(open_source(), data_only=False)
    try:
        for name in sheet_names if mode != "display" else uncalculated:
            if not hasattr(formulas[name], "iter_rows"):
                continue
            missing = uncalculated.get(name, set())
            shown: List[str] = []
            for row in formulas[name].iter_rows():
                for source in row:
                    if source.data_type != "f" or (mode == "display" and source.coordinate not in missing):
                        continue
                    text = _formula_text(source.value)
                    if not text:
                        continue
                    target = workbook[name][source.coordinate]
                    if mode == "display" and target.value is not None:
                        continue  # HYPERLINK 関数のように、表示する値がすでに分かっている
                    if source.coordinate in missing:
                        shown.append(source.coordinate)
                    elif mode == "both":
                        text = f"{cell_display_value(target, opts)} ({text})".lstrip()
                    target.value = text
                    target.data_type = "s"
            if shown:
                listed = ", ".join(shown[:_MAX_CELLS]) + (", ..." if len(shown) > _MAX_CELLS else "")
                warn(
                    f"Sheet '{name}' has {len(shown)} formula(s) without a calculated value ({listed}); "
                    "the formula is output instead. Save the workbook in Excel to get the values."
                )
    finally:
        formulas.close()
