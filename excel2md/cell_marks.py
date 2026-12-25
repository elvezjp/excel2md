# -*- coding: utf-8 -*-
"""値を読むだけでは分からない、セルの内容の補足。

仕様書参照: §5.1.3 取り消し線、§6.3 ハイパーリンク出力形式
"""

import re
from html import unescape
from typing import Any, BinaryIO, Callable, Dict, Iterable, List, Tuple, Union

from openpyxl.cell.rich_text import CellRichText, TextBlock

from .drawing_index import WorkbookDrawingIndex
from .workbook_loader import open_workbook

_SHARED_STRINGS = "xl/sharedStrings.xml"

# =HYPERLINK("リンク先") または =HYPERLINK("リンク先","表示名") のセル
_LITERAL = rb"\s*(?:&quot;|\")((?:(?!&quot;|\").)*)(?:&quot;|\")\s*"
_HYPERLINK = re.compile(
    rb"<(?:\w+:)?c\s[^>]*?\br=[\"']([A-Z]+[0-9]+)[\"'][^>]*>\s*<(?:\w+:)?f>\s*HYPERLINK\("
    + _LITERAL + rb"(?:,(?:" + _LITERAL + rb"|[^<]*))?\)\s*</"
)

# (文字列, 取り消し線があるか) を並べたもの
Runs = List[Tuple[str, bool]]


# (文字列, openpyxl の Color)。色を指定した部分だけ
ColoredRuns = List[Tuple[str, Any]]

# 文字の一部に取り消し線か、黒以外の色がある
_MARKED_RUN = re.compile(rb"<(?:\w+:)?rPr>(?:(?!</(?:\w+:)?rPr>).)*?(?:<(?:\w+:)?strike|<(?:\w+:)?color rgb=\"\w\w(?!000000))", re.DOTALL)


def find_runs(
    sheet_names: Iterable[str], index: WorkbookDrawingIndex, open_source: Callable[[], Union[str, BinaryIO]],
) -> Tuple[Dict[str, Dict[Tuple[int, int], Runs]], Dict[str, Dict[Tuple[int, int], ColoredRuns]]]:
    """文字の一部だけに取り消し線があるセルと、色があるセルを、シートごとに返す。"""
    names = list(sheet_names)
    shared = index.read(_SHARED_STRINGS) if index.exists(_SHARED_STRINGS) else b""
    struck: Dict[str, Dict[Tuple[int, int], Runs]] = {}
    colored: Dict[str, Dict[Tuple[int, int], ColoredRuns]] = {}
    # openpyxl が書いたブックでは、装飾した文字列はシートの XML に直接入る
    if not _MARKED_RUN.search(shared) and not any(_MARKED_RUN.search(index.sheet_xml(name)) for name in names):
        return struck, colored
    workbook = open_workbook(open_source(), data_only=True, rich_text=True)
    try:
        for name in names:
            for position, cell in getattr(workbook[name], "_cells", {}).items():
                if not isinstance(cell.value, CellRichText):
                    continue
                runs = [
                    (part.text, bool(part.font and part.font.strike)) if isinstance(part, TextBlock) else (str(part), False)
                    for part in cell.value
                ]
                if any(strike for _, strike in runs):
                    struck.setdefault(name, {})[position] = runs
                colors = [
                    (part.text, part.font.color) for part in cell.value
                    if isinstance(part, TextBlock) and part.font and part.font.color is not None
                ]
                if colors:
                    colored.setdefault(name, {})[position] = colors
    finally:
        workbook.close()
    return struck, colored


def apply_hyperlink_formulas(workbook, sheet_names: Iterable[str], index: WorkbookDrawingIndex) -> None:
    """HYPERLINK 関数のセルを、リンクを設定したセルと同じに扱う。リンク先が文字列で書かれたものだけが対象。"""
    for name in sheet_names:
        for match in _HYPERLINK.finditer(index.sheet_xml(name)):
            target, label = (unescape((group or b"").decode("utf-8", "replace")) for group in match.group(2, 3))
            cell = workbook[name][match.group(1).decode()]
            if not target or cell.hyperlink:
                continue
            if cell.value is None or str(cell.value).startswith("="):  # 計算結果が保存されていない
                cell.value, cell.data_type = label or target, "s"
            if target.startswith("#"):
                cell.hyperlink = target
                cell.hyperlink.target, cell.hyperlink.location = None, target[1:]
            else:
                cell.hyperlink = target
