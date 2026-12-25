# -*- coding: utf-8 -*-
"""数式の一覧 (value_mode=both)。

仕様書参照: spec.md §3.2.1、spec_appendix.md §C.10
"""

import re
import warnings
from typing import Dict, List, Sequence, Tuple

from .cell_utils import formula_text
from .table_detection import hidden_cell_checker
from .workbook_loader import a1_from_rc, csv_origin_note
from .workbook_source import workbook_file

Cell = Tuple[int, int]
Area = Tuple[int, int, int, int]

LABEL = "- **数式**: "


def formula_lines(formulas: Dict[Cell, str], area: Area = None) -> List[str]:
    """最初に件数、続けてセルごとの `D2: =B2*C2`。数式がなければ空のリスト。

    area はCSVの範囲。CSVがA1から始まらない場合は、左上のセルの番地も書く。
    """
    if not formulas:
        return []
    origin = csv_origin_note(area) if area else ""
    # 1つの数式を1行にするため、数式の中の改行はCSVと同じく空白にする
    return [f"{len(formulas)}個{origin}"] + [
        f"{a1_from_rc(*cell)}: " + re.sub("\r\n|\r|\n", " ", text) for cell, text in sorted(formulas.items())]


def formula_block(lines: List[str]) -> str:
    """formula_lines() の結果を、Markdownに書く形にしたもの。"""
    return "\n".join([LABEL + lines[0], "", "```text", *lines[1:], "```", ""]) + "\n"


class FormulaReader:
    """変換するブックの数式を読む。

    openpyxl は計算結果と数式を同時に読めないため、数式だけを別に読み込む。
    """

    def __init__(self, path):
        from openpyxl import load_workbook
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")  # 最初の読み込みで表示した警告を繰り返さない
            self._workbook = load_workbook(workbook_file(path), read_only=True, data_only=False)

    def close(self):
        self._workbook.close()

    def read(self, ws, areas: Sequence[Area], opts, merged_lookup) -> Dict[Cell, str]:
        """範囲の中のセルの数式。hidden_policy で除くセルは含まない。

        merged_lookup の左上以外のセルに残っている数式は、Excelに表示されないため含まない。
        """
        is_hidden = hidden_cell_checker(ws, opts.get("hidden_policy"))
        formulas = {}
        for top, left, bottom, right in areas:
            for row in self._workbook[ws.title].iter_rows(top, bottom, left, right):
                for cell in row:
                    if cell.data_type != "f" or is_hidden(cell.row, cell.column):
                        continue
                    position = (cell.row, cell.column)
                    if merged_lookup.get(position, position) == position:
                        formulas[position] = formula_text(cell.value)
        return formulas
