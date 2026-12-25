# -*- coding: utf-8 -*-
"""取り消し線のあるセルの読み取りと注記。

仕様書参照: spec.md §3.2.1、spec_appendix.md §C.9
"""

import warnings
import zipfile
from typing import Dict, List, Optional, Tuple

from .cell_utils import cell_display_value, normalize_text
from .table_detection import hidden_cell_checker
from .workbook_loader import a1_from_rc, csv_origin_note
from .workbook_source import workbook_file

Cell = Tuple[int, int]
Pieces = List[Tuple[str, bool]]  # セルの文字を書式の変わり目で分けたもの。(文字, 取り消し線があるか)

LABEL = "- **取り消し線**: "


def struck_parts(pieces: Pieces, opts) -> Optional[List[str]]:
    """取り消し線のある部分の説明。セル全体なら空のリスト、取り消し線がなければ None。"""
    text = ""
    parts: List[Tuple[int, str]] = []  # 続けて取り消し線がある部分の、開始位置と文字
    previous = False
    for piece, struck in pieces:
        piece = normalize_text(piece, {**opts, "strip_whitespace": False})
        piece = piece.replace("\r\n", " ").replace("\n", " ").replace("\r", " ")
        if struck:
            if previous:
                parts[-1] = (parts[-1][0], parts[-1][1] + piece)
            else:
                parts.append((len(text), piece))
        previous = struck
        text += piece
    if not any(part.strip() for _, part in parts):
        return None
    if not any(piece.strip() for piece, struck in pieces if not struck):
        return []
    return [_quote(text, start, part) for start, part in parts if part.strip()]


def _quote(text: str, start: int, part: str) -> str:
    """同じ文字がセルに複数ある場合は、何番目かを付ける。"""
    start += len(part) - len(part.lstrip())
    part = part.strip()
    found = [i for i in range(len(text)) if text.startswith(part, i)]
    return f"「{part}」" + (f"（{found.index(start) + 1}つ目）" if len(found) > 1 else "")


def strikethrough_note(cells: Dict[Cell, List[str]], area: Tuple[int, int, int, int]) -> str:
    """セルごとの struck_parts() の結果を、セルの番地の順に1行にまとめる。

    全体に取り消し線があるセルは、隣り合うものを `A5:F6` のような範囲にする。
    CSVがA1から始まらない場合は、セルの番地とCSVの位置を対応させられるように、左上のセルの番地も書く。
    """
    if not cells:
        return ""
    areas: List[List[int]] = []  # [最小行, 最小列, 最大行, 最大列]
    for row, column in sorted(cell for cell, parts in cells.items() if not parts):
        if areas and areas[-1][0] == row and areas[-1][3] == column - 1:
            areas[-1][3] = column
        else:
            areas.append([row, column, row, column])
    merged: Dict[Tuple[int, int], List[int]] = {}  # 列の範囲ごとの、最後の範囲
    entries: List[Tuple[int, int, str]] = []
    joined = []
    for run in areas:
        above = merged.get((run[1], run[3]))
        if above is not None and above[2] == run[0] - 1:
            above[2] = run[2]
        else:
            merged[run[1], run[3]] = run
            joined.append(run)
    for top, left, bottom, right in joined:
        first, last = a1_from_rc(top, left), a1_from_rc(bottom, right)
        entries.append((top, left, first if first == last else f"{first}:{last}"))
    entries += [(*cell, f"{a1_from_rc(*cell)}の{''.join(parts)}") for cell, parts in cells.items() if parts]
    return "、".join(text for _, _, text in sorted(entries)) + csv_origin_note(area)


class StrikethroughReader:
    """変換するブックの、取り消し線のあるセルを読む。"""

    def __init__(self, wb, path):
        self._has_struck_font = any(font.strike for font in wb._fonts)
        self._rich = self._read_rich_text(path, b"rPr" if self._has_struck_font else b"strike")

    @staticmethod
    def _read_rich_text(path, marker: bytes) -> Dict[Tuple[str, int, int], List[Tuple[str, Optional[bool]]]]:
        """文字ごとに書式の違うセル。取り消し線の指定がない部分は None (セルの書式に従う)。"""
        with zipfile.ZipFile(workbook_file(path)) as archive:
            # ブックを読み直すのは、結果が変わりうるときだけにする。文字の書式 (rPr) は、
            # セルの取り消し線を打ち消すこともあるため、取り消し線のある書式があれば必ず調べる
            if not any(marker in archive.read(name) for name in archive.namelist()
                       if name == "xl/sharedStrings.xml" or name.startswith("xl/worksheets/")):
                return {}
        from openpyxl import load_workbook
        from openpyxl.cell.rich_text import CellRichText, TextBlock
        cells = {}
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")  # 最初の読み込みで表示した警告を繰り返さない
            wb = load_workbook(workbook_file(path), data_only=True, rich_text=True)  # read_only では、セル内に保存された書式を読めない
        for ws in wb.worksheets:
            # iter_rows() は空のセルも作るため、離れた場所に書式があるシートで膨大な数になる
            for cell in ws._cells.values():
                if isinstance(cell.value, CellRichText):
                    cells[ws.title, cell.row, cell.column] = [
                        (p.text, bool(p.font.strike)) if isinstance(p, TextBlock) else (p, None)
                        for p in cell.value]
        return cells

    def note(self, ws, area, opts, merged_lookup) -> str:
        """出力した範囲の注記。取り消し線がなければ空。"""
        if not self._has_struck_font and not self._rich:
            return ""
        is_hidden = hidden_cell_checker(ws, opts.get("hidden_policy"))
        spread = opts.get("csv_apply_merge_policy", True) and opts.get("merge_policy") != "top_left_only"
        cells: Dict[Cell, List[str]] = {}
        top, left, bottom, right = area
        for row in range(top, bottom + 1):
            for column in range(left, right + 1):
                corner = merged_lookup.get((row, column), (row, column))
                if is_hidden(row, column) or (corner != (row, column) and not spread):
                    continue
                cell = ws.cell(row=corner[0], column=corner[1])
                if cell.value is None:
                    continue
                struck = bool(cell.font.strike)
                rich = self._rich.get((ws.title, *corner))
                if not struck and rich is None:
                    continue
                text = cell_display_value(cell, opts)
                if not text.strip():
                    continue
                if isinstance(cell.value, str):
                    text = cell.value  # 表示形式で加わる文字は、セルの文字ではない
                pieces = [(t, struck if s is None else s) for t, s in rich] if rich else [(text, struck)]
                parts = struck_parts(pieces, opts)
                if parts is not None:
                    cells[row, column] = parts
        return strikethrough_note(cells, area)
