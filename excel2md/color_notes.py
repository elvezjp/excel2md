# -*- coding: utf-8 -*-
"""背景や文字の色で意味を表した部分の説明。

仕様書参照: §4.4 色の説明

色の多くは飾りのため、表の一部の行やセルだけに付いた色と、「赤字は変更箇所」のように
シートの中で説明されている色だけを対象にする。
"""

import re
from typing import Any, Dict, List, Optional, Tuple, Union

from .cell_marks import ColoredRuns
from .cell_utils import hyperlink_info, md_escape
from .colors import color_name, color_rgb
from .layout import Block, TableBlock, TextBlock
from .sheet_cells import Cell

_MAX_ITEMS = 10
_MAX_LENGTH = 20
# 色の付いた行がこの割合を超える表では、行ごとの色分けなどの飾りとみなす
_MAX_RATIO = 0.4
_TOTAL = re.compile(r"^(?:合\s*計|小\s*計|総\s*計|総合計|計|total|subtotal)", re.IGNORECASE)
_BACKGROUND, _FONT = "背景", "文字"


def _listed(names: List[str]) -> str:
    names = list(dict.fromkeys(names))
    rest = f" ほか{len(names) - _MAX_ITEMS}件" if len(names) > _MAX_ITEMS else ""
    return "、".join(names[:_MAX_ITEMS]) + rest


def _quoted(value: Union[Cell, str]) -> str:
    text = " ".join((value if isinstance(value, str) else value.text).split())
    return f"「{md_escape(text[:_MAX_LENGTH])}{'…' if len(text) > _MAX_LENGTH else ''}」"


class ColorNotes:
    """1枚のシートの、色の説明を作る。"""

    def __init__(self, theme: List[str], partial: Optional[Dict[Tuple[int, int], ColoredRuns]] = None) -> None:
        self.theme = theme
        # 文字の一部だけに付いた色
        self.partial: Dict[Tuple[int, int], List[Tuple[str, str]]] = {}
        for position, runs in (partial or {}).items():
            named = [(text, color_name(color_rgb(color, theme), font=True)) for text, color in runs if text.strip()]
            if any(name for _, name in named):
                self.partial[position] = [(text, name) for text, name in named if name]
        self.names: Dict[Tuple[str, Any], str] = {}
        self.legend = ""  # 色を説明していそうな文
        self.lines: List[Cell] = []

    def read(self, blocks: List[Block]) -> None:
        """シートの文章から、色の説明と、文章の文字の色を読み取る。"""
        cells = [cell for block in blocks if isinstance(block, TextBlock) for line in block.lines for cell in line.cells]
        texts = [cell.text for cell in cells]
        texts += [
            cell.text for block in blocks if isinstance(block, TableBlock) for row in block.rows for part in row for cell in part
        ]
        self.legend += "\n" + "\n".join(text for text in texts if re.search(r"[赤青緑黄紫灰橙]|オレンジ|ピンク|水色", text))
        self.lines += cells

    def _explained(self, name: str, text: str = "") -> bool:
        return bool(re.search(rf"{name.replace('薄い', '').replace('灰色', '灰')}(?:字|色|の?文字|の?背景|の?セル|の?部分|の?箇所|の?行)", text or self.legend))

    def _name(self, cell: Cell, kind: str) -> str:
        """セルの背景か文字の色の名前。同じ書式の結果は使い回す。"""
        style = getattr(cell.source, "_style", None)
        if style is None:
            return ""
        key = kind, style.fillId if kind == _BACKGROUND else style.fontId
        if key not in self.names:
            if kind == _FONT:
                color = getattr(cell.source.font, "color", None)
            else:
                fill = cell.source.fill
                color = fill.fgColor if getattr(fill, "patternType", None) == "solid" else None
            self.names[key] = color_name(color_rgb(color, self.theme), font=kind == _FONT)
        name = self.names[key]
        return "" if name and kind == _FONT and hyperlink_info(cell.source) else name

    def table_note(self, rows: List[List[List[Cell]]]) -> str:
        """表の見出しより下の行の、色の説明。"""
        styled = {
            (style.fillId, style.fontId): cell for row in rows for cells in row for cell in cells
            for style in [getattr(cell.source, "_style", None)] if style is not None
        }
        if not self.partial and not any(self._name(cell, kind) for cell in styled.values() for kind in (_BACKGROUND, _FONT)):
            return ""  # 大きな表の多くは色がない
        lines = [list({id(cell): cell for cells in row for cell in cells if cell.source is not None}.values()) for row in rows]
        # 1つだけ値のある行は区切りの見出し
        lines = [line for line in lines if len(line) > 1 and not _TOTAL.match(line[0].text.strip())]
        notes = []
        for kind in (_BACKGROUND, _FONT):
            columns: Dict[Tuple[int, str], int] = {}
            named = [[(cell, self._name(cell, kind)) for cell in line] for line in lines]
            for line in named:
                for cell, name in line:
                    columns[cell.col, name] = columns.get((cell.col, name), 0) + 1
            found: Dict[str, List[str]] = {}
            count: Dict[str, int] = {}
            for line in named:
                # 列全体に付いた色は、項目名などの飾り
                colored = [(cell, name) for cell, name in line if name and columns[cell.col, name] <= 0.8 * len(lines)]
                for name in dict.fromkeys(name for _, name in colored):
                    cells = [cell for cell, other in colored if other == name]
                    whole = len(cells) == len(line)
                    found.setdefault(name, []).extend(
                        [_quoted(line[0][0]) + "の行"] if whole
                        else [_quoted(cell) if cell is line[0][0] else f"{_quoted(line[0][0])}の行の{_quoted(cell)}" for cell in cells]
                    )
                    count[name] = count.get(name, 0) + 1
                for cell, whole_name in line if kind == _FONT else []:
                    for text, name in self.partial.get((cell.row, cell.col), []) if not whole_name else []:
                        place = _quoted(text) if cell is line[0][0] else f"{_quoted(line[0][0])}の行の{_quoted(text)}"
                        found.setdefault(name, []).append(place)
                        count.setdefault(name, 0)
            for name, places in found.items():
                single = len(places) == 1 and not places[0].endswith("の行")  # 小さな表の1か所だけの色
                if single or count[name] <= _MAX_RATIO * len(lines) or self._explained(name):
                    notes.append(f"{kind}が{name}: {_listed(places)}")
        return "※ " + "／".join(notes) if notes else ""

    def text_note(self) -> str:
        """文章のうち、シートの中で説明されている色の文字。"""
        found: Dict[str, List[str]] = {}
        for cell in self.lines:
            name = self._name(cell, _FONT)
            if name and self._explained(name) and not self._explained(name, cell.text):
                found.setdefault(name, []).append(_quoted(cell))
            elif not name:
                for text, part in self.partial.get((cell.row, cell.col), []):
                    if self._explained(part) and not self._explained(part, text):
                        found.setdefault(part, []).append(_quoted(text))
        return "※ " + "／".join(f"文字が{name}: {_listed(places)}" for name, places in found.items()) if found else ""
