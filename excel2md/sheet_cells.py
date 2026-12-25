# -*- coding: utf-8 -*-
"""レイアウト解析のための、セルの値・罫線・塗りつぶしの読み取り。

仕様書参照: §4.2 レイアウト解析フロー
"""

import statistics
from dataclasses import dataclass
from typing import Any, Dict, Iterable, List, Set, Tuple

from .cell_utils import cell_display_value, normalize_numeric_text
from .table_detection import collect_hidden

Area = Tuple[int, int, int, int]
Sides = Tuple[bool, bool, bool, bool]  # 左、右、上、下の罫線の有無

# 列幅の中央値がこの文字数以下のシートを方眼紙とみなす (Excel の既定は約 8.4)
_GRID_PAPER_WIDTH = 5.0

# セルの位置 → 塗りつぶしの色 (RRGGBB。テーマの色などで分からないものは識別用の "?" 付きの文字列)
Fills = Dict[Tuple[int, int], str]


@dataclass
class Cell:
    """値のあるセル。結合セルは範囲全体で1つ。"""

    row: int
    col: int
    bottom: int
    right: int
    text: str
    source: Any


def is_grid_paper(ws, area: Area) -> bool:
    """列幅を狭くそろえた「方眼紙」のシートかどうか。"""
    dimensions = getattr(ws, "column_dimensions", None)
    if not dimensions:
        return False
    sheet_format = getattr(ws, "sheet_format", None)
    default = getattr(sheet_format, "defaultColWidth", None) or getattr(sheet_format, "baseColWidth", None) or 8
    _, first, _, last = area
    widths = {}
    for dimension in dimensions.values():
        if dimension.width and dimension.min:
            for col in range(max(first, dimension.min), min(last, dimension.max or dimension.min) + 1):
                widths[col] = dimension.width
    values = [widths.get(col, default) for col in range(first, last + 1)]
    return len(values) >= 5 and statistics.median(values) <= _GRID_PAPER_WIDTH


class Borders:
    """範囲内の罫線。"""

    def __init__(self):
        self.boxed: Set[Tuple[int, int]] = set()  # 2辺以上に罫線があるセル
        self.vertical: Set[Tuple[int, int]] = set()  # (行, 列): 列の左側に縦線がある
        self.horizontal: Set[Tuple[int, int]] = set()  # (行, 列): 行の上側に横線がある
        self.faces: Dict[Tuple[int, int], Area] = {}  # 四方を線で囲まれた、複数セルの長方形

    def add(self, row: int, col: int, sides: Sides) -> None:
        left, right, top, bottom = sides
        if left:
            self.vertical.add((row, col))
        if right:
            self.vertical.add((row, col + 1))
        if top:
            self.horizontal.add((row, col))
        if bottom:
            self.horizontal.add((row + 1, col))
        if sum(sides) >= 2:
            self.boxed.add((row, col))

    def find_faces(self) -> None:
        """四方を線で囲まれた長方形を探す。

        方眼紙では、セルを結合せず、複数のセルの外周にだけ線を引いて表の升目を描くことが多い。
        """
        if not self.vertical or not self.horizontal:
            return
        rows = [row for row, _ in self.vertical]
        cols = [col for _, col in self.horizontal]
        top, bottom, left, right = min(rows), max(rows), min(cols), max(cols)
        seen: Set[Tuple[int, int]] = set()
        for start in sorted(self.vertical & self.horizontal):  # 長方形の左上には、左と上の線がある
            if start in seen:
                continue
            seen.add(start)
            face = [start]
            closed = True
            for row, col in face:  # 見つけたセルを face に足しながら進む
                neighbors = []
                if (row, col) not in self.vertical:
                    neighbors.append((row, col - 1))
                if (row, col + 1) not in self.vertical:
                    neighbors.append((row, col + 1))
                if (row, col) not in self.horizontal:
                    neighbors.append((row - 1, col))
                if (row + 1, col) not in self.horizontal:
                    neighbors.append((row + 1, col))
                for near in neighbors:
                    if not (top <= near[0] <= bottom and left <= near[1] <= right):
                        closed = False
                    elif near not in seen:
                        seen.add(near)
                        face.append(near)
            box = (
                min(row for row, _ in face), min(col for _, col in face),
                max(row for row, _ in face), max(col for _, col in face),
            )
            size = (box[2] - box[0] + 1) * (box[3] - box[1] + 1)
            if closed and len(face) == size > 1:
                self.faces.update(dict.fromkeys(face, box))
        self.boxed.update(self.faces)


def _sides(cell, cache: Dict[Any, Sides]) -> Sides:
    key = getattr(getattr(cell, "_style", None), "borderId", None)
    if key is None or key not in cache:
        border = getattr(cell, "border", None)
        sides = tuple(
            getattr(getattr(border, name, None), "style", None) not in (None, "none")
            for name in ("left", "right", "top", "bottom")
        )
        if key is None:
            return sides  # type: ignore[return-value]
        cache[key] = sides  # type: ignore[assignment]
    return cache[key]


def _fill_color(cell) -> str:
    """塗りつぶしの色。塗りつぶしがないか白なら空文字列。"""
    fill = getattr(cell, "fill", None)
    if getattr(fill, "patternType", None) in (None, "none"):
        return ""
    color: Any = getattr(fill, "fgColor", None)
    kind = getattr(color, "type", None)
    if kind == "rgb":
        rgb = str(color.rgb)[-6:].upper()
        return "" if rgb == "FFFFFF" else rgb
    if kind == "theme":
        # テーマの 0 番は背景色 (通常は白)
        return "" if color.theme == 0 and not color.tint else f"?theme{color.theme}:{color.tint:.2f}"
    return "" if getattr(color, "indexed", None) in (1, 9, 64, 65) else f"?indexed{getattr(color, 'indexed', '')}"


def _centered_spans(slots: Dict[Tuple[int, int], bool], right: int) -> Dict[Tuple[int, int], int]:
    """「選択範囲内で中央」の文字が広がる右端の列。slots は、その配置のセル → 値があるか。"""
    spans = {}
    for (row, col), has_value in slots.items():
        if not has_value:
            continue
        end = col
        while end < right and slots.get((row, end + 1)) is False:
            end += 1
        if end > col:
            spans[row, col] = end
    return spans


def _perimeter(top: int, left: int, bottom: int, right: int) -> Iterable[Tuple[int, int]]:
    for col in range(left, right + 1):
        yield top, col
        yield bottom, col
    for row in range(top + 1, bottom):
        yield row, left
        yield row, right


def _iter_cells(ws, area: Area):
    cells = getattr(ws, "_cells", None)
    if cells is None:  # read_only
        for row in ws.iter_rows(min_row=area[0], min_col=area[1], max_row=area[2], max_col=area[3]):
            for cell in row:
                if getattr(cell, "row", None):
                    yield cell.row, cell.column, cell
        return
    for (row, col), cell in list(cells.items()):
        if area[0] <= row <= area[2] and area[1] <= col <= area[3]:
            yield row, col, cell


def _merged_boxes(ws, area: Area) -> Dict[Tuple[int, int], Area]:
    """左上のセル → 結合セルの範囲。area からはみ出す部分は除く。"""
    merged = {}
    for rng in getattr(getattr(ws, "merged_cells", None), "ranges", None) or []:
        if area[0] <= rng.min_row <= area[2] and area[1] <= rng.min_col <= area[3]:
            merged[rng.min_row, rng.min_col] = (
                rng.min_row, rng.min_col, min(rng.max_row, area[2]), min(rng.max_col, area[3])
            )
    return merged


class _StyleCache:
    """書式の番号ごとに1回だけ調べた結果。セルの書式は、参照するたびに複製されて遅い。"""

    def __init__(self) -> None:
        self.sides: Dict[Any, Sides] = {}
        self.fills: Dict[Any, str] = {}
        self.centered: Dict[Any, bool] = {}

    def fill_of(self, cell) -> str:
        key = getattr(getattr(cell, "_style", None), "fillId", None)
        if key is not None and key not in self.fills:
            self.fills[key] = _fill_color(cell)
        return self.fills.get(key, "")

    def is_centered(self, cell) -> bool:
        """「選択範囲内で中央」の配置か。"""
        key = getattr(getattr(cell, "_style", None), "alignmentId", None)
        if not key:
            return False
        if key not in self.centered:
            self.centered[key] = cell.alignment.horizontal == "centerContinuous"
        return self.centered[key]


def read_cells(ws, area: Area, opts) -> Tuple[List[Cell], Borders, Fills]:
    """範囲内の、値のあるセル (上から順)、罫線、値のないセルの塗りつぶしを返す。"""
    hidden_rows: Set[int] = set()
    hidden_cols: Set[int] = set()
    if opts.get("hidden_policy") == "exclude":
        hidden_rows, hidden_cols = collect_hidden(ws)

    merged = _merged_boxes(ws, area)
    borders = Borders()
    styles = _StyleCache()
    contents = []
    sides_of = {}
    fills: Fills = {}
    centered: Dict[Tuple[int, int], bool] = {}
    for row, col, cell in _iter_cells(ws, area):
        sides = _sides(cell, styles.sides)
        if any(sides):
            sides_of[row, col] = sides
            borders.add(row, col, sides)
        _, _, bottom, right = merged.get((row, col), (row, col, row, col))
        # 結合セルは、一部でも表示されていれば残す
        if hidden_rows and all(r in hidden_rows for r in range(row, bottom + 1)):
            continue
        if hidden_cols and all(c in hidden_cols for c in range(col, right + 1)):
            continue
        text = normalize_numeric_text(cell_display_value(cell, opts), opts)
        has_text = bool(text and text.strip())
        if styles.is_centered(cell):
            centered[row, col] = has_text
        if has_text:
            contents.append(Cell(row, col, bottom, right, text, cell))
        elif styles.fill_of(cell):
            fills[row, col] = styles.fill_of(cell)

    spans = _centered_spans(centered, area[3])
    for content in contents if spans else []:
        content.right = max(content.right, spans.get((content.row, content.col), 0))

    # 結合セルの罫線は外周のセルに分かれているため、範囲全体で判定する
    for box in merged.values():
        edge = set(_perimeter(*box))
        union = [any(sides_of.get(position, (False,) * 4)[i] for position in edge) for i in range(4)]
        if sum(union) >= 2:
            borders.boxed |= edge
    borders.find_faces()
    contents.sort(key=lambda cell: (cell.row, cell.col))
    return contents, borders, fills
