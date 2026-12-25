# -*- coding: utf-8 -*-
"""セルで描いた箱や表を結ぶ線の解釈。

仕様書参照: §7.1.1 shapes検出モード

ER図や構成図では、罫線で囲んだセルを箱に見立て、その間に線だけを図形で引くことが多い。
図形につながっていない線の端がセルの箱に触れていれば、その箱を図形とみなす。
"""

from collections import deque
from typing import Callable, Dict, Optional, Tuple

from .drawing_links import distance_to_line
from .drawing_shapes import Drawing, DrawingItem
from .table_detection import build_merged_lookup

_EMU_PER_PIXEL = 9525
_EMU_PER_POINT = 12700
_PIXELS_PER_CHARACTER = 7  # 標準のフォントの場合。列幅の値は余白を含む

# 箱として調べるセルの最大数
_MAX_BOX_CELLS = 5000
# 線の両端のラベル (多重度など) とみなすテキストボックスの、線からの距離
_LABEL_DISTANCE = 400000


def _walk(offset: float, first: int, limit: int, size: Callable[[int], float]) -> int:
    """first 番の行・列の先頭から offset だけ離れた位置にある、行・列の番号。"""
    number = first
    while offset < 0 and number > 1:
        number -= 1
        offset += size(number)
    while offset >= size(number) and number < limit:
        offset -= size(number)
        number += 1
    return number


def cell_at(ws, item: DrawingItem, point: Tuple[float, float]) -> Optional[Tuple[int, int]]:
    """シート上の位置にあるセル。図形の左上のセルを基準に、行の高さと列の幅から求める。"""
    if item.cell is None or item.rect is None or not hasattr(ws, "column_dimensions"):  # グラフシート
        return None
    default_width = ws.sheet_format.defaultColWidth or 64 / _PIXELS_PER_CHARACTER
    default_height = ws.sheet_format.defaultRowHeight or 15.0
    widths: Dict[int, float] = {}
    for dimension in ws.column_dimensions.values():
        width = 0.0 if dimension.hidden else dimension.width if dimension.customWidth else default_width
        for col in range(dimension.min or 0, min(dimension.max or 0, 16384) + 1):
            widths[col] = width

    def column_width(col: int) -> float:
        return widths.get(col, default_width) * _PIXELS_PER_CHARACTER * _EMU_PER_PIXEL

    def row_height(row: int) -> float:
        dimension = ws.row_dimensions[row] if row in ws.row_dimensions else None
        if dimension is not None and dimension.hidden:
            return 0.0
        height = dimension.height if dimension is not None else None
        return (height if height is not None else default_height) * _EMU_PER_POINT

    return (
        _walk(point[1] - item.rect[1], item.cell[0], min(item.cell[0] + 2000, 1048576), row_height),
        _walk(point[0] - item.rect[0], item.cell[1], min(item.cell[1] + 500, 16384), column_width),
    )


class _Boxes:
    """罫線のあるセルのつながり。"""

    def __init__(self, ws) -> None:
        self.cells = ws._cells
        self.merged = build_merged_lookup(ws, (1, 1, 1048576, 16384))
        self.bordered: Dict[int, bool] = {}
        self.found: Dict[Tuple[int, int], Optional[DrawingItem]] = {}

    def _has_border(self, position: Tuple[int, int]) -> bool:
        cell = self.cells.get(position)
        if cell is None:
            return False
        key = cell._style.borderId
        if key not in self.bordered:
            border = cell.border
            self.bordered[key] = any(
                getattr(getattr(border, side, None), "style", None) for side in ("left", "right", "top", "bottom")
            )
        return self.bordered[key] or position in self.merged

    def near(self, position: Tuple[int, int]) -> Optional[DrawingItem]:
        """位置にあるか、上下左右で隣り合う箱。"""
        row, col = position
        for near in (position, (row, col - 1), (row, col + 1), (row - 1, col), (row + 1, col)):
            box = self._box(near)
            if box is not None:
                return box
        return None

    def _box(self, start: Tuple[int, int]) -> Optional[DrawingItem]:
        if start in self.found:
            return self.found[start]
        if not self._has_border(start):
            return None
        seen = {start}
        queue = deque([start])
        while queue and len(seen) <= _MAX_BOX_CELLS:
            row, col = queue.popleft()
            for near in ((row + 1, col), (row - 1, col), (row, col + 1), (row, col - 1)):
                if near not in seen and self._has_border(near):
                    seen.add(near)
                    queue.append(near)
        box = None
        name = next((str(self.cells[p].value).strip() for p in sorted(seen) if self.cells[p].value is not None), "")
        if name and len(name) <= 50 and len(seen) <= _MAX_BOX_CELLS:
            rows, cols = [r for r, _ in seen], [c for _, c in seen]
            top, left = min(rows), min(cols)
            box = DrawingItem(
                kind="shape", id=f"cell-{top}-{left}", name=name, text=name, cell=(top, left), in_cells=True,
                bbox=[top - 1, left - 1, max(rows) - 1, max(cols) - 1],
            )
        for position in seen:
            self.found[position] = box
        return box


def connect_cells(ws, drawing: Drawing) -> None:
    """図形につながっていない線の端を、セルの箱につなぐ。"""
    loose = [line for line in drawing.of("connector") if line.start_point and not (line.start_id and line.end_id)]
    if not loose or not hasattr(ws, "column_dimensions") or not getattr(ws, "_cells", None):
        return
    boxes = _Boxes(ws)
    shapes = {item.id: item for item in drawing.items if item.kind == "shape"}
    for line in loose:
        ends = []
        for end_id, point in ((line.start_id, line.start_point), (line.end_id, line.end_point)):
            if end_id in shapes:
                ends.append(shapes[end_id])
                continue
            position = cell_at(ws, line, point) if point else None
            box = boxes.near(position) if position else None
            if box is not None:
                ends.append(box)
        if len(ends) < 2 or ends[0].id == ends[1].id:
            continue
        for end in ends:
            if end.id not in shapes:
                shapes[end.id] = end
                drawing.items.append(end)
        line.start_id, line.end_id = ends[0].id, ends[1].id
        # 「1」「N」のような、線の端に置いた文字
        labels = [
            box for box in drawing.of("shape")
            if box.is_text_box and box.rect and len(box.text) <= 3 and distance_to_line(box, line) <= _LABEL_DISTANCE
        ]
        if len(labels) == 2 and line.start_point:
            x, y = line.start_point
            labels.sort(key=lambda box: abs((box.rect or (x,))[0] - x) + abs((box.rect or (0, y))[1] - y))
            line.text = f"{labels[0].text} : {labels[1].text}"
            for label in labels:
                label.kind = "used"
