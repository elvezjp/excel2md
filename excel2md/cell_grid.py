# -*- coding: utf-8 -*-
"""シート上の座標とセルの対応。

仕様書参照: spec_appendix.md §C.4.6
"""

import bisect
from typing import Dict, List, Tuple

from .drawing_shapes import EMU_PER_PIXEL, Point, Rect, Shape

_EMU_PER_POINT = 12700
_MAX_INDEX = 1_048_576  # Excelの最大行数


class _Axis:
    """シート上の長さ (EMU) と、列または行の番号の対応。

    列幅の実際の長さはブックの標準フォントで変わり、列幅の設定だけでは決まらない。
    図形のアンカーには列番号と座標の両方があるため、それを目印にして補正する。
    """

    def __init__(self, sizes: Dict[int, float], default: float, marks: Dict[int, float]):
        self._sizes = sizes
        self._default = default
        self._starts = [0.0]  # 設定上の長さで数えた、各列(行)の開始位置
        self._actual, self._declared = [0.0], [0.0]
        for index, position in sorted(marks.items()):
            declared = self._start_of(index)
            if position > self._actual[-1] and declared > self._declared[-1]:
                self._actual.append(position)
                self._declared.append(declared)

    def _start_of(self, index: int) -> float:
        while len(self._starts) <= index:
            last = len(self._starts) - 1
            self._starts.append(self._starts[-1] + self._sizes.get(last, self._default))
        return self._starts[index]

    def position_of(self, index: int) -> float:
        """列(行)の開始位置。index_at の逆。"""
        declared = self._start_of(index)
        i = min(bisect.bisect_right(self._declared, declared), len(self._declared) - 1)
        if i == 0:
            return declared
        scale = ((self._actual[i] - self._actual[i - 1])
                 / (self._declared[i] - self._declared[i - 1]))
        return self._actual[i - 1] + (declared - self._declared[i - 1]) * scale

    def index_at(self, position: float) -> int:
        """位置を含む列(行)の、0から始まる番号。"""
        position = max(position, 0.0)
        i = min(bisect.bisect_right(self._actual, position), len(self._actual) - 1)
        if i == 0:
            declared = position
        else:
            scale = ((self._declared[i] - self._declared[i - 1])
                     / (self._actual[i] - self._actual[i - 1]))
            declared = self._declared[i - 1] + (position - self._actual[i - 1]) * scale
        while self._starts[-1] <= declared and len(self._starts) <= _MAX_INDEX:
            self._start_of(len(self._starts))
        return max(bisect.bisect_right(self._starts, declared + 0.5) - 1, 0)


class CellGrid:
    """シート上の座標 (EMU) とセルの対応。行と列の番号は0から始まる。"""

    def __init__(self, ws, shapes: List[Shape]):
        if not hasattr(ws, "column_dimensions"):
            # 列幅が分からないまま既定値で求めると、違うセルを指してしまう
            raise ValueError("column widths are not available with --read-only")
        column_marks: Dict[int, float] = {}
        row_marks: Dict[int, float] = {}
        for shape in shapes:
            corner = shape.anchor_corner
            if corner is None or shape.rect is None:
                continue
            (column, column_offset), (row, row_offset) = corner
            column_marks.setdefault(column, shape.rect[0] - column_offset)
            row_marks.setdefault(row, shape.rect[1] - row_offset)
        fmt = ws.sheet_format
        columns: Dict[int, float] = {}
        for dimension in ws.column_dimensions.values():
            if dimension.min is None or not (dimension.customWidth or dimension.hidden):
                continue
            size = 0.0 if dimension.hidden else _column_size(dimension.width)
            for index in range(dimension.min, min(dimension.max or dimension.min, 16384) + 1):
                columns[index - 1] = size
        rows = {index - 1: 0.0 if d.hidden else d.height * _EMU_PER_POINT
                for index, d in ws.row_dimensions.items() if d.hidden or d.height is not None}
        default_width = fmt.defaultColWidth or (fmt.baseColWidth or 8) + 0.71
        self._columns = _Axis(columns, _column_size(default_width), column_marks)
        self._rows = _Axis(rows, (fmt.defaultRowHeight or 15) * _EMU_PER_POINT, row_marks)

    def cell_at(self, x: float, y: float) -> Tuple[int, int]:
        return self._rows.index_at(y), self._columns.index_at(x)

    def corner_of(self, row: int, column: int) -> Point:
        """セルの左上の座標。"""
        return self._columns.position_of(column), self._rows.position_of(row)

    def cells_of(self, rect: Rect) -> Tuple[int, int, int, int]:
        """図形がかかるセル (上の行, 左の列, 下の行, 右の列)。1ピクセル未満のかかりは無視する。"""
        left, top, right, bottom = rect
        inset_x = min(EMU_PER_PIXEL, (right - left) / 2)
        inset_y = min(EMU_PER_PIXEL, (bottom - top) / 2)
        return (*self.cell_at(left + inset_x, top + inset_y),
                *self.cell_at(right - inset_x, bottom - inset_y))


def _column_size(width: float) -> float:
    return int(width * 7 + 0.5) * EMU_PER_PIXEL
