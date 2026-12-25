# -*- coding: utf-8 -*-
"""図形の位置の説明 (Mermaidでは表せない、図形とセルや他の図形との位置関係)。

仕様書参照: spec_appendix.md §C.4.6

原本と照合できるよう、セル番地とセルの文字をそのまま書く。「この項目を指している」
のような意味の解釈はしない。
"""

import bisect
import colorsys
import xml.etree.ElementTree as ET
from typing import Dict, List, Optional, Tuple

from openpyxl.utils import get_column_letter

from .drawing_shapes import Rect, Shape, contains, map_points, point_rect_distance
from .image_extraction import _DRAWINGML_NS

_EMU_PER_PIXEL = 9525
_EMU_PER_POINT = 12700
_MAX_CELLS_INSIDE = 10
_MAX_CELLS_IN_ROW = 4
_MAX_TEXT_LENGTH = 40
_TIP_TOLERANCE = 10 * _EMU_PER_PIXEL
_MAX_INDEX = 1_048_576  # Excelの最大行数

_KIND_NAMES = {
    "rect": "四角", "flowChartProcess": "四角", "roundRect": "角丸四角",
    "flowChartAlternateProcess": "角丸四角", "ellipse": "楕円", "flowChartConnector": "楕円",
    "flowChartTerminator": "端子", "diamond": "ひし形", "flowChartDecision": "ひし形",
    "can": "円柱", "flowChartMagneticDisk": "円柱", "mathMultiply": "×印",
    "noSmoking": "禁止マーク", "leftBrace": "左かっこ", "rightBrace": "右かっこ",
    "leftBracket": "左かっこ", "rightBracket": "右かっこ", "bracePair": "かっこ", "bracketPair": "かっこ",
    "rightArrow": "右向き矢印", "leftArrow": "左向き矢印", "upArrow": "上向き矢印", "downArrow": "下向き矢印",
}

# 吹き出しの先端の位置を決める調整値: (横の名前, 既定値, 縦の名前, 既定値, 中心からの値か)
_WEDGE_TIP = ("adj1", -20833, "adj2", 62500, True)
_LINE_CALLOUT_TIPS = {
    "1": ("adj4", -38333, "adj3", 112500, False),
    "2": ("adj6", -46667, "adj5", 112500, False),
    "3": ("adj8", -8333, "adj7", 112963, False),
}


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


class _CellGrid:
    def __init__(self, ws, shapes: List[Shape]):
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

    def cells_of(self, rect: Rect) -> Tuple[int, int, int, int]:
        """図形がかかるセル (上の行, 左の列, 下の行, 右の列)。1ピクセル未満のかかりは無視する。"""
        left, top, right, bottom = rect
        inset_x = min(_EMU_PER_PIXEL, (right - left) / 2)
        inset_y = min(_EMU_PER_PIXEL, (bottom - top) / 2)
        return (*self.cell_at(left + inset_x, top + inset_y),
                *self.cell_at(right - inset_x, bottom - inset_y))


def _column_size(width: float) -> float:
    return int(width * 7 + 0.5) * _EMU_PER_PIXEL


def _shorten(text: str) -> str:
    text = " ".join(str(text).split())
    return text if len(text) <= _MAX_TEXT_LENGTH else text[:_MAX_TEXT_LENGTH] + "…"


def _cell_name(row: int, column: int) -> str:
    return f"{get_column_letter(column + 1)}{row + 1}"


def _range_name(cells: Tuple[int, int, int, int]) -> str:
    first, last = _cell_name(*cells[:2]), _cell_name(*cells[2:])
    return first if first == last else f"{first}:{last}"


def _color_name(fill: Optional[ET.Element]) -> Optional[str]:
    """直接指定された、灰色以外の色の名前。テーマの色は既定の見た目なので扱わない。"""
    color = fill.find("a:solidFill/a:srgbClr", _DRAWINGML_NS) if fill is not None else None
    value = color.get("val", "") if color is not None else ""
    try:
        red, green, blue = (int(value[i:i + 2], 16) / 255 for i in (0, 2, 4))
    except ValueError:
        return None
    hue, saturation, brightness = colorsys.rgb_to_hsv(red, green, blue)
    if saturation < 0.15 or brightness < 0.25:
        return None
    limits = [(15, "赤"), (45, "オレンジ"), (70, "黄"), (165, "緑"), (200, "水色"),
              (260, "青"), (290, "紫"), (345, "ピンク"), (360, "赤")]
    name = next(n for limit, n in limits if hue * 360 <= limit)
    return f"{name}(#{value.upper()})"


def _geometry(element: ET.Element) -> Tuple[str, Dict[str, float]]:
    geometry = element.find("xdr:spPr/a:prstGeom", _DRAWINGML_NS)
    if geometry is None:
        return "", {}
    adjust = {}
    for guide in geometry.iterfind(".//a:gd", _DRAWINGML_NS):
        parts = guide.get("fmla", "").split()
        if len(parts) == 2 and parts[0] == "val" and parts[1].lstrip("-").isdigit():
            adjust[guide.get("name")] = int(parts[1])
    return geometry.get("prst", ""), adjust


def _callout_tip(shape: Shape):
    """吹き出しの先端の座標。吹き出しでなければ None。"""
    kind, adjust = _geometry(shape.element)
    if kind.startswith("wedge") or kind == "cloudCallout":
        rule = _WEDGE_TIP
    elif "allout" in kind and kind[-1] in _LINE_CALLOUT_TIPS:
        rule = _LINE_CALLOUT_TIPS[kind[-1]]
    else:
        return None
    x_name, x_default, y_name, y_default, from_center = rule
    base = 0.5 if from_center else 0.0
    point = (base + adjust.get(x_name, x_default) / 100000,
             base + adjust.get(y_name, y_default) / 100000)
    points = map_points(shape.element, shape.transform, [point])
    return points[0] if points else None


def _kind_name(shape: Shape) -> str:
    kind, _ = _geometry(shape.element)
    if "allout" in kind or kind.startswith("wedge"):
        return "吹き出し"
    return _KIND_NAMES.get(kind, "図形")


def describe_positions(ws, shapes: List[Shape], names: List[str], cells: Dict[Tuple[int, int], str],
                       ) -> List[str]:
    """図形ごとの位置の説明を、Markdownの箇条書きの行で返す。

    Args:
        shapes: 説明する図形
        names: shapes と同じ順の、Mermaidでの呼び名
        cells: 空でないセルの文字。キーは0から始まる (行, 列)
    """
    if not hasattr(ws, "column_dimensions"):
        # 列幅が分からないまま既定値で求めると、違うセルを書いてしまう
        raise ValueError("column widths are not available with --read-only")
    grid = _CellGrid(ws, shapes)
    by_row: Dict[int, List[int]] = {}
    for row, column in cells:
        by_row.setdefault(row, []).append(column)
    for columns in by_row.values():
        columns.sort()
    rows = sorted(by_row)
    heads_by_column: Dict[int, Dict[int, int]] = {}

    def quote(row, column):
        return f"{_cell_name(row, column)}「{_shorten(cells[row, column])}」"

    def join(found):
        return "、".join(quote(r, c) for r, c in found)

    def cells_inside(area):
        top, left, bottom, right = area
        return [(r, c) for r in rows[bisect.bisect_left(rows, top):bisect.bisect_right(rows, bottom)]
                for c in by_row[r] if left <= c <= right]

    def nearest_in_row(row, column, exclude=()):
        columns = [c for c in by_row.get(row, []) if (row, c) not in exclude]
        nearest = sorted(columns, key=lambda c: (abs(c - column), c))[:_MAX_CELLS_IN_ROW]
        return [(row, c) for c in nearest]

    def column_head(row, column):
        """すき間なく並んだセルを上へたどった先頭 (表の見出しなど)。"""
        if column not in heads_by_column:
            heads: Dict[int, int] = {}
            for r in rows:
                if (r, column) in cells:
                    heads[r] = heads.get(r - 1, r)
            heads_by_column[column] = heads
        return heads_by_column[column][row], column

    def surroundings(row, column, inside=()):
        """項目名や見出しが分かるように、同じ行のセルと、最も近いセルの列の先頭を書く。"""
        beside = nearest_in_row(row, column, exclude=inside)
        facts = ["同じ行のセル: " + join(sorted(beside))] if beside else []
        nearest = list(inside) or beside[:1]
        heads = [column_head(*cell) for cell in nearest]
        heads = [h for h in heads if h not in nearest and h not in beside]
        if heads:
            facts.append("列の先頭のセル: " + join(heads))
        return facts

    def shape_at(point, exclude):
        """先端が触れている図形のうち、最も小さいもの。"""
        touching = [i for i, s in enumerate(shapes) if s is not exclude and s.rect is not None
                    and point_rect_distance(point, s.rect, filled=True) <= _TIP_TOLERANCE]
        return min(touching, default=None, key=lambda i: _area(shapes[i].rect))

    lines = []
    for shape, name in zip(shapes, names):
        parts = [_kind_name(shape)]
        properties = shape.element.find("xdr:spPr", _DRAWINGML_NS)
        if properties is not None:
            for label, holder in (("塗り", properties), ("枠線", properties.find("a:ln", _DRAWINGML_NS))):
                color = _color_name(holder)
                if color:
                    parts.append(f"{label} {color}")
        if shape.rect is None:
            lines.append(f"- {name}: " + "、".join(parts))
            continue
        area = grid.cells_of(shape.rect)
        facts = [f"{'、'.join(parts)}、{_range_name(area)}"]
        children = [n for s, n in zip(shapes, names)
                    if s.rect is not None and contains(shape.rect, s.rect)]
        if children:
            facts.append("中の図形: " + "、".join(children))
        inside = cells_inside(area)
        if inside:
            rest = len(inside) - _MAX_CELLS_INSIDE
            facts.append("範囲内のセル: " + join(inside[:_MAX_CELLS_INSIDE])
                         + (f" ほか{rest}セル" if rest > 0 else ""))
        tip = _callout_tip(shape)
        center_column = (area[1] + area[3]) // 2
        if tip is not None:
            row, column = grid.cell_at(*tip)
            target = shape_at(tip, shape)
            facts.append(f"吹き出しの先: {_cell_name(row, column)}"
                         + (f"、{names[target]}" if target is not None else ""))
            if target is None:
                facts += [f"先と{fact}" if fact.startswith("同じ行") else fact
                          for fact in surroundings(row, column)]
        elif not inside:
            facts += surroundings((area[0] + area[2]) // 2, center_column)
        elif len(inside) <= _MAX_CELLS_IN_ROW and inside[0][0] == inside[-1][0]:
            facts += surroundings(inside[0][0], center_column, inside)
        lines.append(f"- {name}: " + "。".join(facts))
    return lines


def _area(rect: Rect) -> float:
    return (rect[2] - rect[0]) * (rect[3] - rect[1])
