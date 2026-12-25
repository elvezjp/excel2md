# -*- coding: utf-8 -*-
"""図形とその周りのセルを描いた、人の確認用のSVGの生成。

仕様書参照: spec_appendix.md §C.6

原本と見比べて、変換で図形が落ちていないかを確かめるためのもの。Excelの見た目の
完全な再現は目的とせず、形を再現できない図形は、点線の枠で示して黙って落とさない。
"""

import colorsys
import math
import re
import unicodedata
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Dict, List, Optional, Tuple
from xml.sax.saxutils import escape, quoteattr

from openpyxl.styles.colors import COLOR_INDEX

from .cell_grid import CellGrid
from .cell_utils import cell_display_value
from .drawing_index import WorkbookDrawingIndex
from .drawing_shapes import (
    EMU_PER_PIXEL,
    Line,
    Point,
    Rect,
    Shape,
    anchor_corner,
    is_line,
    iter_shapes,
    map_points,
    read_line,
    shape_rect,
)
from .image_extraction import _DRAWINGML_NS as NS
from .image_extraction import sanitize_sheet_name
from .output import info, warn
from .shape_positions import callout_unit_tip, geometry_of

_FONT = "Meiryo, 'Hiragino Sans', 'Noto Sans CJK JP', sans-serif"
_POINT = 96 / 72  # 1ポイントのピクセル数
_MARGIN = 20
# 図形の上下に描く行数。図形が一部にしかない長い表で、ファイルが巨大になるのを防ぐ
_ROWS_AROUND = 20
_ILLEGAL_XML = re.compile("[^\t\n\r\u0020-\ud7ff\ue000-\ufffd\U00010000-\U0010ffff]")

_DEFAULT_THEME = {
    "dk1": "000000", "lt1": "FFFFFF", "dk2": "44546A", "lt2": "E7E6E6",
    "accent1": "4472C4", "accent2": "ED7D31", "accent3": "A5A5A5", "accent4": "FFC000",
    "accent5": "5B9BD5", "accent6": "70AD47", "hlink": "0563C1", "folHlink": "954F72",
}
_THEME_ALIASES = {"tx1": "dk1", "bg1": "lt1", "tx2": "dk2", "bg2": "lt2"}
_CELL_THEME = ("lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4",
               "accent5", "accent6", "hlink", "folHlink")
_DASHES = {"dot": "1 2", "sysDot": "1 1", "dash": "4 3", "sysDash": "3 1", "lgDash": "8 3",
           "dashDot": "4 3 1 3", "sysDashDot": "3 1 1 1", "lgDashDot": "8 3 1 3",
           "sysDashDotDot": "3 1 1 1 1 1", "lgDashDotDot": "8 3 1 3 1 3"}

# 図形の枠を (0,0)-(1,1) とした頂点
_POLYGONS = {
    "rect": [(0, 0), (1, 0), (1, 1), (0, 1)],
    "diamond": [(.5, 0), (1, .5), (.5, 1), (0, .5)],
    "triangle": [(.5, 0), (1, 1), (0, 1)],
    "rtTriangle": [(0, 0), (1, 1), (0, 1)],
    "parallelogram": [(.2, 0), (1, 0), (.8, 1), (0, 1)],
    "hexagon": [(.2, 0), (.8, 0), (1, .5), (.8, 1), (.2, 1), (0, .5)],
    "trapezoid": [(.2, 0), (.8, 0), (1, 1), (0, 1)],
    "flowChartManualOperation": [(0, 0), (1, 0), (.8, 1), (.2, 1)],
    "flowChartManualInput": [(0, .2), (1, 0), (1, 1), (0, 1)],
    "flowChartOffpageConnector": [(0, 0), (1, 0), (1, .8), (.5, 1), (0, .8)],
    "homePlate": [(0, 0), (.8, 0), (1, .5), (.8, 1), (0, 1)],
    "chevron": [(0, 0), (.8, 0), (1, .5), (.8, 1), (0, 1), (.2, .5)],
    "rightArrow": [(0, .25), (.7, .25), (.7, 0), (1, .5), (.7, 1), (.7, .75), (0, .75)],
    "leftArrow": [(1, .25), (.3, .25), (.3, 0), (0, .5), (.3, 1), (.3, .75), (1, .75)],
    "downArrow": [(.25, 0), (.25, .7), (0, .7), (.5, 1), (1, .7), (.75, .7), (.75, 0)],
    "upArrow": [(.25, 1), (.25, .3), (0, .3), (.5, 0), (1, .3), (.75, .3), (.75, 1)],
    "leftRightArrow": [(0, .5), (.2, 0), (.2, .25), (.8, .25), (.8, 0), (1, .5),
                       (.8, 1), (.8, .75), (.2, .75), (.2, 1)],
    "upDownArrow": [(.5, 0), (1, .2), (.75, .2), (.75, .8), (1, .8), (.5, 1),
                    (0, .8), (.25, .8), (.25, .2), (0, .2)],
    "mathMultiply": [(.16, .27), (.27, .16), (.5, .39), (.73, .16), (.84, .27), (.61, .5),
                     (.84, .73), (.73, .84), (.5, .61), (.27, .84), (.16, .73), (.39, .5)],
    "mathPlus": [(.38, .13), (.62, .13), (.62, .38), (.87, .38), (.87, .62), (.62, .62),
                 (.62, .87), (.38, .87), (.38, .62), (.13, .62), (.13, .38), (.38, .38)],
}
_SAME_SHAPES = {
    "flowChartProcess": "rect", "flowChartDecision": "diamond", "flowChartExtract": "triangle",
    "flowChartInputOutput": "parallelogram", "flowChartPreparation": "hexagon",
    "flowChartAlternateProcess": "roundRect", "flowChartConnector": "ellipse",
    "flowChartMagneticDisk": "can",
}


def _circle(x, y, rx, ry, start=0, end=360, steps=36) -> List[Point]:
    return [(x + rx * math.cos(math.radians(start + (end - start) * i / steps)),
             y + ry * math.sin(math.radians(start + (end - start) * i / steps)))
            for i in range(steps + 1)]


def _rounded(rx: float, ry: float) -> List[Point]:
    return (_circle(1 - rx, ry, rx, ry, -90, 0, 8) + _circle(1 - rx, 1 - ry, rx, ry, 0, 90, 8)
            + _circle(rx, 1 - ry, rx, ry, 90, 180, 8) + _circle(rx, ry, rx, ry, 180, 270, 8))


def _outline(element, width: float, height: float):
    """図形の形 (輪郭, 塗らない線, 形を再現できたか)。座標は枠を (0,0)-(1,1) としたもの。"""
    kind, adjust = geometry_of(element)
    kind = _SAME_SHAPES.get(kind, kind)
    short = min(width, height)

    def corner(ratio):
        return _rounded(short * ratio / width, short * ratio / height) if short else _POLYGONS["rect"]

    if kind in _POLYGONS:
        return _POLYGONS[kind], [], True
    if kind == "roundRect":
        return corner(max(0.0, min(adjust.get("adj", 16667) / 100000, 0.5))), [], True
    if kind == "flowChartTerminator":
        return corner(0.5), [], True
    if kind == "ellipse":
        return _circle(.5, .5, .5, .5), [], True
    if kind == "noSmoking":
        return _circle(.5, .5, .5, .5), [[(.15, .15), (.85, .85)]], True
    if kind == "foldedCorner":
        return [(0, 0), (1, 0), (1, .8), (.8, 1), (0, 1)], [[(1, .8), (.8, .8), (.8, 1)]], True
    if kind == "can":
        side = _circle(.5, .15, .5, .15, 180, 0, 18)
        return (_circle(.5, .15, .5, .15, 180, 360, 18) + _circle(.5, .85, .5, .15, 0, 180, 18),
                [side], True)
    if kind == "flowChartPredefinedProcess":
        return _POLYGONS["rect"], [[(.125, 0), (.125, 1)], [(.875, 0), (.875, 1)]], True
    if kind == "flowChartInternalStorage":
        return _POLYGONS["rect"], [[(.125, 0), (.125, 1)], [(0, .125), (1, .125)]], True
    if kind == "flowChartDocument":
        wave = [(1 - i / 20, .9 + .1 * math.sin(2 * math.pi * i / 20 + math.pi)) for i in range(21)]
        return [(0, 0), (1, 0), *wave], [], True
    if kind in ("leftBracket", "leftBrace", "rightBracket", "rightBrace"):
        path = [(1, 0), (0, 0), (0, 1), (1, 1)]
        if kind.endswith("Brace"):
            path = [(1, 0), (.5, .05), (.5, .45), (0, .5), (.5, .55), (.5, .95), (1, 1)]
        return [], [[(1 - x, y) for x, y in path] if kind.startswith("right") else path], True
    if kind == "bracketPair":
        return [], [[(.1, 0), (0, .1), (0, .9), (.1, 1)], [(.9, 0), (1, .1), (1, .9), (.9, 1)]], True
    if kind == "line" or "Connector" in kind:
        return [], [[(0, 0), (1, 1)]], True
    tip = callout_unit_tip(element)
    if tip is not None:
        base = {"wedgeRoundRectCallout": corner(.16667),
                "wedgeEllipseCallout": _circle(.5, .5, .5, .5)}.get(kind, _POLYGONS["rect"])
        known = kind != "cloudCallout"
        if kind.startswith("wedge"):
            return _with_wedge(base, tip), [], known
        return base, [[_nearest_edge(tip), tip]], known
    return _POLYGONS["rect"], [], False


def _with_wedge(base: List[Point], tip: Point) -> List[Point]:
    """輪郭のうち先端に近い辺に、三角形の突起を加える。"""
    x, y = tip[0] - .5, tip[1] - .5
    if max(abs(x), abs(y)) <= .5:
        return base
    turn = math.atan2(y, x)
    points = []
    for a, b in zip(base, base[1:] + base[:1]):
        points += [(a[0] + (b[0] - a[0]) * i / 24, a[1] + (b[1] - a[1]) * i / 24) for i in range(24)]
    gap = math.radians(14)

    def off(p):
        return (math.atan2(p[1] - .5, p[0] - .5) - turn + math.pi) % (2 * math.pi) - math.pi

    points.sort(key=off)
    return [p for p in points if off(p) < -gap] + [tip] + [p for p in points if off(p) > gap]


def _nearest_edge(tip: Point) -> Point:
    x, y = min(max(tip[0], 0), 1), min(max(tip[1], 0), 1)
    return (x, .5) if x in (0, 1) else (x, y)


class _Colors:
    """DrawingMLとセルの色を #RRGGBB にする。"""

    def __init__(self, theme_xml):
        self._theme = dict(_DEFAULT_THEME)
        try:
            scheme = ET.fromstring(theme_xml).find(".//a:clrScheme", NS) if theme_xml else None
        except ET.ParseError:
            scheme = None
        for entry in scheme if scheme is not None else ():
            for color in entry:
                value = color.get("lastClr") or color.get("val", "")
                if re.fullmatch("[0-9A-Fa-f]{6}", value):
                    self._theme[entry.tag.rsplit("}", 1)[-1]] = value

    def drawing(self, holder, placeholder: Optional[str] = None) -> Optional[str]:
        """solidFill など、色の要素を1つ含む要素の色。"""
        for color in holder if holder is not None else ():
            tag = color.tag.rsplit("}", 1)[-1]
            value = color.get("val", "")
            if tag == "schemeClr":
                value = placeholder if value == "phClr" else self._theme.get(_THEME_ALIASES.get(value, value))
                value = (value or "").lstrip("#")
            elif tag == "sysClr":
                value = color.get("lastClr", "")
            elif tag == "prstClr":
                value = {"black": "000000", "white": "FFFFFF", "red": "FF0000", "blue": "0000FF",
                         "green": "008000", "yellow": "FFFF00"}.get(value, "808080")
            elif tag != "srgbClr":
                continue
            if not re.fullmatch("[0-9A-Fa-f]{6}", value):
                return None
            for change in color:
                amount = change.get("val", "")
                if not re.fullmatch(r"-?\d+", amount):
                    continue
                value = _change_color(value, change.tag.rsplit("}", 1)[-1], int(amount) / 100000)
            return "#" + value.upper()
        return None

    def cell(self, color) -> Optional[str]:
        value = None
        if color is None:
            return None
        if color.type == "rgb" and isinstance(color.rgb, str):
            value = color.rgb[-6:]
        elif color.type == "theme" and 0 <= color.theme < len(_CELL_THEME):
            value = self._theme[_CELL_THEME[color.theme]]
        elif color.type == "indexed" and 0 <= color.indexed < len(COLOR_INDEX):
            value = COLOR_INDEX[color.indexed][-6:]
        if value is None or not re.fullmatch("[0-9A-Fa-f]{6}", value):
            return None
        tint = color.tint or 0
        if tint:
            value = _change_color(value, "lumMod", 1 - abs(tint))
            if tint > 0:
                value = _change_color(value, "lumOff", tint)
        return "#" + value.upper()


def _change_color(value: str, change: str, amount: float) -> str:
    red, green, blue = (int(value[i:i + 2], 16) / 255 for i in (0, 2, 4))
    if change in ("lumMod", "lumOff"):
        hue, light, saturation = colorsys.rgb_to_hls(red, green, blue)
        light = light * amount if change == "lumMod" else light + amount
        red, green, blue = colorsys.hls_to_rgb(hue, min(max(light, 0), 1), saturation)
    elif change == "shade":
        red, green, blue = (c * amount for c in (red, green, blue))
    elif change == "tint":
        red, green, blue = (c * amount + 1 - amount for c in (red, green, blue))
    return "".join(f"{round(min(max(c, 0), 1) * 255):02X}" for c in (red, green, blue))


def _text(value: str) -> str:
    return escape(_ILLEGAL_XML.sub("", value))


def _n(value: float) -> str:
    return f"{value:.1f}".rstrip("0").rstrip(".") if abs(value) >= .05 else "0"


def _path(points: List[Point], close: bool = False) -> str:
    return "M" + "L".join(f"{_n(x)} {_n(y)}" for x, y in points) + ("Z" if close else "")


def _text_width(text: str) -> float:
    """文字の大きさを1とした、おおよその幅。"""
    return sum(1.0 if unicodedata.east_asian_width(c) in "WFA" else .35 if c in "[](){}.,:;!|'il " else .55
               for c in text)


def _wrap(text: str, limit: float) -> List[str]:
    lines = []
    for line in text.split("\n"):
        current, width = "", 0.0
        for char in line:
            size = _text_width(char)
            if current and width + size > limit:
                lines.append(current)
                current, width = "", 0.0
            current += char
            width += size
        lines.append(current)
    return lines


def _paragraphs(element):
    """図形の文字を (文字, 大きさpx, 色の要素, 太字か, 揃え) の段落ごとに返す。"""
    body = element.find("xdr:txBody", NS)
    for paragraph in body.iterfind("a:p", NS) if body is not None else ():
        text, first = "", None
        for run in paragraph:
            tag = run.tag.rsplit("}", 1)[-1]
            if tag == "br":
                text += "\n"
            elif tag in ("r", "fld"):
                content = run.findtext("a:t", "", NS)
                text += content
                if first is None and content.strip():
                    first = run.find("a:rPr", NS)
        properties = paragraph.find("a:pPr", NS)
        align = properties.get("algn", "l") if properties is not None else "l"
        size = first.get("sz", "") if first is not None else ""
        size = int(size) / 100 if size.isdigit() and int(size) else 11
        bold = first is not None and first.get("b") in ("1", "true")
        yield text, size * _POINT, first.find("a:solidFill", NS) if first is not None else None, bold, align


class _Canvas:
    def __init__(self, colors: _Colors):
        self.colors = colors
        self.parts: List[str] = []
        self.unknown = 0
        self.left = self.top = math.inf
        self.right = self.bottom = -math.inf

    def include(self, points: List[Point]):
        for x, y in points:
            self.left, self.right = min(self.left, x), max(self.right, x)
            self.top, self.bottom = min(self.top, y), max(self.bottom, y)

    def _line_style(self, element):
        """線の色、太さ、破線。線が無ければ None。"""
        line = element.find("xdr:spPr/a:ln", NS)
        style = element.find("xdr:style/a:lnRef", NS)
        styled = style is not None and style.get("idx") != "0"
        if line is not None and line.find("a:noFill", NS) is not None:
            return None
        fill = line.find("a:solidFill", NS) if line is not None else None
        if fill is None and not styled:
            return None
        color = self.colors.drawing(fill) or (self.colors.drawing(style) if styled else None) or "#000000"
        width = line.get("w", "") if line is not None else ""
        width = max(int(width) / EMU_PER_PIXEL, .75) if width.isdigit() else 1.0
        dash = line.find("a:prstDash", NS) if line is not None else None
        pattern = _DASHES.get(dash.get("val", "")) if dash is not None else None
        return color, width, pattern

    def _fill(self, element) -> Optional[str]:
        properties = element.find("xdr:spPr", NS)
        if properties is not None:
            if properties.find("a:noFill", NS) is not None:
                return None
            for tag, color in (("solidFill", "a:solidFill"), ("gradFill", "a:gradFill/a:gsLst/a:gs"),
                               ("pattFill", "a:pattFill/a:bgClr")):
                if properties.find(f"a:{tag}", NS) is not None:
                    return self.colors.drawing(properties.find(color, NS)) or "#D9D9D9"
        style = element.find("xdr:style/a:fillRef", NS)
        return self.colors.drawing(style) if style is not None and style.get("idx") != "0" else None

    @staticmethod
    def _stroke(style) -> str:
        color, width, pattern = style
        dash = " ".join(_n(float(v) * width) for v in pattern.split()) if pattern else ""
        return (f'stroke="{color}" stroke-width="{_n(width)}"'
                + (f' stroke-dasharray="{dash}"' if dash else ""))

    def line(self, line: Line, element, title: str):
        path = [(x / EMU_PER_PIXEL, y / EMU_PER_PIXEL) for x, y in line.path]
        if not path:
            return
        self.include(path)
        style = self._line_style(element) or ("#000000", 1.0, None)
        kind, _ = geometry_of(element)
        d = _path(path)
        if kind.startswith("curved") and len(path) > 2:
            d = f"M{_n(path[0][0])} {_n(path[0][1])}"
            for i, (x, y) in enumerate(path[1:-1], start=1):
                nx, ny = path[i + 1]
                if i < len(path) - 2:
                    nx, ny = (x + nx) / 2, (y + ny) / 2
                d += f"Q{_n(x)} {_n(y)} {_n(nx)} {_n(ny)}"
        heads = "".join(self._head(path if at_end else path[::-1], end, style)
                        for end, at_end in ((element.find("xdr:spPr/a:ln/a:headEnd", NS), False),
                                            (element.find("xdr:spPr/a:ln/a:tailEnd", NS), True)))
        self.parts.append(f'<g>{title}<path d="{d}" fill="none" {self._stroke(style)}/>{heads}</g>')

    @staticmethod
    def _head(path: List[Point], end, style) -> str:
        """path の終わりに付ける矢じり。"""
        kind = end.get("type", "none") if end is not None else "none"
        if kind == "none":
            return ""
        color, width, _ = style
        x, y = path[-1]
        size = max(width * 3, 6)
        if kind == "oval":
            return f'<circle cx="{_n(x)}" cy="{_n(y)}" r="{_n(size / 2)}" fill="{color}"/>'
        before = next((p for p in reversed(path) if math.dist(p, path[-1]) > .5), None)
        if before is None:
            return ""
        length = math.dist(before, path[-1])
        ux, uy = (x - before[0]) / length, (y - before[1]) / length
        back = (x - ux * size * 1.5, y - uy * size * 1.5)
        side = (uy * size * .6, -ux * size * .6)
        points = [path[-1], (back[0] + side[0], back[1] + side[1]), (back[0] - side[0], back[1] - side[1])]
        return f'<path d="{_path(points, True)}" fill="{color}"/>'

    def shape(self, element, to_sheet, size: Tuple[float, float], angle: float, title: str):
        """to_sheet は、枠を (0,0)-(1,1) とした点の列を、シート上のピクセルに変換する関数。"""
        width, height = size
        outline, extra, known = _outline(element, max(width, .1), max(height, .1))
        line, fill = self._line_style(element), self._fill(element)
        parts = []
        if not known:
            self.unknown += 1
            line = line or ("#808080", 1.0, None)
            line = (line[0], line[1], "4 3")
        stroke = self._stroke(line) if line else 'stroke="none"'
        if outline:
            points = to_sheet(outline)
            self.include(points)
            parts.append(f'<path d="{_path(points, True)}" fill="{fill or "none"}" {stroke}/>')
        for path in extra:
            points = to_sheet(path)
            self.include(points)
            parts.append(f'<path d="{_path(points)}" fill="none" {stroke}/>')
        parts.append(self._shape_text(element, to_sheet([(.5, .5)])[0], width, height, angle))
        self.parts.append(f"<g>{title}{''.join(parts)}</g>")

    def placeholder(self, points: List[Point], name: str, title: str):
        """中身を描かない画像やグラフの、場所だけを示す。"""
        self.include(points)
        x, y = (sum(p[i] for p in points) / 4 for i in (0, 1))
        self.parts.append(f'<g>{title}<path d="{_path(points, True)}" fill="#F2F2F2" stroke="#A6A6A6"/>'
                          f'<text x="{_n(x)}" y="{_n(y + 5)}" font-size="13" fill="#808080" text-anchor="middle">'
                          f"{name}</text></g>")

    def _shape_text(self, element, center: Point, width: float, height: float, angle: float) -> str:
        paragraphs = list(_paragraphs(element))
        while paragraphs and not paragraphs[-1][0].strip():
            paragraphs.pop()
        if not paragraphs:
            return ""
        body = element.find("xdr:txBody/a:bodyPr", NS)
        get = body.get if body is not None else (lambda name, default=None: default)
        vertical = get("vert", "horz")
        upright = vertical in ("eaVert", "wordArtVert", "wordArtVertRtl")
        if vertical in ("vert", "vert270"):
            angle += 90 if vertical == "vert" else 270
        if upright or vertical in ("vert", "vert270"):
            width, height = height, width
        # ここからは、行の進む向きを横、行の並ぶ向きを縦とした座標
        def inset(name, default):
            value = get(name, "")
            return int(value) / EMU_PER_PIXEL if value.isdigit() else default

        inset_left, inset_right = inset("lIns", 9.6), inset("rIns", 9.6)
        inset_top, inset_bottom = inset("tIns", 4.8), inset("bIns", 4.8)
        room = max(width - inset_left - inset_right, 1)
        style_color = self.colors.drawing(element.find("xdr:style/a:fontRef", NS))
        lines = []
        for text, size, color, bold, align in paragraphs:
            color = self.colors.drawing(color) or style_color or "#000000"
            limit = room / size if get("wrap", "square") != "none" else math.inf
            lines += [(t, size, color, bold, align) for t in _wrap(text, max(limit, 1))]
        total = sum(size * 1.3 for _, size, *_ in lines)
        anchor = get("anchor", "t")
        offset = {"ctr": -total / 2, "b": height / 2 - total - inset_bottom}.get(anchor, -height / 2 + inset_top)
        out = []
        cx, cy = center
        cos, sin = math.cos(math.radians(angle)), math.sin(math.radians(angle))
        for text, size, color, bold, align in lines:
            along = {"ctr": (inset_left - inset_right) / 2, "r": width / 2 - inset_right}.get(
                align, -width / 2 + inset_left)
            position = {"ctr": "middle", "r": "end"}.get(align, "start")
            if upright:
                x, y = cx - offset - size * .65, cy + along
                mode = ' writing-mode="vertical-rl"'
            else:
                x, y = cx + along, cy + offset + size
                mode = ""
            # 図形からはみ出す文字も切れないように、描く範囲に含める
            length = _text_width(text) * size
            begin = along - {"middle": length / 2, "end": length}.get(position, 0)
            corners = [(a, b) for a in (begin, begin + length) for b in (offset, offset + size * 1.3)]
            if upright:
                corners = [(-b, a) for a, b in corners]
            self.include([(cx + a * cos - b * sin, cy + a * sin + b * cos) for a, b in corners])
            offset += size * 1.3
            weight = ' font-weight="bold"' if bold else ""
            if text.strip():
                out.append(f'<text x="{_n(x)}" y="{_n(y)}" font-size="{_n(size)}" fill="{color}"'
                           f' text-anchor="{position}"{mode}{weight}>'
                           f"{_text(text)}</text>")
        turn = f' transform="rotate({_n(angle)} {_n(cx)} {_n(cy)})"' if angle % 360 else ""
        return f"<g{turn}>{''.join(out)}</g>"


def _title(element) -> str:
    properties = element.find(".//xdr:cNvPr", NS)
    return f"<title>{_text(properties.get('name', ''))}</title>" if properties is not None else ""


def _is_hidden(element) -> bool:
    properties = element.find(".//xdr:cNvPr", NS)
    return properties is not None and properties.get("hidden") in ("1", "true")


def _anchor_rect(anchor, grid: CellGrid) -> Optional[Rect]:
    """アンカーのセル番地から求めた位置。座標を持たない図形やグラフに使う。"""
    def corner(tag):
        try:
            column, dx, row, dy = (int(anchor.findtext(f"xdr:{tag}/xdr:{name}", "", NS))
                                   for name in ("col", "colOff", "row", "rowOff"))
        except ValueError:
            return None
        x, y = grid.corner_of(row, column)
        return x + dx, y + dy

    start, end = corner("from"), corner("to")
    extent = anchor.find("xdr:ext", NS)
    if start and not end and extent is not None:
        try:
            end = start[0] + int(extent.get("cx", "")), start[1] + int(extent.get("cy", ""))
        except ValueError:
            return None
    return (*start, *end) if start and end else None


def _draw_cells(canvas: _Canvas, ws, grid: CellGrid, areas, rows: Tuple[int, int], opts) -> List[str]:
    """印刷領域のうち、図形の周りの行にあるセルを描く。"""
    background, borders, texts = [], {1: set(), 2: set()}, []
    merged, covered = {}, set()
    for area in ws.merged_cells.ranges:
        merged[area.min_row, area.min_col] = area
        covered.update((r, c) for r in range(max(area.min_row, rows[0]), min(area.max_row, rows[1]) + 1)
                       for c in range(area.min_col, area.max_col + 1))

    def corner(row, column):
        x, y = grid.corner_of(row - 1, column - 1)
        return x / EMU_PER_PIXEL, y / EMU_PER_PIXEL

    seen = set()
    for min_row, min_col, max_row, max_col in areas:
        first, last = max(min_row, rows[0]), min(max_row, rows[1])
        if first > last:
            continue
        for row_cells in ws.iter_rows(min_row=first, max_row=last, min_col=min_col, max_col=max_col):
            filled = [c.column for c in row_cells if c.value is not None]
            for cell in row_cells:
                row, column = cell.row, cell.column
                if (row, column) in seen:
                    continue
                seen.add((row, column))
                if not cell.has_style and cell.value is None:
                    continue
                left, top = corner(row, column)
                right, bottom = corner(row + 1, column + 1)
                border = cell.border
                for side, segment in (("left", (left, top, left, bottom)), ("right", (right, top, right, bottom)),
                                      ("top", (left, top, right, top)), ("bottom", (left, bottom, right, bottom))):
                    kind = getattr(getattr(border, side), "style", None)
                    if kind:
                        borders[2 if kind in ("medium", "thick", "double") else 1].add(segment)
                        canvas.include([segment[:2], segment[2:]])
                area = merged.get((row, column))
                if (row, column) in covered and area is None:
                    continue
                if area is not None:
                    right, bottom = corner(area.max_row + 1, area.max_col + 1)
                if right <= left or bottom <= top:
                    continue  # 非表示の行と列
                fill = canvas.colors.cell(cell.fill.fgColor) if cell.fill.fill_type == "solid" else None
                if fill and fill != "#FFFFFF":
                    background.append(f'<rect x="{_n(left)}" y="{_n(top)}" width="{_n(right - left)}"'
                                      f' height="{_n(bottom - top)}" fill="{fill}"/>')
                    canvas.include([(left, top), (right, bottom)])
                text = cell_display_value(cell, opts) if cell.value is not None else ""
                if text:
                    # 右のセルが空なら、Excelと同じくそこまではみ出してよい
                    following = next((c for c in filled if c > column), None)
                    limit = right
                    if area is None and following is not None:
                        limit = corner(row, following)[0]
                    room = math.inf if area is None and following is None else limit - left
                    texts.append(_cell_text(canvas, cell, text, (left, top, right, bottom), room))
    lines = [f'<path d="{"".join(f"M{_n(a)} {_n(b)}L{_n(c)} {_n(d)}" for a, b, c, d in sorted(found))}"'
             f' stroke="#808080" stroke-width="{width}"/>' for width, found in borders.items() if found]
    return background + lines + texts


def _cell_text(canvas: _Canvas, cell, text: str, rect: Rect, room: float) -> str:
    left, top, right, bottom = rect
    size = (cell.font.sz or 11) * _POINT
    align = cell.alignment
    horizontal = align.horizontal
    if horizontal in (None, "general"):
        horizontal = "right" if isinstance(cell.value, (int, float)) and not isinstance(cell.value, bool) else "left"
    if align.wrap_text:
        room = right - left
        lines = _wrap(text, max((room - 4) / size, 1))
    else:
        lines = text.split("\n")
        if horizontal != "left":
            room = right - left if horizontal == "center" else max(room, right - left)
    # はみ出す文字は、切らずに縮めて全文を残す
    widest = max(_text_width(line) for line in lines) * size
    scale = min(1.0, (room - 4) / widest if room > 4 and widest else 1.0,
                (bottom - top) / (len(lines) * size * 1.2) if len(lines) > 1 else 1.0)
    size = max(size * scale, 1.0)
    height = len(lines) * size * 1.2
    y = {"top": top, "center": (top + bottom - height) / 2}.get(align.vertical, bottom - height)
    x, position = {"center": ((left + right) / 2, "middle"), "centerContinuous": ((left + right) / 2, "middle"),
                   "right": (right - 2, "end")}.get(horizontal, (left + 2, "start"))
    width = widest * scale
    start = x - {"middle": width / 2, "end": width, "start": 0}[position]
    canvas.include([(start, y), (start + width, y + height)])
    color = canvas.colors.cell(cell.font.color) or "#000000"
    bold = ' font-weight="bold"' if cell.font.b else ""
    return "".join(f'<text x="{_n(x)}" y="{_n(y + size * (1 + 1.2 * i))}" font-size="{_n(size)}" fill="{color}"'
                   f' text-anchor="{position}"{bold}>{_text(line)}</text>' for i, line in enumerate(lines))


def build_shape_svg(drawing_xml: bytes, ws, areas, opts) -> Optional[str]:
    """シートの図形と、その周りの印刷領域内のセルを描いたSVG。図形が無ければ None。

    Args:
        areas: 印刷領域。1から始まる (最小行, 最小列, 最大行, 最大列)
    """
    found = [f for f in iter_shapes(ET.fromstring(drawing_xml), ("sp", "cxnSp", "pic", "graphicFrame"))
             if not _is_hidden(f[0])]
    if not any(f[0].tag.endswith(("}sp", "}cxnSp")) for f in found):
        return None
    located = [Shape(e, "", "", shape_rect(e, t), t, anchor_corner(e, a, g)) for e, a, t, g in found]
    grid = CellGrid(ws, located)
    canvas = _Canvas(_Colors(getattr(ws.parent, "loaded_theme", None)))
    missing = 0
    for (element, anchor, transform, in_group), shape in zip(found, located):
        title = _title(element)
        if is_line(element):
            line = read_line(element, transform)
            missing += not line.path
            canvas.line(line, element, title)
            continue
        rect = shape.rect
        if rect is None:
            rect = None if in_group else _anchor_rect(anchor, grid)
            if rect is None:
                missing += 1
                continue

            def to_sheet(points, box=rect):
                return [((box[0] + x * (box[2] - box[0])) / EMU_PER_PIXEL,
                         (box[1] + y * (box[3] - box[1])) / EMU_PER_PIXEL) for x, y in points]
        else:
            def to_sheet(points, e=element, t=transform):
                return [(x / EMU_PER_PIXEL, y / EMU_PER_PIXEL) for x, y in map_points(e, t, points)]
        corners = to_sheet([(0, 0), (1, 0), (0, 1)])
        size = math.dist(corners[0], corners[1]), math.dist(corners[0], corners[2])
        if element.tag.endswith(("}pic", "}graphicFrame")):
            canvas.placeholder(to_sheet([(0, 0), (1, 0), (1, 1), (0, 1)]),
                               "画像" if element.tag.endswith("}pic") else "グラフなど", title)
            continue
        xfrm = element.find("xdr:spPr/a:xfrm", NS)
        rotation = xfrm.get("rot", "0") if xfrm is not None else "0"
        angle = int(rotation) / 60000 if rotation.lstrip("-").isdigit() else 0.0
        canvas.shape(element, to_sheet, size, angle, title)
    shapes = canvas.parts
    if shapes:
        top = grid.cell_at(0, max(canvas.top, 0) * EMU_PER_PIXEL)[0] + 1
        bottom = grid.cell_at(0, max(canvas.bottom, 0) * EMU_PER_PIXEL)[0] + 1
        rows = (max(top - _ROWS_AROUND, 1), bottom + _ROWS_AROUND)
        cells = _draw_cells(canvas, ws, grid, areas, rows, opts)
    else:
        cells = []
        canvas.include([(0, 0), (400, 0)])
    notes = []
    if canvas.unknown:
        notes.append(f"破線の四角のうち{canvas.unknown}個は、形を再現していない図形です。")
    if missing:
        notes.append(f"位置が分からず、描いていない図形と線が{missing}個あります。")
    left, top = canvas.left - _MARGIN, canvas.top - _MARGIN
    width = max(canvas.right + _MARGIN - left, 420 if notes else 0)
    height = canvas.bottom + _MARGIN - top + 20 * len(notes)
    footer = [f'<text x="{_n(left + _MARGIN)}" y="{_n(canvas.bottom + 25 + 20 * i)}" font-size="13" fill="#C00000">{n}</text>'
              for i, n in enumerate(notes)]
    return "\n".join([
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="{_n(left)} {_n(top)} {_n(width)} {_n(height)}"'
        f' width="{_n(width)}" height="{_n(height)}" font-family={quoteattr(_FONT)} xml:space="preserve">',
        f"<title>{_text(ws.title)}</title>",
        f'<rect x="{_n(left)}" y="{_n(top)}" width="{_n(width)}" height="{_n(height)}" fill="#FFFFFF"/>',
        *cells, *shapes, *footer, "</svg>", ""])


def _file_names(titles: List[str]) -> Dict[str, str]:
    """シート名ごとのファイル名。使えない文字の置き換えで重なる場合は、番号で分ける。"""
    # 置き換えの要らないシート名を先に確保し、番号を付けた名前がそれと重ならないようにする
    names = {t: t for t in titles if sanitize_sheet_name(t) == t}
    used = {t.lower() for t in names}
    for title in titles:
        if title in names:
            continue
        base = name = sanitize_sheet_name(title)
        number = 2
        while name.lower() in used:
            name = f"{base}_{number}"
            number += 1
        names[title] = name
        used.add(name.lower())
    return names


def write_shape_svg(ws, areas, opts, drawing_index: WorkbookDrawingIndex, output_dir: Path) -> Optional[Path]:
    """シートに図形があれば <シート名>.svg を書き出す。失敗しても変換は続ける。"""
    try:
        drawing_path = drawing_index.drawing_path(ws.title)
        svg = build_shape_svg(drawing_index.read(drawing_path), ws, areas, opts) if drawing_path else None
        if svg is None:
            return None
        output_dir.mkdir(parents=True, exist_ok=True)
        path = output_dir / f"{_file_names(ws.parent.sheetnames)[ws.title]}.svg"
        path.write_text(svg, encoding="utf-8")
        info(f"Shape SVG saved: {path}")
        return path
    except Exception as e:
        warn(f"Shape SVG output failed for sheet '{ws.title}': {e}")
        return None
