# -*- coding: utf-8 -*-
"""DrawingML図形の読み取りと、線のつながりの解決。

仕様書参照: spec_appendix.md §C.4

Excelの線は、図形に接続されている場合 (stCxn / endCxn) と、図形の近くに置かれて
いるだけの場合がある。後者は端点の位置からつながり先を求め、位置だけで判断した
ことを `inferred` で示す。1つに決められないときは推測せず、不明のまま返す。
"""

import math
import re
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from typing import Callable, Dict, Iterator, List, Optional, Set, Tuple

from .image_extraction import _DRAWINGML_NS

Point = Tuple[float, float]
Transform = Callable[[Point], Point]
Rect = Tuple[float, float, float, float]

_XDR = "{%s}" % _DRAWINGML_NS["xdr"]
_MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"

_CONNECTOR_KIND = re.compile(r"(straight|bent|curved)Connector\d")

_ANCHORS = {_XDR + name for name in ("twoCellAnchor", "oneCellAnchor", "absoluteAnchor")}

EMU_PER_PIXEL = 9525
# 線の端が図形に「触れている」とみなす距離
_ENDPOINT_TOLERANCE = 10 * EMU_PER_PIXEL
# 文字が線の「そばにある」とみなす、文字の枠から線までの距離
_LABEL_TOLERANCE = 15 * EMU_PER_PIXEL
# 2番目に近い線がこの倍率より近ければ、どちらの線の文字か決められないとみなす
_LABEL_AMBIGUITY_RATIO = 1.5


@dataclass
class Shape:
    """線以外の図形。text は図形自身の文字、rect は (左, 上, 右, 下) で単位はEMU。"""
    element: ET.Element
    id: str
    text: str
    rect: Optional[Rect]
    transform: Transform


@dataclass
class Line:
    """線。path は始点から終点までの折れ線で、位置情報が無ければ空。"""
    start_id: Optional[str]
    end_id: Optional[str]
    start_arrow: bool
    end_arrow: bool
    path: List[Point]
    inferred: bool = False
    labels: List[str] = field(default_factory=list)

    @property
    def has_arrow(self) -> bool:
        return self.start_arrow or self.end_arrow

    @property
    def is_resolved(self) -> bool:
        return self.start_id is not None and self.end_id is not None


def _children(parent: ET.Element) -> Iterator[ET.Element]:
    """子の要素。mc:AlternateContent は同じ図形の新旧2通りの表現なので、片方の中身だけを返す。"""
    for child in parent:
        if child.tag != _MC + "AlternateContent":
            yield child
            continue
        content = child.find(_MC + "Choice")
        if content is None:
            content = child.find(_MC + "Fallback")
        if content is not None:
            yield from _children(content)


def iter_anchors(root: ET.Element) -> Iterator[ET.Element]:
    """アンカーを、重なりの下から順 (ファイルに書かれた順) に返す。"""
    return (child for child in _children(root) if child.tag in _ANCHORS)


def iter_shapes(root: ET.Element, tags: Tuple[str, ...] = ("sp", "cxnSp"), skip_hidden: bool = False,
                ) -> Iterator[Tuple[ET.Element, ET.Element, Transform, bool]]:
    """図形と線を、グループの中も含めて (要素, アンカー, 座標変換, グループ内か) で返す。

    skip_hidden では、非表示の図形と、非表示のグループの中の図形を除く。
    """
    names = {_XDR + tag for tag in tags}
    for anchor in iter_anchors(root):
        yield from _walk(anchor, anchor, lambda p: p, False, names, skip_hidden)


def _walk(parent, anchor, transform, in_group, names, skip_hidden):
    for child in _children(parent):
        is_group = child.tag == _XDR + "grpSp"
        if not is_group and child.tag not in names:
            continue
        if skip_hidden and _is_hidden(child):
            continue
        if is_group:
            yield from _walk(child, anchor, _group_transform(child, transform), True, names, skip_hidden)
        else:
            yield child, anchor, transform, in_group


def _is_hidden(element: ET.Element) -> bool:
    properties = element.find("*/xdr:cNvPr", _DRAWINGML_NS)
    return properties is not None and properties.get("hidden") in ("1", "true")


def paragraph_text(paragraph: ET.Element) -> str:
    """段落の文字。セルを参照する図形の文字 (a:fld) と、段落の中の改行 (a:br) も含む。"""
    parts = []
    for child in paragraph:
        tag = child.tag.rsplit("}", 1)[-1]
        if tag == "br":
            parts.append("\n")
        elif tag in ("r", "fld"):
            parts.append(child.findtext("a:t", "", _DRAWINGML_NS))
    return "".join(parts)


def is_line(element: ET.Element) -> bool:
    """線として扱う要素か。

    古い形式 (.xls) から変換したブックなどでは、線が xdr:cxnSp ではなく、線の形をした
    図形 (xdr:sp) として保存されている。文字を持つものは、文字を残すため図形として扱う。
    """
    if element.tag == _XDR + "cxnSp":
        return True
    kind, _ = geometry_of(element)
    if kind != "line" and not _CONNECTOR_KIND.fullmatch(kind):
        return False
    return not any(t.text and t.text.strip() for t in element.iterfind(".//a:t", _DRAWINGML_NS))


def _number(value: Optional[str], default: float = 0.0) -> float:
    """壊れた値があっても残りの図形を出力できるよう、読めない数値は既定値にする。"""
    try:
        number = float(value) if value is not None else default
    except ValueError:
        return default
    return number if math.isfinite(number) else default


def _xfrm_values(xfrm, off_tag="a:off", ext_tag="a:ext"):
    off = xfrm.find(off_tag, _DRAWINGML_NS)
    ext = xfrm.find(ext_tag, _DRAWINGML_NS)
    if off is None or ext is None:
        return None
    return (_number(off.get("x")), _number(off.get("y")),
            _number(ext.get("cx")), _number(ext.get("cy")))


def _box_transform(xfrm, x, y, w, h) -> Transform:
    """反転してから回転する。どちらも枠の中心が基準。"""
    flip_h = xfrm.get("flipH") in ("1", "true")
    flip_v = xfrm.get("flipV") in ("1", "true")
    angle = math.radians(_number(xfrm.get("rot")) / 60000)
    cx, cy = x + w / 2, y + h / 2

    def apply(p: Point) -> Point:
        dx, dy = p[0] - cx, p[1] - cy
        if flip_h:
            dx = -dx
        if flip_v:
            dy = -dy
        return (cx + dx * math.cos(angle) - dy * math.sin(angle),
                cy + dx * math.sin(angle) + dy * math.cos(angle))
    return apply


def _group_transform(group, outer: Transform) -> Transform:
    xfrm = group.find("xdr:grpSpPr/a:xfrm", _DRAWINGML_NS)
    box = _xfrm_values(xfrm) if xfrm is not None else None
    child_box = _xfrm_values(xfrm, "a:chOff", "a:chExt") if xfrm is not None else None
    if box is None or child_box is None:
        return outer
    x, y, w, h = box
    child_x, child_y, child_w, child_h = child_box
    scale_x = w / child_w if child_w else 1.0
    scale_y = h / child_h if child_h else 1.0
    turn = _box_transform(xfrm, x, y, w, h)
    return lambda p: outer(turn((x + (p[0] - child_x) * scale_x,
                                 y + (p[1] - child_y) * scale_y)))


def map_points(element, transform: Transform, unit_points: List[Point]) -> List[Point]:
    """図形の枠を (0,0)-(1,1) とした点を、シート上の座標に変換する。"""
    xfrm = xfrm_of(element)
    box = _xfrm_values(xfrm) if xfrm is not None else None
    if box is None or (box[2] == 0 and box[3] == 0):
        return []
    x, y, w, h = box
    turn = _box_transform(xfrm, x, y, w, h)
    return [transform(turn((x + ux * w, y + uy * h))) for ux, uy in unit_points]


def shape_rect(element, transform: Transform):
    points = map_points(element, transform, [(0, 0), (1, 0), (1, 1), (0, 1)])
    if not points:
        return None
    xs, ys = [p[0] for p in points], [p[1] for p in points]
    return min(xs), min(ys), max(xs), max(ys)


def xfrm_of(element: ET.Element) -> Optional[ET.Element]:
    """位置と大きさの要素。グラフ、グループ、それ以外で書かれる場所が異なる。"""
    for path in ("xdr:spPr/a:xfrm", "xdr:grpSpPr/a:xfrm", "xdr:xfrm"):
        xfrm = element.find(path, _DRAWINGML_NS)
        if xfrm is not None:
            return xfrm
    return None


def anchor_marks(root: ET.Element) -> Tuple[Dict[int, float], Dict[int, float]]:
    """アンカーから分かる、列と行の開始位置 (EMU)。番号は0から始まる。

    アンカーは左上と右下を列と行の番号で、図形は同じ場所を座標で持つ。
    """
    columns: Dict[int, float] = {}
    rows: Dict[int, float] = {}
    for corner, (x_index, y_index) in (("from", (0, 1)), ("to", (2, 3))):
        for anchor in iter_anchors(root):
            for element in _children(anchor):
                xfrm = xfrm_of(element)
                box = _xfrm_values(xfrm) if xfrm is not None else None
                if box is None or (box[2] == 0 and box[3] == 0) or _number(xfrm.get("rot")) != 0:
                    continue
                edges = (box[0], box[1], box[0] + box[2], box[1] + box[3])
                for marks, name, edge in ((columns, "col", edges[x_index]), (rows, "row", edges[y_index])):
                    try:
                        index, offset = (int(anchor.findtext(f"xdr:{corner}/xdr:{tag}", "", _DRAWINGML_NS))
                                         for tag in (name, f"{name}Off"))
                    except ValueError:
                        continue
                    marks.setdefault(index, edge - offset)
    return columns, rows


def geometry_of(element: ET.Element) -> Tuple[str, Dict[str, float]]:
    """図形の種類と、形の調整値。"""
    geometry = element.find("xdr:spPr/a:prstGeom", _DRAWINGML_NS)
    if geometry is None:
        return "", {}
    adjust = {}
    for guide in geometry.iterfind(".//a:gd", _DRAWINGML_NS):
        parts = guide.get("fmla", "").split()
        if len(parts) == 2 and parts[0] == "val" and re.fullmatch(r"-?\d+", parts[1]):
            adjust[guide.get("name")] = int(parts[1])
    return geometry.get("prst", ""), adjust


def _connector_unit_path(element) -> List[Point]:
    """線の種類ごとの折れ方。曲線は同じ折れ方の折れ線で近似する。"""
    kind, adjust = geometry_of(element)
    a1, a2, a3 = (adjust.get(name, 50000) / 100000 for name in ("adj1", "adj2", "adj3"))
    if kind.endswith("Connector2"):
        return [(0, 0), (1, 0), (1, 1)]
    if kind.endswith("Connector3"):
        return [(0, 0), (a1, 0), (a1, 1), (1, 1)]
    if kind.endswith("Connector4"):
        return [(0, 0), (a1, 0), (a1, a2), (1, a2), (1, 1)]
    if kind.endswith("Connector5"):
        return [(0, 0), (a1, 0), (a1, a2), (a3, a2), (a3, 1), (1, 1)]
    return [(0, 0), (1, 1)]


def read_line(element, transform: Transform) -> Line:
    def connected_id(tag):
        connection = element.find(f".//a:{tag}", _DRAWINGML_NS)
        value = connection.get("id") if connection is not None else None
        return f"s{value}" if value else None

    def has_arrow(tag):
        end = element.find(f"xdr:spPr/a:ln/a:{tag}", _DRAWINGML_NS)
        return end is not None and end.get("type", "none") != "none"

    return Line(
        start_id=connected_id("stCxn"), end_id=connected_id("endCxn"),
        start_arrow=has_arrow("headEnd"), end_arrow=has_arrow("tailEnd"),
        path=map_points(element, transform, _connector_unit_path(element)),
    )


def is_plain_text(element) -> bool:
    """枠線も塗りも無い、文字だけの図形か (テキストボックスは塗りがあってもよい)。"""
    properties = element.find("xdr:spPr", _DRAWINGML_NS)
    if properties is None:
        return False
    outline = properties.find("a:ln", _DRAWINGML_NS)
    style = element.find("xdr:style/a:lnRef", _DRAWINGML_NS)
    if outline is not None and outline.find("a:noFill", _DRAWINGML_NS) is not None:
        no_outline = True
    else:
        no_outline = outline is None and (style is None or style.get("idx") == "0")
    if not no_outline:
        return False
    non_visual = element.find("xdr:nvSpPr/xdr:cNvSpPr", _DRAWINGML_NS)
    is_text_box = non_visual is not None and non_visual.get("txBox") in ("1", "true")
    return is_text_box or properties.find("a:noFill", _DRAWINGML_NS) is not None


def _point_segment_distance(p: Point, a: Point, b: Point) -> float:
    dx, dy = b[0] - a[0], b[1] - a[1]
    length = dx * dx + dy * dy
    t = max(0.0, min(1.0, ((p[0] - a[0]) * dx + (p[1] - a[1]) * dy) / length)) if length else 0.0
    return math.hypot(p[0] - a[0] - t * dx, p[1] - a[1] - t * dy)


def _path_distance(p: Point, path: List[Point]) -> float:
    return min(_point_segment_distance(p, a, b) for a, b in zip(path, path[1:]))


def contains(outer, inner) -> bool:
    return (outer != inner and outer[0] <= inner[0] and outer[1] <= inner[1]
            and outer[2] >= inner[2] and outer[3] >= inner[3])


def point_rect_distance(p: Point, rect, filled: bool) -> float:
    left, top, right, bottom = rect
    dx, dy = max(left - p[0], 0, p[0] - right), max(top - p[1], 0, p[1] - bottom)
    if dx or dy or filled:
        return math.hypot(dx, dy)
    return min(p[0] - left, right - p[0], p[1] - top, bottom - p[1])


def _frames(lines: List[Line], shapes: List[Shape]) -> Set[int]:
    """他の図形や線を囲む枠の、shapes の中での番号。"""
    def holds_line(rect):
        inner = (rect[0] + _ENDPOINT_TOLERANCE, rect[1] + _ENDPOINT_TOLERANCE,
                 rect[2] - _ENDPOINT_TOLERANCE, rect[3] - _ENDPOINT_TOLERANCE)
        return any(inner[0] <= x0 <= inner[2] and inner[1] <= y0 <= inner[3]
                   and inner[0] <= x1 <= inner[2] and inner[1] <= y1 <= inner[3]
                   for (x0, y0), (x1, y1) in ends)

    ends = [(line.path[0], line.path[-1]) for line in lines if line.path]
    return {i for i, shape in enumerate(shapes)
            if any(contains(shape.rect, other.rect) for other in shapes) or holds_line(shape.rect)}


def _shape_at(point: Point, shapes: List[Shape], frames: Set[int]) -> Tuple[Optional[str], bool]:
    """端点が触れている図形と、端点が枠線ではなく図形の内側にあるか。

    同じくらい近い図形が複数あれば、図形は None。
    """
    touching = []
    for i, shape in enumerate(shapes):
        if point_rect_distance(point, shape.rect, filled=True) > _ENDPOINT_TOLERANCE:
            continue
        # 他の図形を囲む枠は、内側ではなく枠線に触れたときだけ対象にする
        is_frame = i in frames
        distance = point_rect_distance(point, shape.rect, filled=not is_frame)
        if distance <= _ENDPOINT_TOLERANCE:
            touching.append((is_frame, distance, shape))
    touching.sort(key=lambda t: t[:2])
    if not touching or (len(touching) > 1 and touching[0][:2] == touching[1][:2]):
        return None, False
    shape = touching[0][2]
    return shape.id, point_rect_distance(point, shape.rect, filled=False) > _ENDPOINT_TOLERANCE


def resolve_line_ends(lines: List[Line], shapes: List[Shape]) -> None:
    """接続が設定されていない端を、位置からつながり先に結び付ける。"""
    located = [s for s in shapes if s.rect is not None]
    frames = _frames(lines, located)
    # シーケンス図の縦線のように、片側だけ図形につながる矢印なしの線。
    # この線に触れる矢印は、縦線の持ち主の図形につながるとみなす。
    owners = []
    for line in lines:
        if line.has_arrow or not line.path:
            continue
        ends = [line.start_id or _shape_at(line.path[0], located, frames)[0],
                line.end_id or _shape_at(line.path[-1], located, frames)[0]]
        found = [e for e in ends if e]
        if len(found) == 1:
            owners.append((line, found[0]))

    def find(point: Point) -> Optional[str]:
        direct, is_inside = _shape_at(point, located, frames)
        if direct and not is_inside:
            return direct
        near = {owner for line, owner in owners
                if _path_distance(point, line.path) <= _ENDPOINT_TOLERANCE}
        # 縦線の上に重ねた四角の内側では、四角よりも、触れている縦線を優先する
        return near.pop() if len(near) == 1 else direct

    owner_lines = [line for line, _ in owners]
    for line in lines:
        if line.is_resolved or not line.path or any(line is o for o in owner_lines):
            continue
        start = line.start_id or find(line.path[0])
        end = line.end_id or find(line.path[-1])
        if start is not None and start == end:
            continue
        line.start_id, line.end_id = start, end
        line.inferred = line.is_resolved


def caption_owners(texts: List[Shape], shapes: List[Shape], lines: List[Line]) -> List[Tuple[Shape, Shape]]:
    """文字のない図形に重ねて置かれた、文字だけの図形と、その持ち主の図形。

    他の図形や線を囲む枠は持ち主にしない。枠の中の文字は、中の線の文字のことがあるため。
    """
    frames = _frames(lines, shapes)
    found = []
    for text in texts:
        left, top, right, bottom = text.rect
        center = ((left + right) / 2, (top + bottom) / 2)
        owners = [s for i, s in enumerate(shapes) if i not in frames and not s.text.strip()
                  and s.rect[0] <= center[0] <= s.rect[2] and s.rect[1] <= center[1] <= s.rect[3]]
        if len(owners) == 1:
            found.append((text, owners[0]))
    return found


def attach_labels(
    lines: List[Line], texts: List[Shape], node_ids: Set[str],
) -> Tuple[List[Shape], List[Tuple[str, List[Line]]]]:
    """線のそばの文字を線に付ける。

    Args:
        lines: つながり先を解決済みの線
        texts: 文字だけの図形
        node_ids: ノードとして出力する図形のID。両端がこれに含まれる線だけが出力される

    Returns:
        (線に付けた文字の図形, [(線に付けられなかった文字, 近くの線)])
    """
    def is_drawn(line):
        return line.start_id in node_ids and line.end_id in node_ids

    # 矢印のない線は、罫線や縦線にも使われるため、つながりが分かるものだけを対象にする
    candidates = [line for line in lines if line.path and (line.has_arrow or is_drawn(line))]
    attached: List[Shape] = []
    unattached: List[Tuple[str, List[Line]]] = []
    for shape in texts:
        left, top, right, bottom = shape.rect
        center = ((left + right) / 2, (top + bottom) / 2)
        half_w, half_h = (right - left) / 2, (bottom - top) / 2

        def is_near(line):
            return _path_touches_rect(line.path, center, half_w + _LABEL_TOLERANCE,
                                      half_h + _LABEL_TOLERANCE)

        near = sorted(((_path_distance(center, line.path), i) for i, line in enumerate(candidates)
                       if is_near(line)))
        if not near:
            continue
        if len(near) > 1 and near[1][0] <= near[0][0] * _LABEL_AMBIGUITY_RATIO:
            limit = near[0][0] * _LABEL_AMBIGUITY_RATIO
            unattached.append((shape.text, [candidates[i] for d, i in near if d <= limit]))
            continue
        nearest = candidates[near[0][1]]
        if is_drawn(nearest):
            nearest.labels.append(shape.text)
            attached.append(shape)
        else:
            unattached.append((shape.text, [nearest]))
    return attached, unattached


def _path_touches_rect(path: List[Point], center: Point, half_w: float, half_h: float) -> bool:
    return any(_segment_touches_rect(a, b, center, half_w, half_h) for a, b in zip(path, path[1:]))


def _segment_touches_rect(a: Point, b: Point, center: Point, half_w: float, half_h: float) -> bool:
    """線分が矩形と交わるか (Liang-Barsky法)。"""
    t0, t1 = 0.0, 1.0
    for axis, half in ((0, half_w), (1, half_h)):
        delta = b[axis] - a[axis]
        low, high = center[axis] - half - a[axis], center[axis] + half - a[axis]
        if delta == 0:
            if low > 0 or high < 0:
                return False
            continue
        enter, leave = sorted((low / delta, high / delta))
        t0, t1 = max(t0, enter), min(t1, leave)
        if t0 > t1:
            return False
    return True
