# -*- coding: utf-8 -*-
"""DrawingML (xl/drawings/drawingN.xml) の解析。

仕様書参照: §7.1.1 shapes検出モード、§8 画像抽出規約

図形・コネクタ・画像・グラフなどを、グループの内側まで含めて1回の走査で列挙する。
画像抽出、Mermaid 生成、未変換要素の報告は、いずれもこの結果を使う。
"""

import re
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from typing import Dict, Iterator, List, Optional, Tuple

_XDR = "{http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing}"
_A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
_R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
_MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"

_ANCHORS = {_XDR + name for name in ("twoCellAnchor", "oneCellAnchor", "absoluteAnchor")}
_LINE_PRESETS = {"line", "straightConnector1"}

# 塗りつぶした矢印の図形と、その向き (0: 右 / 1: 下 / 2: 左 / 3: 上)
_BLOCK_ARROWS = {
    "rightArrow": 0, "notchedRightArrow": 0, "stripedRightArrow": 0, "leftRightArrow": 0,
    "downArrow": 1, "leftArrow": 2, "upArrow": 3, "upDownArrow": 1,
}
_TWO_WAY_ARROWS = {"leftRightArrow", "upDownArrow"}

# コネクタの端が図形に接続されていないとき、図形の縁からこの距離までなら接続とみなす
_SNAP_EMU = 150000  # 約4mm

# 線のラベルとみなすテキストの最大文字数
_MAX_LABEL_LENGTH = 20

# 線の端の説明 (多重度など) とみなすテキストボックスの最大文字数
_MAX_END_LABEL_LENGTH = 3

# 線のラベルとみなすテキストボックスの、線からの距離の上限
_LABEL_DISTANCE_EMU = 300000  # 約8mm

Rect = Tuple[float, float, float, float]  # x0, y0, x1, y1


@dataclass
class DrawingItem:
    """描画オブジェクト1件。

    kind: shape (図形) / connector (線) / picture (画像) / chart / diagram (SmartArt) / other
        / used (ほかの要素の解釈に使った線や文字)
    """

    kind: str
    id: str = ""
    name: str = ""
    description: str = ""  # 代替テキスト
    cell: Optional[Tuple[int, int]] = None  # 左上のセル (1-based の行・列)
    bbox: Optional[List[int]] = None  # 0-based の [行, 列, 行, 列]
    rect: Optional[Rect] = None  # シート上の位置 (EMU)
    text: str = ""
    preset: str = ""
    is_text_box: bool = False
    rel_id: str = ""  # 画像・グラフ・SmartArt の実体への参照
    start_id: str = ""  # コネクタの始点・終点に接続された図形
    end_id: str = ""
    start_point: Optional[Tuple[float, float]] = None
    end_point: Optional[Tuple[float, float]] = None
    start_arrow: bool = False
    end_arrow: bool = False
    dashed: bool = False
    is_participant: bool = False  # シーケンス図の、時間軸の線を持つ図形
    in_cells: bool = False  # セルで描いた箱。文字はシートの内容として出力される
    tip: Optional[Tuple[float, float]] = None  # 吹き出しの先端

    @property
    def is_note(self) -> bool:
        """説明の文章に使われる図形 (テキストボックスと吹き出し)。"""
        return self.is_text_box or "callout" in self.preset.lower()


@dataclass
class Drawing:
    items: List[DrawingItem] = field(default_factory=list)

    def of(self, *kinds: str) -> List[DrawingItem]:
        return [item for item in self.items if item.kind in kinds]


@dataclass
class Attachment:
    """セルの外にある内容から作った Markdown。"""

    title: str  # Markdown として安全な文字列。空なら見出しを付けない
    body: str
    cell: Optional[Tuple[int, int]] = None  # 左上のセル。シート全体に関わるものは None

    def as_section(self) -> str:
        return "\n\n".join(part for part in (f"### {self.title}" if self.title else "", self.body) if part)

    def as_paragraph(self) -> str:
        """本文の途中に入れる形。続く本文がこの見出しに属して見えないよう、太字にする。"""
        return "\n\n".join(part for part in (f"**{self.title}**" if self.title else "", self.body) if part)


@dataclass
class Connection:
    """線でつながれた図形の組。向きのある線は source から target へ向かう。"""

    line: DrawingItem
    source: DrawingItem
    target: DrawingItem
    arrow: str  # Mermaid の記法: --> / <--> / ---
    labels: List[DrawingItem] = field(default_factory=list)

    @property
    def label(self) -> str:
        return "\n".join(text for text in [self.line.text, *(box.text for box in self.labels)] if text)


@dataclass
class _Frame:
    """グループ内の座標を、シート上の座標とセル位置へ写すための情報。"""

    origin: Tuple[float, float] = (0.0, 0.0)
    scale: Tuple[float, float] = (1.0, 1.0)
    child_origin: Tuple[float, float] = (0.0, 0.0)

    def map(self, rect: Rect) -> Rect:
        ox, oy = self.origin
        sx, sy = self.scale
        cx, cy = self.child_origin
        return (
            ox + (rect[0] - cx) * sx, oy + (rect[1] - cy) * sy,
            ox + (rect[2] - cx) * sx, oy + (rect[3] - cy) * sy,
        )


def parse_drawing(xml_data: bytes) -> Drawing:
    """drawing XML を解析し、描画オブジェクトを文書内の順に返す。"""
    drawing = Drawing()
    for anchor in _iter_anchors(ET.fromstring(xml_data)):
        bbox = _anchor_bbox(anchor)
        for element in _content(anchor):
            _collect(element, bbox, _Frame(), None, drawing.items)
    _connect_lifelines(drawing)
    _connect_loose_ends(drawing)
    _connect_block_arrows(drawing)
    return drawing


def _content(element) -> Iterator[ET.Element]:
    """子要素を返す。互換用の AlternateContent は、Choice か Fallback の片方だけを開く。"""
    for child in element:
        if child.tag == _MC + "AlternateContent":
            branches = child.findall(_MC + "Choice") + child.findall(_MC + "Fallback")
            for branch in branches:
                if len(branch):
                    yield from _content(branch)
                    break
        else:
            yield child


def _iter_anchors(root) -> Iterator[ET.Element]:
    return (child for child in _content(root) if child.tag in _ANCHORS)


def _int(element, path: str) -> Optional[int]:
    text = element.findtext(path)
    try:
        return int(text) if text is not None else None
    except ValueError:
        return None


def _anchor_bbox(anchor) -> Optional[List[int]]:
    row = _int(anchor, f"{_XDR}from/{_XDR}row")
    col = _int(anchor, f"{_XDR}from/{_XDR}col")
    if row is None or col is None:
        return None
    # 不正な値で処理範囲が際限なく広がらないよう、Excel の行数・列数に収める
    row, col = min(max(row, 0), 1048575), min(max(col, 0), 16383)
    end_row = _int(anchor, f"{_XDR}to/{_XDR}row")
    end_col = _int(anchor, f"{_XDR}to/{_XDR}col")
    return [
        row, col,
        row if end_row is None else min(max(end_row, row), 1048575),
        col if end_col is None else min(max(end_col, col), 16383),
    ]


def _xfrm(element) -> Tuple[Optional[ET.Element], Optional[Rect]]:
    xfrm = element.find(f".//{_A}xfrm")
    if xfrm is None:
        xfrm = element.find(f"{_XDR}xfrm")
    if xfrm is None:
        return None, None
    return xfrm, _rect_of(xfrm, "off", "ext")


def _rect_of(xfrm, off_tag: str, ext_tag: str) -> Optional[Rect]:
    off, ext = xfrm.find(_A + off_tag), xfrm.find(_A + ext_tag)
    if off is None or ext is None:
        return None
    try:
        x, y = float(off.get("x", 0)), float(off.get("y", 0))
        return (x, y, x + float(ext.get("cx", 0)), y + float(ext.get("cy", 0)))
    except ValueError:
        return None


def _sub_bbox(bbox: Optional[List[int]], group: Optional[Rect], rect: Optional[Rect]) -> Optional[List[int]]:
    """グループの占めるセル範囲から、内側の図形のセル範囲を比例配分で求める。"""
    if bbox is None or group is None or rect is None:
        return bbox
    width, height = group[2] - group[0], group[3] - group[1]
    if width <= 0 or height <= 0:
        return bbox

    def cell(position: float, start: float, size: float, first: int, last: int) -> int:
        ratio = min(max((position - start) / size, 0.0), 1.0)
        return min(first + int(ratio * (last - first + 1)), last)

    return [
        cell(rect[1], group[1], height, bbox[0], bbox[2]), cell(rect[0], group[0], width, bbox[1], bbox[3]),
        cell(rect[3], group[1], height, bbox[0], bbox[2]), cell(rect[2], group[0], width, bbox[1], bbox[3]),
    ]


def _collect(element, bbox, frame: _Frame, group_rect: Optional[Rect], out: List[DrawingItem]) -> None:
    tag = element.tag
    if tag == _XDR + "grpSp":
        properties = element.find(_XDR + "grpSpPr")
        xfrm = properties.find(_A + "xfrm") if properties is not None else None
        rect = _rect_of(xfrm, "off", "ext") if xfrm is not None else None
        child = _rect_of(xfrm, "chOff", "chExt") if xfrm is not None else None
        if rect is not None:
            rect = frame.map(rect)
            bbox = _sub_bbox(bbox, group_rect, rect)
            if child is not None:
                frame = _Frame(
                    origin=rect[:2],
                    scale=(
                        (rect[2] - rect[0]) / (child[2] - child[0]) if child[2] != child[0] else 1.0,
                        (rect[3] - rect[1]) / (child[3] - child[1]) if child[3] != child[1] else 1.0,
                    ),
                    child_origin=child[:2],
                )
        for child_element in _content(element):
            _collect(child_element, bbox, frame, rect, out)
        return

    kinds = {"sp": "shape", "cxnSp": "connector", "pic": "picture", "graphicFrame": "other", "contentPart": "other"}
    kind = kinds.get(tag[len(_XDR):]) if tag.startswith(_XDR) else None
    if kind is None:
        return  # from / to / clientData など

    properties = element.find(f".//{_XDR}cNvPr")
    if properties is not None and properties.get("hidden") in ("1", "true"):
        return
    item = DrawingItem(kind=kind)
    if properties is not None:
        item.id, item.name = properties.get("id", ""), properties.get("name", "")
        item.description = " ".join(properties.get("descr", "").split())
        if re.fullmatch(r"(?:Picture|Image|図) *\d*", item.description):
            item.description = ""  # 自動で付いた名前
    xfrm, rect = _xfrm(element)
    if rect is not None and tag != _XDR + "graphicFrame":  # graphicFrame の xfrm は常に 0
        item.rect = frame.map(rect)
    item.bbox = _sub_bbox(bbox, group_rect, item.rect) if group_rect is not None else bbox
    if item.bbox is not None:
        item.cell = (item.bbox[0] + 1, item.bbox[1] + 1)

    if kind == "picture":
        blip = element.find(f".//{_A}blip")
        item.rel_id = blip.get(_R + "embed", "") if blip is not None else ""
    elif tag == _XDR + "graphicFrame":
        _read_graphic_frame(element, item)
    elif kind in ("shape", "connector"):
        geometry = element.find(f".//{_A}prstGeom")
        item.preset = geometry.get("prst", "") if geometry is not None else ""
        item.text = _text(element)
        non_visual = element.find(f".//{_XDR}cNvSpPr")
        item.is_text_box = non_visual is not None and non_visual.get("txBox") in ("1", "true")
        if item.preset in _LINE_PRESETS and not item.text:
            item.kind = "connector"
        if item.kind == "connector":
            _read_connector(element, xfrm, item)
        elif item.rect is not None and xfrm is not None:
            item.tip = _callout_tip(geometry, item.preset, item.rect, xfrm)
            if item.preset in _BLOCK_ARROWS:
                _read_block_arrow(xfrm, item)
    out.append(item)


def _read_graphic_frame(element, item: DrawingItem) -> None:
    data = element.find(f".//{_A}graphicData")
    uri = data.get("uri", "") if data is not None else ""
    if "chart" in uri:
        item.kind = "chart"
        for child in data:
            item.rel_id = child.get(_R + "id", "")
    elif "diagram" in uri:
        item.kind = "diagram"
        for child in data:
            item.rel_id = child.get(_R + "dm", "")


def _read_connector(element, xfrm, item: DrawingItem) -> None:
    for tag, attribute in (("stCxn", "start_id"), ("endCxn", "end_id")):
        connection = element.find(f".//{_A}{tag}")
        if connection is not None:
            setattr(item, attribute, connection.get("id", ""))
    line = element.find(f"{_XDR}spPr/{_A}ln")
    if line is not None:
        # DrawingML では headEnd が線の始点側、tailEnd が終点側
        for tag, attribute in (("headEnd", "start_arrow"), ("tailEnd", "end_arrow")):
            end = line.find(_A + tag)
            setattr(item, attribute, end is not None and end.get("type", "none") != "none")
        dash = line.find(_A + "prstDash")
        item.dashed = dash is not None and dash.get("val", "solid") != "solid"
    # 回転した線の端点は単純には求まらないため、接続情報がなければ未接続のまま扱う
    if item.rect is not None and xfrm.get("rot", "0") == "0":
        x0, y0, x1, y1 = item.rect
        if xfrm.get("flipH") in ("1", "true"):
            x0, x1 = x1, x0
        if xfrm.get("flipV") in ("1", "true"):
            y0, y1 = y1, y0
        item.start_point, item.end_point = (x0, y0), (x1, y1)


def _callout_tip(geometry, preset: str, rect: Rect, xfrm) -> Optional[Tuple[float, float]]:
    """吹き出しの先端の位置。先端を動かしていない吹き出しと、回転した吹き出しは対象外。"""
    if "callout" not in preset.lower() or preset.endswith("ArrowCallout") or xfrm.get("rot", "0") != "0":
        return None
    values = {}
    for guide in geometry.iter(_A + "gd"):
        formula = (guide.get("fmla") or "").split()
        if len(formula) == 2 and formula[0] == "val":
            try:
                values[guide.get("name", "")] = float(formula[1]) / 100000
            except ValueError:
                return None
    if preset.startswith(("wedge", "cloud")):
        names, center = ("adj1", "adj2"), 0.5  # 中心からの距離
    else:  # 線の付いた吹き出し。折れ点の縦・横が順に並び、最後が先端
        points = len(values) // 2
        names, center = (f"adj{points * 2}", f"adj{points * 2 - 1}"), 0.0
    if names[0] not in values or names[1] not in values:
        return None
    x, y = values[names[0]] + center, values[names[1]] + center
    if xfrm.get("flipH") in ("1", "true"):
        x = 1 - x
    if xfrm.get("flipV") in ("1", "true"):
        y = 1 - y
    return rect[0] + x * (rect[2] - rect[0]), rect[1] + y * (rect[3] - rect[1])


def _read_block_arrow(xfrm, item: DrawingItem) -> None:
    """塗りつぶした矢印の図形の、軸の両端を求める。"""
    if item.rect is None:
        return
    try:
        quarter, rest = divmod(int(xfrm.get("rot", "0")), 5400000)
    except ValueError:
        return
    x0, y0, x1, y1 = item.rect
    if rest or x0 >= x1 or y0 >= y1:
        return
    direction = _BLOCK_ARROWS[item.preset]
    if xfrm.get("flipH" if direction % 2 == 0 else "flipV") in ("1", "true"):
        direction += 2
    direction = (direction + quarter) % 4
    cx, cy = (x0 + x1) / 2, (y0 + y1) / 2
    if quarter % 2:  # 位置は回転前の幅と高さで記録されている
        width, height = y1 - y0, x1 - x0
        x0, x1, y0, y1 = cx - width / 2, cx + width / 2, cy - height / 2, cy + height / 2
        item.rect = (x0, y0, x1, y1)
    ends = [((x0, cy), (x1, cy)), ((cx, y0), (cx, y1)), ((x1, cy), (x0, cy)), ((cx, y1), (cx, y0))]
    item.start_point, item.end_point = ends[direction]


def _text(element) -> str:
    """図形内の文字列。段落ごとに改行で区切る。"""
    lines = []
    for paragraph in element.iterfind(f"{_XDR}txBody/{_A}p"):
        line = ""
        for part in paragraph:
            if part.tag in (_A + "r", _A + "fld"):
                line += part.findtext(_A + "t") or ""
            elif part.tag == _A + "br":
                line += "\n"
        lines.append(line.strip())
    return "\n".join(line for line in lines if line)


def _distance(point: Tuple[float, float], rect: Rect) -> float:
    dx = max(rect[0] - point[0], 0.0, point[0] - rect[2])
    dy = max(rect[1] - point[1], 0.0, point[1] - rect[3])
    return (dx * dx + dy * dy) ** 0.5


def distance_to_line(box: DrawingItem, line: DrawingItem) -> float:
    return min((_distance(point, box.rect) for point in _line_points(line)), default=float("inf")) if box.rect else float("inf")


def _connect_lifelines(drawing: Drawing) -> None:
    """シーケンス図の、時間軸を結ぶ矢印を、その持ち主の図形を結ぶ線とみなす。

    図形の下から垂直に伸びる矢じりのない線を時間軸とし、両端がその上にある横線を矢印とする。
    時間軸の上の文字のない四角 (処理中の印) につながる線も、同じ持ち主につなぐ。
    """
    shapes = [s for s in drawing.of("shape") if s.rect is not None]
    axes: List[Tuple[float, DrawingItem, DrawingItem]] = []
    for line in drawing.of("connector"):
        if line.start_point is None or line.end_point is None or line.start_arrow or line.end_arrow:
            continue
        (x0, y0), (x1, y1) = sorted((line.start_point, line.end_point), key=lambda point: point[1])
        if abs(x1 - x0) > _SNAP_EMU or y1 - y0 < 4 * _SNAP_EMU:
            continue
        owners = [s for s in shapes if s.text and s.id and s.rect and s.rect[0] < x0 < s.rect[2] and abs(s.rect[3] - y0) <= _SNAP_EMU]
        ends = [s for s in shapes if s.text and s.rect and s.rect[0] < x1 < s.rect[2] and abs(s.rect[1] - y1) <= _SNAP_EMU]
        if owners and not ends:
            axes.append((x0, owners[0], line))
    if len(axes) < 2:
        return
    axes.sort(key=lambda axis: axis[0])
    gap = min(b[0] - a[0] for a, b in zip(axes, axes[1:]))

    def owner_at(x: float) -> Optional[DrawingItem]:
        distance, number = min((abs(axis[0] - x), n) for n, axis in enumerate(axes))
        return axes[number][1] if distance <= gap / 4 else None

    bars = {
        s.id: owner for s in shapes if not s.text and s.rect and s.rect[2] - s.rect[0] < gap / 2
        for owner in [owner_at((s.rect[0] + s.rect[2]) / 2)] if owner is not None
    }
    lifelines = {id(line) for _, _, line in axes}
    messages = []
    for line in drawing.of("connector"):
        if id(line) in lifelines or not (line.start_arrow or line.end_arrow) or not line.start_point or not line.end_point:
            continue
        level = abs(line.start_point[1] - line.end_point[1]) <= max(_SNAP_EMU, abs(line.start_point[0] - line.end_point[0]) / 2)
        first = bars.get(line.start_id) or owner_at(line.start_point[0])
        last = bars.get(line.end_id) or owner_at(line.end_point[0])
        if first and last and (level or first is last):
            messages.append((line, first, last))
    if not messages:
        return
    for line, first, last in messages:
        line.start_id, line.end_id = first.id, last.id
    for _, owner, line in axes:
        owner.is_participant = True
        line.kind = "used"
    for shape in shapes:
        if shape.id in bars:
            shape.kind = "used"


def _connect_loose_ends(drawing: Drawing) -> None:
    """図形に接続されていない線の端を、すぐ近くにある図形へ結び付ける。"""
    shapes = [
        (s.rect, s.id) for s in drawing.of("shape")
        # 「1」「N」のような短い文字は、線の端の説明
        if s.rect is not None and s.id and not (s.is_text_box and len(s.text) <= _MAX_END_LABEL_LENGTH)
    ]
    for line in drawing.of("connector"):
        for id_name, other_name, point in (
            ("start_id", "end_id", line.start_point), ("end_id", "start_id", line.end_point),
        ):
            if getattr(line, id_name) or point is None:
                continue
            candidates = [
                # 枠と中の図形のように重なる場合は、小さい方を選ぶ
                ((rect[2] - rect[0]) * (rect[3] - rect[1]), n, shape_id)
                for n, (rect, shape_id) in enumerate(shapes)
                if shape_id != getattr(line, other_name) and _distance(point, rect) <= _SNAP_EMU
            ]
            if candidates:
                setattr(line, id_name, min(candidates)[2])


def _connect_block_arrows(drawing: Drawing) -> None:
    """2つの図形の間に置かれた矢印の図形を、両者を結ぶ線とみなす。"""
    shapes = [s for s in drawing.of("shape") if s.preset not in _BLOCK_ARROWS and s.rect is not None and s.id]
    for arrow in drawing.of("shape"):
        if arrow.start_point is None or arrow.end_point is None or arrow.rect is None:
            continue
        (sx, sy), (ex, ey) = arrow.start_point, arrow.end_point
        length = abs(ex - sx) + abs(ey - sy)
        axis = 0 if sy == ey else 1  # 0: 横向き / 1: 縦向き
        across = arrow.start_point[1 - axis]
        found = []
        for point, other in ((arrow.start_point, arrow.end_point), (arrow.end_point, arrow.start_point)):
            outward = 1 if point[axis] > other[axis] else -1
            candidates = []
            for n, shape in enumerate(shapes):
                rect = shape.rect
                if rect is None or not rect[1 - axis] <= across <= rect[3 - axis]:
                    continue
                edge = rect[axis] if outward > 0 else rect[axis + 2]
                gap = (edge - point[axis]) * outward
                # 矢印の端が図形に少し重なる場合と、矢印の長さまで離れた場合を含める
                if -length / 2 < gap <= max(length, _SNAP_EMU):
                    candidates.append((abs(gap), n))
            if candidates:
                found.append(shapes[min(candidates)[1]])
        if len(found) == 2 and found[0] is not found[1]:
            arrow.kind = "connector"
            arrow.start_id, arrow.end_id = found[0].id, found[1].id
            arrow.end_arrow = True
            arrow.start_arrow = arrow.preset in _TWO_WAY_ARROWS


def _line_points(line: DrawingItem) -> List[Tuple[float, float]]:
    """線が通る位置の近似。カギ線は、縦横どちらに折れる場合も候補に含める。"""
    if line.start_point is None or line.end_point is None:
        return []
    (x0, y0), (x1, y1) = line.start_point, line.end_point
    corners = [[(x0, y0), (x1, y1)]]
    if line.preset.startswith(("bent", "curved")):
        mx, my = (x0 + x1) / 2, (y0 + y1) / 2
        corners = [
            [(x0, y0), (mx, y0), (mx, y1), (x1, y1)], [(x0, y0), (x0, my), (x1, my), (x1, y1)],
            [(x0, y0), (x1, y0), (x1, y1)], [(x0, y0), (x0, y1), (x1, y1)],
        ]
    return [
        (a[0] + (b[0] - a[0]) * t / 8, a[1] + (b[1] - a[1]) * t / 8)
        for path in corners for a, b in zip(path, path[1:]) for t in range(9)
    ]


def attach_labels(drawing: Drawing) -> Dict[int, List[DrawingItem]]:
    """線のすぐ近くに置かれた短いテキストボックスを、その線のラベルとみなす。

    Returns:
        connector の並び順の番号 → ラベルになるテキストボックス
    """
    lines = [
        (n, _line_points(line)) for n, line in enumerate(drawing.of("connector"))
        if line.start_id and line.end_id and line.start_point is not None
    ]
    connected = {i for line in drawing.of("connector") for i in (line.start_id, line.end_id)}
    labels: Dict[int, List[DrawingItem]] = {}
    for box in drawing.of("shape"):
        if not box.is_text_box or box.id in connected or box.rect is None:
            continue
        if not box.text or len(box.text) > _MAX_LABEL_LENGTH:
            continue
        center = ((box.rect[0] + box.rect[2]) / 2, (box.rect[1] + box.rect[3]) / 2)
        near = [
            (min((center[0] - x) ** 2 + (center[1] - y) ** 2 for x, y in points), n)
            for n, points in lines if min(_distance(p, box.rect) for p in points) <= _LABEL_DISTANCE_EMU
        ]
        if near:
            labels.setdefault(min(near)[1], []).append(box)
    return labels


def connections(drawing: Drawing) -> List[Connection]:
    """両端の図形が分かる線を、文書内の順に返す。"""
    shapes = {s.id: s for s in drawing.of("shape") if s.id}
    labels = attach_labels(drawing)
    result = []
    for n, line in enumerate(drawing.of("connector")):
        source, target = shapes.get(line.start_id), shapes.get(line.end_id)
        if source is None or target is None:
            continue
        arrow = "-->" if line.end_arrow else "---"
        if line.start_arrow and line.end_arrow:
            arrow = "<-->"
        elif line.start_arrow:
            source, target, arrow = target, source, "-->"
        result.append(Connection(line, source, target, arrow, labels.get(n, [])))
    return result


def flowchart_shapes(drawing: Drawing) -> List[DrawingItem]:
    """フローチャートに出力する図形。フローチャートとみなせない図では空になる。

    線につながっていない吹き出しやテキストボックス、文字のない図形は含めない。
    """
    shapes = drawing.of("shape")
    links = connections(drawing)
    if not links:
        # 線が1本もなくても、フローチャート用の図形が主体なら位置関係から流れを推定する
        parts = [s for s in shapes if not s.is_note and s.text]
        flow = [s for s in parts if s.preset.startswith("flowChart")]
        return parts if not drawing.of("connector") and len(parts) > 1 and len(flow) * 2 >= len(parts) else []
    linked = {id(s) for link in links for s in (link.source, link.target)}
    labels = {id(box) for link in links for box in link.labels}
    if any(s.is_participant for s in shapes):
        return [s for s in shapes if id(s) in linked or s.is_participant]
    return [s for s in shapes if id(s) in linked or (s.text and not s.is_note and id(s) not in labels)]
