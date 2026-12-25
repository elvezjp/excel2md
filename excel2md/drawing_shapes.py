# -*- coding: utf-8 -*-
"""DrawingML (xl/drawings/drawingN.xml) の解析。

仕様書参照: §7.1.1 shapes検出モード、§8 画像抽出規約

図形・コネクタ・画像・グラフなどを、グループの内側まで含めて1回の走査で列挙する。
画像抽出、Mermaid 生成、未変換要素の報告は、いずれもこの結果を使う。
"""

import re
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from typing import Iterator, List, Optional, Tuple

_XDR = "{http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing}"
_A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
_R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
_MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"

_ANCHORS = {_XDR + name for name in ("twoCellAnchor", "oneCellAnchor", "absoluteAnchor")}
_KINDS = {
    _XDR + "sp": "shape", _XDR + "cxnSp": "connector", _XDR + "pic": "picture",
    _XDR + "graphicFrame": "other", _XDR + "contentPart": "other",
}
_LINE_PRESETS = {"line", "straightConnector1"}

# 塗りつぶした矢印の図形と、その向き (0: 右 / 1: 下 / 2: 左 / 3: 上)
BLOCK_ARROWS = {
    "rightArrow": 0, "notchedRightArrow": 0, "stripedRightArrow": 0, "leftRightArrow": 0,
    "downArrow": 1, "leftArrow": 2, "upArrow": 3, "upDownArrow": 1,
}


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


def _group_frame(element, frame: _Frame) -> Tuple[_Frame, Optional[Rect]]:
    """グループの内側で使う座標の変換と、グループの位置。"""
    xfrm = element.find(f"{_XDR}grpSpPr/{_A}xfrm")
    rect = _rect_of(xfrm, "off", "ext") if xfrm is not None else None
    if rect is None:
        return frame, None
    rect = frame.map(rect)
    child = _rect_of(xfrm, "chOff", "chExt")
    if child is None:
        return frame, rect
    scale = (
        (rect[2] - rect[0]) / (child[2] - child[0]) if child[2] != child[0] else 1.0,
        (rect[3] - rect[1]) / (child[3] - child[1]) if child[3] != child[1] else 1.0,
    )
    return _Frame(rect[:2], scale, child[:2]), rect


def _collect(element, bbox, frame: _Frame, group_rect: Optional[Rect], out: List[DrawingItem]) -> None:
    if element.tag == _XDR + "grpSp":
        frame, rect = _group_frame(element, frame)
        if rect is not None:
            bbox = _sub_bbox(bbox, group_rect, rect)
        for child in _content(element):
            _collect(child, bbox, frame, rect, out)
        return
    kind = _KINDS.get(element.tag)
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
    if rect is not None and element.tag != _XDR + "graphicFrame":  # graphicFrame の xfrm は常に 0
        item.rect = frame.map(rect)
    item.bbox = _sub_bbox(bbox, group_rect, item.rect) if group_rect is not None else bbox
    if item.bbox is not None:
        item.cell = (item.bbox[0] + 1, item.bbox[1] + 1)

    if kind == "picture":
        blip = element.find(f".//{_A}blip")
        item.rel_id = blip.get(_R + "embed", "") if blip is not None else ""
    elif element.tag == _XDR + "graphicFrame":
        _read_graphic_frame(element, item)
    elif kind in ("shape", "connector"):
        _read_shape(element, xfrm, item)
    out.append(item)


def _read_shape(element, xfrm, item: DrawingItem) -> None:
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
        if item.preset in BLOCK_ARROWS:
            _read_block_arrow(xfrm, item)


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
    direction = BLOCK_ARROWS[item.preset]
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
