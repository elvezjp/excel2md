# -*- coding: utf-8 -*-
"""DrawingML (xl/drawings/drawingN.xml) の解析。

仕様書参照: §7.1.1 shapes検出モード、§8 画像抽出規約

図形・コネクタ・画像・グラフなどを、グループの内側まで含めて1回の走査で列挙する。
画像抽出、Mermaid 生成、未変換要素の報告は、いずれもこの結果を使う。
"""

import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from typing import Dict, Iterator, List, Optional, Tuple

_XDR = "{http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing}"
_A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
_R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
_MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"

_ANCHORS = {_XDR + name for name in ("twoCellAnchor", "oneCellAnchor", "absoluteAnchor")}
_LINE_PRESETS = {"line", "straightConnector1"}

# コネクタの端が図形に接続されていないとき、図形の縁からこの距離までなら接続とみなす
_SNAP_EMU = 150000  # 約4mm

# 線のラベルとみなすテキストの最大文字数
_MAX_LABEL_LENGTH = 20

Rect = Tuple[float, float, float, float]  # x0, y0, x1, y1


@dataclass
class DrawingItem:
    """描画オブジェクト1件。

    kind: shape (図形) / connector (線) / picture (画像) / chart / diagram (SmartArt) / other
    """

    kind: str
    id: str = ""
    name: str = ""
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


@dataclass
class Drawing:
    items: List[DrawingItem] = field(default_factory=list)

    def of(self, *kinds: str) -> List[DrawingItem]:
        return [item for item in self.items if item.kind in kinds]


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
    _connect_loose_ends(drawing)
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
    # 回転した線の端点は単純には求まらないため、接続情報がなければ未接続のまま扱う
    if item.rect is not None and xfrm.get("rot", "0") == "0":
        x0, y0, x1, y1 = item.rect
        if xfrm.get("flipH") in ("1", "true"):
            x0, x1 = x1, x0
        if xfrm.get("flipV") in ("1", "true"):
            y0, y1 = y1, y0
        item.start_point, item.end_point = (x0, y0), (x1, y1)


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


def _connect_loose_ends(drawing: Drawing) -> None:
    """図形に接続されていない線の端を、すぐ近くにある図形へ結び付ける。"""
    shapes = [(s.rect, s.id) for s in drawing.of("shape") if s.rect is not None and s.id]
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
            for n, points in lines if min(_distance(p, box.rect) for p in points) <= _SNAP_EMU
        ]
        if near:
            labels.setdefault(min(near)[1], []).append(box)
    return labels
