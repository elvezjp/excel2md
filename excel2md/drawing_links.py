# -*- coding: utf-8 -*-
"""図形を結ぶ線の解釈。線の端がどの図形につながるかと、線のラベルを決める。

仕様書参照: §7.1.1 shapes検出モード
"""

from dataclasses import dataclass, field
from typing import Dict, List, Optional, Tuple

from .drawing_shapes import BLOCK_ARROWS, Drawing, DrawingItem, Rect

_TWO_WAY_ARROWS = {"leftRightArrow", "upDownArrow"}

# コネクタの端が図形に接続されていないとき、図形の縁からこの距離までなら接続とみなす
_SNAP_EMU = 150000  # 約4mm

# 線のラベルとみなすテキストの最大文字数
_MAX_LABEL_LENGTH = 20

# 線の端の説明 (多重度など) とみなすテキストボックスの最大文字数
_MAX_END_LABEL_LENGTH = 3

# 線のラベルとみなすテキストボックスの、線からの距離の上限
_LABEL_DISTANCE_EMU = 300000  # 約8mm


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


def resolve_links(drawing: Drawing) -> Drawing:
    """図形に接続されていない線を、位置関係から図形へ結び付ける。"""
    _connect_lifelines(drawing)
    _connect_loose_ends(drawing)
    _connect_block_arrows(drawing)
    return drawing


def _distance(point: Tuple[float, float], rect: Rect) -> float:
    dx = max(rect[0] - point[0], 0.0, point[0] - rect[2])
    dy = max(rect[1] - point[1], 0.0, point[1] - rect[3])
    return (dx * dx + dy * dy) ** 0.5


def distance_to_line(box: DrawingItem, line: DrawingItem) -> float:
    return min((_distance(point, box.rect) for point in _line_points(line)), default=float("inf")) if box.rect else float("inf")


@dataclass
class _Lifelines:
    """シーケンス図の時間軸。左から順に並べる。"""

    axes: List[Tuple[float, DrawingItem, DrawingItem]]  # 横の位置、持ち主の図形、線

    @property
    def gap(self) -> float:
        return min(b[0] - a[0] for a, b in zip(self.axes, self.axes[1:]))

    def owner_at(self, x: float) -> Optional[DrawingItem]:
        distance, number = min((abs(axis[0] - x), n) for n, axis in enumerate(self.axes))
        return self.axes[number][1] if distance <= self.gap / 4 else None


def _find_lifelines(drawing: Drawing, shapes: List[DrawingItem]) -> Optional[_Lifelines]:
    """文字のある図形の下から垂直に伸び、別の図形で終わらない、矢じりのない線を探す。"""
    axes = []
    for line in drawing.of("connector"):
        if line.start_point is None or line.end_point is None or line.start_arrow or line.end_arrow:
            continue
        (x0, y0), (x1, y1) = sorted((line.start_point, line.end_point), key=lambda point: point[1])
        if abs(x1 - x0) > _SNAP_EMU or y1 - y0 < 4 * _SNAP_EMU:
            continue
        named = [(s, s.rect) for s in shapes if s.text and s.rect]
        owners = [s for s, r in named if s.id and r[0] < x0 < r[2] and abs(r[3] - y0) <= _SNAP_EMU]
        ends_at_shape = any(r[0] < x1 < r[2] and abs(r[1] - y1) <= _SNAP_EMU for _, r in named)
        if owners and not ends_at_shape:
            axes.append((x0, owners[0], line))
    return _Lifelines(sorted(axes, key=lambda axis: axis[0])) if len(axes) > 1 else None


def _connect_lifelines(drawing: Drawing) -> None:
    """シーケンス図の、時間軸を結ぶ矢印を、その持ち主の図形を結ぶ線とみなす。

    時間軸の上の文字のない四角 (処理中の印) につながる線も、同じ持ち主につなぐ。
    """
    shapes = [s for s in drawing.of("shape") if s.rect is not None]
    lifelines = _find_lifelines(drawing, shapes)
    if lifelines is None:
        return
    bars = {
        s.id: owner for s in shapes if not s.text and s.rect and s.rect[2] - s.rect[0] < lifelines.gap / 2
        for owner in [lifelines.owner_at((s.rect[0] + s.rect[2]) / 2)] if owner is not None
    }
    messages = []
    for line in drawing.of("connector"):
        if not (line.start_arrow or line.end_arrow) or not line.start_point or not line.end_point:
            continue
        (x0, y0), (x1, y1) = line.start_point, line.end_point
        level = abs(y0 - y1) <= max(_SNAP_EMU, abs(x0 - x1) / 2)
        first = bars.get(line.start_id) or lifelines.owner_at(x0)
        last = bars.get(line.end_id) or lifelines.owner_at(x1)
        if first and last and (level or first is last):
            messages.append((line, first, last))
    if not messages:
        return
    for line, first, last in messages:
        line.start_id, line.end_id = first.id, last.id
    for _, owner, line in lifelines.axes:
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
    shapes = [s for s in drawing.of("shape") if s.preset not in BLOCK_ARROWS and s.rect is not None and s.id]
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
