# -*- coding: utf-8 -*-
"""図形のまとまり。離れた図への分割と、枠やレーン (担当の欄) への所属。

仕様書参照: §7.1.1 shapes検出モード
"""

import re
from typing import Dict, List, NamedTuple, Optional, Sequence, Tuple

from .drawing_links import Connection
from .drawing_shapes import DrawingItem

# 図形の間がこの行数より離れていれば、別の図とみなす
_CLUSTER_GAP = 3
# レーンの見出しを探す、図の上の行数
_LANE_DISTANCE = 4
_LANE_NAME = re.compile(r"(?=.*[^\W\d_])(?!.*[：:。、]$).{1,20}")


class Groups(NamedTuple):
    parents: Dict[int, DrawingItem]  # 図形の id() → それを囲む枠
    lanes: Dict[int, str]  # 図形の id() → レーンの名前


def cluster_shapes(shapes: Sequence[DrawingItem], links: Sequence[Connection]) -> List[List[DrawingItem]]:
    """図形を、縦に離れた集まりごとに分ける。線でつながった図形は同じ集まりにする。"""
    spans = []
    linked: Dict[int, List[DrawingItem]] = {}
    for link in links:
        linked.setdefault(id(link.source), []).append(link.target)
    for item in shapes:
        rows = [box for other in [item, *linked.get(id(item), [])] for box in [other.bbox] if box]
        spans.append((min((b[0] for b in rows), default=0), max((b[2] for b in rows), default=0), item))
    clusters: List[List[DrawingItem]] = []
    end = 0
    for top, bottom, item in sorted(spans, key=lambda span: span[:2]):
        if not clusters or top > end + _CLUSTER_GAP:
            clusters.append([])
        clusters[-1].append(item)
        end = max(end, bottom)
    return clusters


def cluster_flowcharts(shapes: Sequence[DrawingItem], links: Sequence[Connection]) -> List[List[DrawingItem]]:
    """フローチャートの図形を図ごとに分ける。線のない集まりは、隣の図に含める。"""
    linked = {id(item) for link in links for item in (link.source, link.target)}
    charts: List[List[DrawingItem]] = []
    pending: List[DrawingItem] = []
    for cluster in cluster_shapes(shapes, links):
        if any(id(item) in linked for item in cluster):
            charts.append(pending + cluster)
            pending = []
        elif charts:
            charts[-1] += cluster
        else:
            pending += cluster
    order = {id(item): n for n, item in enumerate(shapes)}
    return [sorted(chart, key=lambda item: order[id(item)]) for chart in charts] or [list(shapes)]


def _parents(shapes: Sequence[DrawingItem], links: Sequence[Connection]) -> Dict[int, DrawingItem]:
    """文字のある図形が別の図形を囲んでいれば、枠とみなす。"""
    boxes = []
    for item in shapes:
        if item.rect is not None:
            boxes.append(((item.rect[2] - item.rect[0]) * (item.rect[3] - item.rect[1]), item, item.rect))
    boxes.sort(key=lambda box: box[0])
    parents: Dict[int, DrawingItem] = {}
    for n, (area, item, rect) in enumerate(boxes):
        for size, outer, frame in boxes[n + 1:]:  # 小さい順なので、最初に見つかるのがすぐ外側の枠
            if (
                size > area and outer.text and not outer.is_note
                and frame[0] <= rect[0] and frame[1] <= rect[1] and rect[2] <= frame[2] and rect[3] <= frame[3]
            ):
                parents[id(item)] = outer
                break

    linked = {id(item) for link in links for item in (link.source, link.target)}
    dropped = set()
    for frame_id in {id(outer) for outer in parents.values()}:
        inside = [item for item in shapes if parents.get(id(item)) is not None and id(parents[id(item)]) == frame_id]
        # 番号などを1つ重ねただけの図形は枠とみなさない
        if len(inside) < 2 and not any(id(item) in linked or id(item) in {id(p) for p in parents.values()} for item in inside):
            dropped.add(frame_id)
    for link in links:  # 枠とその中を結ぶ線は、Mermaid では表せない
        for inner, frame_item in ((link.source, link.target), (link.target, link.source)):
            around = parents.get(id(inner))
            while around is not None:
                if around is frame_item:
                    dropped.add(id(around))
                around = parents.get(id(around))
    result = {}
    for key, outer in parents.items():
        frame_or_none: Optional[DrawingItem] = outer
        while frame_or_none is not None and id(frame_or_none) in dropped:
            frame_or_none = parents.get(id(frame_or_none))
        if frame_or_none is not None:
            result[key] = frame_or_none
    return result


def _lanes(ws, shapes: Sequence[DrawingItem]) -> Dict[int, str]:
    """図の上 (または左) に並んだセルを見出しとする、レーンへの所属。"""
    boxes = [(item, item.bbox) for item in shapes if item.bbox]
    cells = getattr(ws, "_cells", None)
    if len(boxes) < 2 or not cells or any(item.in_cells for item in shapes):
        return {}
    top = min(box[0] for _, box in boxes) + 1
    left = min(box[1] for _, box in boxes) + 1
    bottom = max(box[2] for _, box in boxes) + 1
    ends = {(r.min_row, r.min_col): (r.max_row, r.max_col) for r in ws.merged_cells.ranges}
    above: Dict[int, List[Tuple[int, str]]] = {}
    beside: Dict[int, List[Tuple[int, str]]] = {}
    for (row, col), cell in sorted(cells.items()):
        if cell.value is None:
            continue
        name = cell.value.strip() if isinstance(cell.value, str) else ""
        if top - _LANE_DISTANCE - 1 <= row < top or (row == top and ends.get((row, col), (row, col))[0] == row):
            above.setdefault(row, []).append((col, name))
        # 左に並ぶ見出しは、縦に結合したセルだけを対象にする
        if col < left and top - 1 <= row <= bottom and ends.get((row, col), (row, col))[0] > row:
            beside.setdefault(col, []).append((row, name))

    for heads, axis in (
        (above.get(max(above)) if above and len(above.get(max(above) - 1, [])) < 2 else None, 1),
        (beside.get(max(beside)) if beside else None, 0),
    ):
        if not heads or len(heads) < 2 or not all(_LANE_NAME.fullmatch(name) for _, name in heads):
            continue
        starts = [start for start, _ in heads]
        lanes: Dict[int, str] = {}
        for item, box in boxes:
            first, last = box[axis] + 1, max(box[axis] + 1, box[axis + 2])  # 右下は次のセルの先頭にかかることがある
            index = sum(start <= first for start in starts) - 1
            if index < 0 or (index + 1 < len(starts) and last >= starts[index + 1]):
                break
            lanes[id(item)] = heads[index][1]
        else:
            if len(set(lanes.values())) > 1:
                return lanes
    return {}


def find_groups(ws, shapes: Sequence[DrawingItem], links: Sequence[Connection]) -> Groups:
    """図形の所属。レーンは、枠に入っていない図形にだけ付ける。"""
    parents = _parents(shapes, links)
    lanes = _lanes(ws, [item for item in shapes if id(item) not in parents])
    return Groups(parents, lanes)
