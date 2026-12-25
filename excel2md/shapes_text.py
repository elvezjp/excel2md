# -*- coding: utf-8 -*-
"""図形の文字とつながりを、文章として出力する。

仕様書参照: §7.4 図形の文章・グラフ・SmartArt・コメント

吹き出しや説明のテキストボックスなど、フローチャートにならない図形が対象。
Mermaid を使わない場合は、すべての図形をここで出力する。
"""

from typing import List, Sequence, Tuple

from .cell_links import cell_at
from .cell_utils import md_escape
from .drawing_links import connections
from .drawing_shapes import Attachment, Drawing, DrawingItem
from .shape_groups import cluster_shapes, find_groups
from .workbook_loader import a1_from_rc

_ARROWS = {"-->": "→", "<-->": "↔", "---": "—"}


def _inside(point: Tuple[float, float], item: DrawingItem) -> bool:
    r = item.rect
    return r is not None and r[0] <= point[0] <= r[2] and r[1] <= point[1] <= r[3]


def _pointed(ws, drawing: Drawing, item: DrawingItem) -> str:
    """吹き出しが指しているもの。図形・画像の上ならその名前、それ以外はセルの位置。"""
    if item.tip is None or _inside(item.tip, item):
        return ""
    cell = cell_at(ws, item, item.tip)
    parts = [a1_from_rc(*cell)] if cell else []
    targets = [
        other for other in drawing.of("shape", "picture")
        if other is not item and _inside(item.tip, other) and (other.text or other.kind == "picture")
    ]
    if targets:
        parts.append(f"「{_one_line(targets[-1])}」")  # 重なりの一番手前
    return " ".join(parts)


def _one_line(item: DrawingItem) -> str:
    return md_escape(" ".join((item.text or item.name or "図形").split()))


def shapes_to_text(
    ws, drawing: Drawing, in_flowchart: Sequence[DrawingItem] = (), split: bool = False,
) -> Tuple[List[Attachment], List[DrawingItem]]:
    """図形の文字と、線でのつながりを Markdown にする。

    Args:
        ws: 図形のあるシート
        drawing: シートの描画オブジェクト
        in_flowchart: Mermaid に出力済みの図形・線・線のラベル
        split: 縦に離れた図形を別々に出力するか

    Returns:
        (Markdown のリスト, 出力した図形と線)
    """
    done = {id(item) for item in in_flowchart}
    links = [] if done else connections(drawing)
    labels = [box for link in links for box in link.labels]
    converted = labels + [item for link in links for item in (link.line, link.source, link.target)]
    done.update(id(box) for box in labels)
    linked = {id(item) for link in links for item in (link.source, link.target)}
    shapes = [item for item in drawing.of("shape") if id(item) not in done and (item.text or id(item) in linked)]
    result = []
    for cluster in cluster_shapes(shapes, links) if split else [shapes] if shapes else []:
        lines = []
        parents, lanes = find_groups(ws, cluster, links)
        for item in sorted(cluster, key=lambda s: s.cell or (0, 0)):
            if item.in_cells:
                converted.append(item)  # セルの内容として出力される
            elif item.text:
                pointed = _pointed(ws, drawing, item)
                position = a1_from_rc(*item.cell) if item.cell else ""
                frame = _one_line(parents[id(item)]) if id(item) in parents else md_escape(lanes.get(id(item), ""))
                notes = [f"{pointed} への吹き出し"] * bool(pointed) + [f"「{frame}」の中"] * bool(frame)
                head = position + (f"（{'、'.join(notes)}）" if notes else "")
                lines.append(f"- {head}: {md_escape(item.text)}" if head else f"- {md_escape(item.text)}")
                converted.append(item)
        members = {id(item) for item in cluster}
        inside = [link for link in links if id(link.source) in members]
        if inside:
            lines += ["", "つながり:", ""] if lines else []
        for link in inside:
            label = f"（{md_escape(' '.join(link.label.split()))}）" if link.label else ""
            lines.append(f"- {_one_line(link.source)} {_ARROWS[link.arrow]} {_one_line(link.target)}{label}")
        cell = min((item.cell for item in cluster if item.cell), default=None)
        result.append(Attachment("図形", "\n".join(lines), cell))
    return result, converted
