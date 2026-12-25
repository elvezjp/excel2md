# -*- coding: utf-8 -*-
"""図形の文字とつながりを、文章として出力する。

仕様書参照: §7.4 図形の文章・グラフ・SmartArt・コメント

吹き出しや説明のテキストボックスなど、フローチャートにならない図形が対象。
Mermaid を使わない場合は、すべての図形をここで出力する。
"""

from typing import Callable, Dict, List, Optional, Sequence, Tuple

from .cell_utils import md_escape
from .drawing_shapes import Attachment, Connection, Drawing, DrawingItem, connections
from .workbook_loader import a1_from_rc

_EMU_PER_PIXEL = 9525
_EMU_PER_POINT = 12700
_PIXELS_PER_CHARACTER = 7  # 標準のフォントの場合。列幅の値は余白を含む

# 図形の間がこの行数より離れていれば、別の図とみなす
_CLUSTER_GAP = 3

_ARROWS = {"-->": "→", "<-->": "↔", "---": "—"}


def _walk(offset: float, first: int, limit: int, size: Callable[[int], float]) -> int:
    """first 番の行・列の先頭から offset だけ離れた位置にある、行・列の番号。"""
    number = first
    while offset < 0 and number > 1:
        number -= 1
        offset += size(number)
    while offset >= size(number) and number < limit:
        offset -= size(number)
        number += 1
    return number


def _cell_at(ws, item: DrawingItem, point: Tuple[float, float]) -> Optional[Tuple[int, int]]:
    """シート上の位置にあるセル。図形の左上のセルを基準に、行の高さと列の幅から求める。"""
    if item.cell is None or item.rect is None or not hasattr(ws, "column_dimensions"):  # グラフシート
        return None
    default_width = ws.sheet_format.defaultColWidth or 64 / _PIXELS_PER_CHARACTER
    default_height = ws.sheet_format.defaultRowHeight or 15.0
    widths: Dict[int, float] = {}
    for dimension in ws.column_dimensions.values():
        width = 0.0 if dimension.hidden else dimension.width if dimension.customWidth else default_width
        for col in range(dimension.min or 0, min(dimension.max or 0, 16384) + 1):
            widths[col] = width

    def column_width(col: int) -> float:
        return widths.get(col, default_width) * _PIXELS_PER_CHARACTER * _EMU_PER_PIXEL

    def row_height(row: int) -> float:
        dimension = ws.row_dimensions[row] if row in ws.row_dimensions else None
        if dimension is not None and dimension.hidden:
            return 0.0
        height = dimension.height if dimension is not None else None
        return (height if height is not None else default_height) * _EMU_PER_POINT

    return (
        _walk(point[1] - item.rect[1], item.cell[0], min(item.cell[0] + 2000, 1048576), row_height),
        _walk(point[0] - item.rect[0], item.cell[1], min(item.cell[1] + 500, 16384), column_width),
    )


def _inside(point: Tuple[float, float], item: DrawingItem) -> bool:
    r = item.rect
    return r is not None and r[0] <= point[0] <= r[2] and r[1] <= point[1] <= r[3]


def _pointed(ws, drawing: Drawing, item: DrawingItem) -> str:
    """吹き出しが指しているもの。図形・画像の上ならその名前、それ以外はセルの位置。"""
    if item.tip is None or _inside(item.tip, item):
        return ""
    cell = _cell_at(ws, item, item.tip)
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


def _clusters(shapes: Sequence[DrawingItem], links: Sequence[Connection]) -> List[List[DrawingItem]]:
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
    for cluster in _clusters(shapes, links) if split else [shapes] if shapes else []:
        lines = []
        for item in sorted(cluster, key=lambda s: s.cell or (0, 0)):
            if item.text:
                pointed = _pointed(ws, drawing, item)
                position = a1_from_rc(*item.cell) if item.cell else ""
                head = position + (f"（{pointed} への吹き出し）" if pointed else "")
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
