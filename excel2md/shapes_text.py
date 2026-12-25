# -*- coding: utf-8 -*-
"""図形の文字とつながりを、文章として出力する。

仕様書参照: §7.4 図形の文章・グラフ・SmartArt・コメント

吹き出しや説明のテキストボックスなど、フローチャートにならない図形が対象。
Mermaid を使わない場合は、すべての図形をここで出力する。
"""

from typing import Callable, Dict, List, Optional, Sequence, Tuple

from .cell_utils import md_escape
from .drawing_shapes import Drawing, DrawingItem, connections
from .workbook_loader import a1_from_rc

_EMU_PER_PIXEL = 9525
_EMU_PER_POINT = 12700
_PIXELS_PER_CHARACTER = 7  # 標準のフォントの場合。列幅の値は余白を含む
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


def shapes_to_text(ws, drawing: Drawing, in_flowchart: Sequence[DrawingItem] = ()) -> Tuple[Optional[str], List[DrawingItem]]:
    """図形の文字と、線でのつながりを Markdown にする。

    Args:
        ws: 図形のあるシート
        drawing: シートの描画オブジェクト
        in_flowchart: Mermaid に出力済みの図形・線・線のラベル

    Returns:
        (Markdown。出力するものがなければ None, 出力した図形と線)
    """
    done = {id(item) for item in in_flowchart}
    links = [] if done else connections(drawing)
    used = {id(box) for link in links for box in link.labels}
    converted: List[DrawingItem] = []
    lines = []
    shapes = [item for item in drawing.of("shape") if id(item) not in done]
    for item in sorted(shapes, key=lambda s: s.cell or (0, 0)):
        if id(item) in used:
            converted.append(item)
        elif item.text:
            pointed = _pointed(ws, drawing, item)
            position = a1_from_rc(*item.cell) if item.cell else ""
            head = position + (f"（{pointed} への吹き出し）" if pointed else "")
            lines.append(f"- {head}: {md_escape(item.text)}" if head else f"- {md_escape(item.text)}")
            converted.append(item)
    if links:
        lines += ["", "つながり:", ""] if lines else []
        for link in links:
            label = f"（{md_escape(' '.join(link.label.split()))}）" if link.label else ""
            lines.append(f"- {_one_line(link.source)} {_ARROWS[link.arrow]} {_one_line(link.target)}{label}")
            converted += [link.line, link.source, link.target]
    return ("\n".join(["### 図形", "", *lines]) if lines else None), converted
