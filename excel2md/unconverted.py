# -*- coding: utf-8 -*-
"""変換結果に含められなかった描画オブジェクトの報告 (Issue #53)。

仕様書参照: §7.3 未変換要素の報告
"""

from typing import Iterable, List, Optional

from .drawing_shapes import Drawing, DrawingItem
from .workbook_loader import a1_from_rc

# 1種類あたりに名前だけを挙げる最大件数
_MAX_NAMES = 20


def _describe(label: str, items: List[DrawingItem]) -> str:
    names = []
    # 文字を含むものはすべて挙げ、内容が失われないようにする
    listed_items = [item for i, item in enumerate(items) if i < _MAX_NAMES or item.text]
    for item in listed_items:
        text = " ".join((item.text or item.name).split())
        position = a1_from_rc(*item.cell) if item.cell else ""
        names.append(" ".join(part for part in (f"「{text}」" if text else "", position) if part))
    listed = "、".join(name for name in names if name)
    if len(items) > len(listed_items):
        listed += " ほか"
    return f"{label} {len(items)}件" + (f"（{listed}）" if listed else "")


def describe_unconverted(
    drawing: Drawing, *, shapes_converted: bool, images_converted: bool, converted: Iterable[DrawingItem] = ()
) -> List[str]:
    """出力に含まれない要素を、種類ごとに1文ずつ返す。

    Args:
        drawing: シートの描画オブジェクト
        shapes_converted: 図形を Mermaid に変換したか
        images_converted: 画像を出力したか
        converted: 個別に変換できた要素 (グラフと SmartArt)
    """
    done = {id(item) for item in converted}
    report = []
    connectors = drawing.of("connector")
    if shapes_converted:
        loose = [c for c in connectors if not (c.start_id and c.end_id)]
        if loose:
            report.append(_describe("つながる図形が分からない線", loose))
    else:
        shapes = drawing.of("shape")
        if shapes:
            report.append(_describe("図形", shapes))
        if connectors:
            report.append(f"線 {len(connectors)}件")
    pictures = drawing.of("picture")
    if images_converted:
        pictures = [p for p in pictures if not p.rel_id or not p.cell]
    for label, items in (
        ("画像", pictures),
        ("グラフ", [item for item in drawing.of("chart") if id(item) not in done]),
        ("SmartArt", [item for item in drawing.of("diagram") if id(item) not in done]),
        ("その他のオブジェクト", drawing.of("other")),
    ):
        if items:
            report.append(_describe(label, items))
    return report


def format_report(report: List[str]) -> Optional[str]:
    """報告を Markdown の引用にする。報告がなければ None を返す。"""
    if not report:
        return None
    return "\n".join(["> **変換できなかった要素**", ">"] + [f"> - {line}" for line in report])
