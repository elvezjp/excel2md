# -*- coding: utf-8 -*-
"""変換結果に含められなかった描画オブジェクトの報告 (Issue #53)。

仕様書参照: §7.3 未変換要素の報告
"""

from typing import List, Optional

from .drawing_shapes import Drawing, DrawingItem
from .workbook_loader import a1_from_rc

# 1種類あたりに名前を挙げる最大件数
_MAX_NAMES = 20


def _describe(label: str, items: List[DrawingItem]) -> str:
    names = []
    for item in items[:_MAX_NAMES]:
        text = " ".join((item.text or item.name).split())
        position = a1_from_rc(*item.cell) if item.cell else ""
        names.append(" ".join(part for part in (f"「{text}」" if text else "", position) if part))
    listed = "、".join(name for name in names if name)
    if len(items) > _MAX_NAMES:
        listed += " ほか"
    return f"{label} {len(items)}件" + (f"（{listed}）" if listed else "")


def describe_unconverted(drawing: Drawing, *, shapes_converted: bool, images_converted: bool) -> List[str]:
    """出力に含まれない要素を、種類ごとに1文ずつ返す。

    Args:
        drawing: シートの描画オブジェクト
        shapes_converted: 図形を Mermaid に変換したか
        images_converted: 画像を出力したか (利用者が無効にした場合も True を渡す)
    """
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
        ("グラフ", drawing.of("chart")),
        ("SmartArt", drawing.of("diagram")),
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
