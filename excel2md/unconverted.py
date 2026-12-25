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


def describe_unconverted(drawing: Drawing, *, images_converted: bool, converted: Iterable[DrawingItem] = ()) -> List[str]:
    """出力に含まれない要素を、種類ごとに1文ずつ返す。

    Args:
        drawing: シートの描画オブジェクト
        images_converted: 画像を出力したか
        converted: 出力に含めた図形・線・グラフ・SmartArt
    """
    done = {id(item) for item in converted}

    def rest(kind: str) -> List[DrawingItem]:
        return [item for item in drawing.of(kind) if id(item) not in done]

    pictures = drawing.of("picture")
    if images_converted:
        pictures = [p for p in pictures if not p.rel_id or not p.cell]
    report = []
    for label, items in (
        ("文字のない図形", rest("shape")),
        ("つながる図形が分からない線", rest("connector")),
        ("画像", pictures),
        ("グラフ", rest("chart")),
        ("SmartArt", rest("diagram")),
        ("その他のオブジェクト", rest("other")),
    ):
        if items:
            report.append(_describe(label, items))
    return report


def format_report(report: List[str]) -> Optional[str]:
    """報告を Markdown の引用にする。報告がなければ None を返す。"""
    if not report:
        return None
    return "\n".join(["> **変換できなかった要素**", ">"] + [f"> - {line}" for line in report])
