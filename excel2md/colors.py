# -*- coding: utf-8 -*-
"""セルの色を RRGGBB と日本語の名前にする。

仕様書参照: §4.4 色の説明
"""

import colorsys
import re
from typing import Any, List

from openpyxl.styles.colors import COLOR_INDEX

# テーマの色の並び。XML では dk1, lt1, dk2, lt2 の順だが、番号は明るい色から付く
_THEME_ORDER = (1, 0, 3, 2, 4, 5, 6, 7, 8, 9, 10, 11)
_OFFICE_THEME = ("000000", "FFFFFF", "44546A", "E7E6E6", "4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47", "0563C1", "954F72")

_HUES = ((15, "赤"), (45, "オレンジ"), (70, "黄"), (165, "緑"), (200, "水色"), (255, "青"), (290, "紫"), (335, "ピンク"), (361, "赤"))


def theme_colors(workbook) -> List[str]:
    """ブックのテーマの色を、番号順に返す。"""
    data = getattr(workbook, "loaded_theme", None) or b""
    text = data.decode("utf-8", "replace") if isinstance(data, bytes) else str(data)
    scheme = re.search(r"<a:clrScheme.*?</a:clrScheme>", text, re.DOTALL)
    found = re.findall(r'<a:(?:sysClr[^>]*?lastClr|srgbClr\s+val)="([0-9A-Fa-f]{6})"', scheme.group()) if scheme else []
    base = found if len(found) >= 12 else _OFFICE_THEME
    return [base[i].upper() for i in _THEME_ORDER]


def color_rgb(color: Any, theme: List[str]) -> str:
    """openpyxl の Color を RRGGBB にする。自動の色や、分からない色は空文字列。"""
    kind = getattr(color, "type", None)
    if kind == "rgb":
        return str(color.rgb)[-6:].upper()
    if kind == "indexed":
        index = color.indexed
        return COLOR_INDEX[index][-6:].upper() if isinstance(index, int) and 0 <= index < 64 else ""
    if kind != "theme" or not 0 <= color.theme < len(theme):
        return ""
    rgb, tint = theme[color.theme], color.tint or 0.0
    hue, light, saturation = colorsys.rgb_to_hls(*(int(rgb[i:i + 2], 16) / 255 for i in (0, 2, 4)))
    light = light * (1 + tint) if tint < 0 else light + (1 - light) * tint
    return "".join(f"{round(max(0.0, min(1.0, part)) * 255):02X}" for part in colorsys.hls_to_rgb(hue, light, saturation))


def color_name(rgb: str, font: bool = False) -> str:
    """色の名前。白・黒や、文字の色として目立たない色は空文字列。"""
    if not re.fullmatch(r"[0-9A-F]{6}", rgb):
        return ""
    hue, saturation, value = colorsys.rgb_to_hsv(*(int(rgb[i:i + 2], 16) / 255 for i in (0, 2, 4)))
    if saturation < 0.08:
        return "灰色" if 0.35 <= value <= (0.8 if font else 0.96) else ""
    if font and (saturation < 0.5 or value < 0.4):
        return ""
    if value < 0.2:
        return ""
    name = next(name for limit, name in _HUES if hue * 360 < limit)
    return name if font or saturation >= 0.45 else f"薄い{name}"
