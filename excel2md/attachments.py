# -*- coding: utf-8 -*-
"""セルの外にある内容 (グラフ・SmartArt・コメント) の出力。

仕様書参照: §7.4 グラフ・SmartArt・コメント
"""

import re
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from typing import Any, Dict, Iterable, List, Optional, Set, Tuple

from openpyxl.styles.numbers import is_date_format
from openpyxl.utils.cell import range_to_tuple
from openpyxl.utils.datetime import from_excel

from .cell_utils import cell_display_value, md_escape
from .drawing_index import WorkbookDrawingIndex
from .drawing_shapes import Attachment, DrawingItem
from .number_format import format_general, format_number, has_time
from .output import warn
from .table_detection import collect_hidden
from .table_formatting import make_markdown_table
from .workbook_loader import a1_from_rc, print_area_of

_C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
_CX = "{http://schemas.microsoft.com/office/drawing/2014/chartex}"
_A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
_DGM = "{http://schemas.openxmlformats.org/drawingml/2006/diagram}"

_CHART_TYPES = {
    "barChart": "縦棒", "bar3DChart": "縦棒", "lineChart": "折れ線", "line3DChart": "折れ線", "pieChart": "円",
    "pie3DChart": "円", "ofPieChart": "円", "doughnutChart": "ドーナツ", "areaChart": "面", "area3DChart": "面",
    "scatterChart": "散布図", "bubbleChart": "バブル", "radarChart": "レーダー", "stockChart": "株価",
    "surfaceChart": "等高線", "surface3DChart": "等高線",
}
_CHARTEX_TYPES = {
    "waterfall": "ウォーターフォール", "treemap": "ツリーマップ", "sunburst": "サンバースト", "funnel": "じょうご",
    "boxWhisker": "箱ひげ図", "clusteredColumn": "ヒストグラム", "paretoLine": "パレート図", "regionMap": "マップ",
}


# ----------------------------------------------------------------------
# グラフ
# ----------------------------------------------------------------------

@dataclass
class _Series:
    kind: str
    name: str
    categories: List[str]
    values: List[str]
    sizes: List[str] = field(default_factory=list)


def _rich_text(element) -> str:
    if element is None:
        return ""
    lines = ("".join(run.text or "" for run in paragraph.iter(_A + "t")) for paragraph in element.iter(_A + "p"))
    return " ".join(line for line in lines if line).strip()


def _format_point(text: str, number_format: str) -> str:
    try:
        number = float(text)
        if is_date_format(number_format):
            value = from_excel(number)
            return value.strftime("%Y-%m-%d %H:%M" if has_time(number_format) else "%Y-%m-%d")
        return format_number(number, number_format) or format_general(number)
    except (TypeError, ValueError, OverflowError, AttributeError):
        return text


class _ChartReader:
    def __init__(self, workbook, opts) -> None:
        self.workbook = workbook
        self.opts = opts

    def _referenced(self, formula: str) -> List[str]:
        """グラフに値の控えがないとき、参照先のセルから値を読む。"""
        try:
            sheet, (left, top, right, bottom) = range_to_tuple(formula)
            if (right - left + 1) * (bottom - top + 1) > 100000:
                return []
            sheet = sheet.replace("''", "'")
            rows = self.workbook[sheet].iter_rows(min_row=top, min_col=left, max_row=bottom, max_col=right)
            return [cell_display_value(cell, self.opts) for row in rows for cell in row]
        except (ValueError, KeyError, TypeError, AttributeError):
            return []

    def _points(self, element) -> List[str]:
        """c:cat / c:val などが持つ値。"""
        if element is None:
            return []
        levels = [
            self._level(level, "") for level in element.iter(_C + "lvl")
        ]
        if levels:  # 複数の階層を持つ項目名。内側の階層が先に並ぶ
            count = max(len(level) for level in levels)
            filled = []
            for depth, level in enumerate(levels):
                level = level + [""] * (count - len(level))
                if depth:
                    for i in range(1, count):
                        level[i] = level[i] or level[i - 1]
                filled.append(level)
            return [" / ".join(part for part in reversed(parts) if part) for parts in zip(*filled)]
        for cache in ("strCache", "numCache", "strLit", "numLit"):
            found = element.find(f".//{_C}{cache}")
            if found is not None and found.find(_C + "pt") is not None:
                return self._level(found, found.findtext(_C + "formatCode") or "General", cache.startswith("num"))
        formula = element.findtext(f".//{_C}f")
        return self._referenced(formula) if formula else []

    @staticmethod
    def _level(element, number_format: str, numeric: bool = False) -> List[str]:
        points = {int(pt.get("idx", 0)): pt.findtext(_C + "v") or "" for pt in element.findall(_C + "pt")}
        count = element.find(_C + "ptCount")
        length = max([int(count.get("val", 0)) if count is not None else 0] + [i + 1 for i in points])
        if length > 100000:
            raise ValueError("too many points")
        return [_format_point(points[i], number_format) if numeric and i in points else points.get(i, "") for i in range(length)]

    def _name(self, series) -> str:
        tx = series.find(_C + "tx")
        if tx is None:
            return ""
        return tx.findtext(_C + "v") or " ".join(part for part in self._points(tx) if part)

    def read(self, root) -> Tuple[str, List[str], List[_Series]]:
        """(タイトル, 軸の名前 [横軸, 縦軸], 系列)"""
        chart = root.find(_C + "chart")
        if chart is None:
            return "", ["", ""], []
        title = chart.find(_C + "title")
        name = _rich_text(title) or (" ".join(self._points(title)) if title is not None else "")
        plot = chart.find(_C + "plotArea")
        series = []
        axes = ["", ""]
        for element in plot if plot is not None else ():
            tag = element.tag[len(_C):] if element.tag.startswith(_C) else ""
            if tag in ("catAx", "dateAx", "valAx"):
                direction = element.find(_C + "axPos")
                horizontal = direction is not None and direction.get("val") in ("b", "t")
                axes[0 if horizontal else 1] = axes[0 if horizontal else 1] or _rich_text(element.find(_C + "title"))
            kind = _CHART_TYPES.get(tag)
            if not kind:
                continue
            bar = element.find(_C + "barDir")
            if bar is not None and bar.get("val") == "bar":
                kind = "横棒"
            for item in element.findall(_C + "ser"):
                x = item.find(_C + "cat")
                y = item.find(_C + "val")
                series.append(_Series(
                    kind, self._name(item),
                    self._points(x if x is not None else item.find(_C + "xVal")),
                    self._points(y if y is not None else item.find(_C + "yVal")),
                    self._points(item.find(_C + "bubbleSize")),
                ))
        return name, axes, series

    @staticmethod
    def read_extended(root) -> Tuple[str, List[str], List[_Series]]:
        """Excel 2016 以降で加わった種類のグラフ (chartex)。"""
        data = {}
        for element in root.iter(_CX + "data"):
            columns = {"cat": [], "val": []}  # type: Dict[str, List[List[str]]]
            for dimension in element:
                levels = []
                for level in dimension.findall(_CX + "lvl"):
                    number_format = level.get("formatCode") or "General"
                    numeric = dimension.tag == _CX + "numDim"
                    points = {int(pt.get("idx", 0)): pt.text or "" for pt in level.findall(_CX + "pt")}
                    length = max([i + 1 for i in points] or [0])
                    if length > 100000:
                        raise ValueError("too many points")
                    levels.append([
                        _format_point(points[i], number_format) if numeric and i in points else points.get(i, "")
                        for i in range(length)
                    ])
                columns["val" if dimension.tag == _CX + "numDim" else "cat"] += levels
            data[element.get("id")] = columns
        series = []
        for element in root.iter(_CX + "series"):
            reference = element.find(_CX + "dataId")
            columns = data.get(reference.get("val") if reference is not None else None, {"cat": [], "val": []})
            count = max([len(level) for level in columns["cat"]] or [0])
            categories = [
                " / ".join(level[i] for level in reversed(columns["cat"]) if i < len(level) and level[i])
                for i in range(count)
            ]
            series.append(_Series(
                _CHARTEX_TYPES.get(element.get("layoutId", ""), "その他"),
                element.findtext(f".//{_CX}txData/{_CX}v") or "",
                categories, columns["val"][0] if columns["val"] else [],
            ))
        title = root.find(f"{_CX}chart/{_CX}title")
        return _rich_text(title), ["", ""], series


def _chart(root, reader: _ChartReader) -> Optional[Attachment]:
    title, axes, series = (
        reader.read_extended(root) if root.tag == _CX + "chartSpace" else reader.read(root)
    )
    series = [item for item in series if any(item.values) or any(item.categories)]
    if not series:
        return None
    kinds = "・".join(dict.fromkeys(item.kind for item in series))
    parts = []
    notes = [f"{label}: {md_escape(text)}" for label, text in zip(("横軸", "縦軸"), axes) if text]
    if notes:
        parts.append("、".join(notes))

    # 項目名が同じ系列を1つの表にまとめる
    groups: Dict[Tuple[str, ...], List[_Series]] = {}
    for item in series:
        groups.setdefault(tuple(item.categories), []).append(item)
    number = 0
    for categories, members in groups.items():
        scatter = members[0].kind in ("散布図", "バブル")
        header = ["X" if scatter else "項目"]
        columns = [list(categories)]
        for item in members:
            number += 1
            header.append(item.name or ("Y" if scatter else f"系列{number}"))
            columns.append(item.values)
            if item.sizes:
                header.append("大きさ")
                columns.append(item.sizes)
        length = max(len(column) for column in columns)
        if not any(categories):
            columns[0] = [str(i + 1) for i in range(length)]
        rows = [[column[i] if i < len(column) else "" for column in columns] for i in range(length)]
        parts.append(make_markdown_table([[md_escape(cell) for cell in row] for row in [header, *rows]]))
    return Attachment(f"グラフ: {md_escape(title)}（{kinds}）" if title else f"グラフ（{kinds}）", "\n\n".join(parts))


# ----------------------------------------------------------------------
# SmartArt
# ----------------------------------------------------------------------

def _smart_art(root, name: str) -> Optional[Attachment]:
    """SmartArt の文字を、親子関係に沿った箇条書きにする。"""
    texts: Dict[str, str] = {}
    top = ""
    for point in root.iter(_DGM + "pt"):
        kind = point.get("type", "node")
        if kind == "doc":
            top = point.get("modelId", "")
        elif kind in ("node", "asst"):
            texts[point.get("modelId", "")] = _rich_text(point.find(_DGM + "t"))
    children: Dict[str, List[Tuple[int, str]]] = {}
    for link in root.iter(_DGM + "cxn"):
        if link.get("type", "parOf") == "parOf" and link.get("destId") in texts:
            children.setdefault(link.get("srcId", ""), []).append((int(link.get("srcOrd", 0)), link.get("destId", "")))

    lines: List[str] = []
    seen: Set[str] = set()
    stack = [(node, 0) for _, node in sorted(children.get(top, []), reverse=True)]
    # どこにもつながっていない項目も落とさない
    stack = [(node, 0) for node in reversed(texts) if node not in {n for _, n in sum(children.values(), [])}] + stack
    while stack:
        node, depth = stack.pop()
        if node in seen:
            continue
        seen.add(node)
        if texts[node]:
            lines.append("  " * depth + "- " + md_escape(texts[node]))
        stack += [(child, depth + bool(texts[node])) for _, child in sorted(children.get(node, []), reverse=True)]
    return Attachment(f"SmartArt: {md_escape(name)}" if name else "SmartArt", "\n".join(lines)) if lines else None


# ----------------------------------------------------------------------
# コメント
# ----------------------------------------------------------------------

# スレッド形式のコメントは、古い Excel 向けの説明文の後に本文が続く
_THREADED = re.compile(r"^\[[^\]]*\].*?\n(?:コメント|Comment):\s*\n", re.DOTALL)


def _comments(ws, areas: Iterable[Tuple[int, int, int, int]], exclude_hidden: bool) -> Optional[Attachment]:
    # 印刷領域が未設定なら、値のある範囲の外にあるコメントも出力する
    areas = list(areas) if print_area_of(ws) else [(1, 1, 1048576, 16384)]
    hidden_rows, hidden_cols = collect_hidden(ws) if exclude_hidden else (set(), set())
    lines = []
    cells = getattr(ws, "_cells", None) or {}
    for (row, col), cell in sorted(cells.items()):
        comment = getattr(cell, "comment", None)
        if not comment or not any(a[0] <= row <= a[2] and a[1] <= col <= a[3] for a in areas):
            continue
        if row in hidden_rows or col in hidden_cols:
            continue
        text = (comment.text or "").replace("\r\n", "\n")
        author = (comment.author or "").strip()
        threaded = _THREADED.match(text)
        if threaded:
            text, author = text[threaded.end():], ""  # 作成者は内部の ID になっている
        elif author and text.startswith(f"{author}:"):
            text = text[len(author) + 1:]  # Excel が本文の先頭に入れる名前
        text = "\n".join(line.strip() for line in text.strip().split("\n") if line.strip())
        if text:
            by = f"（{md_escape(author)}）" if author else ""
            lines.append(f"- {a1_from_rc(row, col)}{by}: {md_escape(text)}")
    return Attachment("コメント", "\n".join(lines)) if lines else None


# ----------------------------------------------------------------------

def _read_part(index: WorkbookDrawingIndex, sheet: str, rel_id: str) -> Optional[ET.Element]:
    member = index.rel_target(sheet, rel_id)
    return ET.fromstring(index.read(member)) if member and index.exists(member) else None


def convert_attachments(
    workbook, sheet: str, index: WorkbookDrawingIndex, opts: Dict[str, Any],
    areas: Iterable[Tuple[int, int, int, int]] = (),
) -> Tuple[List[Attachment], List[DrawingItem]]:
    """グラフ・SmartArt・コメントを Markdown にする。

    Returns:
        (Markdown のリスト, 変換できたグラフと SmartArt)
    """
    parts: List[Attachment] = []
    converted: List[DrawingItem] = []
    reader = _ChartReader(workbook, opts)
    for item in index.drawing(sheet).of("chart", "diagram"):
        try:
            root = _read_part(index, sheet, item.rel_id)
            attachment = None if root is None else (
                _chart(root, reader) if item.kind == "chart" else _smart_art(root, item.name)
            )
        except (ET.ParseError, ValueError, KeyError) as e:
            warn(f"Failed to read '{item.name}' in sheet '{sheet}': {e}")
            attachment = None
        if attachment:
            attachment.cell = item.cell
            parts.append(attachment)
            converted.append(item)
    comments = _comments(workbook[sheet], areas, opts["hidden_policy"] == "exclude")
    if comments:
        parts.append(comments)
    return parts, converted
