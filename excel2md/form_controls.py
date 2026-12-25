# -*- coding: utf-8 -*-
"""シートに置かれたチェックボックスなどのフォームの部品を、セルの内容として扱う。

仕様書参照: §5.1.4 フォームの部品

申請書やチェックシートでは、回答そのものがフォームの部品で書かれる。部品は図形と同じくセルの
外にあるが、項目名のとなりの升目に置かれるため、重なっているセルの値に加える。
"""

import re
import xml.etree.ElementTree as ET
from dataclasses import dataclass
from typing import Dict, Iterable, List, Optional, Tuple

from .cell_utils import cell_display_value
from .drawing_index import WorkbookDrawingIndex
from .output import warn
from .workbook_loader import a1_from_rc, referenced_values

_V = "{urn:schemas-microsoft-com:vml}"
_X = "{urn:schemas-microsoft-com:office:excel}"

CHECKED, UNCHECKED = "☑", "☐"
SELECTED, UNSELECTED = "◉", "◯"
CONTROL_MARKS = (CHECKED, UNCHECKED, SELECTED, UNSELECTED)

_PIXELS_PER_POINT = 96 / 72
# 部品の左端がセルの右端からこの幅 (ピクセル) に収まるときは、次の列にあるとみなす
_COLUMN_MARGIN = 10


@dataclass
class _Control:
    row: int
    col: int
    offset: int  # セルの左端からの位置
    text: str
    link: str  # 状態を書き込むセル


def _parse_vml(data: bytes) -> Optional[ET.Element]:
    try:
        return ET.fromstring(data)
    except ET.ParseError:
        # Excel は、ラベルの改行を閉じていない <br> で書くことがある
        try:
            return ET.fromstring(re.sub(rb"<br\s*>", b"<br/>", data))
        except ET.ParseError:
            return None


def _label(shape) -> str:
    box = shape.find(_V + "textbox")
    return " ".join(" ".join(box.itertext()).split()) if box is not None else ""


def _control_text(workbook, sheet: str, shape, data, opts) -> str:
    kind = data.get("ObjectType", "")
    label = _label(shape)
    checked = (data.findtext(_X + "Checked") or "0").strip() != "0"
    if kind == "Checkbox":
        return f"{CHECKED if checked else UNCHECKED} {label}".strip()
    if kind == "Radio":
        return f"{SELECTED if checked else UNSELECTED} {label}".strip()
    if kind in ("Drop", "List"):
        choices = referenced_values(workbook, data.findtext(_X + "FmlaRange") or "", opts, sheet)
        try:
            number = int(data.findtext(_X + "Sel") or 0)
        except ValueError:
            return ""
        return choices[number - 1] if 0 < number <= len(choices) else ""
    return label if kind in ("Label", "GBox", "Button", "Edit") else ""


def _position(ws, anchor: str) -> Optional[Tuple[int, int, int]]:
    """部品のある (行, 列, 列の中の位置)。縦に2行へまたがるときは、重なりの大きい行を選ぶ。"""
    try:
        left, dx, top, dy, _, _, bottom, end = (int(float(part)) for part in anchor.split(","))
    except ValueError:
        return None

    def height(row: int) -> float:
        dimension = ws.row_dimensions[row + 1] if row + 1 in ws.row_dimensions else None
        points = dimension.height if dimension is not None else None
        return (points or ws.sheet_format.defaultRowHeight or 15.0) * _PIXELS_PER_POINT

    overlaps = [
        ((end if row == bottom else height(row)) - (dy if row == top else 0), -row) for row in range(top, bottom + 1)
    ]
    row = -max(overlaps)[1] if overlaps else top
    for dimension in ws.column_dimensions.values():
        if (dimension.min or 0) <= left + 1 <= (dimension.max or 0) and dimension.width:
            width = dimension.width * 7
            break
    else:
        width = (ws.sheet_format.defaultColWidth or 9) * 7
    if dx and width - dx < _COLUMN_MARGIN:
        left, dx = left + 1, 0
    return row + 1, left + 1, dx


def find_controls(workbook, sheet: str, index: WorkbookDrawingIndex, opts) -> Dict[Tuple[int, int], List[_Control]]:
    """シートのフォームの部品を、重なっているセルごとに左から順に返す。結合セルは左上のセルで表す。"""
    ws = workbook[sheet]
    if not hasattr(ws, "column_dimensions"):  # グラフシート、read_only
        return {}
    controls = []
    for member in index.vml_paths(sheet):
        root = _parse_vml(index.read(member))
        if root is None:
            warn(f"Failed to read form controls of sheet '{sheet}'")
            continue
        for shape in root.iter(_V + "shape"):
            data = shape.find(_X + "ClientData")
            if data is None or data.get("ObjectType") == "Note" or "visibility:hidden" in shape.get("style", "").replace(" ", ""):
                continue
            position = _position(ws, data.findtext(_X + "Anchor") or "")
            text = _control_text(workbook, sheet, shape, data, opts)
            if position and text:
                link_sheet, _, link = (data.findtext(_X + "FmlaLink") or "").replace("$", "").rpartition("!")
                if link_sheet.strip("'") not in ("", sheet):
                    link = ""  # 別のシートのセル
                controls.append(_Control(*position, text, link))
    if not controls:
        return {}
    ranges = [r.bounds for r in ws.merged_cells.ranges]
    found: Dict[Tuple[int, int], List[_Control]] = {}
    for control in sorted(controls, key=lambda c: (c.row, c.col, c.offset)):
        cell = next(
            ((top, left) for left, top, right, bottom in ranges if top <= control.row <= bottom and left <= control.col <= right),
            (control.row, control.col),
        )
        found.setdefault(cell, []).append(control)
    return found


def apply_controls(workbook, sheet_names: Iterable[str], index: WorkbookDrawingIndex, opts) -> None:
    """フォームの部品の状態とラベルを、重なっているセルの値の前に加える。"""
    for name in sheet_names:
        for (row, col), controls in find_controls(workbook, name, index, opts).items():
            cell = workbook[name].cell(row, col)
            texts = [control.text for control in controls]
            # 状態を書き込むセルの TRUE や番号は、部品の下に隠れている
            if a1_from_rc(row, col) not in {control.link for control in controls}:
                texts.append(cell_display_value(cell, opts))
            cell.value = " ".join(text for text in texts if text)
            cell.data_type, cell.number_format = "s", "General"
