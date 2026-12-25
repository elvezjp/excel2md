# -*- coding: utf-8 -*-
"""Excelファイルに保存されている値の読み取り (変換結果の検証用)。

仕様書参照: spec_appendix.md §C.7

変換と同じ読み取り方では、読み落としに気づけない。そのため openpyxl の読み込み結果は使わず、
ブックの中のXMLから値を直接読む。
"""

import io
import re
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass, field
from typing import Dict, Iterator, List, Optional, Set, Tuple

from defusedxml.ElementTree import fromstring, iterparse
from openpyxl.formula.translate import Translator
from openpyxl.styles.numbers import BUILTIN_FORMATS, is_date_format
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import MAC_EPOCH, WINDOWS_EPOCH
from openpyxl.xml.constants import MAX_COLUMN

from .cell_utils import data_table_formula
from .drawing_index import resolve_target
from .drawing_shapes import iter_shapes
from .number_format import JAPANESE_BUILTIN_FORMATS, serial_to_date

Cell = Tuple[int, int]
_RAISED = {"superscript": "上付き", "subscript": "下付き"}
# ヘッダーとフッターの指定。&L、&C、&R は左、中央、右の始まり
_HEADER_PART = re.compile(r"&[LCR]", re.I)
_HEADER_CODE = re.compile(r'&"[^"]*"|&K(?:[0-9A-F]{6}|\d\d[+-]\d{3})|&P(?:[+-]\d+)?|&\d+|&[A-Z]', re.I)
_HEADER_FIELDS = {"&P": "（ページ番号）", "&N": "（ページ数）", "&D": "（日付）", "&T": "（時刻）", "&F": "（ファイル名）",
                  "&A": "（シート名）", "&Z": "（フォルダー）", "&G": "（画像）"}
_HEADER_ONLY_FIELDS = re.compile("|".join([*_HEADER_FIELDS.values(), "page", "of", "ページ", "頁"]), re.I)
_R_ID = re.compile(r"\{[^}]*\}id$")


@dataclass
class OriginalValue:
    """セルに保存されている値。kind は string / number / boolean / error / date / missing。

    missing は、数式はあるが計算結果が保存されていないことを示す。
    """
    kind: str
    text: str
    number_format: str = "General"
    is_iso: bool = False  # 日時が通し番号ではなく ISO 8601 の文字で保存されているか
    formula: Optional[str] = None
    pieces: List[Tuple[str, bool]] = field(default_factory=list)  # 書式の変わり目で分けた文字と、取り消し線の有無
    raised: List[Tuple[str, str]] = field(default_factory=list)  # 上付きか下付きの文字と、その種類


@dataclass
class OriginalSheet:
    name: str
    values: Dict[Cell, OriginalValue] = field(default_factory=dict)
    merged: Dict[Cell, Cell] = field(default_factory=dict)  # 結合範囲のセル → 左上のセル
    links: Dict[Cell, str] = field(default_factory=dict)  # リンク先。ブック内の場合は → で始まる
    hidden_rows: Set[int] = field(default_factory=set)
    hidden_columns: Set[int] = field(default_factory=set)
    images: Set[Cell] = field(default_factory=set)
    unplaced_image_count: int = 0  # 置き場所がセルで決まっていない画像
    shape_count: int = 0
    chart_count: int = 0
    comment_count: int = 0
    print_area: Optional[str] = None
    is_hidden: bool = False
    headers: List[str] = field(default_factory=list)  # 印刷するヘッダーとフッターの文字


class OriginalWorkbook:
    """xlsx / xlsm を直接読む。シートは sheet() を呼んだときに読む。"""

    def __init__(self, source):
        self._zip = zipfile.ZipFile(io.BytesIO(source) if isinstance(source, bytes) else source)
        self._names = set(self._zip.namelist())
        # ブック、共有文字列、書式の場所は、決まった名前ではなく関連付けから求める
        book = next((path for _, kind, path in self._relationships("") if kind == "officeDocument"), None)
        book = book if book in self._names else "xl/workbook.xml"
        root = self._xml(book)
        related = self._relationships(book)
        targets = {i: path for i, kind, path in related if kind == "worksheet"}
        self._strings_path = self._part(related, "sharedStrings", "xl/sharedStrings.xml")
        self._styles_path = self._part(related, "styles", "xl/styles.xml")
        properties = next(_find(root, "workbookPr"), None)
        self.date1904 = properties is not None and properties.get("date1904") in ("1", "true")
        self._epoch = MAC_EPOCH if self.date1904 else WINDOWS_EPOCH
        all_names = [sheet.get("name") for sheet in _find(root, "sheet")]
        self._paths = {sheet.get("name"): targets[_relation_id(sheet)] for sheet in _find(root, "sheet")
                       if _relation_id(sheet) in targets}
        self._hidden_sheets = {sheet.get("name") for sheet in _find(root, "sheet")
                               if sheet.get("state") in ("hidden", "veryHidden")}
        self._print_areas = {all_names[int(d.get("localSheetId"))]: d.text for d in _find(root, "definedName")
                             if d.get("name") == "_xlnm.Print_Area" and d.get("localSheetId", "").isdigit()
                             and int(d.get("localSheetId")) < len(all_names)}
        self._struck_styles: Set[int] = set()  # セル全体に取り消し線を付ける書式
        self._rich_strings: Dict[int, ET.Element] = {}  # 文字ごとに書式を指定した文字列
        self._strings = self._read_strings()
        self._number_only_styles: Set[int] = set()  # 日本語環境の日付の形式を、番号だけで指定する書式
        self._formats = self._read_formats()

    def __enter__(self):
        return self

    def __exit__(self, *exc):
        self._zip.close()

    @property
    def sheet_names(self) -> List[str]:
        """セルを持つシートの名前。グラフだけのシートは含まない。"""
        return list(self._paths)

    def sheet(self, name: str) -> OriginalSheet:
        sheet = OriginalSheet(name, print_area=self._print_areas.get(name), is_hidden=name in self._hidden_sheets)
        path = self._paths[name]
        relations = {i: (kind, target) for i, kind, target in self._relationships(path)}
        external = self._link_targets(path)
        self._shared_formulas: Dict[str, Translator] = {}
        row_number = 0
        with self._zip.open(path) as stream:
            for _, element in iterparse(stream):
                tag = _local(element.tag)
                if tag == "row":
                    row_number = int(element.get("r", row_number + 1))
                    self._read_row(element, row_number, sheet.values)
                    if element.get("hidden") in ("1", "true"):
                        sheet.hidden_rows.add(row_number)
                    element.clear()
                elif tag == "col" and element.get("hidden") in ("1", "true"):
                    sheet.hidden_columns.update(range(int(element.get("min")), min(int(element.get("max")), MAX_COLUMN) + 1))
                elif tag == "mergeCell":
                    cells = list(_cells_in(element.get("ref", "")))
                    sheet.merged.update((cell, cells[0]) for cell in cells)
                elif tag == "hyperlink":
                    target, location = external.get(_relation_id(element)), element.get("location")
                    link = f"{target}#{location}" if target and location else target or (f"→{location}" if location else "")
                    if link:
                        sheet.links.update((cell, link) for cell in _cells_in(element.get("ref", "")))
                elif tag == "headerFooter":
                    sheet.headers = _header_texts(element)
        for kind, target in relations.values():
            if kind == "drawing" and target in self._names:
                self._read_drawing(target, sheet)
            elif kind == "comments" and target in self._names:
                sheet.comment_count += sum(1 for _ in _find(self._xml(target), "comment"))
        return sheet

    # ------------------------------------------------------------------

    def _xml(self, path: str) -> ET.Element:
        return fromstring(self._zip.read(path))

    def _relationship_elements(self, path: str) -> List[ET.Element]:
        folder, _, name = path.rpartition("/")
        relations = f"{folder}/_rels/{name}.rels".lstrip("/")  # path が空なら、パッケージ全体の関連付け
        return list(_find(self._xml(relations), "Relationship")) if relations in self._names else []

    def _relationships(self, path: str):
        """(ID, 種類, ZIP内のパス) の一覧。"""
        folder = path.rpartition("/")[0]
        return [(r.get("Id"), (r.get("Type") or "").rsplit("/", 1)[-1], resolve_target(folder, r.get("Target") or ""))
                for r in self._relationship_elements(path)]

    def _link_targets(self, path: str) -> Dict[Optional[str], str]:
        """リンクのIDと、書かれているままのリンク先。"""
        return {r.get("Id"): r.get("Target") or "" for r in self._relationship_elements(path)
                if (r.get("Type") or "").endswith("/hyperlink")}

    def _part(self, related, kind: str, default: str) -> Optional[str]:
        """ブックに関連付けられたファイルの場所。なければ None。"""
        path = next((path for _, k, path in related if k == kind and path in self._names), default)
        return path if path in self._names else None

    def _read_strings(self) -> List[str]:
        if self._strings_path is None:
            return []
        items = list(_find(self._xml(self._strings_path), "si"))
        self._rich_strings = {n: item for n, item in enumerate(items) if next(_find(item, "rPr"), None) is not None}
        return [_rich_text(item) for item in items]

    def _read_formats(self) -> List[str]:
        """書式の番号ごとの表示形式。"""
        if self._styles_path is None:
            return []
        root = self._xml(self._styles_path)
        # セルの表示形式は numFmts の直下だけ。条件付き書式 (dxfs) の中にも numFmt があり、番号が重なることがある
        custom = {f.get("numFmtId"): f.get("formatCode", "General")
                  for group in root if _local(group.tag) == "numFmts" for f in group if _local(f.tag) == "numFmt"}
        formats = next(_find(root, "cellXfs"), [])
        ids = [xf.get("numFmtId", "0") for xf in formats]
        struck_fonts = {n for n, font in enumerate(next(_find(root, "fonts"), [])) if _is_struck(font)}
        self._struck_styles = {n for n, xf in enumerate(formats) if int(xf.get("fontId", "0")) in struck_fonts}
        self._number_only_styles = {n for n, i in enumerate(ids) if i not in custom
                                    and int(i) not in BUILTIN_FORMATS and int(i) in JAPANESE_BUILTIN_FORMATS}
        return [custom.get(i) or BUILTIN_FORMATS.get(int(i)) or JAPANESE_BUILTIN_FORMATS.get(int(i), "General")
                for i in ids]

    def _read_row(self, row: ET.Element, row_number: int, values: Dict[Cell, OriginalValue]) -> None:
        column = 0
        for cell in row:
            if _local(cell.tag) != "c":
                continue
            reference = cell.get("r")
            column = _column_number(reference.rstrip("0123456789")) if reference else column + 1
            value = self._read_cell(cell)
            formula = self._read_formula(cell, f"{get_column_letter(column)}{row_number}")
            if formula is not None:
                value = value or OriginalValue("string", "")
                value.formula = formula
            if value is not None:
                runs = self._read_runs(cell, value)
                value.pieces = self._read_pieces(cell, value, runs)
                value.raised = [(_run_text(run), _RAISED[kind]) for run in runs for kind in [_vertical_align(run)]
                                if kind in _RAISED and _run_text(run).strip()]
                values[row_number, column] = value

    def _read_runs(self, cell: ET.Element, value: OriginalValue) -> List[ET.Element]:
        """文字の書式ごとに分かれた要素。分かれていなければ空のリスト。"""
        item = None
        if cell.get("t") == "s" and value.text:
            item = self._rich_strings.get(int(next(c.text for c in cell if _local(c.tag) == "v")))
        elif cell.get("t") == "inlineStr":
            item = next((c for c in cell if _local(c.tag) == "is"), None)
        return [r for r in item if _local(r.tag) == "r"] if item is not None else []

    def _read_pieces(self, cell: ET.Element, value: OriginalValue, runs: List[ET.Element]) -> List[Tuple[str, bool]]:
        """取り消し線のないセルは空のリスト。"""
        struck = int(cell.get("s", "0")) in self._struck_styles
        if not runs:
            return [(value.text, True)] if struck else []
        pieces = []
        for run in runs:
            # 文字の書式がない部分は、セルの書式に従う
            font = next((c for c in run if _local(c.tag) == "rPr"), None)
            pieces.append((_run_text(run), struck if font is None else _is_struck(font)))
        return pieces if any(s for _, s in pieces) else []

    def _read_formula(self, cell: ET.Element, address: str) -> Optional[str]:
        formula = next((child for child in cell if _local(child.tag) == "f"), None)
        if formula is None:
            return None
        if formula.get("t") == "dataTable":
            return data_table_formula(formula.attrib)
        if formula.get("t") == "shared":
            # 数式は最初のセルだけにあり、ほかのセルでは参照をずらして使う
            index = formula.get("si")
            if formula.text:
                self._shared_formulas[index] = Translator(f"={formula.text}", address)
            elif index in self._shared_formulas:
                return self._shared_formulas[index].translate_formula(address)
        return f"={formula.text or ''}"

    def _read_cell(self, cell: ET.Element) -> Optional[OriginalValue]:
        kind = cell.get("t", "n")
        text, has_formula, inline = None, False, None
        for child in cell:
            tag = _local(child.tag)
            if tag == "v":
                text = child.text
            elif tag == "f":
                has_formula = True
            elif tag == "is":
                inline = child
        style = cell.get("s")
        number_format = "General"
        if style and int(style) < len(self._formats):
            number_format = self._formats[int(style)]
        if kind == "inlineStr":
            return OriginalValue("string", _rich_text(inline), number_format) if inline is not None else None
        if text is None:
            return OriginalValue("missing", "") if has_formula and kind != "str" else None
        if kind == "s":
            return OriginalValue("string", self._strings[int(text)], number_format)
        if kind == "str":
            return OriginalValue("string", text, number_format)
        if kind == "b":
            return OriginalValue("boolean", str(text.strip() == "1"))
        if kind == "e":
            return OriginalValue("error", text)
        if kind == "d":
            return OriginalValue("date", text, number_format, is_iso=True)
        is_date = is_date_format(number_format) and int(style) not in self._number_only_styles
        is_date = is_date or serial_to_date(float(text), number_format, self._epoch) is not None
        return OriginalValue("date" if is_date else "number", text, number_format)

    def _read_drawing(self, path: str, sheet: OriginalSheet) -> None:
        # 中身のない画像は、変換でも取り出せず、リンクも範囲も作られない
        images = {i for i, kind, target in self._relationships(path) if kind == "image" and target in self._names}
        root = self._xml(path)
        for element, anchor, _, _ in iter_shapes(root, ("sp", "cxnSp", "pic", "graphicFrame")):
            tag = _local(element.tag)
            if tag == "graphicFrame":
                sheet.chart_count += 1
            elif tag != "pic":
                sheet.shape_count += 1
            elif any(value in images for blip in _find(element, "blip") for value in blip.attrib.values()):
                corner = next(_find(anchor, "from"), None)
                position = [c.text for name in ("row", "col") for c in _find(corner, name)] if corner is not None else []
                if len(position) == 2 and all((p or "").isdigit() for p in position):
                    sheet.images.add((int(position[0]) + 1, int(position[1]) + 1))
                else:
                    sheet.unplaced_image_count += 1


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _find(root: ET.Element, name: str) -> Iterator[ET.Element]:
    """名前空間を問わずに要素を探す (Strict形式では名前空間が異なる)。"""
    return (e for e in root.iter() if _local(e.tag) == name)


def _relation_id(element: ET.Element) -> Optional[str]:
    return next((v for k, v in element.attrib.items() if _R_ID.search(k)), None)


def _is_struck(font: ET.Element) -> bool:
    strike = next((c for c in font if _local(c.tag) == "strike"), None)
    return strike is not None and strike.get("val", "1") in ("1", "true")


def _run_text(run: ET.Element) -> str:
    return "".join(c.text or "" for c in run if _local(c.tag) == "t").replace("x005F_", "")


def _vertical_align(run: ET.Element) -> Optional[str]:
    return next((e.get("val") for e in _find(run, "vertAlign")), None)


def _header_texts(element: ET.Element) -> List[str]:
    """ヘッダーとフッターの、左、中央、右ごとの文字。ページ番号や日付だけのものは除く。"""
    unused = {name for name, option in (("first", "differentFirst"), ("even", "differentOddEven"))
              if element.get(option) not in ("1", "true")}
    texts = []
    for child in element:
        if any(_local(child.tag).startswith(name) for name in unused):
            continue
        for part in _HEADER_PART.split((child.text or "").replace("&&", "\0")):  # && は文字の &
            text = _HEADER_CODE.sub(lambda m: _HEADER_FIELDS.get(m[0][:2].upper(), ""), part)
            text = " ".join(text.replace("\0", "&").split())
            if re.search(r"\w", _HEADER_ONLY_FIELDS.sub("", text)) and text not in texts:
                texts.append(text)
    return texts


def _rich_text(item: ET.Element) -> str:
    """文字列の要素の文字。ふりがな (rPh) は含めない。"""
    parts = []
    for child in item:
        tag = _local(child.tag)
        if tag == "t":
            parts.append(child.text or "")
        elif tag == "r":
            parts += [t.text or "" for t in child if _local(t.tag) == "t"]
    return "".join(parts)


_columns: Dict[str, int] = {}


def _column_number(letters: str) -> int:
    if letters not in _columns:
        number = 0
        for letter in letters:
            number = number * 26 + ord(letter) - 64
        _columns[letters] = number
    return _columns[letters]


def _cells_in(reference: str) -> Iterator[Cell]:
    first, _, last = reference.replace("$", "").partition(":")
    corners = [re.fullmatch(r"([A-Z]+)(\d+)", c) for c in (first, last or first)]
    if not all(corners):
        return
    (left, top), (right, bottom) = ((_column_number(c[1]), int(c[2])) for c in corners)
    for row in range(top, bottom + 1):
        for column in range(left, right + 1):
            yield row, column
