# -*- coding: utf-8 -*-
"""Workbook-level DrawingML index.

画像抽出 (image_extraction) と shapes モードの Mermaid 図形抽出 (mermaid_generator)
は、いずれも「シート名 → sheet rId → sheet ファイル番号 → drawing ファイル」の解決の
ために xlsx を ZIP として開き、workbook.xml / workbook.xml.rels / sheet rels を
シートごと・用途ごとに解析し直していた (Issue #26)。

本モジュールはその解決をワークブック単位で1回に集約する。索引の生成時に ZIP を開いて
関係ファイルを解析し、シート名から drawing ファイルのパスと画像リレーション
(rId → メディアパス) を引けるようにする。ZIP ハンドルは索引が保持するため、
利用側は `read()` / `exists()` でアーカイブ内のファイルへアクセスし、
使い終わったら `close()` する (context manager としても使える)。
"""

import posixpath
import zipfile
import xml.etree.ElementTree as ET
from typing import Any, BinaryIO, Dict, List, Optional, Union

from .drawing_links import resolve_links
from .drawing_shapes import Drawing, parse_drawing
from .output import warn

_NS_MAIN = {
    "main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}
_NS_PKG_REL = {"r": "http://schemas.openxmlformats.org/package/2006/relationships"}
_R_ID_ATTR = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
_DRAWING_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing"


def _resolve(base: str, target: str) -> str:
    """リレーションの Target を、ZIP 内のパスに変換する。

    Excel は相対パス (../drawings/drawing1.xml) を、openpyxl などは
    絶対パス (/xl/drawings/drawing1.xml) を書き出す。
    """
    return posixpath.normpath(posixpath.join("/", posixpath.dirname(base), target)).lstrip("/")


def _rels_path(member: str) -> str:
    folder, name = posixpath.split(member)
    return f"{folder}/_rels/{name}.rels"


class WorkbookDrawingIndex:
    """xlsx ZIP を1回だけ解析し、シート名から DrawingML 情報を引く索引。

    開けない・解析できないファイルに対しては warn を出したうえで空の索引として
    振る舞う (drawing_path() は None、image_rels() は {} を返す)。
    """

    def __init__(self, xlsx_path: Union[str, BinaryIO]):
        self.xlsx_path = xlsx_path
        self._zip: Optional[zipfile.ZipFile] = None
        self._names = set()
        self._drawings: Dict[str, Drawing] = {}
        # sheet_name -> {"drawing_path": Optional[str], "image_rels": Dict[rId, media path]}
        self._sheets: Dict[str, dict] = {}
        try:
            archive = zipfile.ZipFile(xlsx_path, "r")
        except Exception as e:
            warn(f"Failed to open xlsx file as ZIP: {e}")
            return
        self._zip = archive
        try:
            self._names = set(archive.namelist())
            self._parse(archive)
        except Exception as e:
            warn(f"Failed to parse workbook drawing information: {e}")
            self._sheets = {}

    # ------------------------------------------------------------------
    # Public API
    # ------------------------------------------------------------------

    def drawing_path(self, sheet_name: str) -> Optional[str]:
        """シートに対応する drawing ファイルの ZIP 内パスを返す (無ければ None)。"""
        return self._sheets.get(sheet_name, {}).get("drawing_path")

    def image_rels(self, sheet_name: str) -> Dict[str, str]:
        """シートの drawing が参照する画像リレーション (rId → ZIP 内パス) を返す。"""
        return self._sheets.get(sheet_name, {}).get("image_rels", {})

    def rel_target(self, sheet_name: str, rel_id: str) -> str:
        """描画オブジェクトが参照するファイルの、ZIP 内のパス。なければ空文字列。"""
        return self._sheets.get(sheet_name, {}).get("rels", {}).get(rel_id, "")

    def drawing(self, sheet_name: str) -> Drawing:
        """シートの描画オブジェクトを返す (無ければ空)。解析結果は使い回す。"""
        if sheet_name not in self._drawings:
            path = self.drawing_path(sheet_name)
            parsed = Drawing()
            if path:
                try:
                    parsed = resolve_links(parse_drawing(self.read(path)))
                except Exception as e:
                    warn(f"Failed to parse drawing of sheet '{sheet_name}': {e}")
            self._drawings[sheet_name] = parsed
        return self._drawings[sheet_name]

    def sheet_xml(self, sheet_name: str) -> bytes:
        """シートの XML。読めない場合は空。"""
        path = self._sheets.get(sheet_name, {}).get("path")
        if not path:
            return b""
        try:
            return self.read(path)
        except Exception as e:
            warn(f"Failed to read worksheet '{path}': {e}")
            return b""

    def vml_paths(self, sheet_name: str) -> List[str]:
        """フォームの部品やコメントの枠を記録した VML のパス。"""
        return self._sheets.get(sheet_name, {}).get("vml", [])

    def exists(self, member: str) -> bool:
        """ZIP 内にファイルが存在するかを返す。"""
        return member in self._names

    def read(self, member: str) -> bytes:
        """ZIP 内のファイルを読み出す。"""
        if self._zip is None:
            raise KeyError(member)
        return self._zip.read(member)

    def close(self):
        if self._zip is not None:
            self._zip.close()
            self._zip = None

    def __enter__(self):
        return self

    def __exit__(self, exc_type, exc, tb):
        self.close()
        return False

    # ------------------------------------------------------------------
    # Parsing
    # ------------------------------------------------------------------

    def _parse(self, z: zipfile.ZipFile) -> None:

        # 1. シート名 → rId (workbook.xml)
        wb_root = ET.fromstring(z.read("xl/workbook.xml"))
        rid_by_sheet = {}
        for sheet in wb_root.findall(".//main:sheet", _NS_MAIN):
            name = sheet.get("name")
            r_id = sheet.get(_R_ID_ATTR)
            if name and r_id:
                rid_by_sheet[name] = r_id

        # 2. rId → シートのファイル (workbook.xml.rels)
        rels_root = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        path_by_rid = {}
        for rel in rels_root.findall(".//r:Relationship", _NS_PKG_REL):
            path_by_rid[rel.get("Id")] = _resolve("xl/workbook.xml", rel.get("Target") or "")

        # 3. シートごとに drawing パスと画像リレーションを解決
        for name, r_id in rid_by_sheet.items():
            info: Dict[str, Any] = {"path": None, "drawing_path": None, "image_rels": {}, "rels": {}, "vml": []}
            self._sheets[name] = info

            sheet_path = path_by_rid.get(r_id)
            if sheet_path not in self._names:
                continue
            info["path"] = sheet_path
            sheet_rel_path = _rels_path(sheet_path)
            if sheet_rel_path not in self._names:
                continue
            try:
                sheet_rels_root = ET.fromstring(z.read(sheet_rel_path))
            except Exception as e:
                warn(f"Failed to parse relationship file '{sheet_rel_path}': {e}")
                continue

            drawing_path = None
            for rel in sheet_rels_root.findall(".//r:Relationship", _NS_PKG_REL):
                target = _resolve(sheet_path, rel.get("Target") or "")
                if rel.get("Type") == _DRAWING_REL_TYPE:
                    drawing_path = drawing_path or target
                elif (rel.get("Type") or "").endswith("/vmlDrawing") and target in self._names:
                    info["vml"].append(target)
            if not drawing_path or drawing_path not in self._names:
                continue
            info["drawing_path"] = drawing_path

            # drawing rels → 画像パス (rId → xl/media/...)
            drawing_rels_path = _rels_path(drawing_path)
            if drawing_rels_path not in self._names:
                continue
            try:
                drawing_rels_root = ET.fromstring(z.read(drawing_rels_path))
            except Exception as e:
                warn(f"Failed to parse drawing rels '{drawing_rels_path}': {e}")
                continue
            for rel in drawing_rels_root.findall(".//r:Relationship", _NS_PKG_REL):
                info["rels"][rel.get("Id")] = _resolve(drawing_path, rel.get("Target") or "")
                if "image" in (rel.get("Type") or "").lower():
                    info["image_rels"][rel.get("Id")] = info["rels"][rel.get("Id")]
