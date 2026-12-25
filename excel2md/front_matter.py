# -*- coding: utf-8 -*-
"""CSV Markdownの先頭に付けるYAML (csv_front_matter=true)。

仕様書参照: spec.md §3.2.1、spec_appendix.md §C.11
"""

import datetime
import hashlib
import json
import re
from typing import Any, Dict, List, Sequence, Tuple

from . import __version__ as VERSION
from .workbook_loader import a1_from_rc
from .workbook_source import WorkbookBytes, workbook_path

Area = Tuple[int, int, int, int]

_VERIFIED = "verified:\n"
_NOT_PRINTABLE = re.compile("[\x7f-\x9f\u2028\u2029\ufeff\ufffe\uffff]")


def _quoted(value: str) -> str:
    """YAMLの、二重引用符の文字列。"""
    return _NOT_PRINTABLE.sub(lambda m: f"\\u{ord(m[0]):04x}", json.dumps(value, ensure_ascii=False))


def _list(names: Sequence[str]) -> str:
    return f"[{', '.join(map(_quoted, names))}]"


def _now() -> str:
    return _quoted(datetime.datetime.now().astimezone().isoformat(timespec="seconds"))


def file_hash(path) -> str:
    if isinstance(path, WorkbookBytes):
        return hashlib.sha256(path.data).hexdigest()
    digest = hashlib.sha256()
    with open(path, "rb") as file:
        for block in iter(lambda: file.read(1 << 20), b""):
            digest.update(block)
    return digest.hexdigest()


def sheets_section(areas: Dict[str, Area]) -> str:
    """シートごとの範囲。CSVの1行目の1列目が、範囲の左上のセルに当たる。"""
    lines = ["sheets:"]
    for name, (top, left, bottom, right) in areas.items():
        lines += [f"  - name: {_quoted(name)}",
                  f"    range: {_quoted(f'{a1_from_rc(top, left)}:{a1_from_rc(bottom, right)}')}"]
    return "\n".join(lines) + "\n"


def front_matter(source_path, areas: Dict[str, Area], not_converted: Sequence[str] = ()) -> str:
    """変換したときに分かること。照合の結果は set_verified() で加える。"""
    text = (f"---\nsource:\n  file: {_quoted(workbook_path(source_path).name)}\n  sha256: {_quoted(file_hash(source_path))}\n"
            f"generated:\n  by: {_quoted(f'excel2md/{VERSION}')}\n  at: {_now()}\n") + sheets_section(areas)
    if not_converted:
        text += f"sheets_not_converted: {_list(not_converted)}\n"
    return text + "---\n\n"


def split_front_matter(content: str) -> Tuple[str, str]:
    """先頭のYAMLと、それ以降に分ける。YAMLがなければ空。"""
    end = content.find("\n---\n\n") if content.startswith("---\nsource:\n") else -1
    return (content[:end + 6], content[end + 6:]) if end >= 0 else ("", content)


def set_verified(text: str, result: Dict[str, Any]) -> str:
    """照合の結果を書く。既にあれば置き換える。違いや、出力していない情報の内容は、末尾の検証用メタデータにある。"""
    if not text:
        return text
    start = text.find(f"\n{_VERIFIED}")
    text = text[:start + 1] if start >= 0 else text[:-len("---\n\n")]

    def names(key: str) -> List[str]:
        return [sheet["name"] for sheet in result["sheets"] if sheet[key]]
    return (f"{text}{_VERIFIED}  by: {_quoted(f'excel2md-verify/{VERSION}')}\n  at: {_now()}\n"
            f"  status: {_quoted(result['validation']['status'])}\n"
            f"  sheets_with_errors: {_list(names('errors'))}\n"
            f"  sheets_with_omissions: {_list(names('notes'))}\n---\n\n")


def recorded_sheets(text: str) -> str:
    """書かれている sheets_section()。"""
    match = re.search(r"^sheets:\n(?: .*\n)*", text, re.M)
    return match[0] if match else ""


def recorded_hash(text: str) -> str:
    """変換したときの原本のハッシュ値。"""
    match = re.search(r'^  sha256: "([0-9a-f]{64})"$', text, re.M)
    return match[1] if match else ""
