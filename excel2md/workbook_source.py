# -*- coding: utf-8 -*-
"""変換するブックの渡し方 (ファイルのパス、またはメモリ上の内容)。

仕様書参照: §3.1.3 標準入力と標準出力
"""

import io
from dataclasses import dataclass, field
from pathlib import Path


@dataclass(frozen=True)
class WorkbookBytes:
    """標準入力から読んだブック。ディスクには書かず、パスの代わりに渡す。

    name は、見出し、「元ファイル」、出力ファイルの名前に使う。
    """

    data: bytes = field(repr=False)
    name: str


def workbook_file(source):
    """openpyxl や zipfile に渡せる形にする。

    ブックは変換の中で何度も開かれ、read_only では開いたままになる。読み取り位置が
    干渉しないように、呼び出しごとに別の BytesIO を返す (内容は複製されない)。
    """
    return io.BytesIO(source.data) if isinstance(source, WorkbookBytes) else source


def workbook_path(source) -> Path:
    """名前と出力先を決めるためのパス。メモリ上のブックは、現在のフォルダーにあるものとして扱う。"""
    return Path(source.name if isinstance(source, WorkbookBytes) else source)
