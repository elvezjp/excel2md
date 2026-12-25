# -*- coding: utf-8 -*-
"""悪意のある xlsx による資源の枯渇を、読み込みの前に防ぐ検査 (Issue #54)。

仕様書参照: §9.5 資源の上限
"""

import re
import zipfile
from xml.parsers import expat

from .exceptions import WorkbookLimitError

# openpyxl は結合範囲の全セルを読み込み時に生成するため、総数に上限を設ける
MAX_MERGED_CELLS = 5_000_000

_CHUNK = 1 << 16
_OVERLAP = 256
_MERGE_RE = re.compile(rb"mergeCell\s[^<>]*?ref\s*=\s*[\"']\$?([A-Z]{1,3})\$?(\d{1,7}):\$?([A-Z]{1,3})\$?(\d{1,7})")


class _RootReached(Exception):
    pass


def check_package(path, max_uncompressed_mb: int = 0) -> None:
    """xlsx の中身を検査し、危険なら WorkbookLimitError を送出する。

    ZIP として開けないファイルは、ここでは判定せず openpyxl のエラーに任せる。

    Args:
        path: xlsx のパスまたはファイルオブジェクト
        max_uncompressed_mb: 展開後の合計サイズの上限 (MB)。0 は無制限
    """
    try:
        archive = zipfile.ZipFile(path)
    except (OSError, zipfile.BadZipFile):
        return
    with archive:
        members = archive.infolist()
        total = sum(member.file_size for member in members)
        if max_uncompressed_mb and total > max_uncompressed_mb * 1024 * 1024:
            raise WorkbookLimitError(
                f"Workbook expands to {total / 1024 / 1024:,.0f} MB, over the limit of "
                f"{max_uncompressed_mb:,} MB (change it with --max-uncompressed-mb)"
            )
        merged = 0
        for member in members:
            # 参照先のファイル名は自由に決められるため、名前ではなく内容で XML かを判断する。
            # SVG 画像は正当なファイルでも DTD を含むことがあり、本ツールは解析しない。
            if member.filename.lower().endswith(".svg"):
                continue
            if _is_xml(archive, member):
                merged += _count_merged_cells(archive, member)
                if merged > MAX_MERGED_CELLS:
                    raise WorkbookLimitError(f"Workbook has more than {MAX_MERGED_CELLS:,} merged cells")


def _is_xml(archive: zipfile.ZipFile, member: zipfile.ZipInfo) -> bool:
    """XML かどうかを返す。DTD を含む XML は拒否する。

    エンティティ展開による攻撃 (billion laughs) には DTD が必要で、Office Open XML は
    DTD を許していない。DTD は必ずルート要素より前にあるため、そこまでだけを読む。
    """
    def on_doctype(*_):
        raise WorkbookLimitError(f"XML with a DTD is not allowed: {member.filename}")

    def on_element(*_):
        raise _RootReached

    parser = expat.ParserCreate()
    parser.StartDoctypeDeclHandler = on_doctype
    parser.StartElementHandler = on_element
    try:
        with archive.open(member) as stream:
            while chunk := stream.read(_CHUNK):
                parser.Parse(chunk)
            parser.Parse(b"", True)  # expat が保留している末尾まで処理させる
    except _RootReached:
        return True
    except expat.ExpatError:
        pass  # 画像や printerSettings.bin など
    except (RuntimeError, NotImplementedError, zipfile.BadZipFile):
        pass  # 暗号化・破損は openpyxl のエラーに任せる
    return False


def _count_merged_cells(archive: zipfile.ZipFile, member: zipfile.ZipInfo) -> int:
    count = 0
    tail = b""
    try:
        with archive.open(member) as stream:
            while chunk := stream.read(1 << 20):
                data = tail + chunk
                end = 0
                for match in _MERGE_RE.finditer(data):
                    end = match.end()
                    left, top, right, bottom = match.groups()
                    count += (abs(_column(right) - _column(left)) + 1) * (abs(int(bottom) - int(top)) + 1)
                # 塊の境目にまたがる記述を次で読めるよう、未処理の末尾を残す
                tail = data[max(end, len(data) - _OVERLAP):]
    except (RuntimeError, NotImplementedError, zipfile.BadZipFile):
        pass
    return count


def _column(letters: bytes) -> int:
    number = 0
    for ch in letters:
        number = number * 26 + ch - 64
    return number
