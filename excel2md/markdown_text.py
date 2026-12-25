# -*- coding: utf-8 -*-
"""変換した Markdown を、検証のためにシートごとの文字列へ戻す。

仕様書参照: §3.3 出力の検証

変換の処理は使わず、出力された文字だけを見る。
"""

import csv
import re
from dataclasses import dataclass, field
from typing import Iterable, Iterator, List, Optional, Set, Tuple

_METADATA = "検証用メタデータ"
_FENCE = re.compile(r"^(`{3,})(\w*)$")
_TABLE_RULE = re.compile(r"^\|(?: -+:? \|)+$")
_LINK = re.compile(r"(?<!\\)!?\[((?:\\.|[^\]\\])*)\]\(((?:\\.|[^()\\])*)\)")
_IMAGE = re.compile(r"(?<!\\)!\[(?:\\.|[^\]\\])*\]\(([^()]*)\)")
# excel2md が加える行。セルの値と取り違えないように除く
_GENERATED = re.compile(
    r"^(?:### Table \d+|> .*|_※ このテーブルは .*|※ (?:背景が|文字が|Excelでは非表示: |印刷範囲の外にある|■ は塗りつぶした).*)$"
)
_MERMAID_ENTITIES = {"#quot;": '"', "#lt;": "<", "#gt;": ">", "#96;": "`", "#35;": "#", "#59;": ";", "#amp;": "&"}


# グラフの表と図形のつながりは、同じ文字を持つセルの代わりにならない。この見出しは、セルの文字からは作られない
_CHART_TITLE = re.compile(r"^\*\*グラフ(?:: |（).*\*\*$")
_AXES = re.compile(r"^(?:横軸|縦軸): ")
_LINKS_TITLE = "つながり:"
_LINK_ITEM = re.compile(r"^- .* [→↔—] ")


@dataclass
class Section:
    """1枚のシートに当たる部分。"""

    name: str
    texts: List[str] = field(default_factory=list)  # 表の升目や、文章の1行
    bullets: int = 0  # 箇条書きの項目の数
    images: List[str] = field(default_factory=list)  # 画像のパス
    is_truncated: bool = False  # 途中で打ち切られた表がある
    csv_rows: Optional[List[List[str]]] = None
    csv_texts: List[str] = field(default_factory=list)  # CSV の升目


@dataclass
class Document:
    is_csv: bool
    is_single: bool  # シート名が文書の見出しになっている (シートごとの出力か、1シートだけのCSV)
    sections: List[Section]


def squeeze(text: str) -> str:
    return " ".join(text.split())


def strip_markup(text: str, unescape: bool = True) -> str:
    """Markdown の記法を除いた文字列。"""
    text = re.sub(r"(?<!\\)\[\^\d+\]", "", text)
    text = _LINK.sub(r"\1", text)
    text = re.sub(r"(?<!\\)<br/?>", " ", text)
    text = re.sub(r"(?<!\\)~~", "", text)
    text = re.sub(r"\\(.)", r"\1", text) if unescape else re.sub(r"\\(\|)|^(\d*)\\(?=[^\w\s])", r"\1\2", text)
    return squeeze(text)


def _blocks(lines: Iterable[str]) -> Iterator[Tuple[Optional[str], List[str]]]:
    """(コードブロックの言語, 中の行)。コードブロックの外の行は、言語を None として1行ずつ返す。"""
    fence, language = "", ""
    inside: List[str] = []
    for line in lines:
        if fence:
            if line == fence:
                yield language, inside
                fence = ""
            else:
                inside.append(line)
            continue
        match = _FENCE.match(line)
        if match:
            fence, language, inside = match.group(1), match.group(2), []
        else:
            yield None, [line]
    if fence:
        yield language, inside


def _add_line(section: Section, line: str, is_rule: bool, unescape: bool) -> None:
    section.images += _IMAGE.findall(line)
    section.is_truncated |= line.startswith("_※ このテーブルは ")
    if not line.strip() or line == "---" or _GENERATED.match(line):  # セルの「---」には「\\」が付く
        return
    if line.startswith("|") and line.endswith("|"):
        if not is_rule:
            section.texts += [strip_markup(cell, unescape) for cell in re.split(r"(?<!\\)\|", line)[1:-1]]
        return
    text = re.sub(r"^#{1,6} ", "", line.strip())
    if text.startswith("- "):
        text = text[2:]
        section.bullets += 1
    section.texts.append(strip_markup(text, unescape))


def _add_code(section: Section, language: str, lines: List[str]) -> None:
    if language == "csv":
        # 1レコードは必ず1行になっている
        section.csv_rows = [row or [""] for row in csv.reader(lines)] if lines else []
        for row in section.csv_rows:
            for cell in row:
                section.images += _IMAGE.findall(cell)
                section.csv_texts.append(squeeze(_LINK.sub(r"\1", cell)))
    elif language == "mermaid":
        text = "\n".join(lines).replace("<br/>", " ")
        section.texts.append(squeeze(re.sub(r"#\w+;", lambda m: _MERMAID_ENTITIES.get(m.group(), m.group()), text)))
    else:
        section.texts.append(squeeze("\n".join(lines)))


def read_markdown(content: str, sheet_names: Iterable[str], unescape: bool = True) -> Document:
    """excel2md が出力した Markdown を、シートごとに分けて読む。"""
    lines = content.replace("\r\n", "\n").split("\n")
    title = lines[0][2:].strip() if lines[0].startswith("# ") else ""
    known: Set[str] = {name.strip() for name in sheet_names}
    is_multiple = re.match(r"(?:変換結果|CSV出力): ", title) is not None and title not in known
    is_csv = title.startswith("CSV出力: ") if is_multiple else any(language == "csv" for language, _ in _blocks(lines))

    sections = {} if is_multiple else {title: Section(title)}
    current = sections.get(title)
    previous, table_row = "", 0
    part = ""  # セルの値を含まない部分の種類
    for language, block in _blocks(lines[1:]):
        if language is not None:
            if current is not None:
                _add_code(current, language, block)
            continue
        line = block[0]
        if line == f"## {_METADATA}" and is_csv and _METADATA not in known:
            break
        if is_multiple and line.startswith("## "):
            name = line[3:].strip()
            if name in known or not (is_csv and name == "概要"):
                current = sections.setdefault(name, Section(name))
        elif _CHART_TITLE.match(line):
            part = "chart"
        elif line == _LINKS_TITLE:
            part = "links"
        elif part == "chart" and (not line or line.startswith("|") or not previous.startswith("|") and _AXES.match(line)):
            # 表は空行で区切って続く。別の見出しか文章で終わる
            part = "" if not line and previous.startswith("|") else part
        elif part == "links" and (not line or _LINK_ITEM.match(line)):
            part = "" if not line and _LINK_ITEM.match(previous) else part
            label = re.search(r"（(.*)）$", line)  # 線のラベルは、ここにだけ出力される
            if label and current is not None:
                current.texts.append(strip_markup(label.group(1), unescape))
        elif current is not None:
            part = ""
            # 見出しの次の行だけが、表の区切り
            is_rule = table_row == 1 and _TABLE_RULE.match(line) is not None
            _add_line(current, line, is_rule, unescape)
        table_row = table_row + 1 if line.startswith("|") else 0
        previous = line
    return Document(is_csv, not is_multiple, list(sections.values()))
