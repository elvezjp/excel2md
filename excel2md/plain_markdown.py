# -*- coding: utf-8 -*-
"""標準 Markdown の生成。

仕様書参照: §4.3 まとまりの出力形式、§6 Markdown生成規約
"""

import re
from collections import Counter
from pathlib import PurePosixPath
from typing import Any, Dict, List, Optional, Tuple

from .cell_utils import hyperlink_info, is_valid_url, md_escape, md_link_target, numeric_like
from .layout import Block, Cell, DrawingBlock, ImageBlock, Line, TableBlock, TextBlock
from .mermaid_generator import build_mermaid, is_flow_table
from .output import warn
from .table_formatting import detect_code_language, is_source_code, make_markdown_table
from .workbook_loader import a1_from_rc

# 見出し・表題とみなす最大の文字数
_HEADING_LENGTH = 50
_SENTENCE_END = tuple("。．、，,;；:：")

_NUMBER = r"[0-9０-９]+"
_CHAPTER = re.compile(rf"^第(?:{_NUMBER}|[一二三四五六七八九十]+)([章編部節項条])(?=[\s　:：]|$)")
_SECTION = re.compile(rf"^({_NUMBER}(?:[.．-]{_NUMBER})+)[.．]?[\s　]+\S")
_NUMBERED = re.compile(rf"^{_NUMBER}[.．](?:[\s　]+\S|[^\s0-9０-９])")
_HEADING_MARK = re.compile(r"^(?:[■◆▼][\s　]*\S|【[^】]+】$|[＜≪《][^＞≫》]+[＞≫》]$)")

# 箇条書きの記号。Markdown の「-」に置き換えるものと、意味を持つため残すもの
_BULLET = re.compile(r"^[・･•●○◎◦▪➢\-‐–*＊][\s　]*(?=[^\s\-‐–*])")
_KEPT_BULLET = re.compile(r"^(?:[①-⑳■□◆◇▶▼→⇒✓☑☐]|[(（][0-9０-９a-zA-Zア-ンあ-ん]{1,2}[)）]|[0-9０-９a-zA-Z]{1,2}[)）])")
_ORDERED = re.compile(r"^(\d{1,3})[.．][\s　]*(?=\S)")

# 行頭にあると Markdown の書式になる文字
_LINE_START = re.compile(r"^(?:#{1,6}(?=\s|$)|[>+](?=\s|$)|-(?=\s|-|$)|=+(?=\s*$)|\d+(?=[.)](?:\s|$)))")


class Footnotes:
    """脚注。番号はスコープ (ブックまたはシート) の中で連番にする。"""

    def __init__(self) -> None:
        self.targets: List[str] = []

    def add(self, target: str) -> str:
        self.targets.append(target)
        return f"[^{len(self.targets)}]"

    def parts(self) -> List[str]:
        if not self.targets:
            return []
        return ["\n".join(f"[^{number}]: {target}" for number, target in enumerate(self.targets, start=1))]


def _escape_line_start(text: str) -> str:
    """文章の行頭が、見出しや箇条書きなどとして解釈されないようにする。"""
    match = _LINE_START.match(text)
    if not match:
        return text
    if match.group(0).isdigit():
        return f"{match.group(0)}\\{text[match.end():]}"
    return "\\" + text


class SheetRenderer:
    """1枚のシートのまとまりを Markdown にする。"""

    def __init__(self, opts: Dict[str, Any], footnotes: Footnotes) -> None:
        self.opts = opts
        self.footnotes = footnotes
        self.table_number = 0
        self.font_size = 0.0

    def render(self, blocks: List[Block]) -> List[str]:
        """Markdown を、空行で区切るべき部分のリストとして返す。"""
        self.font_size = max(self.font_size, self._usual_font_size(blocks))
        parts: List[str] = []
        for i, block in enumerate(blocks):
            if isinstance(block, ImageBlock):
                parts.append(self._images(block.paths))
            elif isinstance(block, DrawingBlock):
                parts.append(block.markdown)
            elif isinstance(block, TableBlock):
                before = blocks[i - 1] if i else None
                titled = isinstance(before, TextBlock) and block.top <= before.bottom + 2 and self._can_be_title(before.lines[-1])
                parts += self._table(block, titled)
            else:
                after = blocks[i + 1] if i + 1 < len(blocks) else None
                parts += self._text(block, isinstance(after, TableBlock) and after.top <= block.bottom + 2)
        return parts

    # ------------------------------------------------------------------
    # セル
    # ------------------------------------------------------------------

    def _escape(self, text: str) -> str:
        # 数値はエスケープ不要で、付けると右寄せの判定から漏れる
        return text if numeric_like(text) else md_escape(text, self.opts["markdown_escape_level"])

    def _cell(self, cell: Cell, text: Optional[str] = None) -> str:
        """セルの値を、リンクを含めて1行の Markdown にする。text は表示する文字列の上書き。"""
        text = self._escape(cell.text if text is None else text)
        link = hyperlink_info(cell.source)
        if not link:
            return text
        mode = self.opts["hyperlink_mode"]
        target = link.get("target")
        if target and not is_valid_url(target):
            warn(f"Invalid URL detected at {a1_from_rc(cell.row, cell.col)}: {target}")
        arrow = "" if target else "→"  # ブックの中へのリンク
        target = target or link.get("location")
        if not target:
            return text
        if mode == "inline_plain":
            return f"{text} ({arrow}{self._escape(target)})"
        if mode in ("inline", "both"):
            text = f"[{text}]({md_link_target(target)})"
        if mode in ("footnote", "both"):
            text += self.footnotes.add(target)
        return text

    def _images(self, paths: List[str]) -> str:
        return "\n".join(f"![{md_escape(PurePosixPath(path).stem)}]({md_link_target(path)})" for path in paths)

    # ------------------------------------------------------------------
    # 表
    # ------------------------------------------------------------------

    def _table(self, block: TableBlock, titled: bool) -> List[str]:
        rows = block.rows
        self.table_number += 1
        parts = []
        # 先頭行が表の全幅に結合した1つのセルなら、表題とみなす
        first = [cell for cells in rows[0] for cell in cells]
        if len(rows) > 2 and first and all(cell is first[0] for cell in first) and len(rows[0]) > 1 and (
            first[0].col <= block.left and first[0].right >= block.right
        ):
            parts.append(f"### {self._cell(first[0])}")
            rows = rows[1:]
        elif not titled:
            parts.append(f"### Table {self.table_number}")

        truncated = False
        limit = self.opts["max_cells_per_table"]
        if len(rows) * len(rows[0]) > limit:
            rows = rows[:max(1, limit // len(rows[0]))]
            truncated = True

        table = make_markdown_table(
            [["<br>".join(self._cell(cell) for cell in cells) for cells in row] for row in rows],
            header_detection=self.opts["header_detection"],
            align_detect=self.opts["align_detection"],
            align_threshold=self.opts["numbers_right_threshold"],
        )
        mermaid = self._mermaid(rows)
        if mermaid:
            parts.append(mermaid)
        if not mermaid or self.opts["mermaid_keep_source_table"]:
            parts.append(table)
        if truncated:
            parts.append("_※ このテーブルは max_cells_per_table 制限により途中で打ち切られました。_")
        if block.images:
            parts.append(self._images(block.images))
        return parts

    def _mermaid(self, rows: List[List[List[Cell]]]) -> Optional[str]:
        if not self.opts["mermaid_enabled"] or self.opts["mermaid_detect_mode"] not in ("column_headers", "heuristic"):
            return None
        values = [[" ".join(cell.text for cell in cells) for cells in row] for row in rows]
        try:
            found, columns = is_flow_table(values, self.opts)
            return build_mermaid(values, self.opts, columns) if found else None
        except Exception as e:
            warn(f"Mermaid generation failed: {e}")
            return None

    # ------------------------------------------------------------------
    # 文章
    # ------------------------------------------------------------------

    @staticmethod
    def _font(line: Line) -> Tuple[float, bool]:
        font = getattr(line.cells[-1].source, "font", None)
        return float(getattr(font, "sz", None) or 0), bool(getattr(font, "b", False))

    def _usual_font_size(self, blocks: List[Block]) -> float:
        """文字数で最も多く使われている文字の大きさ。"""
        sizes: Counter = Counter()
        for block in blocks:
            if isinstance(block, TextBlock):
                for line in block.lines:
                    sizes[self._font(line)[0]] += len(line.cells[-1].text)
        return sizes.most_common(1)[0][0] if sizes else 0.0

    @staticmethod
    def _plain(line: Line) -> str:
        return " ".join(cell.text.strip() for cell in line.cells)

    def _can_be_title(self, line: Line) -> bool:
        text = self._plain(line)
        return len(text) <= _HEADING_LENGTH and "\n" not in text and not text.endswith(_SENTENCE_END) and not (
            _BULLET.match(text) or text.startswith(("※", "*", "＊", "注"))
        )

    def _heading_level(self, line: Line) -> int:
        """見出しなら 1 (最上位) からの深さ、見出しでなければ 0。"""
        if not self._can_be_title(line):
            return 0
        text = self._plain(line)
        chapter = _CHAPTER.match(text)
        if chapter:
            return {"節": 2, "項": 3, "条": 2}.get(chapter.group(1), 1)
        section = _SECTION.match(text)
        if section:
            return len(re.split(r"[.．-]", section.group(1)))
        if _NUMBERED.match(text) or _HEADING_MARK.match(text):
            return 1
        size, bold = self._font(line)
        return 1 if bold or (self.font_size and size >= self.font_size + 2) else 0

    def _is_list_like(self, line: Line) -> bool:
        """見出しにも箇条書きにも使う書き方 (「1. 」「■」) の行。"""
        text = self._plain(line)
        return not self._font(line)[1] and bool(
            (_NUMBERED.match(text) or _HEADING_MARK.match(text)) and not _SECTION.match(text)
        )

    def _headings(self, lines: List[Line], before_table: bool) -> List[int]:
        levels = [self._heading_level(line) for line in lines]
        listed = [
            self._is_list_like(line) and any(
                0 <= j < len(lines) and lines[j].col == line.col and self._is_list_like(lines[j])
                for j in (i - 1, i + 1)
            )
            for i, line in enumerate(lines)
        ]
        levels = [0 if in_list else level for level, in_list in zip(levels, listed)]
        # 表の直前にある短い文は、書式がなくても表題とみなす
        if before_table and not levels[-1] and not listed[-1] and self._can_be_title(lines[-1]):
            levels[-1] = max([level for level in levels if level] or [0]) + 1
        return levels

    def _text(self, block: TextBlock, before_table: bool) -> List[str]:
        parts: List[str] = []
        body: List[Line] = []
        for line, level in zip(block.lines, self._headings(block.lines, before_table)):
            if not level:
                body.append(line)
                continue
            parts += self._body(body)
            body = []
            parts.append(f"{'#' * min(level + 2, 6)} {self._line(line)}")
        return parts + self._body(body)

    def _line(self, line: Line, strip: int = 0) -> str:
        """1行分の Markdown。strip は先頭から取り除く文字数。"""
        first = line.cells[0]
        head = self._cell(first, first.text.strip()[strip:].strip()) if strip else self._cell(first)
        return " ".join(part.strip() for part in [head] + [self._cell(cell) for cell in line.cells[1:]] if part.strip())

    def _body(self, lines: List[Line]) -> List[str]:
        """見出し以外の行を、段落・箇条書き・コードブロックにする。"""
        if not lines:
            return []
        code = self._code_range(lines)
        if code:
            start, end = code
            return self._body(lines[:start]) + [self._code(lines[start:end])] + self._body(lines[end:])
        # 字下げだけで階層を表した一覧 (文を含まない) は、全体を箇条書きにする
        bulleted = [self._bullet(line) for line in lines]
        outline = (
            len({line.col for line in lines}) > 1 and not any(bulleted)
            and not any(self._plain(line).endswith("。") for line in lines)
        )
        parts: List[str] = []
        paragraph: List[str] = []
        items: List[str] = []
        stack: List[Tuple[int, int]] = []  # (列, 本文の字下げの幅)

        def flush() -> None:
            if paragraph:
                parts.append("  \n".join(paragraph))
            if items:
                parts.append("\n".join(items))
            paragraph.clear()
            items.clear()
            stack.clear()

        for line, bullet in zip(lines, bulleted):
            if bullet or outline:
                if paragraph:
                    flush()
                while stack and stack[-1][0] >= line.col:
                    stack.pop()
                indent = stack[-1][1] if stack else 0
                marker, strip = bullet or ("- ", 0)
                items.append(" " * indent + marker + self._line(line, strip))
                stack.append((line.col, indent + len(marker)))
            elif stack and line.col > stack[-1][0]:
                # 箇条書きの項目の続き
                items[-1] += "  \n" + " " * stack[-1][1] + _escape_line_start(self._line(line))
            else:
                if items:
                    flush()
                paragraph.append(_escape_line_start(self._line(line)))
        flush()
        return parts

    def _bullet(self, line: Line) -> Optional[Tuple[str, int]]:
        """箇条書きの行なら (Markdown の記号, 元の文から取り除く文字数)。"""
        text = self._plain(line)
        first = line.cells[0].text.strip()
        match = _ORDERED.match(text)
        if match:
            return f"{match.group(1)}. ", min(match.end(), len(first))
        match = _BULLET.match(text)
        if match and not numeric_like(text):
            return "- ", min(match.end(), len(first))
        return ("- ", 0) if _KEPT_BULLET.match(text) else None

    def _code_range(self, lines: List[Line]) -> Optional[Tuple[int, int]]:
        """ソースコードらしい行が続く範囲。半分以上がソースコードらしくなければ None。"""
        texts = [self._plain(line) for line in lines]
        certain = {i for i, text in enumerate(texts) if is_source_code(text)}
        if not certain:
            return None
        first = min(certain)
        found = [i for i in range(first, len(texts)) if i in certain or texts[i].endswith((";", "{", "}", ")"))]
        start, end = found[0], found[-1] + 1
        # コードブロックの中ではリンクを表せない
        linked = any(hyperlink_info(cell.source) for line in lines[start:end] for cell in line.cells)
        return None if linked or len(found) * 2 < end - start else (start, end)

    @staticmethod
    def _code(lines: List[Line]) -> str:
        left = min(line.col for line in lines)
        code: List[str] = []
        for line in lines:
            text = " ".join(cell.text for cell in line.cells)
            value = line.cells[0].source.value
            if isinstance(value, str) and not text.startswith((" ", "\t")):
                text = value[:len(value) - len(value.lstrip(" \t"))] + text
            code += ["  " * (line.col - left) + part for part in text.replace("\r\n", "\n").split("\n")]
        fence = "```"
        while any(fence in part for part in code):
            fence += "`"
        return "\n".join([fence + detect_code_language(code), *code, fence])
