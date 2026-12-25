# -*- coding: utf-8 -*-
"""標準 Markdown の生成。

仕様書参照: §4.3 まとまりの出力形式、§6 Markdown生成規約
"""

import re
from collections import Counter
from pathlib import PurePosixPath
from typing import Any, Dict, List, Optional, Tuple

from .cell_utils import hyperlink_info, is_valid_url, md_escape, md_link_target, numeric_like
from .cell_marks import Runs
from .color_notes import ColorNotes
from .form_controls import CONTROL_MARKS
from .layout import FILL_MARK, Block, DrawingBlock, ImageBlock, Line, TableBlock, TextBlock
from .mermaid_tables import build_mermaid, is_flow_table
from .output import warn
from .sheet_cells import Cell
from .table_formatting import DITTO, detect_code_language, is_data_line, is_source_code, make_markdown_table
from .workbook_loader import a1_from_rc

# 見出し・表題とみなす最大の文字数
_HEADING_LENGTH = 50
_SENTENCE_END = tuple("。．、，,;；:：")

_NUMBER = r"[0-9０-９]+"
_CHAPTER = re.compile(rf"^第(?:{_NUMBER}|[一二三四五六七八九十]+)([章編部節項条])(?=[\s　:：]|$)")
_SECTION = re.compile(rf"^({_NUMBER}(?:[.．-]{_NUMBER})+)[.．]?[\s　]+\S")
_NUMBERED = re.compile(rf"^{_NUMBER}[.．](?:[\s　]+\S|[^\s0-9０-９])")
_HEADING_MARK = re.compile(r"^(?:[■◆▼][\s　]*\S|【[^】]+】$|[＜≪《][^＞≫》]+[＞≫》]$)")

_TABLE_NOTE = re.compile(r"^(?:[（(].*[）)]|[nNｎＮ]\s*[=＝]\s*[0-9０-９,]+)$")

# 箇条書きの記号。Markdown の「-」に置き換えるものと、意味を持つため残すもの
_BULLET = re.compile(r"^[・･•●○◎◦▪➢\-‐–*＊][\s　]*(?=[^\s\-‐–*])")
_KEPT_BULLET = re.compile(r"^(?:[①-⑳■□◆◇▶▼→⇒✓☑☐◉◯]|[(（][0-9０-９a-zA-Zア-ンあ-ん]{1,2}[)）]|[0-9０-９a-zA-Z]{1,2}[)）])")
_ORDERED = re.compile(r"^(\d{1,3})[.．](?:[\s　]+(?=\S)|(?=[^\s0-9０-９]))")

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


def _header_depth(rows: List[List[List[Cell]]]) -> int:
    """見出しの行数。

    先頭行に、縦に結合した見出し (「No」など) と横に結合した見出し (「予定」など) の両方が
    あれば、縦の結合が続くところまでを見出しとみなす。縦に結合していなくても、2行目が
    横に結合した見出しの下にだけあれば、2行とも見出しとみなす。
    """
    first = [cell for cells in rows[0] for cell in cells]
    if not first:
        return 1
    top = first[0].row
    bottom = max(cell.bottom for cell in first)
    if bottom == top and len(rows) > 2:
        wide = [cell for cell in first if cell.right > cell.col]
        second = [cell for cells in rows[1] for cell in cells]
        if wide and len(wide) < len(first) and all(any(w.col <= c.col <= w.right for w in wide) for c in second) and all(
            sum(w.col <= c.col <= w.right for c in second) > 1 for w in wide
        ):
            return 2
    if bottom == top or bottom > top + 2:
        return 1
    # 横の結合がなければ、左端の見出しが縦に結合されている場合だけ (日付と曜日の2段など)
    if not any(cell.right > cell.col and cell.bottom < bottom for cell in first) and (
        first[0].bottom < bottom or len(first) < 3 or any(cell.bottom > top for cell in first[1:])
    ):
        return 1
    depth = sum(1 for row in rows if any(top <= cell.row <= bottom for cells in row for cell in cells))
    return depth if depth < len(rows) else 1


def _starts_with_data(rows: List[List[List[Cell]]]) -> bool:
    """先頭行が見出しではなくデータと分かる表。「1」「2」…の連番や、すべての行の「□」が先頭行から始まる。"""
    for j in range(min(2, len(rows[0]))):
        values = [row[j][0].text.strip() for row in rows if row[j]]
        if not rows[0][j] or len(values) < 2:
            continue
        if (len(values) > 2 and values == [str(n) for n in range(1, len(values) + 1)]) or all(value in ("□", "■", "☐", "☑", "✓") for value in values):
            return True
    return False


def _fill_note(fills: List[str]) -> str:
    if len(fills) == 1:
        return f"※ {FILL_MARK} は塗りつぶしたセル"
    colors = "、".join(f"{FILL_MARK}{n}{f' = #{color}' if color else ''}" for n, color in enumerate(fills, 1))
    return f"※ {FILL_MARK} は塗りつぶしたセル。番号は色の違い（{colors}）"


def _slice(runs: Runs, start: int, end: int) -> Runs:
    result = []
    position = 0
    for text, strike in runs:
        part = text[max(0, start - position):max(0, end - position)]
        if part:
            result.append((part, strike))
        position += len(text)
    return result


class SheetRenderer:
    """1枚のシートのまとまりを Markdown にする。"""

    def __init__(
        self, opts: Dict[str, Any], footnotes: Footnotes, struck: Optional[Dict[Tuple[int, int], Runs]] = None,
        descriptions: Optional[Dict[str, str]] = None, colors: Optional[ColorNotes] = None,
    ) -> None:
        self.opts = opts
        self.struck = struck or {}
        self.descriptions = descriptions or {}  # 画像のパス → 代替テキスト
        self.struck_fonts: Dict[int, bool] = {}
        self.footnotes = footnotes
        self.table_number = 0
        self.font_size = 0.0
        self.colors = colors or ColorNotes([])

    def render(self, blocks: List[Block]) -> List[str]:
        """Markdown を、空行で区切るべき部分のリストとして返す。"""
        self.font_size = max(self.font_size, self._usual_font_size(blocks))
        self.colors.read(blocks)
        parts: List[str] = []
        for i, block in enumerate(blocks):
            if isinstance(block, ImageBlock):
                parts.append(self._images(block.paths))
            elif isinstance(block, DrawingBlock):
                parts.append(block.markdown)
            elif isinstance(block, TableBlock):
                before = blocks[i - 1] if i else None
                titled = isinstance(before, TextBlock) and block.top <= before.bottom + 2 and self._ends_with_title(before.lines)
                parts += self._table(block, titled)
            else:
                after = blocks[i + 1] if i + 1 < len(blocks) else None
                parts += self._text(block, isinstance(after, TableBlock) and after.top <= block.bottom + 2)
        return parts

    def closing_notes(self) -> List[str]:
        """シートの最後に置く説明。"""
        note = self.colors.text_note()
        return [note] if note else []

    # ------------------------------------------------------------------
    # セル
    # ------------------------------------------------------------------

    def _escape(self, text: str) -> str:
        # 数値はエスケープ不要で、付けると右寄せの判定から漏れる
        return text if numeric_like(text) else md_escape(text, self.opts["markdown_escape_level"])

    def _is_struck(self, source) -> bool:
        # cell.font は呼ぶたびに複製されて遅いため、書式の番号ごとに1回だけ調べる
        key = getattr(getattr(source, "_style", None), "fontId", None)
        if key is None:
            return False
        if key not in self.struck_fonts:
            self.struck_fonts[key] = bool(source.font.strike)
        return self.struck_fonts[key]

    def _decorated(self, cell: Cell, text: str) -> str:
        """文字列をエスケープし、取り消し線を付ける。"""
        runs = self.struck.get((cell.row, cell.col))
        if runs is None:
            runs = [(text, self._is_struck(cell.source))]
        elif "".join(run for run, _ in runs) != text:
            # 前後の空白や行頭の記号を除いて出力する場合は、その分だけ前後を縮める
            whole = "".join(run for run, _ in runs)
            start = whole.rfind(text)
            if start < 0:
                return self._escape(text)
            runs = _slice(runs, start, start + len(text))
        if not any(strike for _, strike in runs):
            return self._escape(text)
        parts = []
        for run, strike in runs:
            # 記号のすぐ内側に空白があると、取り消し線として扱われない
            body = run.strip()
            if not strike or not body:
                parts.append(self._escape(run))
                continue
            before, after = run[:len(run) - len(run.lstrip())], run[len(run.rstrip()):]
            parts.append(f"{self._escape(before)}~~{self._escape(body)}~~{self._escape(after)}")
        return "".join(parts)

    def _cell(self, cell: Cell, text: Optional[str] = None) -> str:
        """セルの値を、リンクを含めて1行の Markdown にする。text は表示する文字列の上書き。"""
        text = self._decorated(cell, cell.text if text is None else text)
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
        return "\n".join(f"![{md_escape(self.descriptions.get(path) or PurePosixPath(path).stem)}]({md_link_target(path)})" for path in paths)

    # ------------------------------------------------------------------
    # 表
    # ------------------------------------------------------------------

    def _table(self, block: TableBlock, titled: bool) -> List[str]:
        rows = block.rows
        self.table_number += 1
        parts = []
        skipped = 0
        # 先頭行が表の全幅に結合した1つのセルなら、表題とみなす
        first = [cell for cells in rows[0] for cell in cells]
        if len(rows) > 2 and first and all(cell is first[0] for cell in first) and len(rows[0]) > 1 and (
            first[0].col <= block.left and first[0].right >= block.right
        ):
            parts.append(f"### {self._cell(first[0])}")
            rows = rows[1:]
            skipped = 1
        elif not titled:
            parts.append(f"### Table {self.table_number}")

        truncated = False
        limit = self.opts["max_cells_per_table"]
        if len(rows) * len(rows[0]) > limit:
            rows = rows[:max(1, limit // len(rows[0]))]
            truncated = True

        header_detection, depth = self.opts["header_detection"], _header_depth(rows)
        if not header_detection or (depth == 1 and _starts_with_data(rows)):
            header_detection, depth = False, 0
        # まとめる見出しは _joined_header で作る。ここで作ると、リンクの脚注が二重になる
        joined = depth if depth > 1 else 0
        texts = [[""] * len(row) for row in rows[:joined]]
        texts += [["<br>".join(self._cell(cell) for cell in cells) for cells in row] for row in rows[joined:]]
        self._keep_indents(rows, texts)
        self._mark_merged(rows, block.numbers[skipped:], texts)
        if depth > 1:
            texts = [self._joined_header(rows, depth), *texts[depth:]]
        table = make_markdown_table(
            texts,
            header_detection=header_detection,
            align_detect=self.opts["align_detection"],
            align_threshold=self.opts["numbers_right_threshold"],
        )
        mermaid = self._mermaid(rows)
        if mermaid:
            parts.append(mermaid)
        if not mermaid or self.opts["mermaid_keep_source_table"]:
            parts.append(table)
        if block.fills:
            parts.append(_fill_note(block.fills))
        # 見出しにしない設定でも、1行目の色は項目名の飾りのことが多い
        note = self.colors.table_note(rows if _starts_with_data(rows) else rows[max(depth, 1):])
        if note:
            parts.append(note)
        if truncated:
            parts.append("_※ このテーブルは max_cells_per_table 制限により途中で打ち切られました。_")
        if block.images:
            parts.append(self._images(block.images))
        return parts

    def _keep_indents(self, rows: List[List[List[Cell]]], texts: List[List[str]]) -> None:
        """同じ列の文字に字下げの違いがあれば、階層を表すとみなし、全角の空白で残す。"""
        for j in range(len(rows[0])):
            indents = {
                i: self._cell_indent(row[j][0]) for i, row in enumerate(rows[1:], 1)
                if len(row[j]) == 1 and row[j][0].source is not None and not numeric_like(row[j][0].text)
            }
            levels = sorted(set(indents.values()))
            if 1 < len(levels) <= 6:
                for i, indent in indents.items():
                    if not texts[i][j].startswith("\u3000"):
                        texts[i][j] = "\u3000" * levels.index(indent) + texts[i][j]

    def _mark_merged(self, rows: List[List[List[Cell]]], numbers: List[int], texts: List[List[str]]) -> None:
        """縦に結合したセルの2行目以降に、空欄と区別するための「〃」を入れる。

        numbers は各行の、シートでの行番号。罫線のない表では空になる。
        """
        if self.opts["merge_policy"] != "top_left_only":
            return  # 値を繰り返して出力済み
        numbers = numbers or [min((cell.row for cells in row for cell in cells), default=0) for row in rows]
        for i, row in enumerate(rows):
            for j, cells in enumerate(row):
                bottom = max((cell.bottom for cell in cells), default=0)
                for below in range(i + 1, len(rows)):
                    if numbers[below] > bottom:
                        break
                    if not rows[below][j]:
                        texts[below][j] = DITTO

    def _joined_header(self, rows: List[List[List[Cell]]], depth: int) -> List[str]:
        """複数の行にまたがる見出しを「予定 / 担当」のように1行にまとめる。"""
        above = list({id(cell): cell for row in rows[:depth] for cells in row for cell in cells}.values())
        texts = {id(cell): self._cell(cell) for cell in above}
        header = []
        for i in range(len(rows[0])):
            # 左の列から続く結合セル (値を繰り返す設定のとき) は、列の位置の手掛かりにならない
            starts = [cell.col for row in rows for cell in row[i] if not (i and any(cell is left for left in row[i - 1]))]
            start = min(starts, default=0)
            names = [texts[id(cell)] for cell in above if cell.col <= start <= cell.right]
            header.append(" / ".join(dict.fromkeys(names)))
        return header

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

    @classmethod
    def _indent(cls, line: Line) -> Tuple[int, int]:
        """文章の始まる位置。列と、その中での字下げ。"""
        return line.col, cls._cell_indent(line.cells[0])

    @staticmethod
    def _cell_indent(cell: Cell) -> int:
        """先頭の空白とセルの書式による字下げ。"""
        source = cell.source
        value = getattr(source, "value", None)
        spaces = 0
        if isinstance(value, str):
            spaces = sum(2 if ch in "\u3000\t" else 1 for ch in value[:len(value) - len(value.lstrip())])
        alignment = getattr(source, "alignment", None)
        return spaces + 2 * int(getattr(alignment, "indent", None) or 0)

    def _can_be_title(self, line: Line) -> bool:
        text = self._plain(line)
        if any(hyperlink_info(cell.source) for cell in line.cells):
            return False  # 目次や参照先
        if len(line.cells) > 1 and line.cells[0].text.rstrip().endswith(("：", ":")):
            return False  # 「申請日：」と日付のような、項目名と値
        if len(line.cells) > 1 and all(re.search(r"[^：:][：:].", cell.text) for cell in line.cells):
            return False
        return len(text) <= _HEADING_LENGTH and "\n" not in text and not _TABLE_NOTE.match(text) and not text.endswith(_SENTENCE_END) and not (
            _BULLET.match(text) or text.startswith(("※", "*", "＊", "注", *CONTROL_MARKS))
        )

    def _ends_with_title(self, lines: List[Line]) -> bool:
        if len(lines) > 1 and _TABLE_NOTE.match(self._plain(lines[-1])):
            lines = lines[:-1]
        return self._can_be_title(lines[-1])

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
        # 「（単位：千円）」は表題ではなく、その前の行を表題とみなす
        if before_table and len(lines) > 1 and _TABLE_NOTE.match(self._plain(lines[-1])):
            return [*self._headings(lines[:-1], True), 0]
        # 表の直前にある短い文は、書式がなくても表題とみなす
        if before_table and not levels[-1] and not listed[-1] and self._can_be_title(lines[-1]):
            levels[-1] = next((level for level in reversed(levels) if level), 0) + 1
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
            len({self._indent(line) for line in lines}) > 1 and not any(bulleted)
            and not any(self._plain(line).endswith("。") for line in lines)
        )
        parts: List[str] = []
        paragraph: List[str] = []
        items: List[str] = []
        stack: List[Tuple[Tuple[int, int], int]] = []  # (始まる位置, 本文の字下げの幅)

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
                while stack and stack[-1][0] >= self._indent(line):
                    stack.pop()
                indent = stack[-1][1] if stack else 0
                marker, strip = bullet or ("- ", 0)
                text = self._line(line, strip)
                if not text[:1].isdigit():  # 「- 1) 」は、そのままで読める
                    text = _escape_line_start(text)
                items.append(" " * indent + marker + text)
                stack.append((self._indent(line), indent + len(marker)))
            elif stack and self._indent(line) > stack[-1][0]:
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
        if end - start == 1 and is_data_line(texts[start]):
            return None  # 「<氏名>」のような語句と区別できない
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
