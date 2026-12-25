# -*- coding: utf-8 -*-
"""Markdown table formatting utilities.

仕様書参照: §4.3 テーブル形式判定フロー、§6 Markdown生成規約
"""

import re

from .cell_utils import numeric_like

_CODE_KEYWORD = re.compile(
    r"\b(?:public|private|protected|class|interface|import|package|static|final|void|return|if|else|for|while|switch"
    r"|case|try|catch|throw|throws|extends|implements|def|function|var|let|const|async|await|namespace|using|struct|enum)\b",
    re.IGNORECASE | re.ASCII,
)
_SQL = re.compile(
    r"(?:SELECT|INSERT INTO|UPDATE|DELETE FROM|CREATE (?:TABLE|INDEX|VIEW)|ALTER TABLE|FROM|WHERE|(?:LEFT |RIGHT |INNER |OUTER )*JOIN"
    r"|VALUES|ORDER BY|GROUP BY|HAVING|UNION(?: ALL)?)\b|(?:ON|AND|OR|SET)\b[\x00-\x7f]*$", re.ASCII
)
_CODE_SYMBOLS = ("{", "}", ";", "//", "/*", "*/")
_URL = re.compile(r"\b[a-z][a-z0-9+.-]*://\S*", re.IGNORECASE)


def is_source_code(text: str) -> bool:
    """1行の文字列がソースコードらしいかどうか。"""
    text = _URL.sub("", text or "").strip()  # URL の // をコメントとみなさない
    if re.match(r"@(?:[A-Z]\w*|[A-Za-z_][\w.]*\()", text, re.ASCII):
        return True  # アノテーション
    if _SQL.match(text):
        return True
    symbols = sum(symbol in text for symbol in _CODE_SYMBOLS)
    return symbols >= 2 or (symbols == 1 and bool(_CODE_KEYWORD.search(text)))

def is_code_block(md_rows) -> bool:
    """Check if rows appear to be a code block."""
    if not md_rows:
        return False

    code_lines = []
    is_code = False

    for row in md_rows:
        if not row:
            if is_code:
                code_lines.append("")
            continue

        # Get the first non-empty cell value
        row_text = ""
        for val in row:
            if val and str(val).strip():
                row_text = str(val).strip()
                break

        if row_text and is_source_code(row_text):
            code_lines.append(row_text)
            is_code = True
        elif is_code and row_text:
            # If we've started a code block, continue collecting lines
            code_lines.append(row_text)
        elif is_code and not row_text:
            # Empty line in code block - preserve it
            code_lines.append("")

    # If we detected code, return True
    return is_code and len(code_lines) > 0

def detect_code_language(lines: list) -> str:
    """Detect programming language from code lines."""
    if not lines:
        return ""

    # Combine all lines for analysis
    combined = " ".join(lines).lower()

    if re.match(r"(?:select|insert into|update|delete from|create|alter table|with)\b", combined.strip()):
        return "sql"

    # Java indicators
    if any(kw in combined for kw in ['public class', 'private class', 'import java', '@override', '@annotation']):
        return "java"

    # Python indicators
    if any(kw in combined for kw in ['def ', 'import ', 'from ', 'if __name__', 'class ']) and ':' in combined:
        return "python"

    # JavaScript indicators
    if any(kw in combined for kw in ['function ', 'const ', 'let ', 'var ', '=>', 'export ', 'import ']):
        return "javascript"

    # C# indicators
    if any(kw in combined for kw in ['namespace ', 'using ', 'public class', '[attribute']):
        return "csharp"

    # C/C++ indicators
    if any(kw in combined for kw in ['#include', 'int main', 'printf', 'cout']):
        return "c"

    return ""

def build_code_block_from_rows(md_rows):
    """Build code block from rows if they look like source code; otherwise return None."""
    if not md_rows:
        return None

    code_lines = []
    is_code_block = False

    for row in md_rows:
        if not row:
            if is_code_block:
                # Empty line in code block - preserve it
                code_lines.append("")
            continue

        # Get the first non-empty cell value
        row_text = ""
        for val in row:
            if val and val.strip():
                row_text = val.strip()
                break

        if row_text and is_source_code(row_text):
            code_lines.append(row_text)
            is_code_block = True
        elif is_code_block and row_text:
            # If we've started a code block, continue collecting lines
            # even if they don't match code patterns (might be continuation)
            code_lines.append(row_text)
        elif is_code_block and not row_text:
            # Empty line in code block - preserve it
            code_lines.append("")

    if is_code_block and code_lines:
        language = detect_code_language(code_lines)
        code_block = "```" + (language if language else "") + "\n"
        code_block += "\n".join(code_lines)
        code_block += "\n```"
        return code_block

    return None


def choose_header_row_heuristic(md_rows):
    """Pick header row using simple heuristics:
    - First row with >=50% non-empty AND less numeric_ratio than next row.
    - Fallback: first non-empty row.
    """
    if not md_rows:
        return None
    def numeric_ratio(row):
        vals = [x for x in row if (x or "").strip()]
        if not vals:
            return 0.0
        nums = sum(1 for v in vals if numeric_like(v))
        return nums/len(vals)
    first_nonempty = None
    for i, row in enumerate(md_rows[:3]):  # peek first up to 3 rows
        nonempty = sum(1 for v in row if (v or "").strip())
        if first_nonempty is None and nonempty>0:
            first_nonempty = i
        if nonempty >= max(1, len(row)//2):
            r_this = numeric_ratio(row)
            r_next = numeric_ratio(md_rows[i+1]) if i+1 < len(md_rows) else 1.0
            if r_this < r_next:  # header tends to be less numeric than data
                return i
    return first_nonempty if first_nonempty is not None else None

def detect_right_align(col_vals, threshold=0.8):
    """Detect if column should be right-aligned based on numeric ratio."""
    if not col_vals:
        return False
    non_empty = [v for v in col_vals if (v or "").strip()]
    if not non_empty:
        return False
    numeric_count = sum(1 for v in non_empty if numeric_like(str(v).lstrip("△▲")))
    return (numeric_count / len(non_empty)) >= threshold

def make_markdown_table(md_rows, header_detection=True, align_detect=True, align_threshold=0.8):
    """行のリストから GFM テーブルを作る。

    header_detection が True なら先頭行を、"heuristic" なら先頭行が見出しらしい場合だけ
    先頭行をヘッダーにする。GFM はヘッダーのないテーブルを表せないため、ヘッダーに
    しない場合は空のヘッダー行を置く。
    """
    if not md_rows:
        return ""

    # Remove completely empty columns
    if md_rows:
        cols = len(md_rows[0])
        non_empty_cols = []
        for c in range(cols):
            # Check if column has any non-empty cell
            has_data = any((row[c] if c < len(row) else "").strip() for row in md_rows)
            if has_data:
                non_empty_cols.append(c)

        # Filter rows to only include non-empty columns
        if non_empty_cols:
            md_rows = [[row[c] if c < len(row) else "" for c in non_empty_cols] for row in md_rows]
        else:
            return ""  # All columns are empty

    header = None
    data = md_rows
    if header_detection == "heuristic":
        header_detection = choose_header_row_heuristic(md_rows) == 0
    if header_detection and any((cell or "").strip() for cell in md_rows[0]):
        header = md_rows[0]
        data = md_rows[1:]
    cols = len(header) if header else len(md_rows[0])
    aligns = []
    if align_detect:
        for c in range(cols):
            col_vals = [row[c] for row in data if c < len(row)]
            right = detect_right_align(col_vals, threshold=align_threshold)
            aligns.append("---:" if right else "---")
    else:
        aligns = ["---"] * cols
    lines = []
    lines.append("| " + " | ".join(header or [""] * cols) + " |")
    lines.append("| " + " | ".join(aligns) + " |")
    for row in data:
        if len(row) < cols:
            row = row + [""] * (cols - len(row))
        lines.append("| " + " | ".join(row) + " |")
    return "\n".join(lines)
