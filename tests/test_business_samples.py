"""業務でよく使われる Excel のダミーを変換し、結果が変わっていないこと、値が欠けないことを確かめる。

変換結果を意図して変えたときは、次のコマンドで作り直し、差分を確認する。

    uv run python scripts/make_business_samples.py --expected
    uv run python scripts/make_more_business_samples.py --expected
"""
import re
from pathlib import Path

import openpyxl
import pytest

from excel2md import convert_to_markdown

SAMPLES = sorted((Path(__file__).parent / "fixtures" / "business").glob("*.xlsx"))


def convert(path):
    return convert_to_markdown(path, mermaid_enabled=True)["markdown"]


@pytest.mark.parametrize("path", SAMPLES, ids=lambda path: path.stem)
def test_output(path):
    def content(text):
        return [line for line in text.splitlines() if not line.startswith("- 仕様バージョン")]

    assert content(convert(path)) == content(path.with_suffix(".md").read_text(encoding="utf-8"))


@pytest.mark.parametrize("path", SAMPLES, ids=lambda path: path.stem)
def test_no_text_is_lost(path):
    def plain(text):
        return re.sub(r"[\s\\~]|<br>|^[-*・] ?", "", text.strip())

    markdown = plain(convert(path))
    missing = [
        line for ws in openpyxl.load_workbook(path) for row in ws.iter_rows() for cell in row
        if isinstance(cell.value, str) and not cell.value.startswith("=")
        for line in cell.value.splitlines() if plain(line) not in markdown
    ]
    assert missing == []
