"""設計書風のサンプルを通して、内容と並び順が保たれることを確かめる。"""
from pathlib import Path

import pytest

from excel2md import convert_to_markdown

EXAMPLES = Path(__file__).resolve().parent.parent / "docs" / "examples"


@pytest.fixture(scope="module")
def markdown():
    return convert_to_markdown(EXAMPLES / "test_design.xlsx", csv_markdown_enabled=False, mermaid_enabled=True)["markdown"]


def test_matches_the_published_example(markdown):
    def content(text):
        return [line for line in text.splitlines() if not line.startswith("- 仕様バージョン")]

    published = (EXAMPLES / "output-design" / "test_design.md").read_text(encoding="utf-8")
    assert content(markdown) == content(published)


def test_drawings_are_placed_in_their_sections(markdown):
    order = [
        "### 1. 概要", "### 2. 画面レイアウト", "**図形**", "必須項目がそろうと押せる", "### 3. 項目定義",
        "| 1 | 顧客コード |", "### 4. 補足", "### 処理の流れ", "```mermaid", "※ 在庫の確認は", "### 受注（ORDERS）",
    ]
    positions = [markdown.index(text) for text in order]
    assert positions == sorted(positions)


def test_callouts_and_labels(markdown):
    assert "- Z20（Q21 「登録」 への吹き出し）: 必須項目がそろうと押せる" in markdown
    assert '__3 -->|"はい"| __4' in markdown
    assert '__4 -->|"書き込み"| __5' in markdown
