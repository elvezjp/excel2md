"""excel2md-verify のテスト。"""
import json

import openpyxl
import pytest

from excel2md import convert_to_markdown
from excel2md.verify_markdown import main, verify_markdown

from .test_business_samples import SAMPLES

BUSINESS = SAMPLES[0].parent


@pytest.fixture
def book(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "一覧"
    for row in (["No", "品名", "数量"], [1, "りんご", 10], [2, "りんご", 1], [3, "a|b *c*", "・箇条書き"]):
        ws.append(row)
    ws["A6"] = "1.概要"
    ws["A7"] = "・説明\n２行目"
    wb.create_sheet("別紙")["B2"] = "補足"
    wb.save(tmp_path / "a.xlsx")
    return tmp_path / "a.xlsx"


def run(book, *names, options=()):
    with pytest.raises(SystemExit) as stop:
        main([str(book), *(str(book.parent / name) for name in names), *options])
    return stop.value.code


@pytest.mark.parametrize("options", [
    {}, {"mermaid_enabled": True}, {"csv_markdown_enabled": True}, {"split_by_sheet": True, "hyperlink_mode": "both"},
    {"markdown_escape_level": "minimal", "hidden_policy": "exclude"}, {"merge_policy": "expand", "value_mode": "both"},
], ids=str)
@pytest.mark.parametrize("path", SAMPLES, ids=lambda path: path.stem)
def test_samples_are_ok(tmp_path, path, options):
    result = convert_to_markdown(path, tmp_path / "out.md", **options)
    verified = verify_markdown(path, [tmp_path / name for name in result["documents"]], options)
    assert verified["validation"] == {"status": "OK", "errors": [], "skipped": []}


@pytest.mark.parametrize("csv", [False, True])
@pytest.mark.parametrize("old, new, place", [
    ("りんご", "", "りんご"), ("10", "1", "C2"), ("補足", "", "B2"), ("概要", "", "A6"),
])
def test_missing_values_are_found(book, csv, old, new, place):
    out = book.parent / "a.md"
    text = convert_to_markdown(book, out, csv_markdown_enabled=csv, csv_include_metadata=False, csv_include_description=False)["markdown"]
    assert verify_markdown(book, out)["validation"]["status"] == "OK"
    out.write_text(text.replace(old, new, 1), encoding="utf-8")
    [error] = verify_markdown(book, out)["validation"]["errors"]
    assert "1 value(s) not found" in error and place in error


def test_missing_sheet_and_row(book, capsys):
    out = book.parent / "a.md"
    text = convert_to_markdown(book, out)["markdown"]
    out.write_text(text[:text.index("## 別紙")], encoding="utf-8")
    assert run(book, "a.md") == 1
    assert "Sheet '別紙' exists in Excel but not in the Markdown" in capsys.readouterr().out


def test_split_output(book, capsys):
    convert_to_markdown(book, book.parent / "a.md", split_by_sheet=True)
    names = sorted(path.name for path in book.parent.glob("*.md"))
    assert run(book, *names) == 0
    assert "Not checked" not in capsys.readouterr().out
    assert run(book, "a_一覧.md") == 0
    assert "Not checked (not in this file): 別紙" in capsys.readouterr().out


def test_missing_image_file(tmp_path):
    path = BUSINESS.parents[2] / "docs" / "examples" / "test_standard.xlsx"
    convert_to_markdown(path, tmp_path / "a.md")
    assert verify_markdown(path, tmp_path / "a.md")["validation"]["status"] == "OK"
    image = next((tmp_path / "a_images").iterdir())
    image.unlink()
    assert any(image.name in error for error in verify_markdown(path, tmp_path / "a.md")["validation"]["errors"])


def test_conversion_options(book, capsys):
    wb = openpyxl.load_workbook(book)
    wb["一覧"].row_dimensions[2].hidden = True
    wb.save(book)
    convert_to_markdown(book, book.parent / "a.md", hidden_policy="exclude")
    assert run(book, "a.md") == 1
    assert run(book, "a.md", options=["--hidden-policy", "exclude"]) == 0
    (book.parent / "c.json").write_text(json.dumps({"hidden_policy": "exclude"}), encoding="utf-8")
    assert run(book, "a.md", options=["--config", str(book.parent / "c.json")]) == 0
    (book.parent / "c.json").write_text(json.dumps({"hiden": 1}), encoding="utf-8")
    capsys.readouterr()
    assert run(book, "a.md", options=["--config", str(book.parent / "c.json")]) == 2
    assert "hiden" in capsys.readouterr().err


def test_metadata_is_updated_only_in_csv(book, capsys):
    out = book.parent / "a.md"
    convert_to_markdown(book, out, csv_markdown_enabled=True)
    assert run(book, "a.md", options=["--update-metadata"]) == 0
    text = out.read_text(encoding="utf-8")
    assert text.count("\n## 検証用メタデータ\n") == 1 and "**検証ステータス**: OK" in text
    assert run(book, "a.md") == 0
    convert_to_markdown(book, out)
    assert run(book, "a.md", options=["--update-metadata"]) == 2


def test_missing_file_is_an_error(book, capsys):
    assert run(book, "none.md") == 2
    assert "[ERROR]" in capsys.readouterr().err


def test_joined_headers_with_repeated_merged_values(tmp_path):
    result = convert_to_markdown(BUSINESS / "accounting.xlsx", merge_policy="expand")["markdown"]
    assert "| 部門 | 2024年度 / 上期 | 2024年度 / 下期 | 2025年度 / 上期 | 2025年度 / 下期 | 増減率 |" in result
