"""CSV Markdownの先頭のYAMLのテスト。仕様書参照: spec.md §3.2.1、spec_appendix.md §C.11"""
import datetime
import hashlib
import sys

import openpyxl
import pytest
import yaml
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment

from excel2md import __version__, convert_to_markdown
from excel2md.verify_csv_markdown import main, verify_csv_markdown

NAME = '"項目" - #1,\u2028é\x85'  # YAMLで特別な意味を持つ文字を含むシート名


@pytest.fixture
def path(tmp_path):
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = NAME
    sheet["B3"], sheet["C4"] = "項目", "---"
    sheet["B3"].comment = Comment("メモ", "a")
    workbook.create_sheet("条件")["A1"] = "値"
    chart = BarChart()
    chart.add_data(Reference(sheet, min_col=2, min_row=3))
    workbook.create_chartsheet("グラフ").add_chart(chart)
    path = tmp_path / "設計書.xlsx"
    workbook.save(path)
    return path


def convert(path, tmp_path, **options):
    result = convert_to_markdown(str(path), csv_output_dir=str(tmp_path / "out"), csv_front_matter=True, **options)
    return result["output_path"], result["markdown"]


def read(markdown):
    assert markdown.startswith("---\n")
    front, body = markdown[4:].split("\n---\n\n", 1)
    assert body.startswith("# ")
    return yaml.safe_load(front), body


def edit(path, change):
    with open(path, encoding="utf-8") as file:
        text = file.read()
    with open(path, "w", encoding="utf-8") as file:
        file.write(change(text))


def test_contents(path, tmp_path):
    output, markdown = convert(path, tmp_path)
    front, _ = read(markdown)
    times = [datetime.datetime.fromisoformat(front[key].pop("at")) for key in ("generated", "verified")]
    assert all(time.utcoffset() is not None for time in times)
    assert front == {
        "source": {"file": "設計書.xlsx", "sha256": hashlib.sha256(path.read_bytes()).hexdigest()},
        "generated": {"by": f"excel2md/{__version__}"},
        "sheets": [{"name": NAME, "range": "B3:C4"}, {"name": "条件", "range": "A1:A1"}],
        "sheets_not_converted": ["グラフ"],
        "verified": {"by": f"excel2md-verify/{__version__}", "status": "OK", "sheets_with_errors": [],
                     "sheets_with_omissions": [NAME]},
    }
    result = verify_csv_markdown(str(path), output)
    assert result["validation"]["status"] == "OK" and not result["source_changed"]


def test_off_by_default(path, tmp_path):
    assert convert_to_markdown(str(path), csv_output_dir=str(tmp_path / "out"))["markdown"].startswith("# ")


@pytest.mark.parametrize("options", [{}, {"split_by_sheet": True}])
def test_the_rest_is_the_same_without_repeating_the_file_information(path, tmp_path, options):
    _, body = read(convert(path, tmp_path, **options)[1])
    plain = convert_to_markdown(str(path), csv_output_dir=str(tmp_path / "plain"), **options)["markdown"]
    left = [line for line in plain.splitlines() if line not in body.splitlines() and "生成日時**" not in line]
    if options:
        assert [line.split(":")[0] for line in left] == ["- 仕様バージョン", "- 元ファイル"]
    else:
        assert [line.split(":")[0] for line in left] == [
            "### ファイル情報", "- 元のExcelファイル名", "- シート数", "- 生成日時"]


def test_without_verification(path, tmp_path):
    """照合していないファイルには、verified を書かない。"""
    front, body = read(convert(path, tmp_path, csv_include_metadata=False)[1])
    assert "verified" not in front and front["sheets"]
    assert "検証ステータス**" not in body


def test_sheets_beyond_the_limit_are_listed(path, tmp_path):
    front, _ = read(convert(path, tmp_path, max_sheet_count=1)[1])
    assert [sheet["name"] for sheet in front["sheets"]] == [NAME]
    assert front["sheets_not_converted"] == ["条件", "グラフ"]


def run_verify(monkeypatch, *arguments):
    monkeypatch.setattr(sys, "argv", ["excel2md-verify", *map(str, arguments)])
    with pytest.raises(SystemExit) as exit_info:
        main()
    return exit_info.value.code


def test_update_metadata_replaces_the_result(path, tmp_path, monkeypatch):
    output, before = convert(path, tmp_path)
    edit(output, lambda text: text.replace("```csv\n値\n", "```csv\n別の値\n"))
    assert run_verify(monkeypatch, path, output, "--update-metadata") == 1
    with open(output, encoding="utf-8") as file:
        front, body = read(file.read())
    old = read(before)[0]
    assert front["verified"]["status"] == "FAILED"
    assert front["verified"]["sheets_with_errors"] == ["条件"]
    assert {**front, "verified": 0} == {**old, "verified": 0}
    assert body.count("## 検証用メタデータ\n") == 1


def test_a_changed_source_is_reported(path, tmp_path, monkeypatch, capsys):
    """値が同じでも、変換したときのファイルでなければ知らせる。"""
    output, _ = convert(path, tmp_path)
    workbook = openpyxl.load_workbook(path)
    workbook["条件"]["A1"].font = openpyxl.styles.Font(bold=True)
    workbook.save(path)
    assert run_verify(monkeypatch, path, output, "--update-metadata") == 0
    assert "原本の変更: " in capsys.readouterr().out
    with open(output, encoding="utf-8") as file:
        assert "- **原本の変更**: " in file.read()


@pytest.mark.parametrize("old, new", [
    ('range: "B3:C4"', 'range: "A1:B2"'),
    ('range: "A1:A1"\n', 'range: "A1:A1"\n  - name: "ないシート"\n    range: "A1:A1"\n'),
    ('  - name: "条件"\n    range: "A1:A1"\n', ""),
])
def test_wrong_sheets_are_found(path, tmp_path, old, new):
    output, markdown = convert(path, tmp_path)
    assert old in markdown
    edit(output, lambda text: text.replace(old, new))
    assert verify_csv_markdown(str(path), output)["validation"]["errors"] == ["先頭のYAMLにあるシートの名前か範囲が違う"]
