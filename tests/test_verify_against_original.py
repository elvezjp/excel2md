"""CSV Markdownと原本の照合 (検証用メタデータ、excel2md-verify) のテスト。

仕様書参照: spec_appendix.md §C.7
"""
import datetime
import re
import sys
import zipfile

import openpyxl
import pytest
from openpyxl.comments import Comment

from excel2md import convert_to_markdown
from excel2md import runner as runner_module
from excel2md.verify_csv_markdown import main, update_metadata_section, verify_csv_markdown
from tests.test_drawing_shapes import line, make_book, shape  # noqa: F401


@pytest.fixture
def book(tmp_path):
    def make(cells, edit=None, replace=None, sheets=("表",)):
        """replace は、保存後のシートのXMLに行う置き換え (前, 後)。"""
        source, path = tmp_path / "source.xlsx", tmp_path / "book.xlsx"
        workbook = openpyxl.Workbook()
        workbook.active.title = sheets[0]
        for name in sheets[1:]:
            workbook.create_sheet(name)["A1"] = name
        for address, value in cells.items():
            workbook.active[address] = value
        if edit:
            edit(workbook)
        workbook.save(source)
        with zipfile.ZipFile(source) as src, zipfile.ZipFile(path, "w") as dst:
            for name in src.namelist():
                data = src.read(name).decode("utf-8", "surrogateescape")
                if replace and name in ("xl/worksheets/sheet1.xml", "xl/sharedStrings.xml"):
                    data = data.replace(*replace)
                dst.writestr(name, data.encode("utf-8", "surrogateescape"))
        return path
    return make


@pytest.fixture
def convert(tmp_path):
    def run(path, **options):
        return convert_to_markdown(str(path), csv_output_dir=str(tmp_path / "out"), **options)
    return run


def corrupt(result, before, after):
    """出力されたファイルを、照合の前に書き換える。"""
    with open(result["output_path"], encoding="utf-8") as f:
        content = f.read()
    assert before in content
    with open(result["output_path"], "w", encoding="utf-8") as f:
        f.write(content.replace(before, after, 1))
    return result["output_path"]


def errors(markdown):
    return [row.split("**: ", 1)[1] for row in markdown.splitlines() if row.startswith("- **エラー**: ")]


CELLS = {
    "B2": "項目", "C2": 'カンマ, と "引用符"', "D2": "改行\nあり", "B3": 1.5, "C3": True, "D3": "#N/A",
    "B4": datetime.datetime(2026, 4, 1), "C4": datetime.time(9, 30), "D4": 0.1 + 0.2, "B5": " 空白 ", "D5": 0,
}


class TestAfterConversion:
    def test_faithful_output_is_ok(self, book, convert):
        markdown = convert(book(CELLS))["markdown"]
        assert "- **検証ステータス**: OK" in markdown and errors(markdown) == []
        assert "- **照合した値**: 11" in markdown

    def test_backticks_only_row_does_not_close_the_code_block(self, book, convert):
        markdown = convert(book({"A1": "前", "A2": "```", "A3": "後"}))["markdown"]
        assert '```csv\n前\n"```"\n後\n```\n' in markdown
        assert "- **検証ステータス**: OK" in markdown

    @pytest.mark.parametrize("lost, message", [
        ("", "C3: 原本「True」、CSVは空"), ("False", "C3: 原本「True」、CSV「False」")])
    def test_wrong_value_is_reported_with_its_cell(self, book, convert, monkeypatch, capsys, lost, message):
        real = runner_module.extract_print_area_for_csv

        def broken(*args, **kwargs):
            rows = real(*args, **kwargs)
            rows[1][1] = lost
            return rows
        monkeypatch.setattr(runner_module, "extract_print_area_for_csv", broken)
        markdown = convert(book(CELLS))["markdown"]
        assert "- **検証ステータス**: FAILED" in markdown and errors(markdown) == [message]
        assert message in capsys.readouterr().err

    def test_sheet_that_failed_to_convert_is_reported(self, book, convert, monkeypatch):
        real = runner_module.extract_print_area_for_csv

        def broken(ws, *args, **kwargs):
            if ws.title == "二":
                raise ValueError("想定外")
            return real(ws, *args, **kwargs)
        monkeypatch.setattr(runner_module, "extract_print_area_for_csv", broken)
        markdown = convert(book(CELLS, sheets=("表", "二")))["markdown"]
        assert errors(markdown) == ["シートが出力されていない"]

    def test_formula_without_a_stored_result(self, book, convert):
        markdown = convert(book({"A1": 1, "B1": "=A1*2"}))["markdown"]
        assert errors(markdown) == ["B1: 数式の計算結果が原本に保存されていないため、値を出力できない"]

    def test_formula_resulting_in_an_empty_string_is_ok(self, book, convert):
        path = book({"A1": 1, "B1": "=A1"}, replace=('<c r="B1"><f>A1</f><v', '<c r="B1" t="str"><f>A1</f><v'))
        assert errors(convert(path)["markdown"]) == []

    def test_many_errors_are_counted(self, book, convert):
        markdown = convert(book({f"A{r}": f"=B{r}" for r in range(1, 31)}))["markdown"]
        assert len(errors(markdown)) == 21 and "ほか10件" in errors(markdown)[-1]
        assert "- **エラー数**: 30" in markdown

    def test_phonetic_guides_are_not_part_of_the_value(self, book, convert):
        path = book({"A1": "漢字"}, replace=("漢字</t>", '漢字</t><rPh sb="0" eb="2"><t>カンジ</t></rPh>'))
        assert errors(convert(path)["markdown"]) == []

    def test_iso_8601_dates(self, book, convert):
        cells = {"A1": datetime.datetime(2026, 4, 1, 9, 30), "A2": datetime.date(2026, 4, 1), "A3": datetime.time(9, 30)}
        path = book(cells, edit=lambda workbook: setattr(workbook, "iso_dates", True))
        assert b't="d"' in zipfile.ZipFile(path).read("xl/worksheets/sheet1.xml")
        markdown = convert(path)["markdown"]
        assert "- **検証ステータス**: OK" in markdown
        assert "日時の時刻を省いたセル1個: A1" in markdown

    def test_metadata_can_be_turned_off(self, book, convert):
        assert "検証用メタデータ\n" not in convert(book(CELLS), csv_include_metadata=False)["markdown"]


class TestInformationNotInTheOutput:
    def notes(self, markdown):
        return [row.split("**: ", 1)[1] for row in markdown.splitlines() if row.startswith("- **出力していない情報**: ")]

    def test_time_of_day(self, book, convert):
        path = book({"A1": datetime.datetime(2026, 4, 1, 9, 30), "A2": datetime.datetime(2026, 4, 1)})
        assert self.notes(convert(path)["markdown"]) == [
            "日時の時刻を省いたセル1個: A1（`--excel-number-format` を付けると、Excelの表示どおりに出力する）"]
        assert self.notes(convert(path, date_default_format="YYYY-MM-DD HH:mm")["markdown"]) == []

    def test_shapes_unless_mermaid_is_enabled(self, make_book, convert):  # noqa: F811
        path = make_book(shape(2, "A", 0, 0), shape(3, "B", 300, 0), line(4, 100, 20, 200, 0, 2, 3), cells={"A1": "図"})
        assert self.notes(convert(path)["markdown"]) == ["図形と線3個（`--mermaid-enabled` を付けると出力する）"]
        assert self.notes(convert(path, mermaid_enabled=True)["markdown"]) == []

    def test_comments(self, book, convert):
        def edit(workbook):
            workbook.active["A1"].comment = Comment("確認中", "担当")
        assert self.notes(convert(book({"A1": 1}, edit=edit))["markdown"]) == ["コメント1個"]


class TestStandalone:
    @pytest.mark.parametrize("options", [
        {}, {"mermaid_enabled": True}, {"merge_policy": "expand"}, {"hyperlink_mode": "inline"},
        {"hyperlink_mode": "text_only"}, {"csv_include_description": False}, {"strip_whitespace": False},
        {"date_default_format": "YYYY/MM/DD"}, {"max_sheet_count": 1}, {"split_by_sheet": True}])
    @pytest.mark.parametrize("sheets", [("表",), ("表", "検証用メタデータ")])
    def test_uses_the_settings_recorded_in_the_file(self, book, convert, options, sheets):
        def edit(workbook):
            workbook.active.merge_cells("B7:C8")
            workbook.active["B7"] = "結合"
            workbook.active["D7"].hyperlink = "https://example.com/a(b)"
            workbook.active["B7"].hyperlink = "https://example.com/"
        path = book(CELLS, edit=edit, sheets=sheets)
        result = convert(path, **options)
        assert "- **検証ステータス**: OK" in result["markdown"]
        assert verify_csv_markdown(str(path), result["output_path"])["validation"]["errors"] == []

    def test_used_range_of_read_only(self, book, convert):
        """read_only の使用範囲は、値のないセルも含めて保存されている範囲になる。"""
        path = book({"B2": 1, "C3": 2}, replace=('<dimension ref="B2:C3"', '<dimension ref="A1:D5"'))
        assert ",1,,\n" in convert(path, read_only=True)["markdown"]
        result = convert(path, read_only=True)
        assert "- **検証ステータス**: OK" in result["markdown"]
        assert verify_csv_markdown(str(path), result["output_path"])["validation"]["errors"] == []

    @pytest.mark.parametrize("before, after, message", [
        ("1.5,True", ",True", "B3: 原本「1.5」、CSVは空"),
        ("1.5,True", "15,True", "B3: 原本「1.5」、CSV「15」"),
        ("空白,,0", "空白,余計,0", "C5: 原本は空、CSV「余計」"),
        ("空白,,0\n", "", "原本は4行3列、CSVは3行3列"),
        ("# 表\n", "# 別名\n", "シートが出力されていない")])
    def test_changes_to_the_file_are_found(self, book, convert, before, after, message):
        path = book(CELLS)
        output = corrupt(convert(path), before, after)
        assert f"シート「表」 {message}" in verify_csv_markdown(str(path), output)["validation"]["errors"]

    def test_lost_links_and_images_are_found(self, tmp_path, book, convert):
        def edit(workbook):
            workbook.active["A1"].hyperlink = "https://example.com/"
        path = book({"A1": "仕様"}, edit=edit)
        output = corrupt(convert(path), "仕様 (https://example.com/)", "仕様")
        found = verify_csv_markdown(str(path), output)["validation"]["errors"]
        assert found == ["シート「表」 A1: リンク先が出力されていない「仕様」"]

    @pytest.mark.parametrize("before, after", [
        ("```csv\n表\n```", ""), ("```csv\n表\n```", "```csv\n表\n"),
    ])
    def test_lost_csv_block_of_a_split_file(self, tmp_path, before, after):
        workbook = openpyxl.Workbook()
        workbook.active.title = "表"
        workbook.active["A1"] = "表"
        workbook.create_sheet("別")["A1"] = "別"
        path = tmp_path / "book.xlsx"
        workbook.save(path)
        convert_to_markdown(str(path), csv_output_dir=str(tmp_path), split_by_sheet=True)
        output = next(p for p in tmp_path.glob("*.md") if "表" in p.name)
        assert verify_csv_markdown(str(path), str(output))["validation"]["status"] == "OK"
        content = output.read_text(encoding="utf-8")
        assert before in content
        output.write_text(content.replace(before, after), encoding="utf-8")
        assert verify_csv_markdown(str(path), str(output))["validation"]["errors"] == ["シート「表」 シートが出力されていない"]

    def test_changed_workbook_is_found(self, book, convert):
        result = convert(book(CELLS))
        path = book({**CELLS, "B3": 2.5, "F9": "追加"})
        found = " ".join(verify_csv_markdown(str(path), result["output_path"])["validation"]["errors"])
        assert "B3: 原本「2.5」、CSV「1.5」" in found and "原本は8行5列、CSVは4行3列" in found

    def test_updating_the_metadata_replaces_the_old_section(self, book, convert):
        path = book(CELLS, sheets=("検証用メタデータ", "二"))
        result = convert(path)
        update_metadata_section(result["output_path"], verify_csv_markdown(str(path), result["output_path"]))
        with open(result["output_path"], encoding="utf-8") as f:
            content = f.read()
        assert content.count("検証ステータス**: OK") == 1
        assert content.count("```csv") == 2

    @pytest.mark.parametrize("before, after, code", [("1.5", "1.5", 0), ("1.5", "9", 1)])
    def test_command_line(self, book, convert, monkeypatch, capsys, before, after, code):
        path = book(CELLS)
        output = corrupt(convert(path), before, after)
        monkeypatch.setattr(sys, "argv", ["excel2md-verify", str(path), output])
        with pytest.raises(SystemExit) as exit_info:
            main()
        assert exit_info.value.code == code
        assert ("B3: 原本「1.5」、CSV「9」" in capsys.readouterr().out) == bool(code)


def test_lost_image_link_is_found(tmp_path):
    from excel2md.config import ConversionConfig
    from excel2md.original_cells import OriginalSheet
    from excel2md.verify_csv_markdown import compare_sheet
    opts = ConversionConfig().to_opts_dict()
    sheet = OriginalSheet("図", images={(1, 2)})
    assert compare_sheet(sheet, [["", ""]], (1, 1, 1, 2), opts)["errors"] == ["B1: 画像のリンクがない"]
    assert compare_sheet(sheet, [["", "![Image at B1](a.png)"]], (1, 1, 1, 2), opts)["errors"] == []


def test_unreadable_print_area_is_noted(tmp_path):
    from excel2md.config import ConversionConfig
    from excel2md.original_cells import OriginalSheet
    from excel2md.verify_csv_markdown import compare_sheet
    opts = ConversionConfig().to_opts_dict()

    def notes(area):
        return compare_sheet(OriginalSheet("表", print_area=area), [[""]], (1, 1, 1, 1), opts)["notes"]
    assert "を読めない" in notes("OFFSET(表!$A$1,0,0,5,3)")[0]
    assert notes("表!$A:$D,表!$1:$3") == []
    assert notes("'a,b!c'!$A$1:$B$2,'a,b!c'!$D$1") == []


# ----------------------------------------------------------------------
# レビューで見つかった誤判定
# ----------------------------------------------------------------------

def rewrite(path, target, edit):
    """ZIPの中のファイルを書き換える。edit は (名前, 文字) を受け取り、(名前, 文字) を返す。"""
    with zipfile.ZipFile(path) as src:
        files = {name: src.read(name).decode("utf-8") for name in src.namelist()}
    with zipfile.ZipFile(target, "w") as dst:
        for name, data in files.items():
            dst.writestr(*edit(name, data))
    return target


@pytest.mark.parametrize("before, after", [
    ("123456789012345", "123456789012346"), ("4111111111111111", "4111111111111121"),
    ("0.123456789012345", "0.123456789012346"), ("3.14", "３.１４"),
])
def test_changed_digit_of_a_long_number_is_found(book, convert, before, after):
    source = book({"A1": "番号", "A2": 123456789012345, "A3": 4111111111111111, "A4": 0.123456789012345, "A5": 3.14})
    result = convert(source)
    assert "- **ステータス**: OK" in result["markdown"]
    assert verify_csv_markdown(str(source), corrupt(result, before, after))["validation"]["status"] == "FAILED"


def test_number_written_differently_is_the_same_value(book, convert):
    """Excelは 4.35 を 4.3499999999999996 と保存する。"""
    path = book({"A1": 4.35}, replace=("<v>4.35</v>", "<v>4.3499999999999996</v>"))
    assert "- **ステータス**: OK" in convert(path)["markdown"]


def test_image_on_a_number_or_in_a_file_with_a_wide_space():
    from excel2md.config import ConversionConfig
    from excel2md.original_cells import OriginalSheet, OriginalValue
    from excel2md.verify_csv_markdown import compare_sheet
    opts = ConversionConfig().to_opts_dict()
    sheet = OriginalSheet("図", images={(1, 1)}, values={(1, 1): OriginalValue("number", "4.3499999999999996")})
    assert compare_sheet(sheet, [["![4.35](a_images/b.png)"]], (1, 1, 1, 1), opts)["errors"] == []
    assert compare_sheet(sheet, [["![4.36](a_images/b.png)"]], (1, 1, 1, 1), opts)["errors"] != []
    for name in ("設計書　v1_images/図_img_1.png", "a\u00a0b_images/c.png"):
        assert compare_sheet(sheet, [[f"![4.35]({name})"]], (1, 1, 1, 1), opts)["errors"] == []


def test_shared_strings_under_another_name(tmp_path, book, convert):
    def edit(name, data):
        return name.replace("sharedStrings", "SharedStrings"), data.replace("sharedStrings.xml", "SharedStrings.xml")
    path = rewrite(book({"A1": "項目", "A2": "値"}), tmp_path / "renamed.xlsx", edit)
    markdown = convert(path)["markdown"]
    assert "- **ステータス**: OK" in markdown and "- **照合した値**: 2" in markdown


def test_number_format_of_conditional_formatting_is_not_the_cell_format(tmp_path, book, convert):
    def number_format(workbook):
        workbook.active["A1"].number_format = "0.00_ "

    def edit(name, data):
        if name == "xl/styles.xml":
            assert '<numFmt numFmtId="164"' in data
            data = re.sub(r"<dxfs[^>]*/>|</styleSheet>", lambda m: (
                '<dxfs count="1"><dxf><numFmt numFmtId="164" formatCode="yyyy/mm/dd"/></dxf></dxfs>'
                + ("" if m[0].startswith("<dxfs") else m[0])), data, count=1)
        return name, data
    path = rewrite(book({"A1": 1234.5}, edit=number_format), tmp_path / "dxf.xlsx", edit)
    markdown = convert(path)["markdown"]
    assert "- **ステータス**: OK" in markdown and "1234.5" in markdown


def test_escaped_control_characters_are_noted(book, convert):
    markdown = convert(book({"A1": "a_x000D_\nb", "A2": "c"}))["markdown"]
    assert "- **ステータス**: OK" in markdown
    assert "`_x000D_` の形の文字をそのまま出力しているセル1個（Excelの画面には表示されない）: A1" in markdown


def test_large_number_with_a_date_format_written_as_an_exponent(book, convert):
    def date_format(workbook):
        workbook.active["A1"].number_format = "yyyy/m/d"
    path = book({"A1": 5}, edit=date_format, replace=("<v>5</v>", "<v>1E+20</v>"))
    markdown = convert(path)["markdown"]
    assert "100000000000000000000" in markdown and "- **ステータス**: OK" in markdown
