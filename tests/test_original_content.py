"""原本の内容が、別の値に置き換わったり、知らせずに落ちたりしないことのテスト。

仕様書参照: spec.md §3.2.1、§6.3、spec_appendix.md §C.7、§C.8
"""
import datetime
import zipfile

import openpyxl
import pytest

from excel2md import convert_to_markdown
from excel2md.verify_csv_markdown import verify_csv_markdown
from tests.test_print_areas_and_images import PNG, picture
from tests.test_drawing_shapes import NS, REL

SHEET = "xl/worksheets/sheet1.xml"


def rewrite(path, edits, added=()):
    """ブックの中のXMLの一部を置き換え、ファイルを加える。"""
    with zipfile.ZipFile(path) as source:
        files = {name: source.read(name) for name in source.namelist()}
    for name, old, new in edits:
        assert old.encode() in files[name]
        files[name] = files[name].replace(old.encode(), new.encode(), 1)
    files.update(added)
    with zipfile.ZipFile(path, "w") as target:
        for name, content in files.items():
            target.writestr(name, content)


@pytest.fixture
def book(tmp_path):
    def make(cells, edits=(), added=(), **attributes):
        workbook = openpyxl.Workbook()
        for address, value in cells.items():
            workbook.active[address] = value
        for name, value in attributes.items():
            setattr(workbook.active, name, value)
        path = tmp_path / "設計.xlsx"
        workbook.save(path)
        rewrite(path, edits, added)
        return path
    return make


@pytest.fixture
def convert(tmp_path):
    def run(path, status="OK", **options):
        result = convert_to_markdown(str(path), csv_output_dir=str(tmp_path / "out"), **options)
        verified = verify_csv_markdown(str(path), result["output_path"])
        assert verified["validation"]["status"] == status, verified
        assert f"- **検証ステータス**: {status}" in result["markdown"]
        rows = result["markdown"].split("```csv\n")[1].split("\n```")[0].splitlines()
        return rows, verified["sheets"][0]["notes"]
    return run


def add_picture(path, anchor):
    head = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    with zipfile.ZipFile(path) as source:
        name = "xl/worksheets/_rels/sheet1.xml.rels"
        existing = source.read(name).decode() if name in source.namelist() else head + "</Relationships>"
    rewrite(path, [], {
        name: existing.replace("</Relationships>", f'<Relationship Id="rIdD" Type="{REL}/drawing" '
                                                   'Target="../drawings/drawing1.xml"/></Relationships>'),
        "xl/drawings/_rels/drawing1.xml.rels":
            f'{head}<Relationship Id="rId1" Type="{REL}/image" Target="../media/image1.png"/></Relationships>',
        "xl/drawings/drawing1.xml": f"<xdr:wsDr {NS}>{anchor}</xdr:wsDr>",
        "xl/media/image1.png": PNG})


def at(column, row):
    return (f"<xdr:oneCellAnchor><xdr:from><xdr:col>{column}</xdr:col><xdr:row>{row}</xdr:row></xdr:from>"
            f"{picture('rId1')}</xdr:oneCellAnchor>")


@pytest.mark.parametrize("number", [20260401, 3000000.5])
@pytest.mark.parametrize("options", [{}, {"excel_number_format": True}])
def test_number_too_large_for_a_date_is_kept(book, convert, number, options):
    """20260401 のような値に日付の書式が付いていても、#VALUE! にしない。"""
    path = book({"A1": 1})
    workbook = openpyxl.load_workbook(path)
    workbook.active["A1"].value = number
    workbook.active["A1"].number_format = "yyyy/m/d"
    workbook.save(path)
    assert convert(path, **options)[0] == [str(number)]


def test_link_keeps_the_part_after_the_hash(book, convert):
    path = book({"A1": "仕様"})
    workbook = openpyxl.load_workbook(path)
    workbook.active["A1"].hyperlink = "https://example.com/p"
    workbook.active["A1"].hyperlink.location = "sec2"
    workbook.save(path)
    assert convert(path)[0] == ["仕様 (https://example.com/p#sec2)"]
    assert convert(path, hyperlink_mode="inline")[0] == ["[仕様](https://example.com/p#sec2)"]


def test_wrong_link_target_is_found(book, convert, tmp_path):
    path = book({"A1": "仕様"})
    workbook = openpyxl.load_workbook(path)
    workbook.active["A1"].hyperlink = "https://example.com/p"
    workbook.save(path)
    convert(path)
    output = tmp_path / "out" / "設計_csv.md"
    output.write_text(output.read_text(encoding="utf-8").replace("example.com/p", "example.com/q"), encoding="utf-8")
    assert verify_csv_markdown(str(path), str(output))["validation"]["status"] == "FAILED"


def test_link_over_empty_cells_does_not_invent_text(book, convert):
    path = book({"A1": "目次", "D1": "終"}, [(SHEET, "<pageMargins", '<hyperlinks><hyperlink ref="A1:B1" '
                'location="Sheet!A5" display="別の文字"/></hyperlinks><pageMargins')])
    assert convert(path)[0] == ["目次 (→Sheet!A5),(→Sheet!A5),,終"]
    assert convert(path, hyperlink_mode="text_only")[0] == ["目次,,,終"]


def test_text_equal_to_its_link_is_kept(book, convert):
    path = book({"A1": "https://example.com/"})
    workbook = openpyxl.load_workbook(path)
    workbook.active["A1"].hyperlink = "https://example.com/"
    workbook.save(path)
    assert convert(path)[0] == ["https://example.com/ (https://example.com/)"]


def test_link_of_a_cell_with_an_image_is_reported(book, convert):
    path = book({"A1": "ロゴ", "B1": "x"})
    workbook = openpyxl.load_workbook(path)
    workbook.active["A1"].hyperlink = "https://example.com/"
    workbook.save(path)
    add_picture(path, at(0, 0))
    assert convert(path)[1] == ["画像のあるセルのリンク先1個: A1（https://example.com/）"]


def test_picture_without_a_cell_is_reported(book, convert):
    path = book({"A1": "x"})
    add_picture(path, f'<xdr:absoluteAnchor><xdr:pos x="0" y="0"/>{picture("rId1")}</xdr:absoluteAnchor>')
    assert convert(path)[1] == ["置き場所がセルで決まっていない画像1個"]


def test_image_cell_is_not_reported_as_a_mismatch(book, convert):
    path = book({"A1": "1,234"})
    add_picture(path, at(0, 0))
    assert convert(path, numeric_thousand_sep="remove")[0][0].startswith('"![1,234](')
    path = book({"A1": 20260401})
    workbook = openpyxl.load_workbook(path)
    workbook.active["A1"].number_format = "yyyy/m/d"
    workbook.save(path)
    add_picture(path, at(0, 0))
    assert "![20260401](" in convert(path)[0][0]
    path = book({"A1": "ロゴ", "C1": "x"})
    workbook = openpyxl.load_workbook(path)
    workbook.active.merge_cells("A1:B1")
    workbook.save(path)
    add_picture(path, at(1, 0))
    assert "![Image at B1](" in convert(path, merge_policy="expand")[0][0]


def test_print_area_without_cells_is_reported(book, convert):
    rows, notes = convert(book({"A1": "表", "B2": "x"}, print_area="F20:G30"))
    assert rows == ["表,", ",x"]
    assert notes == ["印刷領域 `'Sheet'!$F$20:$G$30` にセルがないため、シートの使用範囲を出力していること"]


@pytest.mark.parametrize("print_area", [None, "A1:B1"])
def test_read_only_without_the_size_of_the_sheet(book, convert, print_area):
    path = book({"A1": "表", "B2": "x"}, print_area=print_area)
    with zipfile.ZipFile(path) as archive:
        xml = archive.read(SHEET).decode()
    rewrite(path, [(SHEET, xml[xml.index("<dimension"):xml.index("/>", xml.index("<dimension")) + 2], "")])
    assert convert(path, read_only=True)[0] == (["表,"] if print_area else ["表,", ",x"])


@pytest.mark.parametrize("number_format,expected", [
    ("#,##0_);(#,##0)", "-1,234"), ("#,##0_);[Red](#,##0)", "-1,234"),
    ("#,##0.00_);[Red](#,##0.00)", "-1,234.00"), (r"#,##0_);[Red]\(#,##0\)", "(1,234)"),
    ('"$"#,##0_);[Red]("$"#,##0)', "¥-1,234"), ('"¥"#,##0;[Red]"¥"-#,##0', "¥-1,234"),
])
def test_negative_numbers_of_builtin_formats(book, convert, number_format, expected):
    """番号だけで保存された桁区切りは、日本語環境では負の数に - が付く。"""
    path = book({"A1": -1234})
    workbook = openpyxl.load_workbook(path)
    workbook.active["A1"].number_format = number_format
    workbook.save(path)
    assert convert(path, excel_number_format=True)[0] == [f'"{expected}"']


def test_builtin_minutes_and_seconds(book, convert):
    path = book({"A1": 0.0038194444})  # 5分30秒
    workbook = openpyxl.load_workbook(path)
    workbook.active["A1"].number_format = "mmss.0"
    workbook.save(path)
    assert convert(path, excel_number_format=True)[0] == ["05:30.0"]


def test_date_format_override_takes_precedence(book, convert):
    path = book({"A1": datetime.datetime(2026, 4, 1)})
    assert convert(path, excel_number_format=True, date_format_override="YYYYMMDD")[0] == ["20260401"]


def test_file_name_in_the_output_is_the_real_one(book, tmp_path):
    path = book({"A1": "x"})
    workbook = openpyxl.load_workbook(path)
    workbook.properties.title = "別の題名"
    workbook.create_sheet("明細")["A1"] = "y"
    workbook.save(path)
    for options in ({}, {"split_by_sheet": True}):
        convert_to_markdown(str(path), csv_output_dir=str(tmp_path / "o"), **options)
    for name in ("設計", "設計_Sheet", "設計_明細"):
        text = (tmp_path / "o" / f"{name}_csv.md").read_text(encoding="utf-8")
        assert text.count("設計.xlsx") >= 2 and "別の題名" not in text and "設計_明細.xlsx" not in text


@pytest.mark.parametrize("options", [{}, {"value_mode": "both"}])
def test_sheets_are_separated_in_standard_markdown(book, tmp_path, options):
    path = book({"A1": "項目", "B1": "型", "A2": "a", "B2": "b"})
    workbook = openpyxl.load_workbook(path)
    workbook.copy_worksheet(workbook.active)
    workbook.save(path)
    result = convert_to_markdown(str(path), csv_markdown_enabled=False, output_path=str(tmp_path / "o.md"), **options)
    assert result["markdown"].splitlines().count("---") == 3


@pytest.mark.parametrize("mode,expected", [
    ("inline", r"[仕様\[1\]](https://example.com/a_b)"), ("inline_plain", r"仕様\[1\] (https://example.com/a_b)"),
    ("footnote", r"仕様\[1\][^1]"), ("both", r"[仕様\[1\]](https://example.com/a_b)[^1]"),
])
def test_links_work_in_standard_markdown(book, tmp_path, mode, expected):
    path = book({"A1": "項目", "B1": "型", "A2": "仕様[1]", "B2": "b"})
    workbook = openpyxl.load_workbook(path)
    workbook.active["A2"].hyperlink = "https://example.com/a_b"
    workbook.save(path)
    result = convert_to_markdown(str(path), csv_markdown_enabled=False, output_path=str(tmp_path / "o.md"),
                                 hyperlink_mode=mode)
    assert f"| {expected} |" in result["markdown"]


@pytest.mark.parametrize("mode,expected", [
    ("inline", r"[仕様]('a\|b'!A1)"), ("inline_plain", r"仕様 (→'a\|b'!A1)"), ("both", r"[仕様]('a\|b'!A1)"),
])
def test_link_inside_the_book_does_not_split_the_row(book, tmp_path, mode, expected):
    path = book({"A1": "項目", "B1": "型", "A2": "仕様", "B2": "b"}, [(SHEET, "<pageMargins", '<hyperlinks><hyperlink '
                'ref="A2" location="\'a|b\'!A1"/></hyperlinks><pageMargins')])
    result = convert_to_markdown(str(path), csv_markdown_enabled=False, output_path=str(tmp_path / "o.md"),
                                 hyperlink_mode=mode)
    assert f"| {expected} | b |" in result["markdown"]


def test_merge_policy_warn(book, capsys):
    path = book({"A1": "x"})
    workbook = openpyxl.load_workbook(path)
    workbook.active.merge_cells("A1:B1")
    workbook.save(path)
    convert_to_markdown(str(path), merge_policy="warn")
    assert "has merged cells" in capsys.readouterr().err


MODES = {"inline": "[仕様]({0})", "inline_plain": "仕様 ({0})", "footnote": "仕様[^1]", "both": "[仕様]({0})[^1]",
         "text_only": "仕様"}


@pytest.fixture
def standard_link(book, tmp_path):
    def run(attribute, link, mode):
        path = book({"A1": "項目", "B1": "型", "A2": "仕様", "B2": "b"})
        workbook = openpyxl.load_workbook(path)
        workbook.active["A2"].hyperlink = openpyxl.worksheet.hyperlink.Hyperlink(ref="A2", **{attribute: link})
        workbook.save(path)
        return convert_to_markdown(str(path), csv_markdown_enabled=False, output_path=str(tmp_path / "o.md"),
                                   hyperlink_mode=mode)["markdown"]
    return run


@pytest.mark.parametrize("mode", MODES)
@pytest.mark.parametrize("link", [
    "javascript:alert(1)", " JavaScript:alert(1)", "java\tscript:alert(1)", "javascript&#58;alert(1)",
    r"javascript\:alert(1)", "vbscript:x", "data:text/html,x", "https://a)[x](javascript:alert(1)",
])
def test_unsafe_link_is_written_as_text_only(standard_link, capsys, link, mode):
    out = standard_link("target", link, mode)
    noted = mode in ("footnote", "both")
    assert f"| {'仕様[^1]' if noted else '仕様'} | b |" in out
    assert ("[^1]: 不正URL" in out) == noted and "alert" not in out and "vbscript" not in out and "data:" not in out
    assert "Invalid URL detected at A2" in capsys.readouterr().err


def test_unsafe_location_is_written_as_text_only(standard_link):
    assert "| 仕様 | b |" in standard_link("location", "javascript:alert(1)", "inline")


@pytest.mark.parametrize("mode", MODES)
@pytest.mark.parametrize("link", [
    "https://example.com/a?x=data:1#javascript:", "http://example.com/a(b)", "mailto:a@example.com", "file:///C:/設計/a.xlsx",
    "./a.xlsx", "../data/a.xlsx", "data/a.xlsx", "別紙.xlsx", r"\\server\data\a.xlsx", "ftp://example.com/a", "tel:0312345678",
])
def test_other_links_are_unchanged(standard_link, link, mode):
    out = standard_link("target", link, mode)
    assert f"| {MODES[mode].format(link)} | b |" in out
    assert (f"[^1]: {link}" in out) == (mode in ("footnote", "both"))


def test_link_inside_the_book_is_unchanged(standard_link):
    assert "| 仕様 (→data!A1) | b |" in standard_link("location", "data!A1", "inline_plain")


def test_number_too_large_for_a_date_is_kept_with_read_only(book, tmp_path):
    path = book({"A1": "日付", "A2": 5})
    workbook = openpyxl.load_workbook(path)
    workbook.active["A2"].number_format = "yyyy/m/d"
    workbook.save(path)
    edited = tmp_path / "large.xlsx"
    with zipfile.ZipFile(path) as src, zipfile.ZipFile(edited, "w") as dst:
        for name in src.namelist():
            dst.writestr(name, src.read(name).decode("utf-8").replace("<v>5</v>", "<v>20260401</v>"))
    markdown = convert_to_markdown(str(edited), csv_output_dir=str(tmp_path / "out"), read_only=True)["markdown"]
    assert "20260401" in markdown and "#VALUE!" not in markdown and "- **ステータス**: OK" in markdown


def test_description_says_only_what_applies_to_the_output(book, tmp_path):
    """図形や数式のないブックで、それらの説明を書かない。--read-only ではリンク先を出力しないと書く。"""
    def describe(**options):
        return convert_to_markdown(str(book({"A1": "項目", "A2": 1})), csv_output_dir=str(tmp_path / "out"),
                                   **options)["markdown"]
    plain = describe(mermaid_enabled=True, mermaid_shape_positions=True, value_mode="both")
    assert "Mermaidフローチャートについて" not in plain and "数式の一覧" not in plain
    assert "印刷領域のないシートは `used_range` 設定に従う" in plain
    assert "**ハイパーリンク**: 平文形式で出力" in plain
    assert "**ハイパーリンク**: 表示テキストのみを出力（`--read-only` ではリンク先を読めない）" in describe(read_only=True)
