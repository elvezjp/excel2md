"""取り消し線の注記のテスト。仕様書参照: spec.md §3.2.1、spec_appendix.md §C.9"""
import re
import zipfile

import openpyxl
import pytest
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.styles import Font

from excel2md import convert_to_markdown
from excel2md.verify_csv_markdown import verify_csv_markdown

STRUCK = Font(strike=True)


def old(text, **font):
    return TextBlock(InlineFont(strike=True, **font), text)


def new(text):
    return TextBlock(InlineFont(b=True), text)


@pytest.fixture
def convert(tmp_path):
    def run(cells, struck=(), edit=None, sheets=("表",), shared=False, status="OK", **options):
        """cells は最初のシートの値、struck はセル全体に取り消し線を付けるセルの番地。"""
        workbook = openpyxl.Workbook()
        workbook.active.title = sheets[0]
        for name in sheets[1:]:
            workbook.create_sheet(name)["A1"] = "値"
        for address, value in cells.items():
            workbook.active[address] = value
        for address in struck:
            workbook.active[address].font = STRUCK
        if edit:
            edit(workbook.active)
        path = tmp_path / "book.xlsx"
        workbook.save(path)
        if shared:
            use_shared_strings(path)
        result = convert_to_markdown(str(path), csv_output_dir=str(tmp_path / "out"), **options)
        assert f"- **検証ステータス**: {status}" in result["markdown"]
        assert verify_csv_markdown(str(path), result["output_path"])["validation"]["status"] == status
        return result["markdown"]
    return run


def use_shared_strings(path):
    """Excelと同じく、文字列を sharedStrings.xml に置く (openpyxl はセルの中に書く)。"""
    with zipfile.ZipFile(path) as source:
        files = {name: source.read(name).decode("utf-8") for name in source.namelist()}
    strings = []

    def move(match):
        strings.append(match[2])
        return f'<c{match[1]} t="s"><v>{len(strings) - 1}</v></c>'
    sheet = "xl/worksheets/sheet1.xml"
    files[sheet] = re.sub(r'<c([^>]*) t="inlineStr"><is>(.*?)</is></c>', move, files[sheet], flags=re.S)
    assert strings
    items = "".join(f"<si>{s}</si>" for s in strings)
    files["xl/sharedStrings.xml"] = f'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">{items}</sst>'
    files["[Content_Types].xml"] = files["[Content_Types].xml"].replace("</Types>", (
        '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.'
        'spreadsheetml.sharedStrings+xml"/></Types>'))
    with zipfile.ZipFile(path, "w") as target:
        for name, data in files.items():
            target.writestr(name, data)


def note(markdown):
    after = markdown.split("```csv\n")[1].split("```\n")[1].split("---")[0]
    found = re.findall(r"^- \*\*取り消し線\*\*: (.*)$", after, re.M)
    assert len(found) <= 1
    return found[0] if found else None


def test_nothing_is_written_without_strikethrough(convert):
    markdown = convert({"A1": "値", "B1": CellRichText("一部", new("太字"))}, struck=["C1"])  # C1は空
    assert "取り消し線" not in markdown


def test_whole_cells_are_joined_into_ranges(convert):
    cells = {f"{c}{r}": f"{c}{r}" for c in "ABCD" for r in range(1, 7)}
    markdown = convert(cells, struck=["B2", "C2", "D2", "B3", "C3", "D3", "A5", "C5", "D6"])
    assert note(markdown) == "B2:D3、A5、C5、D6"
    assert "A2,B2,C2,D2\n" in markdown  # 値は変えない
    assert "- **取り消し線**: CSVの値は変えず" in markdown.split("```csv")[0]


@pytest.mark.parametrize("shared", [False, True])
@pytest.mark.parametrize("read_only", [False, True])
@pytest.mark.parametrize("value, expected", [
    (CellRichText(old("旧項目"), " 新項目"), "A1の「旧項目」"),
    (CellRichText("型、", old("型"), new("、型")), "A1の「型」（2つ目）"),
    (CellRichText(old("A"), "B", old("C")), "A1の「A」「C」"),
    (CellRichText("前", old("旧"), old("項目", b=True), "後"), "A1の「旧項目」"),  # 続いた部分は1つにする
    (CellRichText("前", old(" 旧\n項目 "), "後"), "A1の「旧 項目」"),
    (CellRichText(old("旧"), old("項目", b=True)), "A1"),
    (CellRichText(old("旧項目"), " "), "A1"),
    (CellRichText("前", old(" "), "後"), None),
])
def test_part_of_the_text(convert, value, expected, shared, read_only):
    assert note(convert({"A1": value}, shared=shared, read_only=read_only)) == expected


def test_text_without_its_own_font_follows_the_cell(convert):
    value = CellRichText("旧項目", new("新項目"))
    assert note(convert({"A1": value, "B1": value}, struck=["A1"])) == "A1の「旧項目」"


def test_numbers_dates_and_links(convert):
    def link(sheet):
        sheet["B1"].hyperlink = "https://example.com/"
        sheet["B1"].font = STRUCK
    assert note(convert({"A1": 10, "B1": "リンク", "C1": True}, struck=["A1", "C1"], edit=link)) == "A1:C1"


def test_each_sheet_has_its_own_note(convert, tmp_path):
    markdown = convert({"A1": "旧"}, struck=["A1"], sheets=("表", "二"))
    assert markdown.count("- **取り消し線**: A1\n") == 1
    assert note(markdown) == "A1"
    convert({"A1": "旧"}, struck=["A1"], sheets=("表", "二"), split_by_sheet=True)
    assert "取り消し線" not in (tmp_path / "out" / "book_二_csv.md").read_text(encoding="utf-8")


@pytest.mark.parametrize("policy, expected", [("top_left_only", "A1"), ("repeat", "A1:B1")])
def test_merged_cells(convert, policy, expected):
    markdown = convert({"A1": "旧", "C1": "値"}, struck=["A1"], edit=lambda s: s.merge_cells("A1:B1"), merge_policy=policy)
    assert note(markdown) == expected


def test_cells_that_are_not_output(convert):
    def edit(sheet):
        sheet.print_area = "A1:C2"
        sheet.column_dimensions["B"].hidden = True
    cells = {"A1": "a", "B1": "b", "C1": "c", "C5": "範囲外"}
    assert note(convert(cells, struck=["A1", "B1", "C1", "C5"], edit=edit, hidden_policy="exclude")) == "A1、C1"


def test_the_origin_is_written_unless_the_csv_starts_at_a1(convert):
    assert note(convert({"B3": "a", "C4": "b"}, struck=["C4"])) == "C4（CSVの左上はB3）"


def test_formatting_far_from_the_values(convert):
    """値のある範囲から離れた書式があっても、その間のセルを作らない (作ると終わらない)。"""
    def edit(sheet):
        sheet.print_area = "A1:B1"
        sheet["XFD1048576"].font = STRUCK
    assert note(convert({"A1": CellRichText(old("旧"), "新")}, edit=edit)) == "A1の「旧」"


def test_formulas(convert):
    assert note(convert({"A1": 1, "B1": "=A1*2"}, struck=["B1"], value_mode="formula")) == "B1"


def test_a_missing_or_wrong_note_is_found(convert, tmp_path):
    markdown = convert({"A1": "a", "A2": "b"}, struck=["A1"])
    path = tmp_path / "out" / "book_csv.md"
    for replacement, shown in (("", ""), ("- **取り消し線**: A2\n", "A2")):
        path.write_text(markdown.replace("- **取り消し線**: A1\n", replacement), encoding="utf-8")
        errors = verify_csv_markdown(str(tmp_path / "book.xlsx"), str(path))["sheets"][0]["errors"]
        assert errors == [f"取り消し線の注記が違う: 原本「A1」、CSV「{shown}」"]


def test_failure_to_read_the_formatting_is_reported(convert, monkeypatch, capsys):
    def broken(*args):
        raise ValueError("想定外")
    monkeypatch.setattr("excel2md.runner.StrikethroughReader", broken)
    markdown = convert({"A1": "a"}, struck=["A1"], status="FAILED")
    assert "```csv\na\n```" in markdown
    assert "Failed to read strikethrough formatting: 想定外" in capsys.readouterr().err


def test_failure_in_one_sheet_keeps_its_values(convert, monkeypatch, capsys):
    def broken(*args):
        raise ValueError("想定外")
    monkeypatch.setattr("excel2md.runner.StrikethroughReader.note", broken)
    assert "```csv\na\n```" in convert({"A1": "a"}, struck=["A1"], status="FAILED")
    assert "Failed to read strikethrough formatting of sheet '表': 想定外" in capsys.readouterr().err


@pytest.mark.parametrize("value", ["\t", CellRichText(old(" "))])
def test_text_added_by_the_number_format_is_not_the_text_of_the_cell(convert, value):
    def edit(sheet):
        sheet["A1"].number_format = '@"様"'
    assert note(convert({"A1": value}, struck=["A1"], edit=edit, excel_number_format=True)) is None
