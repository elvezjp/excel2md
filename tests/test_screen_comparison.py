"""Excelの画面で見えるものと出力の違いを知らせるテスト。仕様書参照: spec_appendix.md §C.7、§C.8"""
import openpyxl
import pytest
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont

from excel2md import convert_to_markdown
from excel2md.verify_csv_markdown import verify_csv_markdown

UP, DOWN = InlineFont(vertAlign="superscript"), InlineFont(vertAlign="subscript")


@pytest.fixture
def convert(tmp_path):
    def run(edit, **options):
        workbook = openpyxl.Workbook()
        workbook.active["A1"] = "見出し"
        edit(workbook)
        path = tmp_path / "book.xlsx"
        workbook.save(path)
        result = convert_to_markdown(str(path), csv_output_dir=str(tmp_path / "out"), **options)
        verified = verify_csv_markdown(str(path), result["output_path"])
        assert verified["validation"]["status"] == "OK"
        assert "- **検証ステータス**: OK" in result["markdown"]
        rows = result["markdown"].split("```csv\n")[-1].split("\n```")[0].splitlines()
        return rows, verified["sheets"][-1]["notes"]
    return run


def test_superscript_and_subscript_are_reported(convert):
    """10の5乗が「105」と読めてしまうことを知らせる。値は変えない。"""
    def edit(workbook):
        workbook.active["B1"] = CellRichText("10", TextBlock(UP, "5"), "件")
        workbook.active["B2"] = CellRichText("H", TextBlock(DOWN, "2"), "O", TextBlock(InlineFont(b=True), "太字"))
    rows, notes = convert(edit)
    assert rows == ["見出し,105件", ",H2O太字"]
    assert notes == ["上付きと下付きの書式2個（値は普通の文字で出力している）: B1の「5」（上付き）、B2の「2」（下付き）"]


@pytest.mark.parametrize("state", ["hidden", "veryHidden"])
def test_hidden_sheet_is_reported(convert, state):
    def edit(workbook):
        workbook.create_sheet("旧版")["A1"] = "旧仕様"
        workbook["旧版"].sheet_state = state
    assert convert(edit) == (["旧仕様"], ["シートが非表示に設定されていること（値は出力している）"])


def test_hidden_rows_and_columns_are_reported(convert):
    def edit(workbook):
        sheet = workbook.active
        sheet["C1"], sheet["A3"], sheet["D4"] = "隠れた列", "隠れた行", "見える"
        sheet.column_dimensions["C"].hidden = sheet.row_dimensions[3].hidden = True
    assert convert(edit)[1] == ["行と列が非表示に設定されていること（値2個は出力している）: C1、A3"]
    assert convert(edit, hidden_policy="exclude")[1] == ["非表示の行と列にある値2個: C1、A3"]


@pytest.mark.parametrize("header, texts", [
    ('&L社外秘&C&"游ゴシック,太字"&14文書番号 D-001&R&D', "「社外秘」、「文書番号 D-001」"),
    ("&CR&&D 仕様&R第&P版", "「R&D 仕様」、「第（ページ番号）版」"),
    ("&C&KFF0000取扱注意 &P / &N", "「取扱注意 （ページ番号） / （ページ数）」"),
    ("&C（社外秘）&R（ページ番号は&P）", "「（社外秘）」、「（ページ番号は（ページ番号））」"),
    ("&CPage &P of &N", None), ("&L&F&C&A&R&P/&N", None), ("&C- &P -", None),
])
def test_header_text_is_reported(convert, tmp_path, header, texts):
    from zipfile import ZipFile

    from excel2md.original_cells import OriginalWorkbook
    from excel2md.verify_csv_markdown import compare_sheet
    from excel2md.config import ConversionConfig
    workbook = openpyxl.Workbook()
    workbook.active["A1"] = "見出し"
    workbook.active.oddHeader.center.text = "印"
    workbook.active.firstHeader.center.text = "表紙だけ"  # 先頭のページだけ別にする設定がなければ使われない
    source, path = tmp_path / "source.xlsx", tmp_path / "header.xlsx"
    workbook.save(source)
    escaped = header.replace("&", "&amp;")
    with ZipFile(source) as src, ZipFile(path, "w") as dst:
        for name in src.namelist():
            data = src.read(name).decode("utf-8")
            if name == "xl/worksheets/sheet1.xml":
                assert "&amp;C印" in data
                data = data.replace("&amp;C印", escaped)
            dst.writestr(name, data)
    with OriginalWorkbook(str(path)) as original:
        sheet = original.sheet("Sheet")
    notes = compare_sheet(sheet, [["見出し"]], (1, 1, 1, 1), ConversionConfig().to_opts_dict())["notes"]
    assert notes == ([f"印刷するヘッダーとフッター: {texts}"] if texts else [])


@pytest.mark.parametrize("value, default, shown", [
    (True, "True", "TRUE"), (False, "False", "FALSE"), (0.00001, "1e-05", "0.00001"), (-0.000012, "-1.2e-05", "-0.000012"),
    (0.0000123456, "1.23456e-05", "1.23456e-05"), (0.5, "0.5", "0.5"),
])
def test_values_as_displayed(convert, value, default, shown):
    def edit(workbook):
        workbook.active["A1"] = value
    assert convert(edit) == ([default], [])
    assert convert(edit, excel_number_format=True) == ([shown], [])
