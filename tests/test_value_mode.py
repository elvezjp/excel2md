"""--value-mode formula のテスト。仕様書参照: spec.md §3.1、§5.1"""
import zipfile

import openpyxl
import pytest

from excel2md import convert_to_markdown
from excel2md.verify_csv_markdown import verify_csv_markdown

# 計算結果を持つ数式は openpyxl では書けないため、シートのXMLを直接作る
ROWS = """
<row r="1"><c r="A1"><v>2</v></c><c r="B1"><f>A1*2</f><v>4</v></c><c r="C1" t="str"><f>IF(A1&gt;1,"大","小")</f><v>大</v></c></row>
<row r="2"><c r="A2"><v>3</v></c><c r="B2"><f t="shared" ref="B2:B3" si="0">A2+$A$1</f><v>5</v></c><c r="C2"><f>A2</f></c></row>
<row r="3"><c r="A3"><v>4</v></c><c r="B3"><f t="shared" si="0"/><v>6</v></c><c r="C3" t="str"><f>""</f><v></v></c></row>
<row r="4"><c r="A4"><f t="array" ref="A4">SUM(A1:A3*2)</f><v>18</v></c><c r="B4"><f t="dataTable" ref="B4:B5" dt2D="0" dtr="0" r1="A1"/><v>7</v></c><c r="C4" t="inlineStr"><is><t>=文字</t></is></c></row>
<row r="5"><c r="A5"><f t="dataTable" ref="A5" dt2D="1" dtr="1" r1="A1" r2="A2"/><v>7</v></c><c r="B5"><f t="dataTable" ref="B5" dtr="1" r1="A1"/><v>8</v></c><c r="C5"><f>A1
+A2</f><v>5</v></c></row>
"""
FORMULAS = [
    '2,=A1*2,"=IF(A1>1,""大"",""小"")"',
    "3,=A2+$A$1,=A2",
    '4,=A3+$A$1,"="""""',
    '=SUM(A1:A3*2),"=TABLE(,A1)",=文字',
    '"=TABLE(A1,A2)","=TABLE(A1,)",=A1 +A2',
]
RESULTS = ["2,4,大", "3,5,", "4,6,", "18,7,=文字", "7,8,5"]


@pytest.fixture
def path(tmp_path):
    source, path = tmp_path / "source.xlsx", tmp_path / "book.xlsx"
    workbook = openpyxl.Workbook()
    workbook.active["C5"] = 1
    workbook.save(source)
    with zipfile.ZipFile(source) as src, zipfile.ZipFile(path, "w") as dst:
        for name in src.namelist():
            data = src.read(name).decode("utf-8")
            if name == "xl/worksheets/sheet1.xml":
                before, rest = data.split("<sheetData>")
                data = f"{before.replace('C5:C5', 'A1:C5')}<sheetData>{ROWS}</sheetData>{rest.split('</sheetData>')[1]}"
            dst.writestr(name, data)
    return str(path)


@pytest.mark.parametrize("options", [{}, {"read_only": True}, {"excel_number_format": True}])
def test_formulas_are_output(path, tmp_path, options):
    result = convert_to_markdown(path, csv_output_dir=str(tmp_path), value_mode="formula", **options)
    assert result["markdown"].split("```csv\n")[1].split("\n```")[0].splitlines() == FORMULAS
    assert "- **検証ステータス**: OK" in result["markdown"]
    assert verify_csv_markdown(path, result["output_path"])["validation"]["status"] == "OK"


def test_results_are_output_by_default(path, tmp_path):
    markdown = convert_to_markdown(path, csv_output_dir=str(tmp_path))["markdown"]
    assert markdown.split("```csv\n")[1].split("\n```")[0].splitlines() == RESULTS
    assert "C2: 数式の計算結果が原本に保存されていないため" in markdown


def test_a_wrong_formula_is_found(path, tmp_path):
    result = convert_to_markdown(path, csv_output_dir=str(tmp_path), value_mode="formula")
    with open(result["output_path"], "w", encoding="utf-8") as file:
        file.write(result["markdown"].replace("=A3+$A$1", "6"))
    assert verify_csv_markdown(path, result["output_path"])["sheets"][0]["errors"] == ["B3: 原本「=A3+$A$1」、CSV「6」"]


def test_standard_markdown(path, tmp_path):
    markdown = convert_to_markdown(path, output_path=str(tmp_path / "out.md"), csv_markdown_enabled=False,
                                   value_mode="formula", markdown_escape_level="none")["markdown"]
    assert "=A1*2" in markdown and "=A3+$A$1" in markdown
