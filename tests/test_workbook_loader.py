"""ブックの読み込みのテスト。"""
import openpyxl
from openpyxl.styles import Border, Side
from openpyxl.worksheet.merge import MergedCellRange

from excel2md import convert_to_markdown
from excel2md.config import ConversionConfig
from excel2md.csv_export import extract_print_area_for_csv
from excel2md.verify_csv_markdown import verify_csv_markdown
from excel2md.workbook_loader import load_workbook_safe


def test_merged_cells_keep_their_borders_without_reformatting(tmp_path, monkeypatch):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["B2"] = "値"
    ws["C3"].border = Border(right=Side(style="thin"), bottom=Side(style="thin"))
    ws.merge_cells("B2:C3")
    ws["C3"].border = Border(right=Side(style="thin"), bottom=Side(style="thin"))
    wb.save(tmp_path / "a.xlsx")

    def fail(self):
        raise AssertionError("slow border formatting must not run")

    monkeypatch.setattr(MergedCellRange, "format", fail)
    ws = load_workbook_safe(str(tmp_path / "a.xlsx")).active
    assert [str(area) for area in ws.merged_cells.ranges] == ["B2:C3"]
    assert ws["B2"].value == "値" and ws["C3"].value is None
    assert ws["C3"].border.bottom.style == "thin"


def test_read_only_respects_the_print_area(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "売上, 'A'"
    for row in range(1, 5):
        ws.append([f"a{row}", f"b{row}", f"外{row}"])
    ws.print_area = "A1:B2"
    wb.save(tmp_path / "a.xlsx")
    for csv in (False, True):
        result = convert_to_markdown(tmp_path / "a.xlsx", read_only=True, csv_markdown_enabled=csv, csv_include_description=False)
        assert "b2" in result["markdown"] and "a3" not in result["markdown"] and "外" not in result["markdown"]
        assert result["warnings"] == []


def test_line_breaks_in_image_text_do_not_split_a_csv_record():
    ws = openpyxl.Workbook().active
    ws["A1"] = "ロゴ\n新版"
    rows = extract_print_area_for_csv(ws, (1, 1, 1, 1), ConversionConfig().to_opts_dict(), {}, {(1, 1): "a.png"})
    assert rows == [["![ロゴ 新版](a.png)"]]


def test_cell_with_only_a_code_fence_does_not_end_the_csv_block(tmp_path):
    wb = openpyxl.Workbook()
    for value in ("```python", "print(1)", "```", "最後"):
        wb.active.append([value])
    wb.save(tmp_path / "a.xlsx")
    result = convert_to_markdown(tmp_path / "a.xlsx", tmp_path / "a.md", csv_markdown_enabled=True)
    assert "\n\"```\"\n最後\n```\n" in result["markdown"]
    verified = verify_csv_markdown(str(tmp_path / "a.xlsx"), str(tmp_path / "a.md"))
    assert verified["validation"]["status"] == "OK"
