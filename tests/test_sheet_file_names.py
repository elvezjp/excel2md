"""似た名前のシートのファイルが上書きされないことのテスト。仕様書参照: spec.md §3.2.1、§8.3"""
import openpyxl
import pytest

from excel2md import convert_to_markdown
from excel2md.verify_csv_markdown import verify_csv_markdown


@pytest.fixture
def make_book(tmp_path):
    def make(titles):
        workbook = openpyxl.Workbook()
        workbook.remove(workbook.active)
        for title in titles:
            workbook.create_sheet(title)["A1"] = title
        path = tmp_path / "book.xlsx"
        workbook.save(path)
        return str(path)
    return make


TITLES = ["設計書(1)", "設計書（1）", "設計書_1_", "一覧"]
NAMES = ["設計書_1__2", "設計書_1__3", "設計書_1_", "一覧"]


def test_split_csv_markdown(make_book, tmp_path):
    path = make_book(TITLES)
    out = tmp_path / "out"
    convert_to_markdown(path, csv_output_dir=str(out), split_by_sheet=True)
    assert {f.name for f in out.iterdir()} == {f"book_{name}_csv.md" for name in NAMES}
    for title, name in zip(TITLES, NAMES):
        file = out / f"book_{name}_csv.md"
        assert f"```csv\n{title}\n```" in file.read_text(encoding="utf-8")
        assert verify_csv_markdown(path, str(file))["validation"]["status"] == "OK"


def test_split_standard_markdown(make_book, tmp_path):
    out = tmp_path / "out"
    out.mkdir()
    convert_to_markdown(make_book(TITLES), output_path=str(out / "x.md"), csv_markdown_enabled=False, split_by_sheet=True)
    assert {f.name for f in out.iterdir()} == {f"x_{name}.md" for name in NAMES}
    for title, name in zip(TITLES, NAMES):
        assert (out / f"x_{name}.md").read_text(encoding="utf-8").startswith(f"# {title}\n")


def test_images(make_book, tmp_path, monkeypatch):
    names = []
    monkeypatch.setattr("excel2md.runner.extract_images_from_sheet",
                        lambda ws, output_dir, name, *args, **kwargs: names.append(name) or {})
    convert_to_markdown(make_book(["A<B", "A>B", "図"]), csv_output_dir=str(tmp_path / "out"))
    assert names == ["A_B", "A_B_2", "図"]
