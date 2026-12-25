# -*- coding: utf-8 -*-
"""出力先の指定 (-o、標準入出力) と、メモリ上での変換のテスト (Issue #55)。"""

import io
import subprocess
import sys
import tempfile
from pathlib import Path

import openpyxl
import pytest

from .drawing_helpers import anchor, picture, save_with_drawing
from excel2md import ExcelConverter, OutputError, convert_to_markdown
from excel2md.cli import main

PNG = b"\x89PNG\r\n\x1a\nimage"


@pytest.fixture
def book(tmp_path):
    """画像を1つ含むブック。出力との混同を避けるため専用のフォルダーに置く。"""
    path = tmp_path / "in" / "設計書.xlsx"
    path.parent.mkdir()
    save_with_drawing(path, anchor(picture(1, "rId1"), x=0, y=2), cells=[("名前", "値"), ("a", "1")], images=[PNG])
    for extra in path.parent.glob("*.base.xlsx"):
        extra.unlink()
    return path


@pytest.fixture
def two_sheets(tmp_path):
    path = tmp_path / "two.xlsx"
    wb = openpyxl.Workbook()
    wb.active["A1"] = "one"
    wb.create_sheet("Second")["A1"] = "two"
    wb.save(path)
    return path


def files_in(directory):
    return sorted(p.relative_to(directory).as_posix() for p in Path(directory).rglob("*") if p.is_file())


class TestOutputOption:
    def test_markdown_is_written_to_the_given_path(self, book, tmp_path, capsys):
        out = tmp_path / "new" / "dir" / "out.md"
        main([str(book), "-o", str(out)])
        assert files_in(tmp_path / "new") == ["dir/out.md", "dir/out_images/Sheet_img_1.png"]
        assert "out_images/Sheet_img_1.png" in out.read_text(encoding="utf-8")
        assert files_in(book.parent) == [book.name]
        assert capsys.readouterr().out.strip() == str(out)

    def test_output_wins_over_csv_output_dir(self, book, tmp_path):
        main([str(book), "-o", str(tmp_path / "out.md"), "--csv-output-dir", str(tmp_path / "csv")])
        assert (tmp_path / "out.md").exists()
        assert not (tmp_path / "csv").exists()

    @pytest.mark.parametrize("extra, names", [
        ([], ["r_Second.md", "r_Sheet.md"]),
        (["--csv-markdown-enabled"], ["r_Second_csv.md", "r_Sheet_csv.md"]),
    ])
    def test_split_uses_output_name_as_prefix(self, two_sheets, tmp_path, extra, names):
        main([str(two_sheets), "-o", str(tmp_path / "o" / "r.md"), "--split-by-sheet", *extra])
        assert files_in(tmp_path / "o") == names

    def test_input_is_never_overwritten(self, two_sheets, capsys):
        before = two_sheets.read_bytes()
        with pytest.raises(SystemExit) as e:
            main([str(two_sheets), "-o", str(two_sheets)])
        assert e.value.code == 2
        assert two_sheets.read_bytes() == before
        assert "[ERROR]" in capsys.readouterr().err

    @pytest.mark.parametrize("extra", [[], ["--csv-markdown-enabled"]])
    def test_write_failure_is_an_error(self, two_sheets, tmp_path, capsys, extra):
        (tmp_path / "file").write_text("x")
        with pytest.raises(SystemExit) as e:
            main([str(two_sheets), "-o", str(tmp_path / "file" / "out.md"), *extra])
        assert e.value.code == 2
        assert "[ERROR] Failed to write output" in capsys.readouterr().err
        with pytest.raises(OutputError):
            convert_to_markdown(two_sheets, output_path=tmp_path / "file" / "out.md")

    def test_csv_output_dir_applies_to_both_formats(self, two_sheets, tmp_path):
        for extra in ([], ["--csv-markdown-enabled"]):
            main([str(two_sheets), "--csv-output-dir", str(tmp_path / "d"), *extra])
        assert files_in(tmp_path / "d") == [f"{two_sheets.stem}.md", f"{two_sheets.stem}_csv.md"]

    @pytest.mark.parametrize("extra", [[], ["--csv-markdown-enabled"]])
    def test_nothing_to_output_is_an_error(self, two_sheets, capsys, extra):
        with pytest.raises(SystemExit) as e:
            main([str(two_sheets), "--no-print-area-mode", "skip_sheet", *extra])
        assert e.value.code == 2
        captured = capsys.readouterr()
        assert captured.out == ""
        assert "Nothing to output" in captured.err


class TestStandardStreams:
    @staticmethod
    def run(*args, cwd, stdin=None):
        code = "from excel2md.cli import main; main()"
        return subprocess.run([sys.executable, "-c", code, *args], cwd=cwd, input=stdin, capture_output=True)

    @pytest.mark.parametrize("extra", [[], ["--csv-markdown-enabled"]])
    def test_pipe(self, book, tmp_path, extra):
        cwd = tmp_path / "cwd"
        cwd.mkdir()
        result = self.run("-", "-o", "-", "--input-name", "dir/元.xlsx", *extra, cwd=cwd, stdin=book.read_bytes())
        assert result.returncode == 0, result.stderr
        text = result.stdout.decode("utf-8")
        assert text.startswith("# ")
        assert "元.xlsx" in text and "dir/" not in text
        assert "名前" in text
        # 画像は置き場所がないので、リンクの代わりに未変換として報告する
        assert "_images/" not in text
        assert "画像 1件" in text
        assert files_in(cwd) == []

    def test_images_need_a_directory(self, book, tmp_path):
        result = self.run(str(book), "-o", "-", "--csv-output-dir", "img", cwd=tmp_path)
        assert "設計書_images/Sheet_img_1.png" in result.stdout.decode("utf-8")
        assert files_in(tmp_path / "img") == ["設計書_images/Sheet_img_1.png"]

    def test_stdin_to_default_file(self, two_sheets, tmp_path):
        cwd = tmp_path / "cwd"
        cwd.mkdir()
        assert self.run("-", cwd=cwd, stdin=two_sheets.read_bytes()).returncode == 0
        assert files_in(cwd) == ["stdin.md"]

    @pytest.mark.parametrize("stdin", [b"", b"not a workbook"])
    def test_invalid_stdin(self, tmp_path, stdin):
        result = self.run("-", "-o", "-", cwd=tmp_path, stdin=stdin)
        assert (result.returncode, result.stdout) == (2, b"")
        assert b"[ERROR]" in result.stderr and b"Traceback" not in result.stderr

    def test_split_to_stdout_is_rejected(self, two_sheets, tmp_path):
        result = self.run(str(two_sheets), "-o", "-", "--split-by-sheet", cwd=tmp_path)
        assert (result.returncode, result.stdout) == (2, b"")


class TestInMemory:
    @pytest.mark.parametrize("as_source", [str, Path, lambda p: p.read_bytes(), lambda p: io.BytesIO(p.read_bytes())])
    @pytest.mark.parametrize("csv", [True, False])
    def test_nothing_is_written(self, book, tmp_path, monkeypatch, as_source, csv):
        work = tmp_path / "work"
        work.mkdir()
        monkeypatch.chdir(work)
        monkeypatch.setattr(tempfile, "tempdir", str(work))
        result = convert_to_markdown(as_source(book), csv_markdown_enabled=csv)
        assert "名前" in result["markdown"]
        assert result["output_path"] is None and result["result"] is None
        assert files_in(work) == [] and files_in(book.parent) == [book.name]

    def test_images_and_names(self, book):
        with open(book, "rb") as f:
            result = convert_to_markdown(f)
        assert result["files"] == {"設計書_images/Sheet_img_1.png": PNG}
        assert list(result["documents"]) == ["設計書.md"]
        assert "a.xlsm" in convert_to_markdown(book, source_name="a.xlsm")["markdown"]

    def test_split_returns_every_document(self, two_sheets):
        result = convert_to_markdown(two_sheets, split_by_sheet=True)
        assert list(result["documents"]) == ["two_Sheet.md", "two_Second.md"]
        assert result["markdown"] == result["documents"]["two_Sheet.md"]

    def test_warnings_belong_to_each_conversion(self, book, two_sheets):
        converter = ExcelConverter()
        converter.config.hyperlink_mode = "inline"
        converter.config.image_extraction = False
        assert any("画像 1件" in w for w in converter.convert(book)["warnings"])
        assert converter.convert(two_sheets)["warnings"] == []
