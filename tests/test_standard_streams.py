# -*- coding: utf-8 -*-
"""標準入力と標準出力 (Issue #55)。

仕様書参照: §3.1.3 標準入力と標準出力
"""

import os
import re
import subprocess
import sys
from pathlib import Path

import pytest
from openpyxl import Workbook
from openpyxl.styles import Font

REPOSITORY = Path(__file__).parent.parent
FIXTURES = Path(__file__).parent / "fixtures"
STANDARD = FIXTURES / "test_standard.xlsx"
MERMAID = FIXTURES / "test_mermaid.xlsx"


def excel2md(*args, cwd, stdin=None, encoding="cp1252"):
    """別のプロセスで実行する。標準入力を渡さない場合は空にする。

    既定では、日本語を表せない環境 (英語版のWindowsなど) と同じ文字コードにして、
    `-o -` の出力がそれに左右されないことも確かめる。
    """
    code = f"import sys; sys.path.insert(0, {str(REPOSITORY)!r}); from excel2md.cli import main; main()"
    return subprocess.run([sys.executable, "-c", code, *map(str, args)], cwd=cwd,
                          input=stdin or b"", capture_output=True,
                          env={**os.environ, "PYTHONIOENCODING": encoding})


def without_time(text):
    text = re.sub(r"(生成日時\**: ).*", r"\1", text)
    return re.sub(r'(?m)^  at: ".*"$', "", text)


def convert_file(source, folder, *options):
    """ファイルからファイルへの、これまでの変換の結果。"""
    folder.mkdir()
    (folder / source.name).write_bytes(source.read_bytes())
    result = excel2md(source.name, *options, cwd=folder)
    assert result.returncode == 0, result.stderr.decode()
    return (folder / result.stdout.decode().strip()).read_text(encoding="utf-8")


@pytest.mark.parametrize("source", [STANDARD, MERMAID, FIXTURES / "test_macro.xlsm"], ids=lambda p: p.stem)
@pytest.mark.parametrize("options", [
    (),
    ("--read-only",),
    ("--value-mode", "both", "--excel-number-format", "--mermaid-enabled", "--mermaid-shape-positions", "--csv-front-matter"),
    ("--no-csv-include-metadata",),
    ("--no-csv-markdown-enabled", "--mermaid-enabled"),
], ids=["default", "read-only", "ai", "no-metadata", "standard-markdown"])
def test_same_output_as_file(source, options, tmp_path):
    expected = convert_file(source, tmp_path / "file", *options, "--no-image-extraction")
    folder = tmp_path / "stream"
    folder.mkdir()
    result = excel2md("-", "--input-name", source.name, "-o", "-", *options, cwd=folder, stdin=source.read_bytes())
    assert result.returncode == 0, result.stderr.decode()
    expected = expected.replace(f"- **CSVマークダウンファイル**: {source.stem}_csv.md", "- **CSVマークダウンファイル**: （標準出力）")
    assert without_time(result.stdout.decode("utf-8")) == without_time(expected)
    assert list(folder.iterdir()) == []


def test_file_to_standard_output(tmp_path):
    result = excel2md(STANDARD, "-o", "-", cwd=tmp_path)
    assert result.returncode == 0
    assert result.stdout.startswith("# CSV出力: test_standard.xlsx\n".encode())
    assert "- **検証ステータス**: OK" in result.stdout.decode()
    assert b"Images are not extracted" in result.stderr
    assert not (FIXTURES / "test_standard_csv.md").exists()


def test_standard_input_to_files(tmp_path):
    result = excel2md("-", "--input-name", "remote:folder/設計書.xlsx", cwd=tmp_path,
                      stdin=STANDARD.read_bytes(), encoding="utf-8")
    assert result.returncode == 0
    assert result.stdout.decode().strip() == "設計書_csv.md"
    text = (tmp_path / "設計書_csv.md").read_text(encoding="utf-8")
    assert "- 元のExcelファイル名: 設計書.xlsx" in text
    assert "](設計書_images/" in text
    assert {p.name for p in tmp_path.iterdir()} == {"設計書_csv.md", "設計書_images"}


def test_split_by_sheet_from_standard_input(tmp_path):
    result = excel2md("-", "--input-name", "a.xlsx", "--split-by-sheet", cwd=tmp_path,
                      stdin=STANDARD.read_bytes(), encoding="utf-8")
    assert result.returncode == 0
    names = {p.name for p in tmp_path.glob("*.md")}
    assert names and all(re.fullmatch(r"a_.+_csv\.md", name) for name in names)


def test_name_is_stdin_by_default(tmp_path):
    result = excel2md("-", "-o", "-", cwd=tmp_path, stdin=STANDARD.read_bytes())
    assert result.stdout.startswith("# CSV出力: stdin\n".encode())


def test_files_go_to_the_specified_folder(tmp_path):
    result = excel2md("-", "--input-name", "a.xlsx", "-o", "-", "--csv-output-dir", "out", "--shape-svg",
                      cwd=tmp_path, stdin=MERMAID.read_bytes())
    assert result.returncode == 0
    assert list((tmp_path / "out" / "a_shapes").glob("*.svg"))
    result = excel2md("-", "--input-name", "a.xlsx", "-o", "-", "--csv-output-dir", "out",
                      cwd=tmp_path, stdin=STANDARD.read_bytes())
    links = re.findall(r"!\[[^\]]*\]\(([^)]+)\)", result.stdout.decode())
    assert links and all((tmp_path / "out" / link).is_file() for link in links)
    assert not list((tmp_path / "out").glob("*.md"))


def test_strikethrough_and_formulas_are_read_from_memory(tmp_path):
    book = Workbook()
    book.active.append(["旧項目", 2, "=B1*2"])
    book.active["A1"].font = Font(strike=True)
    book.save(tmp_path / "a.xlsx")
    data = (tmp_path / "a.xlsx").read_bytes()
    result = excel2md("-", "-o", "-", "--value-mode", "both", cwd=tmp_path, stdin=data)
    text = result.stdout.decode()
    assert "- **取り消し線**: A1\n" in text
    assert "C1: =B1*2" in text
    # 計算結果のない数式は、標準出力でも照合で FAILED になる
    assert "- **検証ステータス**: FAILED" in text
    assert "CSV markdown does not match" in result.stderr.decode()


@pytest.mark.parametrize("args, message", [
    (("a.xlsx", "--input-name", "b.xlsx"), "--input-name can only be used"),
    (("-", "--input-name", ""), "must be a file name"),
    (("-", "--input-name", ".."), "must be a file name"),
    (("-", "-o", "-", "--split-by-sheet"), "--split-by-sheet"),
    (("-", "-o", "-", "--shape-svg"), "--csv-output-dir"),
    (("-", "-o", "-"), "Failed to open workbook"),  # 空の標準入力
    (("missing.xlsx", "-o", "-"), "Failed to open workbook"),
])
def test_errors(args, message, tmp_path):
    result = excel2md(*args, cwd=tmp_path)
    assert result.returncode == 2
    assert result.stdout == b""
    assert message in result.stderr.decode()
    assert "Traceback" not in result.stderr.decode()
    assert list(tmp_path.iterdir()) == []


def test_nothing_to_write_is_an_error(tmp_path):
    result = excel2md("-", "-o", "-", "--no-print-area-mode", "skip_sheet", cwd=tmp_path, stdin=MERMAID.read_bytes())
    assert (result.returncode, result.stdout) == (2, b"")
    assert "Nothing to write" in result.stderr.decode()


@pytest.mark.skipif(sys.platform == "win32", reason="POSIX のパイプ")
def test_closed_pipe(tmp_path):
    code = f"import sys; sys.path.insert(0, {str(REPOSITORY)!r}); from excel2md.cli import main; main()"
    process = subprocess.Popen([sys.executable, "-c", code, str(STANDARD), "-o", "-"], cwd=tmp_path,
                               stdout=subprocess.PIPE, stderr=subprocess.PIPE)
    process.stdout.close()
    errors = process.stderr.read().decode()
    process.stderr.close()
    assert process.wait() == 1
    assert "BrokenPipe" not in errors
