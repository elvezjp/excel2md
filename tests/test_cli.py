# -*- coding: utf-8 -*-
"""CLI の引数とヘルプのテスト。"""

import argparse
import re
import subprocess
import sys
from pathlib import Path

import openpyxl
import pytest

import excel2md
from excel2md.cli import build_argparser, main
from excel2md.config import ConversionConfig


def test_module_and_version():
    result = subprocess.run([sys.executable, "-m", "excel2md", "--version"], capture_output=True, text=True)
    assert result.stdout.strip() == f"excel2md {excel2md.__version__}"


def test_every_visible_option_has_help(capsys):
    for action in build_argparser()._actions:
        assert action.help, action.option_strings
    with pytest.raises(SystemExit):
        main(["--help"])
    assert "--locale" not in capsys.readouterr().out


def test_defaults_match_config():
    assert ConversionConfig.from_args(build_argparser().parse_args(["a.xlsx"])) == ConversionConfig()
    names = {a.dest for a in build_argparser()._actions if not isinstance(a, argparse._HelpAction)}
    # ライブラリだけの設定を増やしたときに、CLI への追加漏れに気付けるようにする
    assert set(ConversionConfig.__dataclass_fields__) - names == {"readonly_fill_policy"}


@pytest.mark.parametrize("option", [
    ["--locale", "en-US"], ["--sort-tables", "document_order"], ["--mermaid-diagram-type", "state"],
    ["--no-dispatch-skip-code-and-mermaid-on-fallback"],
])
def test_hidden_options_are_still_accepted(option):
    build_argparser().parse_args(["a.xlsx", *option])


def test_quiet_keeps_warnings(tmp_path, capsys):
    wb = openpyxl.Workbook()
    wb.active["A1"] = "=1+1"
    wb.save(tmp_path / "a.xlsx")
    main([str(tmp_path / "a.xlsx")])
    assert "[INFO]" in capsys.readouterr().err
    main([str(tmp_path / "a.xlsx"), "-q"])
    err = capsys.readouterr().err
    assert "[WARN]" in err and "[INFO]" not in err


def test_default_link_style_does_not_warn(tmp_path):
    wb = openpyxl.Workbook()
    wb.active["A1"] = "site"
    wb.active["A1"].hyperlink = "https://example.com/"
    wb.save(tmp_path / "a.xlsx")
    result = excel2md.convert_to_markdown(tmp_path / "a.xlsx", csv_markdown_enabled=True)
    assert "site (https://example.com/)" in result["markdown"]
    assert result["warnings"] == []


def test_options_in_the_skill_exist():
    root = Path(__file__).resolve().parent.parent
    options = set(re.findall(r"--[a-z][a-z0-9-]+", (root / "skills/excel2md/SKILL.md").read_text(encoding="utf-8")))
    assert options <= set(build_argparser()._option_string_actions)
