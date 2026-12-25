# -*- coding: utf-8 -*-
"""CSV Markdown の末尾に付ける検証用メタデータ。

仕様書参照: §3.2.1 CSV Markdown（検証用メタデータ）
"""

import re
from datetime import datetime
from typing import Any, Dict, List

_SECTION = re.compile(r"---\s*\n\s*##\s+検証用メタデータ.*?(?=\n---|\Z)", re.DOTALL)


def size_errors(excel: Dict[str, Any], csv: Dict[str, Any]) -> List[str]:
    """1枚のシートの、Excel と CSV の行数・列数の違い。"""
    return [
        f"Excel has {excel[unit]} {unit} but CSV has {csv[unit]} {unit}"
        for unit in ("rows", "cols") if excel[unit] != csv[unit]
    ]


def render_metadata_section(result: Dict[str, Any], csv_filename: str) -> str:
    """検証結果 (verify_markdown の戻り値と同じ形) を Markdown にする。"""
    csv_sheets = {sheet["name"]: sheet for sheet in result["csv_output"]["sheets"]}
    parts = [
        "---",
        "## 検証用メタデータ",
        f"- **生成日時**: {datetime.now():%Y-%m-%d %H:%M:%S}\n"
        f"- **元Excelファイル**: {result['excel'].get('filename', 'N/A')}\n"
        f"- **CSVマークダウンファイル**: {csv_filename}\n"
        "- **CSVモード**: csv_markdown\n"
        "- **検証フェーズ**: 1 (Basic - Row/Column Count)",
    ]
    total = 0
    for sheet in result["excel"]["sheets"]:
        csv = csv_sheets.get(sheet["name"], {"rows": 0, "cols": 0})
        errors = size_errors(sheet, csv)
        cells = sheet["rows"] * sheet["cols"]
        total += cells
        parts += [
            f"### シート: {sheet['name']}",
            "\n".join([
                f"- **Excel範囲**: {sheet.get('range', 'N/A')}",
                f"- **Excel行数**: {sheet['rows']}",
                f"- **Excel列数**: {sheet['cols']}",
                f"- **CSV行数**: {csv['rows']}",
                f"- **CSV列数**: {csv['cols']}",
                f"- **セル総数**: {cells}",
                f"- **ステータス**: {'FAILED' if errors else 'OK'}",
                *(f"- **エラー**: {error}" for error in errors),
            ]),
        ]
    validation = result["validation"]
    summary = [f"- **総セル数**: {total}", f"- **検証ステータス**: {validation['status']}"]
    if validation["errors"]:
        summary += ["- **エラー一覧**:", *(f"  - {error}" for error in validation["errors"])]
    return "\n\n" + "\n\n".join([*parts, "### 全体の検証結果", "\n".join(summary)]) + "\n"


def replace_metadata_section(content: str, result: Dict[str, Any], csv_filename: str) -> str:
    return _SECTION.sub("", content).rstrip() + render_metadata_section(result, csv_filename)


def metadata_from_data(excel_filename: str, csv_filename: str, csv_data_dict: Dict[str, Any]) -> str:
    """変換したデータから作るメタデータ。

    csv_data_dict は {シート名: {"rows": [...], "range": "A1:D10", "size": (行数, 列数)}}。
    size は Excel の範囲から求めた大きさで、省略すると比較しない。
    """
    excel, csv, errors = [], [], []
    for name, data in csv_data_dict.items():
        data = data if isinstance(data, dict) else {"rows": data}
        if not data["rows"]:
            continue
        rows, cols = len(data["rows"]), max(len(row) for row in data["rows"])
        expected = data.get("size", (rows, cols))
        csv.append({"name": name, "rows": rows, "cols": cols})
        excel.append({"name": name, "rows": expected[0], "cols": expected[1], "range": data.get("range", "N/A")})
        errors += [f"Sheet '{name}': {error}" for error in size_errors(excel[-1], csv[-1])]
    return render_metadata_section({
        "excel": {"filename": excel_filename, "sheets": excel},
        "csv_output": {"sheets": csv},
        "validation": {"status": "FAILED" if errors else "OK", "errors": errors},
    }, csv_filename)
