# -*- coding: utf-8 -*-
"""ConversionConfig — Python ネイティブな変換設定を表現する dataclass。

CLI とライブラリの両方がこの設定を使う。CLI の既定値も、ここから取る (cli.py)。
"""
from __future__ import annotations

from dataclasses import dataclass, fields
from typing import Any, Dict, Optional


# ブックの読み込みと書き出しだけに使い、opts 辞書には入れない設定
_WORKBOOK_OPTIONS = {"read_only", "split_by_sheet", "max_cells_per_sheet", "max_uncompressed_mb"}


@dataclass
class ConversionConfig:
    """Excel→Markdown 変換の設定を保持する。

    フィールドは CLI のオプションと 1:1 で対応する。CLI の文字列（"first_row"/"numbers_right" 等）は
    そのまま文字列として保持し、内部の bool 化や辞書展開は to_opts_dict() に
    一元化する。
    """

    # ----- General -----
    read_only: bool = False
    split_by_sheet: bool = False

    # ----- Print area / value handling -----
    no_print_area_mode: str = "used_range"          # used_range / entire_sheet_range / skip_sheet
    value_mode: str = "display"                     # display / formula / both
    merge_policy: str = "top_left_only"             # expand / repeat / warn / top_left_only
    hyperlink_mode: str = "footnote"                # inline / inline_plain / footnote / both / text_only
    header_detection: str = "first_row"             # none / first_row / heuristic
    hidden_policy: str = "ignore"                   # ignore / include / exclude

    # ----- Whitespace / escaping -----
    strip_whitespace: bool = True

    # ----- Date / number formatting -----
    date_format_override: Optional[str] = None
    date_default_format: str = "YYYY-MM-DD"
    numeric_thousand_sep: str = "keep"              # keep / remove
    percent_format: str = "keep"                    # keep / numeric
    currency_symbol: str = "keep"                   # keep / strip
    percent_divide_100: bool = False

    # ----- Misc -----
    align_detection: str = "numbers_right"          # none / numbers_right (string; runner expects bool)
    numbers_right_threshold: float = 0.8
    max_sheet_count: int = 0                        # 0 = unlimited
    max_cells_per_table: int = 200000
    max_cells_per_sheet: int = 2000000              # 0 = unlimited
    max_uncompressed_mb: int = 1024                 # 0 = unlimited
    footnote_scope: str = "book"                    # book / sheet
    markdown_escape_level: str = "safe"             # safe / minimal / aggressive
    prefer_excel_display: bool = True

    # ----- Mermaid -----
    mermaid_enabled: bool = False
    mermaid_detect_mode: str = "shapes"             # none / column_headers / heuristic / shapes
    mermaid_direction: str = "TD"
    mermaid_keep_source_table: bool = True
    mermaid_dedupe_edges: bool = True
    mermaid_node_id_policy: str = "auto"
    mermaid_group_column_behavior: str = "subgraph"
    mermaid_columns: str = "From,To,Label,Group,Note"  # CSV string; expanded to dict in to_opts_dict()
    mermaid_heuristic_min_rows: int = 3
    mermaid_heuristic_arrow_ratio: float = 0.3
    mermaid_heuristic_len_median_ratio_min: float = 0.4
    mermaid_heuristic_len_median_ratio_max: float = 2.5

    # ----- CSV markdown -----
    csv_output_dir: Optional[str] = None
    csv_apply_merge_policy: bool = True
    csv_normalize_values: bool = True
    csv_markdown_enabled: bool = False
    csv_include_metadata: bool = True
    csv_include_description: bool = True

    # ----- Image extraction -----
    image_extraction: bool = True

    # ----- 効果のない設定。以前の呼び出しが失敗しないように受け付ける -----
    escape_pipes: bool = True                       # 表の | は常にエスケープする
    readonly_fill_policy: str = "assume_no_fill"
    sort_tables: str = "document_order"
    locale: str = "ja-JP"
    mermaid_diagram_type: str = "flowchart"         # 図の種類は、図形の配置から決まる
    dispatch_skip_code_and_mermaid_on_fallback: bool = True

    # =============================================================
    # Factories / converters
    # =============================================================

    @classmethod
    def from_args(cls, args: Any) -> "ConversionConfig":
        """argparse.Namespace から ConversionConfig を構築する。

        Namespace に存在しないフィールドはこの dataclass の既定値で埋める
        （getattr で fallback）。これにより、Namespace 側で `dest` が省かれている
        オプションがあっても落ちない。
        """
        defaults = cls()
        kwargs = {
            name: getattr(args, name, getattr(defaults, name))
            for name in cls.__dataclass_fields__
        }
        return cls(**kwargs)

    def to_opts_dict(self) -> Dict[str, Any]:
        """変換処理の各関数に渡す opts 辞書を返す。"""
        opts = {f.name: getattr(self, f.name) for f in fields(self) if f.name not in _WORKBOOK_OPTIONS}
        opts["header_detection"] = {"first_row": True, "none": False}.get(self.header_detection, self.header_detection)
        opts["align_detection"] = self.align_detection == "numbers_right"
        opts["mermaid_columns"] = self._parse_mermaid_columns()
        opts["detect_dates"] = True
        return opts

    def _parse_mermaid_columns(self) -> Dict[str, Optional[str]]:
        parts = self.mermaid_columns.split(",")
        return {
            "from": parts[0].strip() if len(parts) > 0 else "From",
            "to": parts[1].strip() if len(parts) > 1 else "To",
            "label": parts[2].strip() if len(parts) > 2 else "Label",
            "group": parts[3].strip() if len(parts) > 3 else None,
            "note": parts[4].strip() if len(parts) > 4 else None,
        }
