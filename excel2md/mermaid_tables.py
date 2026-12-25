# -*- coding: utf-8 -*-
"""流れを表すテーブルからの Mermaid の生成。

仕様書参照: §7.1.2 column_headers検出モード、§7.1.3 heuristic検出モード
"""

import re
import statistics
import unicodedata
from typing import Dict, Optional, Set, Tuple

from .mermaid_generator import escape_label, sanitize_node_id, unique_id
from .output import warn
from .table_formatting import is_code_block

_ARROW = re.compile(r"->|→|⇒")

Columns = Dict[str, Optional[int]]  # from / to / label / group / note → 列番号


def _normalize_header_name(s: str) -> str:
    s = s or ""
    s = unicodedata.normalize("NFKC", s)
    s = s.casefold()
    s = " ".join(s.split())
    return s


def _resolve_columns_by_name(header_row, mapping):
    norm_map = {k: _normalize_header_name(v) for k, v in mapping.items() if v}
    index = {}
    dups = set()
    for i, name in enumerate(header_row):
        key = _normalize_header_name(str(name or ""))
        for want_k, want in norm_map.items():
            if key == want and want_k not in index:
                index[want_k] = i
            elif key == want and want_k in index:
                dups.add(want_k)
    if dups:
        warn(f"duplicate header names detected for {sorted(dups)}: first occurrence will be used")
    if "from" not in index or "to" not in index:
        return None
    return index


def is_flow_table(md_rows, opts) -> Tuple[bool, Optional[Columns]]:
    """1行が1本の線を表すテーブルかどうかと、その列の対応を返す。"""
    mode = opts.get("mermaid_detect_mode", "shapes")
    if mode == "none" or not md_rows or not md_rows[0]:
        return False, None
    columns = _named_columns(md_rows, opts) if mode == "column_headers" else _guess_columns(md_rows, opts)
    return columns is not None, columns


def _named_columns(md_rows, opts) -> Optional[Columns]:
    """見出しの名前が一致する列。"""
    header = md_rows[0]
    if not opts.get("header_detection", True) or not any(str(cell or "").strip() for cell in header):
        return None
    names = opts.get("mermaid_columns", {"from": "From", "to": "To", "label": "Label", "group": None, "note": None})
    return _resolve_columns_by_name(header, names)


def _guess_columns(md_rows, opts) -> Optional[Columns]:
    """先頭の2列が線の両端に見えるテーブルなら、列の並び順で割り当てる。"""
    width, data = len(md_rows[0]), md_rows[1:]
    if width < 2 or not data or is_code_block(md_rows):
        return None
    filled = [row for row in data if len(row) >= 2 and all(str(cell or "").strip() for cell in row[:2])]
    if len(filled) < int(opts.get("mermaid_heuristic_min_rows", 3)):
        return None
    arrows = sum(any(_ARROW.search(str(cell or "")) for cell in row) for row in data)
    if arrows / len(data) < float(opts.get("mermaid_heuristic_arrow_ratio", 0.3)):
        return None
    # 両端の名前は、長さが同じくらいになる
    first, second = (
        statistics.median(len(unicodedata.normalize("NFKC", str(row[i] or ""))) for row in data if len(row) > i)
        for i in (0, 1)
    )
    ratio = first / max(second, 1)
    if not (
        float(opts.get("mermaid_heuristic_len_median_ratio_min", 0.4)) <= ratio
        <= float(opts.get("mermaid_heuristic_len_median_ratio_max", 2.5))
    ):
        return None
    return {name: i if i < width else None for i, name in enumerate(("from", "to", "label", "group", "note"))}


def build_mermaid(md_rows, opts, colmap):
    """1行が1本の線を表すテーブルから、Mermaid のフローチャートを作る。

    colmap は from / to / label / group の列番号 (label と group は None でもよい)。
    """
    def value(row, name) -> str:
        i = colmap.get(name)
        return str(row[i] or "").strip() if i is not None and i < len(row) else ""

    nodes: Dict[str, str] = {}  # 表示名 → ID
    used: Set[str] = set()

    def node_id(name: str) -> str:
        if name not in nodes:
            nodes[name] = unique_id(sanitize_node_id(name), used)
            used.add(nodes[name])
        return nodes[name]

    edges = []
    seen: Set[Tuple[str, str, str]] = set()
    groups: Dict[str, Set[str]] = {}
    for row in md_rows[1:]:
        start, end = value(row, "from"), value(row, "to")
        if not start or not end:
            continue
        edge = (node_id(start), node_id(end), value(row, "label"))
        if edge in seen and opts.get("mermaid_dedupe_edges", True):
            continue
        seen.add(edge)
        edges.append(edge)
        group = value(row, "group")
        if group and opts.get("mermaid_group_column_behavior", "subgraph") == "subgraph":
            groups.setdefault(group, set()).update(edge[:2])

    diagram_type = opts.get("mermaid_diagram_type", "flowchart")
    if diagram_type != "flowchart":
        warn(f"mermaid_diagram_type='{diagram_type}' is not supported, using flowchart")
    lines = ["```mermaid", f"flowchart {opts.get('mermaid_direction', 'TD')}"]
    labels = {node: f'{node}["{escape_label(name)}"]' for name, node in nodes.items()}
    placed: Set[str] = set()
    for number, (group, members) in enumerate(groups.items(), start=1):
        group_id = unique_id(f"group{number}", used)
        lines.append(f'  subgraph {group_id}["{escape_label(group)}"]')
        lines += [f"    {labels[node]}" for node in labels if node in members - placed]
        lines.append("  end")
        placed |= members
    lines += [f"  {label}" for node, label in labels.items() if node not in placed]
    for start, end, label in edges:
        arrow = f'-->|"{escape_label(label)}"|' if label else "-->"
        lines.append(f"  {start} {arrow} {end}")
    lines.append("```")
    return "\n".join(lines)
