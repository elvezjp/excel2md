# -*- coding: utf-8 -*-
"""Mermaid generation utilities.

仕様書参照: §7 Mermaid生成規約
"""

from .drawing_index import WorkbookDrawingIndex
from .drawing_shapes import Connection, Drawing, DrawingItem, connections, flowchart_shapes
from .output import warn
from .shape_groups import cluster_flowcharts, find_groups
from .table_formatting import is_code_block

import re as _re
import unicodedata as _unicodedata
from typing import Dict, Iterable, List, Optional, Set, Tuple

def _normalize_header_name(s: str) -> str:
    s = s or ""
    s = _unicodedata.normalize("NFKC", s)
    s = s.casefold()
    s = " ".join(s.split())
    return s

def _sanitize_node_id(name: str) -> str:
    s = _unicodedata.normalize("NFKC", name or "")
    # keep only ascii letters, digits, underscore. Replace others with underscore.
    s = "".join(ch if ("a"<=ch<="z" or "A"<=ch<="Z" or "0"<=ch<="9" or ch=="_") else "_" for ch in s)
    if not s:
        s = "_"
    if s[0].isdigit():
        s = "_" + s
    # collapse multiple underscores
    s = _re.sub(r"_+", "_", s)
    # "end" は Mermaid の予約語で、ノードIDに使うと図全体が表示されない
    if s.lower() == "end":
        s += "_"
    return s

def _unique_id(base: str, used: Iterable[str]) -> str:
    """既にある ID と重なるときは、末尾に番号を付ける。"""
    used = set(used)
    node_id, number = base, 2
    while node_id in used:
        node_id = f"{base}_{number}"
        number += 1
    return node_id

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

def shapes_to_mermaid(xlsx_path: str, ws, opts, drawing_index: Optional[WorkbookDrawingIndex] = None) -> Optional[str]:
    """Extract shapes from DrawingML and build Mermaid flowchart.

    Args:
        xlsx_path: Path to Excel file
        ws: Worksheet object
        opts: Options dictionary
        drawing_index: Optional pre-built WorkbookDrawingIndex. Pass it in to reuse
                       the workbook-level DrawingML parse across sheets and across
                       image/Mermaid extraction (Issue #26); built (and closed)
                       internally when omitted.

    Returns:
        Mermaid code block string or None if no shapes detected
    """
    try:
        # 図形の無いシートでは後続のセルグリッド構築を省くため、先に判定する。
        index = drawing_index if drawing_index is not None else WorkbookDrawingIndex(xlsx_path)
        try:
            drawing = index.drawing(ws.title)
        finally:
            if drawing_index is None:
                index.close()
        if not drawing.of("shape"):
            return None
        shapes = flowchart_shapes(drawing)
        return _flowchart(shapes, connections(drawing), ws, opts) if shapes else None
    except Exception as e:
        warn(f"Shape extraction failed: {e}")
        return None


# 図形の種類 → Mermaid のノード記法。ここに無い図形は四角にする
_NODE_SHAPES = {
    "decision": ("{", "}"),
    "terminator": ("([", "])"),
    "io": ("[/", "/]"),
    "prep": ("{{", "}}"),
    "manual": ("[\\", "/]"),
    "connector": ("((", "))"),
    "subroutine": ("[[", "]]"),
    "database": ("[(", ")]"),
    "rounded": ("(", ")"),
}
_PRESET_SHAPES = {
    "flowChartDecision": "decision",
    "diamond": "decision",
    "flowChartTerminator": "terminator",
    "ellipse": "terminator",
    "roundRect": "terminator",
    "flowChartInputOutput": "io",
    "parallelogram": "io",
    "trapezoid": "io",
    "flowChartPreparation": "prep",
    "hexagon": "prep",
    "flowChartManualOperation": "manual",
    "flowChartConnector": "connector",
    "flowChartOffpageConnector": "connector",
    "flowChartAlternateProcess": "rounded",
    "flowChartPredefinedProcess": "subroutine",
    "cube": "subroutine",
    "flowChartMagneticDisk": "database",
    "flowChartMagneticDrum": "database",
    "flowChartMagneticTape": "database",
    "flowChartOnlineStorage": "database",
    "can": "database",
}


def _escape_mermaid_text(text: str) -> str:
    """Mermaid表示名の特殊文字をHTMLエンティティに変換する。"""
    for ch, entity in (
        ("<", "&lt;"), (">", "&gt;"), ("[", "&#91;"), ("]", "&#93;"), ("{", "&#123;"), ("}", "&#125;"),
        ("|", "&#124;"), ('"', "&quot;"), ("'", "&#39;"), ("\n", "<br/>"),
    ):
        text = text.replace(ch, entity)
    return text


def _nearby_cell_text(ws, bbox) -> str:
    """図形の周囲1セルまでにある値から、図形の説明として使う文字列を選ぶ。"""
    if not bbox:
        return ""
    r1, c1, r2, c2 = bbox
    texts = []
    for row in ws.iter_rows(
        min_row=max(1, r1), max_row=min(r2 + 2, ws.max_row),
        min_col=max(1, c1), max_col=min(c2 + 2, ws.max_column), values_only=True,
    ):
        for value in row:
            text = str(value).strip() if value is not None else ""
            if text and text not in texts:
                texts.append(text)
    if not texts:
        return ""
    longest = max(texts, key=len)
    return longest if len(longest) >= 4 else "\n".join(texts[:4])


def shapes_to_flowcharts(drawing: Drawing, ws, opts) -> List[Tuple[List[DrawingItem], str]]:
    """シートの図形を、離れた図ごとに (図形, Mermaid) にする。"""
    shapes = flowchart_shapes(drawing)
    if not shapes:
        return []
    links = connections(drawing)
    charts = cluster_flowcharts(shapes, links) if links else [shapes]
    return [(chart, _flowchart(chart, links, ws, opts)) for chart in charts]


def _sequence_diagram(shapes: List[DrawingItem], links: List[Connection]) -> str:
    """シーケンス図。矢印は上から順に並べる。"""
    def escaped(text: str) -> str:
        for old, new in (("#", "#35;"), (";", "#59;"), ("#35#59;", "#35;"), ("<", "#lt;"), (">", "#gt;"), ("\n", "<br/>")):
            text = text.replace(old, new)
        return text

    names = {}
    lines = ["```mermaid", "sequenceDiagram"]
    for number, item in enumerate(sorted(shapes, key=lambda s: s.rect or (0, 0, 0, 0)), start=1):
        names[id(item)] = f"p{number}"
        lines.append(f"  participant p{number} as {escaped(item.text or item.name)}")
    for link in sorted(links, key=lambda link: link.line.start_point[1] if link.line.start_point else 0):
        source, target = names.get(id(link.source)), names.get(id(link.target))
        if source and target:
            arrow = "-->>" if link.line.dashed else "->>"
            lines.append(f"  {source}{arrow}{target}: {escaped(link.label) or ' '}")
    lines.append("```")
    return "\n".join(lines)


def _flowchart(shapes: List[DrawingItem], links: List[Connection], ws, opts) -> str:
    if all(item.is_participant for item in shapes):
        return _sequence_diagram(shapes, links)
    names = {id(item): f"s{item.id}" if item.id else f"local{n}" for n, item in enumerate(shapes)}
    parents, lanes = find_groups(ws, shapes, links)
    frames = {id(item) for item in parents.values()}
    ids: Dict[int, str] = {}
    labels: Dict[int, str] = {}
    for item in shapes:
        text = item.text or _nearby_cell_text(ws, item.bbox) or item.name or names[id(item)]
        node_id = names[id(item)]
        if opts.get("mermaid_node_id_policy", "auto") == "auto":
            node_id = _unique_id(_sanitize_node_id(text), ids.values())
        ids[id(item)] = node_id
        labels[id(item)] = _escape_mermaid_text(text)

    lines = ["```mermaid", f"flowchart {opts.get('mermaid_direction', 'TD')}"]

    def write(items: List[DrawingItem], indent: str) -> None:
        for item in items:
            node_id, label = ids[id(item)], labels[id(item)]
            if id(item) in frames:
                lines.append(f'{indent}subgraph {node_id}["{label}"]')
                write([child for child in shapes if parents.get(id(child)) is item], indent + "  ")
                lines.append(f"{indent}end")
            else:
                opening, closing = _NODE_SHAPES.get(_PRESET_SHAPES.get(item.preset, "process"), ("[", "]"))
                lines.append(f'{indent}{node_id}{opening}"{label}"{closing}')

    outer = [item for item in shapes if id(item) not in parents]
    for number, lane in enumerate(dict.fromkeys(lanes.values()), start=1):
        lines.append(f'  subgraph {_unique_id(f"lane{number}", ids.values())}["{_escape_mermaid_text(lane)}"]')
        write([item for item in outer if lanes.get(id(item)) == lane], "    ")
        lines.append("  end")
    write([item for item in outer if id(item) not in lanes], "  ")

    for link in links:
        if id(link.source) in ids and id(link.target) in ids:
            text = f'|"{_escape_mermaid_text(link.label)}"|' if link.label else ""
            lines.append(f"  {ids[id(link.source)]} {link.arrow}{text} {ids[id(link.target)]}")
    if not links:
        # 線が1本も無い図だけ、上下の位置関係から流れを推定する
        nodes = [{"id": ids[id(item)], "bbox": item.bbox} for item in shapes if id(item) not in frames]
        lines += [f"  {edge['from']} -.->|inferred| {edge['to']}" for edge in _infer_edges(nodes, [])]
    lines.append("```")
    return "\n".join(lines)


def _infer_edges(nodes: List[Dict], exist_edges: List[Dict], max_out: int = 2, v_bias: float = 1.0) -> List[Dict]:
    """Infer edges based on vertical proximity."""
    def center_of(bbox):
        if not bbox or None in bbox:
            return None
        r1, c1, r2, c2 = bbox
        return ((r1 + r2) / 2.0, (c1 + c2) / 2.0)

    node_list = [n for n in nodes if n.get("bbox")]
    centers = {n["id"]: center_of(n.get("bbox")) for n in node_list}
    existing_pairs = {(e.get("from"), e.get("to")) for e in exist_edges if e.get("from") and e.get("to")}
    new_edges = []

    for n in node_list:
        nid = n["id"]
        c = centers.get(nid)
        if not c:
            continue
        dists = []
        for m in node_list:
            mid = m["id"]
            if mid == nid:
                continue
            mc = centers.get(mid)
            if not mc:
                continue
            dr = mc[0] - c[0]
            dc = abs(mc[1] - c[1])
            if dr >= 0:  # prefer downward flow
                dist = dr * v_bias + dc
                dists.append((dist, mid))
        dists.sort(key=lambda x: x[0])
        out = 0
        for _, mid in dists:
            if out >= max_out:
                break
            pair = (nid, mid)
            if pair in existing_pairs:
                continue
            new_edges.append({"from": nid, "to": mid, "bbox": None, "inferred": True})
            existing_pairs.add(pair)
            out += 1

    return new_edges

def is_flow_table(md_rows, opts):
    """Return (True, colmap) if table looks like flow table. colmap may be None for heuristic."""
    detect_mode = opts.get("mermaid_detect_mode","shapes")
    if detect_mode == "none":
        return False, None
    if not md_rows or not md_rows[0]:
        return False, None

    # column_headers mode
    if detect_mode == "column_headers":
        header_detection = opts.get("header_detection", True)
        if not header_detection:
            return False, None

        header = md_rows[0]
        def _is_empty_cell(v): return not (v and str(v).strip())
        if all(_is_empty_cell(cell) for cell in header):
            return False, None

        mapping = opts.get("mermaid_columns", {"from":"From","to":"To","label":"Label","group":None,"note":None})
        colmap = _resolve_columns_by_name(header, mapping)
        if colmap:
            return True, colmap
        return False, None

    # heuristic mode
    if is_code_block(md_rows):
        return False, None

    # thresholds
    min_rows = int(opts.get("mermaid_heuristic_min_rows", 3))
    arrow_ratio = float(opts.get("mermaid_heuristic_arrow_ratio", 0.3))
    ratio_min = float(opts.get("mermaid_heuristic_len_median_ratio_min", 0.4))
    ratio_max = float(opts.get("mermaid_heuristic_len_median_ratio_max", 2.5))
    data = md_rows[1:] if len(md_rows)>1 else []
    if len(md_rows[0]) < 2:
        return False, None
    # count rows with first two columns non-empty (先頭2列: 列インデックス 0 と 1)
    def _val(x): return (str(x).strip() if x is not None else "")
    nonempty12 = [r for r in data if len(r)>=2 and _val(r[0]) and _val(r[1])]
    if len(nonempty12) < min_rows:
        return False, None
    # arrow presence ratio
    arrow_lines = 0
    pat = _re.compile(r"(->|→|⇒)")
    for r in data:
        if any(pat.search(str(c or "")) for c in r):
            arrow_lines += 1
    if len(data) == 0 or (arrow_lines / len(data)) < arrow_ratio:
        return False, None
    # median length ratio (空列削除前の元の列インデックス 0 と 1 を使用)
    import statistics as _stats
    def _len_nfkc(s): return len(_unicodedata.normalize("NFKC", str(s or "")))
    l0 = [_len_nfkc(r[0]) for r in data if len(r) >= 1]
    l1 = [_len_nfkc(r[1]) for r in data if len(r) >= 2]
    if not l0 or not l1:
        return False, None
    med0 = _stats.median(l0)
    med1 = _stats.median(l1) if any(l1) else 1
    ratio = med0 / max(med1, 1)  # ゼロ割防止
    if ratio < ratio_min or ratio > ratio_max:
        return False, None
    # heuristic assumes columns: 0,1,(2 label),(3 group),(4 note)
    colmap = {"from":0, "to":1, "label":2 if len(md_rows[0])>2 else None, "group":3 if len(md_rows[0])>3 else None, "note":4 if len(md_rows[0])>4 else None}
    return True, colmap

def build_mermaid(md_rows, opts, colmap):
    """1行が1本の線を表すテーブルから、Mermaid のフローチャートを作る。

    colmap は from / to / label / group の列番号 (label と group は None でもよい)。
    """
    def value(row, name) -> str:
        i = colmap.get(name)
        return str(row[i] or "").strip() if i is not None and i < len(row) else ""

    nodes: Dict[str, str] = {}  # 表示名 → ID

    def node_id(name: str) -> str:
        if name not in nodes:
            nodes[name] = _unique_id(_sanitize_node_id(name), nodes.values())
        return nodes[name]

    edges = []
    groups: Dict[str, Set[str]] = {}
    for row in md_rows[1:]:
        start, end = value(row, "from"), value(row, "to")
        if not start or not end:
            continue
        edge = (node_id(start), node_id(end), value(row, "label"))
        if edge in edges and opts.get("mermaid_dedupe_edges", True):
            continue
        edges.append(edge)
        group = value(row, "group")
        if group and opts.get("mermaid_group_column_behavior", "subgraph") == "subgraph":
            groups.setdefault(group, set()).update(edge[:2])

    diagram_type = opts.get("mermaid_diagram_type", "flowchart")
    if diagram_type != "flowchart":
        warn(f"mermaid_diagram_type='{diagram_type}' is not supported, using flowchart")
    lines = ["```mermaid", f"flowchart {opts.get('mermaid_direction', 'TD')}"]
    labels = {node: f'{node}["{_escape_mermaid_text(name)}"]' for name, node in nodes.items()}
    placed: Set[str] = set()
    for number, (group, members) in enumerate(groups.items(), start=1):
        group_id = _unique_id(f"group{number}", labels)
        lines.append(f'  subgraph {group_id}["{_escape_mermaid_text(group)}"]')
        lines += [f"    {labels[node]}" for node in labels if node in members - placed]
        lines.append("  end")
        placed |= members
    lines += [f"  {label}" for node, label in labels.items() if node not in placed]
    for start, end, label in edges:
        arrow = f'-->|"{_escape_mermaid_text(label)}"|' if label else "-->"
        lines.append(f"  {start} {arrow} {end}")
    lines.append("```")
    return "\n".join(lines)
