# -*- coding: utf-8 -*-
"""Mermaid generation utilities.

仕様書参照: §7 Mermaid生成規約
"""

from .drawing_index import WorkbookDrawingIndex
from .drawing_shapes import Drawing, attach_labels
from .output import warn
from .table_formatting import is_code_block

import re as _re
import unicodedata as _unicodedata
from typing import Dict, List, Optional

def _v14_normalize_header_name(s: str) -> str:
    s = s or ""
    s = _unicodedata.normalize("NFKC", s)
    s = s.casefold()
    s = " ".join(s.split())
    return s

def _v14_sanitize_node_id(name: str) -> str:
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

def _v14_resolve_columns_by_name(header_row, mapping):
    norm_map = {k: _v14_normalize_header_name(v) for k, v in mapping.items() if v}
    index = {}
    dups = set()
    for i, name in enumerate(header_row):
        key = _v14_normalize_header_name(str(name or ""))
        for want_k, want in norm_map.items():
            if key == want and want_k not in index:
                index[want_k] = i
            elif key == want and want_k in index:
                dups.add(want_k)
    if dups:
        warn(f"duplicate header names detected for {sorted(list(dups))}: first occurrence will be used")
    if "from" not in index or "to" not in index:
        return None
    return index

def _v14_extract_shapes_to_mermaid(xlsx_path: str, ws, opts, drawing_index: Optional[WorkbookDrawingIndex] = None) -> Optional[str]:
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
        return _shapes_to_flowchart(drawing, ws, opts)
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
    "flowChartPredefinedProcess": "subroutine",
    "flowChartMagneticDisk": "database",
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


def _shapes_to_flowchart(drawing: Drawing, ws, opts) -> Optional[str]:
    labels = attach_labels(drawing)
    label_boxes = {id(box) for boxes in labels.values() for box in boxes}
    nodes = []
    for n, item in enumerate(drawing.of("shape")):
        if id(item) in label_boxes:
            continue
        nodes.append({
            "id": f"s{item.id}" if item.id else f"local{n}",
            "text": item.text or _nearby_cell_text(ws, item.bbox) or item.name,
            "bbox": item.bbox,
            "type": _PRESET_SHAPES.get(item.preset, "process"),
        })
    if not nodes:
        return None

    connectors = drawing.of("connector")
    edges = []
    for n, line in enumerate(connectors):
        if not (line.start_id and line.end_id):
            continue
        source, target = f"s{line.start_id}", f"s{line.end_id}"
        arrow = "-->" if line.end_arrow else "---"
        if line.start_arrow and line.end_arrow:
            arrow = "<-->"
        elif line.start_arrow:
            source, target, arrow = target, source, "-->"
        label = "\n".join(box.text for box in labels.get(n, []))
        edges.append((source, target, arrow, label))
    if not connectors:
        # 線が1本も無い図だけ、上下の位置関係から流れを推定する
        edges = [(e["from"], e["to"], "-.->", "inferred") for e in _v14_infer_edges(nodes, [])]

    lines = ["```mermaid", f"flowchart {opts.get('mermaid_direction', 'TD')}"]
    node_map = {}
    for node in nodes:
        display = node["text"] or node["id"]
        node_id = node["id"]
        if opts.get("mermaid_node_id_policy", "auto") == "auto":
            node_id = base = _v14_sanitize_node_id(display)
            counter = 2
            while node_id in node_map.values():
                node_id = f"{base}_{counter}"
                counter += 1
        node_map[node["id"]] = node_id
        opening, closing = _NODE_SHAPES.get(node["type"], ("[", "]"))
        lines.append(f'  {node_id}{opening}"{_escape_mermaid_text(display)}"{closing}')
    for source, target, arrow, label in edges:
        if source in node_map and target in node_map:
            text = f'|"{_escape_mermaid_text(label)}"|' if label and label != "inferred" else f"|{label}|" if label else ""
            lines.append(f"  {node_map[source]} {arrow}{text} {node_map[target]}")
    lines.append("```")
    return "\n".join(lines)


def _v14_infer_edges(nodes: List[Dict], exist_edges: List[Dict], max_out: int = 2, v_bias: float = 1.0) -> List[Dict]:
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
        colmap = _v14_resolve_columns_by_name(header, mapping)
        if colmap:
            return True, colmap
        else:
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
    """Build mermaid flowchart codeblock from md_rows and colmap indices (or name indices)."""
    diagram_type = opts.get("mermaid_diagram_type", "flowchart")
    direction = opts.get("mermaid_direction","TD")
    keep_table = bool(opts.get("mermaid_keep_source_table", True))
    node_id_policy = opts.get("mermaid_node_id_policy", "auto")
    group_behavior = opts.get("mermaid_group_column_behavior", "subgraph")

    # Prepare sets
    nodes = {}
    edges = set()
    groups = {}
    header = md_rows[0]
    data_rows = md_rows[1:] if len(md_rows)>1 else []

    def node_id(name):
        if node_id_policy == "explicit":
            # Future extension: use explicit ID column if available
            # For now, fall back to auto
            pass
        # auto policy: sanitize display name
        nid = _v14_sanitize_node_id(str(name))
        i = 2
        base = nid
        while nid in nodes.values():
            nid = f"{base}_{i}"; i += 1
        return nid

    def get_val(row, idx):
        try:
            if idx is None: return ""
            return row[idx] if idx < len(row) else ""
        except Exception:
            return ""

    # Build nodes/edges
    for row in data_rows:
        f = get_val(row, colmap.get("from")) if isinstance(colmap.get("from"), int) else get_val(row, colmap.get("from"))
        t = get_val(row, colmap.get("to"))
        if not str(f).strip() or not str(t).strip():
            continue
        fid = nodes.get(f) or node_id(f); nodes[f]=fid
        tid = nodes.get(t) or node_id(t); nodes[t]=tid
        label = get_val(row, colmap.get("label"))
        key = (fid, tid, str(label or "").strip())
        if opts.get("mermaid_dedupe_edges", True):
            if key in edges:
                continue
        edges.add(key)
        g = get_val(row, colmap.get("group"))
        if g and group_behavior == "subgraph":
            groups.setdefault(g, set()).update([fid, tid])
        # group_behavior="ignore" の場合は groups に追加しない

    # Emit code
    lines = []
    lines.append("```mermaid")

    # diagram_type handling (currently only flowchart is supported)
    if diagram_type == "flowchart":
        lines.append(f"flowchart {direction}")
    elif diagram_type in ("sequence", "state"):
        # Future extension: sequenceDiagram / stateDiagram support
        # For now, fall back to flowchart
        warn(f"mermaid_diagram_type='{diagram_type}' is not yet implemented, using flowchart")
        lines.append(f"flowchart {direction}")
    else:
        lines.append(f"flowchart {direction}")

    # subgraphs (only if group_behavior="subgraph")
    if group_behavior == "subgraph":
        for gname in sorted(groups.keys()):
            lines.append(f"  subgraph {gname}")
            for nid in sorted(groups[gname]):
                # find display name
                disp = None
                for k,v in nodes.items():
                    if v==nid: disp = k; break
                lines.append(f'    {nid}["{str(disp)}"]')
            lines.append("  end")

    # nodes not in any group
    grouped = set().union(*groups.values()) if groups else set()
    for k, nid in sorted(nodes.items(), key=lambda kv: str(kv[0])):
        if nid in grouped:
            continue
        lines.append(f'  {nid}["{str(k)}"]')

    # edges
    for (a,b,lab) in sorted(edges):
        if lab:
            lines.append(f'  {a} -->|{lab}| {b}')
        else:
            lines.append(f'  {a} --> {b}')
    lines.append("```")
    return "\n".join(lines)
