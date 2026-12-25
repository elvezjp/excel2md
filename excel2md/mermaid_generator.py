# -*- coding: utf-8 -*-
"""Mermaid generation utilities.

仕様書参照: §7 Mermaid生成規約
"""

from .cell_utils import cell_display_value
from .output import warn
from .drawing_index import WorkbookDrawingIndex
from .drawing_shapes import (
    Line,
    Shape,
    anchor_marks,
    attach_labels,
    caption_owners,
    is_line,
    is_plain_text,
    iter_shapes,
    paragraph_text,
    read_line,
    resolve_line_ends,
    shape_rect,
)
from .image_extraction import _DRAWINGML_NS
from .shape_positions import POSITIONS_HEADING, describe_positions, inline_text
from .table_detection import hidden_cell_checker
from .table_formatting import is_code_block

import re as _re
import unicodedata as _unicodedata
from typing import Dict, Tuple, Optional, List, Set, Any

from defusedxml.ElementTree import fromstring

def _v14_normalize_header_name(s: str) -> str:
    s = s or ""
    s = _unicodedata.normalize("NFKC", s)
    s = s.casefold()
    s = " ".join(s.split())
    return s

_MERMAID_RESERVED = {
    "end", "style", "class", "classDef", "linkStyle", "graph", "flowchart", "subgraph", "click", "href", "call",
    "interpolate", "_self", "_blank", "_parent", "_top",
}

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
    # Reserved words of Mermaid would break the whole diagram
    return f"{s}_" if s in _MERMAID_RESERVED else s

def _escape_mermaid_text(text: str) -> str:
    """二重引用符の中で意味を持つ文字だけを変換する (spec_appendix.md §B.3)"""
    text = _re.sub(r"&(?=#?\w+;)", "&amp;", text or "")
    text = _re.sub(r"#(?=\w+;)", "#35;", text)
    text = (text.replace('"', "&quot;").replace("<", "&lt;").replace("\\n", "&bsol;n")
            .replace("```", "#96;#96;#96;"))
    # %% はコメントや設定 (%%{init: …}%%) の始まりに、先頭の ` はMarkdown文字列の始まりになる
    text = text.replace("%%", "#37;#37;")
    return "#96;" + text[1:] if text.startswith("`") else text


def _comment_text(text: str) -> str:
    """Mermaidのコメントに書く文字。1行にし、設定 (%%{…}%%) として働かないようにする。"""
    return " ".join(str(text).split()).replace("%%", "% %")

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

def _existing_rows(ws):
    """ブックに保存されているセルだけを、行ごとに返す。

    iter_rows() は空のセルも作るため、離れたセルが1つあるだけで、メモリや時間を使い切る。
    """
    if hasattr(ws, "_cells"):
        yield (ws._cells[position] for position in sorted(ws._cells))
        return
    # read_only では、ファイルに書かれたシートの大きさまで空の行を返すため、大きさを使わずに読む
    size = ws._max_row, ws._max_column
    ws.reset_dimensions()
    try:
        yield from ws.iter_rows()
    finally:
        ws._max_row, ws._max_column = size


def _v14_extract_shapes_to_mermaid(xlsx_path: str, ws, opts, drawing_index: Optional[WorkbookDrawingIndex] = None,
                                   print_areas: Optional[List[Tuple[int, int, int, int]]] = None) -> Optional[str]:
    """Extract shapes from DrawingML and build Mermaid flowchart.

    Args:
        xlsx_path: Path to Excel file
        ws: Worksheet object
        opts: Options dictionary
        drawing_index: Optional pre-built WorkbookDrawingIndex. Pass it in to reuse
                       the workbook-level DrawingML parse across sheets and across
                       image/Mermaid extraction (Issue #26); built (and closed)
                       internally when omitted.
        print_areas: Print areas as 1-based (min_row, min_col, max_row, max_col).
                     The shape position text quotes only cells inside them;
                     all cells when omitted.

    Returns:
        Mermaid code block string or None if no shapes detected
    """
    try:
        # Find and read the DrawingML file corresponding to this sheet.
        # 図形の無いシートでは後続のセルグリッド構築を省くため、先に判定する。
        index = drawing_index if drawing_index is not None else WorkbookDrawingIndex(xlsx_path)
        try:
            drawing_path = index.drawing_path(ws.title)
            if not drawing_path:
                return None  # No drawing file for this sheet
            xml_data = index.read(drawing_path)
        finally:
            if drawing_index is None:
                index.close()

        root = fromstring(xml_data)

        # Build cell grid {(row, col): value} (0-based)
        grid: Dict[Tuple[int, int], str] = {}
        is_hidden = hidden_cell_checker(ws, opts.get("hidden_policy"))
        for row in _existing_rows(ws):
            for cell in row:
                # CSVと同じ文字を引用する (日付の形式など)
                text = cell_display_value(cell, opts).strip() if cell.value is not None else ""
                if text and not is_hidden(cell.row, cell.column):
                    grid[(cell.row - 1, cell.column - 1)] = text

        nodes: List[Dict[str, Any]] = []
        shapes: List[Shape] = []
        lines_found: List[Line] = []
        tmp_id = 1

        id_counts: Dict[str, int] = {}

        def get_id(cnv):
            nonlocal tmp_id
            if cnv is not None and "id" in cnv.attrib:
                # IDが重複したブックもあるため、2つ目からは番号を付けて区別する
                # IDは数字のはずだが、そのままノードIDにするため、記号は置き換える
                shape_id = "s" + _re.sub(r"\W", "_", cnv.attrib["id"])
                count = id_counts[shape_id] = id_counts.get(shape_id, 0) + 1
                return shape_id if count == 1 else f"{shape_id}_{count}"
            tmp_id += 1
            return f"local{tmp_id}"

        def get_text_from_txBody(sp):
            """Get text from txBody element.

            Note: In Excel DrawingML, text is stored in xdr:txBody (not a:txBody).
            The structure is: xdr:txBody -> a:p -> a:r / a:fld -> a:t
            """
            for name in ("xdr:txBody", "a:txBody"):  # The latter is for compatibility
                texts = [paragraph_text(p).strip() for body in sp.iterfind(f".//{name}", _DRAWINGML_NS)
                         for p in body.iterfind(".//a:p", _DRAWINGML_NS)]
                if any(texts):
                    return "\n".join(t for t in texts if t)
            return ""

        def cell_bbox(anc):
            def int_or_none(e):
                return int(e.text) if e is not None and e.text and e.text.isdigit() else None
            fr_c = anc.find(".//xdr:from/xdr:col", _DRAWINGML_NS)
            fr_r = anc.find(".//xdr:from/xdr:row", _DRAWINGML_NS)
            to_c = anc.find(".//xdr:to/xdr:col", _DRAWINGML_NS)
            to_r = anc.find(".//xdr:to/xdr:row", _DRAWINGML_NS)
            if all(x is not None for x in (fr_c, fr_r, to_c, to_r)):
                return [int_or_none(fr_r), int_or_none(fr_c), int_or_none(to_r), int_or_none(to_c)]
            return None

        def text_from_bbox(bbox):
            if not bbox or None in bbox:
                return ''
            r1, c1, r2, c2 = bbox
            pad = 1
            texts = []
            for r in range(max(0, r1-pad), r2+pad+1):
                for c in range(max(0, c1-pad), c2+pad+1):
                    v = grid.get((r, c))
                    if v:
                        texts.append(v)
            if texts:
                seen = set()
                uniq = [t for t in texts if t not in seen and not seen.add(t)]
                longest = max(uniq, key=len)
                return longest if len(longest) >= 4 else "\n".join(uniq[:4])
            return ''

        # Scan shapes (including those inside groups)
        # 非表示の図形は、画面にも確認用SVGにも表れないため出力しない
        hidden_count = sum(1 for _ in iter_shapes(root)) - sum(1 for _ in iter_shapes(root, skip_hidden=True))
        for element, anc, transform, in_group in iter_shapes(root, skip_hidden=True):
            sp = None if is_line(element) else element
            # グループ内の図形のセル範囲は分からないため、周辺セルの文字は使わない
            bbox = None if in_group else cell_bbox(anc)

            if sp is not None:
                cNvPr = sp.find(".//xdr:cNvPr", _DRAWINGML_NS)
                _id = get_id(cNvPr)
                name = cNvPr.get("name") if cNvPr is not None else None

                # テキスト取得（優先順位1: txBody、優先順位2: bbox近傍、優先順位3: 名前）
                text = own_text = get_text_from_txBody(sp)
                if not text:
                    text = text_from_bbox(bbox)
                is_borrowed = bool(text) and not own_text
                if not text:
                    text = name or ""

                # 形状種類の判定
                prstGeom = sp.find(".//a:prstGeom", _DRAWINGML_NS)
                prst = prstGeom.get("prst") if prstGeom is not None else None
                shape_type = "process"  # デフォルト
                if prst:
                    if prst in ("flowChartDecision", "diamond"):
                        shape_type = "decision"
                    elif prst in ("flowChartTerminator", "ellipse", "roundRect"):
                        shape_type = "terminator"
                    elif prst in ("flowChartInputOutput", "trapezoid"):
                        shape_type = "io"
                    elif prst in ("flowChartPreparation", "hexagon"):
                        shape_type = "prep"
                    elif prst == "flowChartManualOperation":
                        shape_type = "manual"
                    elif prst == "flowChartDocument":
                        shape_type = "document"
                    elif prst == "flowChartConnector":
                        shape_type = "connector"

                nodes.append({"id": _id, "name": name, "text": text, "bbox": bbox, "type": shape_type,
                              "is_borrowed": is_borrowed})
                shapes.append(Shape(sp, _id, own_text, shape_rect(sp, transform), transform))
            else:
                lines_found.append(read_line(element, transform))

        if not nodes:
            return None

        for line in lines_found:
            # 接続先のIDを持つ図形が複数あるときは、どれか決められないため、位置から判断する。
            # IDが図形を指していないとき (図形を消した後など) も同じ
            if id_counts.get(line.start_id, 0) != 1:
                line.start_id = None
            if id_counts.get(line.end_id, 0) != 1:
                line.end_id = None
        connected = {i for line in lines_found for i in (line.start_id, line.end_id) if i}
        text_of = {n["id"]: n["text"] for n in nodes}
        plain_texts = [s for s in shapes
                       if s.id not in connected and s.rect and s.text and is_plain_text(s.element)]
        # 文字のない図形に重ねた文字だけの図形は、線の文字ではなく、その図形の文字とする
        framed = [s for s in shapes if s.rect and not any(s is p for p in plain_texts)]
        captions = caption_owners(plain_texts, framed, lines_found)
        captioned: List[str] = []
        for node, shape in zip(nodes, shapes):
            texts = [t.text for t, owner in captions if owner is shape]
            if texts:
                node["text"] = shape.text = "\n".join(texts)
                node["is_borrowed"] = False
                captioned.append(node["id"])
        caption_keys = {id(t) for t, _ in captions}
        plain_texts = [s for s in plain_texts if id(s) not in caption_keys]
        nodes, shapes = (list(kept) for kept in zip(
            *((n, s) for n, s in zip(nodes, shapes) if id(s) not in caption_keys)))
        text_of = {n["id"]: n["text"] for n in nodes}
        plain_keys = {id(s) for s in plain_texts}
        resolve_line_ends(lines_found, [s for s in shapes if id(s) not in plain_keys])
        attached, unattached = attach_labels(lines_found, plain_texts, set(text_of))
        attached_keys = {id(s) for s in attached}
        nodes, shapes = (list(kept) for kept in zip(
            *((n, s) for n, s in zip(nodes, shapes) if id(s) not in attached_keys)))

        # Build Mermaid code
        direction = opts.get("mermaid_direction", "TD")
        node_id_policy = opts.get("mermaid_node_id_policy", "auto")

        def format_node(nid: str, display: str, shape_type: str) -> str:
            """シェイプ種類に応じたMermaidノード形式を生成"""
            display_escaped = _escape_mermaid_text(display)
            if shape_type == "decision":
                return f'  {nid}{{"{display_escaped}"}}'
            elif shape_type == "terminator":
                return f'  {nid}(["{display_escaped}"])'
            elif shape_type == "io":
                return f'  {nid}[("{display_escaped}")]'
            elif shape_type == "prep":
                return f'  {nid}{{{{"{display_escaped}"}}}}'
            elif shape_type in ("manual", "document"):
                return f'  {nid}[("{display_escaped}")]'
            else:  # process, connector, その他
                return f'  {nid}["{display_escaped}"]'

        lines = []
        lines.append("```mermaid")
        lines.append(f"flowchart {direction}")

        # Map original IDs to sanitized IDs
        node_map = {}
        node_names = []
        for n, shape in zip(nodes, shapes):
            display = n["text"] or n["name"] or n["id"]
            shape_type = n.get("type", "process")

            # ノードID生成
            if node_id_policy == "shape_id":
                # Excel描画IDをそのまま使用（s{id}形式）
                nid = n["id"]  # 既に "s{id}" 形式で格納されている
            elif node_id_policy == "auto":
                # 表示名をサニタイズしてID化
                nid = _v14_sanitize_node_id(str(display))
                # Handle duplicates
                base_nid = nid
                counter = 2
                while nid in node_map.values():
                    nid = f"{base_nid}_{counter}"
                    counter += 1
            else:  # explicit（将来拡張）
                nid = n["id"]

            node_map[n["id"]] = nid
            own_text = inline_text(" ".join(shape.text.split()))
            node_names.append(f"`{nid}`「{own_text}」" if own_text else f"`{nid}`（文字なし）")
            lines.append(format_node(nid, display, shape_type))

        def one_line(text: str) -> str:
            return " ".join(str(text).split())

        def describe(line: Line) -> str:
            """コメント用に、線を「始点 → 終点」の形で表す。"""
            names = [f"「{_comment_text(text_of[i])}」" if i in text_of else "不明"
                     for i in (line.start_id, line.end_id)]
            arrow = {(False, True): "→", (True, False): "←", (True, True): "↔"}.get(
                (line.start_arrow, line.end_arrow), "―")
            return f"{names[0]} {arrow} {names[1]}"

        # Add edges
        comments = []
        for line in lines_found:
            start, end = node_map.get(line.start_id), node_map.get(line.end_id)
            if start is None or end is None:
                # 矢印のない線は罫線や縦線としても使われるため、矢印だけを知らせる
                if line.has_arrow:
                    comments.append(f"  %% つながり先を特定できない線: {describe(line)}")
                continue
            if line.start_arrow and not line.end_arrow:
                start, end = end, start
            arrow = "<-->" if line.start_arrow and line.end_arrow else "-->" if line.has_arrow else "---"
            label = " / ".join(one_line(t) for t in line.labels)
            if line.inferred:
                label += "（推定）" if label else "推定"
            label_part = f'|"{_escape_mermaid_text(label)}"|' if label else ""
            lines.append(f"  {start} {arrow}{label_part} {end}")

        if attached:
            comments.insert(0, "  %% 線の文字は、図形の位置から対応付けたもの（推定）")
        for text, candidates in unattached:
            near = "、".join(describe(line) for line in candidates)
            comments.append(f"  %% どの線の文字か特定できない: 「{_comment_text(text)}」（近くの線: {near}）")
        borrowed = [node_map[n["id"]] for n in nodes if n["is_borrowed"]]
        if borrowed:
            comments.append(f"  %% 文字のない図形に、周りのセルの文字を付けたもの（推定）: {', '.join(borrowed)}")
        if captioned:
            comments.append("  %% 文字のない図形に、重ねて置かれた文字を付けたもの（推定）: "
                            + ", ".join(node_map[i] for i in captioned))
        if hidden_count:
            comments.append(f"  %% 非表示の図形と線{hidden_count}個は出力していない")
        lines.extend(comments)

        lines.append("```")
        if opts.get("mermaid_shape_positions", False):
            # 印刷領域外のセルは変換の対象外なので、説明にも書かない
            cells = grid if print_areas is None else {
                (r, c): text for (r, c), text in grid.items()
                if any(r0 <= r + 1 <= r1 and c0 <= c + 1 <= c1 for r0, c0, r1, c1 in print_areas)}
            try:
                positions = describe_positions(ws, anchor_marks(root), shapes, node_names, cells)
                lines += ["", POSITIONS_HEADING, "", *positions]
            except Exception as e:
                warn(f"Shape position description failed: {e}")
        return "\n".join(lines)

    except Exception as e:
        warn(f"Shape extraction failed: {e}")
        return None

def _v14_infer_edges(nodes: List[Dict], exist_edges: List[Dict], max_out: int = 2, v_bias: float = 1.0) -> List[Dict]:
    """Infer edges based on vertical proximity.

    図形の近さだけで線を作るため、変換では使わない (spec_appendix.md §C.4.4)。
    `excel_to_md` から公開しているため、互換性のために残している。
    """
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


    def unescape(text):
        """md_rows の文字は、Markdownの表のためにエスケープされている (cell_utils.md_escape)。"""
        text = str(text or "")
        if opts.get("markdown_escape_level", "safe") != "minimal":
            text = _re.sub(r"\\(.)", r"\1", text)
        return text.replace("\\|", "|").replace("<br>", "\n")

    def plain_or_quoted(text):
        """記号を含む文字は、Mermaidの文法エラーになるため引用符で囲む。"""
        text = str(text)
        return text if _re.fullmatch(r"[\w ]+", text) else f'"{_escape_mermaid_text(text)}"'

    def get_val(row, idx):
        try:
            if idx is None: return ""
            return unescape(row[idx]) if idx < len(row) else ""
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
            lines.append(f"  subgraph {plain_or_quoted(gname)}")
            for nid in sorted(groups[gname]):
                # find display name
                disp = None
                for k,v in nodes.items():
                    if v==nid: disp = k; break
                lines.append(f'    {nid}["{_escape_mermaid_text(str(disp))}"]')
            lines.append("  end")

    # nodes not in any group
    grouped = set().union(*groups.values()) if groups else set()
    for k, nid in sorted(nodes.items(), key=lambda kv: str(kv[0])):
        if nid in grouped:
            continue
        lines.append(f'  {nid}["{_escape_mermaid_text(str(k))}"]')

    # edges
    for (a,b,lab) in sorted(edges):
        if lab:
            lines.append(f'  {a} -->|{plain_or_quoted(lab)}| {b}')
        else:
            lines.append(f'  {a} --> {b}')
    lines.append("```")
    return "\n".join(lines)
