# -*- coding: utf-8 -*-
"""シートの範囲・結合セル・非表示の行と列を扱う補助関数。"""

from typing import Dict, List, Set, Tuple


def collect_hidden(ws):
    """非表示の行番号と列番号 (1-based) の集合を返す。"""
    # read_only のワークシートは行・列の情報を持たない
    row_dimensions = getattr(ws, "row_dimensions", None) or {}
    column_dimensions = getattr(ws, "column_dimensions", None) or {}
    hidden_rows = {i for i, d in row_dimensions.items() if getattr(d, "hidden", False)}
    hidden_cols_idx: Set[int] = set()
    for key, d in column_dimensions.items():
        if getattr(d, "hidden", False):
            from openpyxl.utils import column_index_from_string
            try:
                # 連続する非表示列は先頭列の1件にまとめて保存され、範囲は min/max が持つ
                first = getattr(d, "min", None) or column_index_from_string(key)
                last = min(getattr(d, "max", None) or first, 16384)  # Excel の列数の上限
                hidden_cols_idx.update(range(first, last + 1))
            except Exception:
                pass
    return hidden_rows, hidden_cols_idx

def union_rects(rects: List[Tuple[int,int,int,int]]) -> List[Tuple[int,int,int,int]]:
    """Line-sweep union of rectangles (row-based), returns disjoint rectangles covering union."""
    if not rects:
        return []
    events: Dict[int, List[Tuple[str, Tuple[int, int]]]] = {}
    min_r = min(r0 for r0,_,r1,_ in rects)
    max_r = max(r1 for r0,_,r1,_ in rects)
    for r0,c0,r1,c1 in rects:
        events.setdefault(r0, []).append(("add",(c0,c1)))
        events.setdefault(r1+1, []).append(("rem",(c0,c1)))
    active: List[Tuple[int,int]] = []
    def merge_intervals(iv):
        if not iv:
            return []
        iv.sort()
        out = [list(iv[0])]
        for s,e in iv[1:]:
            if s <= out[-1][1]+0:
                out[-1][1] = max(out[-1][1], e)
            else:
                out.append([s,e])
        return [(a,b) for a,b in out]

    out_rects = []
    prev_row = None
    prev_spans = []
    # sweep rows
    for row in range(min_r, max_r+2):  # include sentinel
        for ev in events.get(row, []):
            kind,(s,e) = ev
            if kind=="add":
                active.append((s,e))
            else:
                try:
                    active.remove((s,e))
                except ValueError:
                    pass
        spans = merge_intervals(active)
        if prev_row is None:
            prev_row = row
            prev_spans = [(s,e) for s,e in spans]
            continue
        # If spans changed, close previous run
        if spans != prev_spans:
            # Close rectangles from prev_row to row-1
            for s,e in prev_spans:
                out_rects.append((prev_row, s, row-1, e))
            prev_row = row
            prev_spans = [(s,e) for s,e in spans]
    return out_rects

def build_merged_lookup(ws, area=None):
    """Map each cell (r,c) in a merged range to its top-left (r0,c0).

    If area is provided, only cells within the print area are included.

    Args:
        ws: Worksheet object
        area: Optional print area tuple (r0, c0, r1, c1). If provided, only merged cells
              that intersect with the print area are included, and only cells within
              the print area are added to the lookup.
    """
    lookup = {}
    for rng in getattr(ws, "merged_cells", []):
        try:
            r0,c0,r1,c1 = rng.min_row, rng.min_col, rng.max_row, rng.max_col
        except Exception:
            continue

        if area is not None:
            area_r0, area_c0, area_r1, area_c1 = area
            if r1 < area_r0 or r0 > area_r1 or c1 < area_c0 or c0 > area_c1:
                continue
            if r0 < area_r0 or c0 < area_c0:
                continue

            # Leave out the cells outside the print area
            r1, c1 = min(r1, area_r1), min(c1, area_c1)

        for R in range(r0, r1+1):
            for C in range(c0, c1+1):
                lookup[(R,C)] = (r0,c0)
    return lookup
