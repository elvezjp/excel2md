# -*- coding: utf-8 -*-
"""シートの内容を、文章・表・画像のまとまりに分ける。

仕様書参照: §4.2 レイアウト解析フロー

設計書などの業務文書では、1枚のシートに見出し・文章・表が混在し、列幅を狭くそろえた
「方眼紙」の上に、結合や罫線で表を描くことが多い。ここではセルの位置と罫線だけを使って
まとまりに分け、Markdown の記法は plain_markdown に任せる。

値のあるセルは必ずどれか1つのまとまりに入る。判定を誤っても、内容は失われない。
"""

import re
import statistics
from bisect import bisect_right
from collections import deque
from dataclasses import dataclass, field
from typing import Any, Dict, Iterable, List, Optional, Sequence, Set, Tuple, Union

from .cell_utils import cell_display_value, normalize_numeric_text
from .table_detection import collect_hidden

Area = Tuple[int, int, int, int]

# 列幅の中央値がこの文字数以下のシートを方眼紙とみなす (Excel の既定は約 8.4)
_GRID_PAPER_WIDTH = 5.0

# 表の右の文字を、その行への注記とみなす列数
_NOTE_DISTANCE = 3

# 見出しや箇条書きの記号。単独のセルに置かれることがある
_MARKER_ONLY = re.compile(
    r"^(?:[・･•●○◎◦■□◆◇▪▼▶➢※＊*\-–]|[①-⑳]|\d{1,2}(?:[.．-]\d{1,2})*[.．)）]?|[(（]\d{1,2}[)）]|[a-zA-Z][.．)）])$"
)


# 工程表の帯のように、塗りつぶしで内容を表す空のセルに出力する印
FILL_MARK = "■"

# セルの位置 → 塗りつぶしの色 (RRGGBB。テーマの色などで分からないものは識別用の "?" 付きの文字列)
Fills = Dict[Tuple[int, int], str]


@dataclass
class Cell:
    """値のあるセル。結合セルは範囲全体で1つ。"""

    row: int
    col: int
    bottom: int
    right: int
    text: str
    source: Any


@dataclass
class Line:
    """文章の1行。通常はセル1つで、記号だけのセルと本文のセルに分かれることもある。"""

    cells: List[Cell]

    @property
    def row(self) -> int:
        return self.cells[0].row

    @property
    def col(self) -> int:
        return self.cells[0].col


@dataclass
class TextBlock:
    lines: List[Line]

    @property
    def top(self) -> int:
        return self.lines[0].row

    @property
    def left(self) -> int:
        return min(line.col for line in self.lines)

    @property
    def bottom(self) -> int:
        return max(cell.bottom for line in self.lines for cell in line.cells)


@dataclass
class TableBlock:
    """表。rows[行][列] は、その升目に入るセルのリスト。"""

    top: int
    left: int
    bottom: int
    right: int
    rows: List[List[List[Cell]]]
    images: List[str] = field(default_factory=list)
    numbers: List[int] = field(default_factory=list)  # 各行の、シートでの行番号 (罫線のある表だけ)
    fills: List[str] = field(default_factory=list)  # 塗りつぶしの印を付けた色。番号は 1 から


@dataclass
class ImageBlock:
    top: int
    left: int
    paths: List[str]

    @property
    def bottom(self) -> int:
        return self.top


@dataclass
class DrawingBlock:
    """図形やグラフから作った Markdown。"""

    top: int
    left: int
    markdown: str

    @property
    def bottom(self) -> int:
        return self.top


Block = Union[TextBlock, TableBlock, ImageBlock, DrawingBlock]


# ----------------------------------------------------------------------
# セルと罫線の読み取り
# ----------------------------------------------------------------------

def is_grid_paper(ws, area: Area) -> bool:
    """列幅を狭くそろえた「方眼紙」のシートかどうか。"""
    dimensions = getattr(ws, "column_dimensions", None)
    if not dimensions:
        return False
    sheet_format = getattr(ws, "sheet_format", None)
    default = getattr(sheet_format, "defaultColWidth", None) or getattr(sheet_format, "baseColWidth", None) or 8
    _, first, _, last = area
    widths = {}
    for dimension in dimensions.values():
        if dimension.width and dimension.min:
            for col in range(max(first, dimension.min), min(last, dimension.max or dimension.min) + 1):
                widths[col] = dimension.width
    values = [widths.get(col, default) for col in range(first, last + 1)]
    return len(values) >= 5 and statistics.median(values) <= _GRID_PAPER_WIDTH


class _Borders:
    """範囲内の罫線。"""

    def __init__(self):
        self.boxed: Set[Tuple[int, int]] = set()  # 2辺以上に罫線があるセル
        self.vertical: Set[Tuple[int, int]] = set()  # (行, 列): 列の左側に縦線がある
        self.horizontal: Set[Tuple[int, int]] = set()  # (行, 列): 行の上側に横線がある
        self.faces: Dict[Tuple[int, int], Area] = {}  # 四方を線で囲まれた、複数セルの長方形

    def add(self, row: int, col: int, sides: Tuple[bool, bool, bool, bool]) -> None:
        left, right, top, bottom = sides
        if left:
            self.vertical.add((row, col))
        if right:
            self.vertical.add((row, col + 1))
        if top:
            self.horizontal.add((row, col))
        if bottom:
            self.horizontal.add((row + 1, col))
        if sum(sides) >= 2:
            self.boxed.add((row, col))

    def find_faces(self) -> None:
        """四方を線で囲まれた長方形を探す。

        方眼紙では、セルを結合せず、複数のセルの外周にだけ線を引いて表の升目を描くことが多い。
        """
        if not self.vertical or not self.horizontal:
            return
        rows = [row for row, _ in self.vertical]
        cols = [col for _, col in self.horizontal]
        top, bottom, left, right = min(rows), max(rows), min(cols), max(cols)
        seen: Set[Tuple[int, int]] = set()
        for start in sorted(self.vertical & self.horizontal):  # 長方形の左上には、左と上の線がある
            if start in seen:
                continue
            seen.add(start)
            face = [start]
            closed = True
            for row, col in face:  # 見つけたセルを face に足しながら進む
                neighbors = []
                if (row, col) not in self.vertical:
                    neighbors.append((row, col - 1))
                if (row, col + 1) not in self.vertical:
                    neighbors.append((row, col + 1))
                if (row, col) not in self.horizontal:
                    neighbors.append((row - 1, col))
                if (row + 1, col) not in self.horizontal:
                    neighbors.append((row + 1, col))
                for near in neighbors:
                    if not (top <= near[0] <= bottom and left <= near[1] <= right):
                        closed = False
                    elif near not in seen:
                        seen.add(near)
                        face.append(near)
            box = (
                min(row for row, _ in face), min(col for _, col in face),
                max(row for row, _ in face), max(col for _, col in face),
            )
            size = (box[2] - box[0] + 1) * (box[3] - box[1] + 1)
            if closed and len(face) == size > 1:
                self.faces.update(dict.fromkeys(face, box))
        self.boxed.update(self.faces)


def _sides(cell, cache: Dict[Any, Tuple[bool, bool, bool, bool]]) -> Tuple[bool, bool, bool, bool]:
    key = getattr(getattr(cell, "_style", None), "borderId", None)
    if key is None or key not in cache:
        border = getattr(cell, "border", None)
        sides = tuple(
            getattr(getattr(border, name, None), "style", None) not in (None, "none")
            for name in ("left", "right", "top", "bottom")
        )
        if key is None:
            return sides  # type: ignore[return-value]
        cache[key] = sides  # type: ignore[assignment]
    return cache[key]


def _fill_color(cell) -> str:
    """塗りつぶしの色。塗りつぶしがないか白なら空文字列。"""
    fill = getattr(cell, "fill", None)
    if getattr(fill, "patternType", None) in (None, "none"):
        return ""
    color: Any = getattr(fill, "fgColor", None)
    kind = getattr(color, "type", None)
    if kind == "rgb":
        rgb = str(color.rgb)[-6:].upper()
        return "" if rgb == "FFFFFF" else rgb
    if kind == "theme":
        # テーマの 0 番は背景色 (通常は白)
        return "" if color.theme == 0 and not color.tint else f"?theme{color.theme}:{color.tint:.2f}"
    return "" if getattr(color, "indexed", None) in (1, 9, 64, 65) else f"?indexed{getattr(color, 'indexed', '')}"


def _centered_spans(slots: Dict[Tuple[int, int], bool], right: int) -> Dict[Tuple[int, int], int]:
    """「選択範囲内で中央」の文字が広がる右端の列。slots は、その配置のセル → 値があるか。"""
    spans = {}
    for (row, col), has_value in slots.items():
        if not has_value:
            continue
        end = col
        while end < right and slots.get((row, end + 1)) is False:
            end += 1
        if end > col:
            spans[row, col] = end
    return spans


def _perimeter(top: int, left: int, bottom: int, right: int) -> Iterable[Tuple[int, int]]:
    for col in range(left, right + 1):
        yield top, col
        yield bottom, col
    for row in range(top + 1, bottom):
        yield row, left
        yield row, right


def _iter_cells(ws, area: Area):
    cells = getattr(ws, "_cells", None)
    if cells is None:  # read_only
        for row in ws.iter_rows(min_row=area[0], min_col=area[1], max_row=area[2], max_col=area[3]):
            for cell in row:
                if getattr(cell, "row", None):
                    yield cell.row, cell.column, cell
        return
    for (row, col), cell in list(cells.items()):
        if area[0] <= row <= area[2] and area[1] <= col <= area[3]:
            yield row, col, cell


def _read(ws, area: Area, opts) -> Tuple[List[Cell], _Borders, Fills]:
    hidden_rows: Set[int] = set()
    hidden_cols: Set[int] = set()
    if opts.get("hidden_policy") == "exclude":
        hidden_rows, hidden_cols = collect_hidden(ws)

    merged = {}
    for rng in getattr(getattr(ws, "merged_cells", None), "ranges", None) or []:
        if area[0] <= rng.min_row <= area[2] and area[1] <= rng.min_col <= area[3]:
            box = rng.min_row, rng.min_col, min(rng.max_row, area[2]), min(rng.max_col, area[3])
            merged[box[:2]] = box

    borders = _Borders()
    cache: Dict[Any, Tuple[bool, bool, bool, bool]] = {}
    contents = []
    sides_of = {}
    fills: Fills = {}
    fill_cache: Dict[Any, str] = {}
    centered_cache: Dict[Any, bool] = {}
    centered: Dict[Tuple[int, int], bool] = {}
    for row, col, cell in _iter_cells(ws, area):
        sides = _sides(cell, cache)
        if any(sides):
            sides_of[row, col] = sides
            borders.add(row, col, sides)
        _, _, bottom, right = merged.get((row, col), (row, col, row, col))
        # 結合セルは、一部でも表示されていれば残す
        if hidden_rows and all(r in hidden_rows for r in range(row, bottom + 1)):
            continue
        if hidden_cols and all(c in hidden_cols for c in range(col, right + 1)):
            continue
        text = normalize_numeric_text(cell_display_value(cell, opts), opts)
        key = getattr(getattr(cell, "_style", None), "alignmentId", None)
        if key:
            if key not in centered_cache:
                centered_cache[key] = cell.alignment.horizontal == "centerContinuous"
            if centered_cache[key]:
                centered[row, col] = bool(text and text.strip())
        if text and text.strip():
            contents.append(Cell(row, col, bottom, right, text, cell))
        else:
            key = getattr(getattr(cell, "_style", None), "fillId", None)
            if key is not None and key not in fill_cache:
                fill_cache[key] = _fill_color(cell)
            color = fill_cache.get(key, "")
            if color:
                fills[row, col] = color

    spans = _centered_spans(centered, area[3])
    for content in contents if spans else []:
        content.right = max(content.right, spans.get((content.row, content.col), 0))

    # 結合セルの罫線は外周のセルに分かれているため、範囲全体で判定する
    for top, left, bottom, right in merged.values():
        edge = set(_perimeter(top, left, bottom, right))
        union = [any(sides_of.get(position, (False,) * 4)[i] for position in edge) for i in range(4)]
        if sum(union) >= 2:
            borders.boxed |= edge
    borders.find_faces()
    contents.sort(key=lambda cell: (cell.row, cell.col))
    return contents, borders, fills


# ----------------------------------------------------------------------
# 罫線で囲まれた表
# ----------------------------------------------------------------------

def _boxes(boxed: Set[Tuple[int, int]]) -> List[Area]:
    """罫線のあるセルのつながりを囲む矩形。"""
    remaining = set(boxed)
    boxes: List[Area] = []
    while remaining:
        start = remaining.pop()
        queue = deque([start])
        top, left, bottom, right = *start, *start
        while queue:
            row, col = queue.popleft()
            top, left, bottom, right = min(top, row), min(left, col), max(bottom, row), max(right, col)
            for near in ((row + 1, col), (row - 1, col), (row, col + 1), (row, col - 1)):
                if near in remaining:
                    remaining.remove(near)
                    queue.append(near)
        boxes.append((top, left, bottom, right))

    return sorted(boxes)


def _exclude_page_frames(contents: List[Cell], borders: _Borders) -> None:
    """ページ全体を囲む枠のように、表の升目ではない長方形を除く。

    表の下に続く本文の枠は、表と線を共有することが多い。左右に並ぶ升目がなく、3行以上の
    値を含む長方形は、升目ではなく文章の枠とみなす。
    """
    lines: Dict[Area, Set[int]] = {}
    for cell in contents:
        face = borders.faces.get((cell.row, cell.col))
        if face:
            lines.setdefault(face, set()).add(cell.row)
    for face, rows in lines.items():
        top, left, bottom, right = face
        beside = any((row, col) in borders.boxed for row in range(top, bottom + 1) for col in (left - 1, right + 1))
        if len(rows) >= 3 and not beside:
            inside = {(row, col) for row in range(top, bottom + 1) for col in range(left, right + 1)}
            borders.boxed -= inside
            for position in inside:
                del borders.faces[position]


def _merge_overlapping(boxes: List[Area]) -> List[Area]:
    merged = True
    while merged:
        merged = False
        result: List[Area] = []
        for box in boxes:
            for i, other in enumerate(result):
                if box[0] <= other[2] and other[0] <= box[2] and box[1] <= other[3] and other[1] <= box[3]:
                    result[i] = (
                        min(box[0], other[0]), min(box[1], other[1]), max(box[2], other[2]), max(box[3], other[3])
                    )
                    merged = True
                    break
            else:
                result.append(box)
        boxes = result
    return boxes


def _group_by_box(positions: Iterable[Any], boxes: List[Area], at=lambda p: p) -> List[List[Any]]:
    """位置 (行, 列) を、それを含む矩形ごとに分ける。どの矩形にも入らないものは除く。"""
    by_row: Dict[int, List[int]] = {}
    for i, box in enumerate(boxes):
        for row in range(box[0], box[2] + 1):
            by_row.setdefault(row, []).append(i)
    groups: List[List[Any]] = [[] for _ in boxes]
    for position in positions:
        row, col = at(position)
        for i in by_row.get(row, ()):
            if boxes[i][1] <= col <= boxes[i][3]:
                groups[i].append(position)
    return groups


def _column_starts(cells: List[Cell], box: Area, lines: Set[int]) -> List[int]:
    """表の各列の左端。縦線の位置で分け、縦線のない表では値の位置で分ける。"""
    starts = sorted({box[1]} | lines)
    inside: List[Dict[int, Set[int]]] = [{} for _ in starts]  # 縦線の間ごとの、行 → 値のある列
    for cell in cells:
        inside[_interval(starts, cell.col)].setdefault(cell.row, set()).add(cell.col)
    result = set(starts)
    for rows in inside:
        if sum(len(cols) > 1 for cols in rows.values()) >= 2:
            result |= set().union(*rows.values())
    return sorted(result)


def _bordered_table(
    cells: List[Cell], box: Area, vertical: Set[int], horizontal: Set[int],
    faces: Dict[Tuple[int, int], Area], repeat_merged: bool, fills: Fills,
) -> Optional[TableBlock]:
    """罫線の範囲を表にする。vertical は縦線のある列、horizontal は横線のある行。"""
    top, left, bottom, right = box
    starts = _column_starts(cells, box, vertical)
    # 囲まれた長方形の中のセルは、その左上の升目に入れる
    rows = _to_grid(cells, starts, repeat_merged, {
        id(cell): faces[cell.row, cell.col] for cell in cells if (cell.row, cell.col) in faces
    })
    if len({_interval(starts, cell.col) for cell in cells}) == 1:
        inner = range(cells[0].row + 1, cells[-1].row + 1)
        if horizontal.isdisjoint(inner):
            return None  # 枠で囲んだ文章

    # 1つの升目の文章を複数の行に分けて書いた部分を、元の升目に戻す
    result: List[List[List[Cell]]] = []
    numbers: List[int] = []
    previous = 0
    for number, row in rows:
        if result and not row[0] and horizontal.isdisjoint(range(previous + 1, number + 1)):
            for target, extra in zip(result[-1], row):
                target.extend(cell for cell in extra if cell not in target)
        else:
            result.append(row)
            numbers.append(number)
        previous = number
    colors = _mark_fills(result, numbers, starts, box, fills) if fills else []
    return TableBlock(top, left, bottom, right, _drop_empty_columns(result), numbers=numbers, fills=colors)


def _mark_fills(
    rows: List[List[List[Cell]]], numbers: List[int], starts: List[int], box: Area, fills: Fills,
) -> List[str]:
    """塗りつぶしで内容を表す表の、塗られた空の升目に印を入れる。使った色を返す。

    見出しの行や、1行おきの色分け、記入欄の列のような飾りの塗りつぶしは対象にしない。
    同じ行にも同じ列にも、塗られた升目と塗られていない升目がある表だけを対象にする。
    """
    merged = [cell for row in rows for cells in row for cell in cells if (cell.bottom, cell.right) != (cell.row, cell.col)]
    covered = {
        (r, c) for cell in merged for r in range(cell.row, min(cell.bottom, box[2]) + 1)
        for c in range(cell.col, min(cell.right, box[3]) + 1)
    }
    row_ends = [number - 1 for number in numbers[1:]] + [box[2]]
    column_ends = [start - 1 for start in starts[1:]] + [box[3]]
    filled: Dict[Tuple[int, int], str] = {}
    blank = set()
    for i, (top, bottom) in enumerate(zip(numbers, row_ends)):
        for j, (left, right) in enumerate(zip(starts, column_ends)):
            if rows[i][j]:
                continue
            slots = [(r, c) for r in range(top, bottom + 1) for c in range(left, right + 1) if (r, c) not in covered]
            color = next((fills[slot] for slot in slots if slot in fills), "")
            if color:
                filled[i, j] = color
            elif slots:
                blank.add((i, j))
    blank_rows, blank_columns = {i for i, _ in blank}, {j for _, j in blank}
    filled = {slot: color for slot, color in filled.items() if slot[0] in blank_rows}
    if not any(j in blank_columns for _, j in filled):
        return []
    colors = list(dict.fromkeys(color for _, color in sorted(filled.items())))
    for (i, j), color in filled.items():
        text = FILL_MARK + (str(colors.index(color) + 1) if len(colors) > 1 else "")
        rows[i][j].append(Cell(numbers[i], starts[j], numbers[i], starts[j], text, None))
    return ["" if color.startswith("?") else color for color in colors]


def _take_side_notes(tables: List[TableBlock], cells: List[Cell]) -> List[Cell]:
    """表のすぐ右に書かれた、行ごとの注記を表の最後の列に加える。残りのセルを返す。"""
    for table in tables:
        notes = [c for c in cells if table.top <= c.row <= table.bottom and c.col > table.right]
        if (
            not notes or len({cell.row for cell in notes}) < len(notes)
            or min(cell.col for cell in notes) > table.right + _NOTE_DISTANCE
            or any(  # 間に別の表がある
                table.right < other.left <= notes[0].col and other.top <= table.bottom and table.top <= other.bottom
                for other in tables
            )
            # 表の上下にも続く文章は、表と並べて書いた別の文章とみなす
            or any(cell.col > table.right and cell.row in (table.top - 1, table.bottom + 1) for cell in cells)
        ):
            continue
        for row in table.rows:
            row.append([])
        for note in notes:
            index = max(i for i, number in enumerate(table.numbers) if number <= max(note.row, table.numbers[0]))
            table.rows[index][-1].append(note)
        cells = [cell for cell in cells if not any(cell is note for note in notes)]
    return cells


def _interval(starts: List[int], col: int) -> int:
    return max(0, bisect_right(starts, col) - 1)


def _to_grid(
    cells: List[Cell], starts: List[int], repeat_merged: bool, faces: Optional[Dict[int, Area]] = None
) -> List[Tuple[int, List[List[Cell]]]]:
    """セルを (シートの行番号, 列ごとのセル) に並べる。"""
    rows: Dict[int, List[List[Cell]]] = {}

    def slots(row: int) -> List[List[Cell]]:
        if row not in rows:
            rows[row] = [[] for _ in starts]
        return rows[row]

    for cell in cells:
        top, left = (faces or {}).get(id(cell), (cell.row, cell.col))[:2]
        first = _interval(starts, left)
        slots(top)[first].append(cell)
        if not repeat_merged:
            continue
        for row in range(cell.row, cell.bottom + 1):
            for i in range(first, _interval(starts, cell.right) + 1):
                target = slots(row)[i]
                if cell not in target:
                    target.append(cell)
    return sorted(rows.items(), key=lambda item: item[0])


def _drop_empty_columns(rows: List[List[List[Cell]]]) -> List[List[List[Cell]]]:
    used = [i for i in range(len(rows[0])) if any(row[i] for row in rows)]
    return [[row[i] for i in used] for row in rows]


# ----------------------------------------------------------------------
# 罫線のない部分
# ----------------------------------------------------------------------

def _split_rows(rows: List[List[Cell]]) -> List[List[List[Cell]]]:
    """空行で分ける。"""
    groups: List[List[List[Cell]]] = []
    bottom = 0
    for row in rows:
        number = row[0].row
        if not groups or number > bottom + 1:
            groups.append([])
        groups[-1].append(row)
        bottom = max(bottom, *(cell.bottom for cell in row))
    return groups


def _split_text(block: TextBlock, breaks: Set[int]) -> List[Block]:
    """文章を、breaks の行の直後で分ける。"""
    parts: List[Block] = []
    lines: List[Line] = []
    for line in block.lines:
        if lines and not breaks.isdisjoint(range(lines[-1].row, line.row)):
            parts.append(TextBlock(lines))
            lines = []
        lines.append(line)
    return [*parts, TextBlock(lines)]


def _rows_of(cells: List[Cell]) -> List[List[Cell]]:
    rows: Dict[int, List[Cell]] = {}
    for cell in cells:
        rows.setdefault(cell.row, []).append(cell)
    return [rows[row] for row in sorted(rows)]


def _split_columns(rows: List[List[Cell]]) -> List[List[List[Cell]]]:
    """空の列をはさんで左右に並ぶ表を分ける。"""
    columns: Dict[int, List[Cell]] = {}
    for row in rows:
        for cell in row:
            columns.setdefault(cell.col, []).append(cell)
    order = sorted(columns)

    # その列から右に、2行2列以上の値がある列
    enough_to_right = set()
    seen: Set[int] = set()
    for col, right in reversed(list(zip(order, order[1:]))):
        seen.update(cell.row for near in (col, right) for cell in columns[near])
        if len(seen) >= 2:
            enough_to_right.add(col)

    parts: List[List[Cell]] = [[]]
    used: Set[int] = set()  # 今の部分で値のある列
    end = order[0]
    for col in order:
        if (
            col > end + 1 and col in enough_to_right
            and len(used) >= 2 and len({cell.row for cell in parts[-1]}) >= 2
        ):
            parts.append([])
            used = set()
        parts[-1] += columns[col]
        used.add(col)
        end = max(end, *(cell.right for cell in columns[col]))
    return [_rows_of(part) for part in parts] if len(parts) > 1 else [rows]


def _is_marked(row: List[Cell]) -> bool:
    """「1.」と「概要」のように、記号と本文が別のセルに分かれた行。"""
    return len(row) == 2 and bool(_MARKER_ONLY.match(row[0].text.strip()))


def _blocks_without_borders(rows: List[List[Cell]], grid_paper: bool, repeat_merged: bool) -> List[Block]:
    blocks: List[Block] = []
    lines: List[Line] = []

    def flush() -> None:
        if lines:
            blocks.append(TextBlock(list(lines)))
            lines.clear()

    i = 0
    while i < len(rows):
        row = rows[i]
        isolated = not (i + 1 < len(rows) and len(rows[i + 1]) > 1)
        if len(row) == 1 or (_is_marked(row) and (grid_paper or isolated)):
            lines.append(Line(row))
            i += 1
            continue
        end = _table_end(rows, i, grid_paper)
        if grid_paper and end == i + 1:
            lines.append(Line(row))
        else:
            flush()
            cells = [cell for r in rows[i:end] for cell in r]
            grid = [r for _, r in _to_grid(cells, sorted({cell.col for cell in cells}), repeat_merged)]
            blocks.append(TableBlock(
                cells[0].row, min(c.col for c in cells), max(c.bottom for c in cells), max(c.right for c in cells),
                _drop_empty_columns(grid),
            ))
        i = end
    flush()
    return blocks


def _table_end(rows: List[List[Cell]], start: int, grid_paper: bool) -> int:
    """rows[start] から始まる表の、最後の行の次の位置。"""
    columns = {cell.col for cell in rows[start]}
    left = min(columns)
    end = start + 1
    for i in range(start + 1, len(rows)):
        row = rows[i]
        if len(row) == 1:
            # 値が1つだけの行は、表の途中の行か、表の後に続く文章のどちらか
            cell = row[0]
            if cell.col < left or cell.col not in columns or cell.text.rstrip().endswith("。"):
                break
            if grid_paper and cell.col == left:
                break
        elif grid_paper and not columns & {cell.col for cell in row}:
            break
        columns |= {cell.col for cell in row}
        end = i + 1
    return end


# ----------------------------------------------------------------------

def analyze(
    ws, area: Area, opts, images: Optional[Dict[Tuple[int, int], List[str]]] = None,
    drawings: Sequence[DrawingBlock] = (),
) -> List[Block]:
    """area の内容をまとまりに分け、上から順に返す。

    images は画像の左上のセル → 画像のパス。表の中の画像はその表に、ほかは独立した
    まとまりになる。drawings は、その位置で文章を区切って間に入れる。
    """
    images = {
        cell: paths for cell, paths in (images or {}).items()
        if area[0] <= cell[0] <= area[2] and area[1] <= cell[1] <= area[3]
    }
    contents, borders, fills = _read(ws, area, opts)
    repeat_merged = opts.get("merge_policy", "top_left_only") != "top_left_only"
    blocks: List[Block] = []

    def position(cell: Cell) -> Tuple[int, int]:
        return cell.row, cell.col

    _exclude_page_frames(contents, borders)
    boxes = _boxes(borders.boxed)
    boxes = _merge_overlapping([box for box, inside in zip(boxes, _group_by_box(contents, boxes, position)) if inside])
    taken: Set[Tuple[int, int]] = set()
    for box, inside, vertical, horizontal in zip(
        boxes, _group_by_box(contents, boxes, position),
        _group_by_box(borders.vertical, boxes), _group_by_box(borders.horizontal, boxes),
    ):
        if len(inside) < 2:
            continue
        table = _bordered_table(inside, box, {col for _, col in vertical}, {row for row, _ in horizontal}, borders.faces, repeat_merged, fills)
        if table is not None:
            blocks.append(table)
            taken.update(position(cell) for cell in inside)
    remaining = [cell for cell in contents if position(cell) not in taken]
    remaining = _take_side_notes([block for block in blocks if isinstance(block, TableBlock)], remaining)

    loose = {}
    for anchor, paths in images.items():
        for block in blocks:
            if not isinstance(block, TableBlock):
                continue
            if block.top <= anchor[0] <= block.bottom and block.left <= anchor[1] <= block.right:
                block.images.extend(paths)
                break
        else:
            loose[anchor] = paths
    blocks += [ImageBlock(row, col, paths) for (row, col), paths in loose.items()]

    grid_paper = is_grid_paper(ws, area)
    blocks += drawings
    breaks = {row for row, _ in loose} | {block.top for block in drawings}
    for group in _split_rows(_rows_of(remaining)) if remaining else []:
        for part in [group] if grid_paper else _split_columns(group):
            for region in _split_rows(part):
                for block in _blocks_without_borders(region, grid_paper, repeat_merged):
                    # 横に図形やグラフがあっても、表は分けない
                    blocks += _split_text(block, breaks) if isinstance(block, TextBlock) else [block]

    # 同じ行では文章を画像や図形より先に置く
    blocks.sort(key=lambda block: (block.top, isinstance(block, (ImageBlock, DrawingBlock)), block.left))
    return blocks
