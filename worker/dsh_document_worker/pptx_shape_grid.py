from dataclasses import dataclass
from statistics import fmean

from .pptx_geometry import A, P, union
from .pptx_text import paragraph_text

GRID_LINE_TOLERANCE = 25400
MIN_GRID_ROWS = 2
MIN_GRID_COLUMNS = 2
MIN_GRID_CELLS = 4
MAX_GRID_CELLS = 10000
MIN_TILED_COVERAGE = 0.75
BLOCKING_TAGS = frozenset({P + "pic", P + "graphicFrame", P + "contentPart", P + "cxnSp"})


@dataclass
class GridCell:
    row: int
    column: int
    row_span: int
    col_span: int
    text: str
    shape_id: int


@dataclass
class ShapeGrid:
    rows: int
    columns: int
    cells: list
    box: tuple
    column_edges: list
    row_edges: list


def shape_text(element):
    body = element.find(P + "txBody")
    if body is None:
        return ""
    paragraphs = (paragraph_text(paragraph).strip() for paragraph in body.findall(A + "p"))
    return "\n".join(text for text in paragraphs if text)


@dataclass
class _Candidate:
    outer: tuple | None
    inner: tuple | None
    text: str
    shape_id: int


def _candidates(group, is_marker):
    found = []
    for child in group.children:
        leaves = list(child.leaves())
        if any(leaf.element.tag in BLOCKING_TAGS or is_marker(leaf.element) for leaf in leaves):
            return None
        texts = [(leaf, shape_text(leaf.element)) for leaf in leaves]
        texts = [(leaf, text) for leaf, text in texts if text]
        if not texts:
            continue
        if any(not leaf.grid_trusted for leaf, _ in texts):
            return None
        if child.is_group and len(texts) > 1:
            nested = _candidates(child, is_marker)
            if nested is None:
                return None
            found.extend(nested)
            continue
        leaf, text = texts[0]
        outer = union([item.box for item in leaves]) if all(item.box is not None for item in leaves) else None
        found.append(_Candidate(outer, leaf.box, text, leaf.shape.shape_id))
    return found


def _grid_lines(values):
    lines, cluster = [], []
    for value in sorted(values):
        if cluster and value - cluster[0] > GRID_LINE_TOLERANCE:
            lines.append(fmean(cluster))
            cluster = []
        cluster.append(value)
    if cluster:
        lines.append(fmean(cluster))
    return lines


def _line_index(lines, value):
    index = min(range(len(lines)), key=lambda number: abs(lines[number] - value))
    return index if abs(lines[index] - value) <= GRID_LINE_TOLERANCE else None


def _tiled(candidates, boxes):
    columns = _grid_lines([edge for box in boxes for edge in (box[0], box[2])])
    rows = _grid_lines([edge for box in boxes for edge in (box[1], box[3])])
    row_count, column_count = len(rows) - 1, len(columns) - 1
    if row_count < MIN_GRID_ROWS or column_count < MIN_GRID_COLUMNS or row_count * column_count > MAX_GRID_CELLS:
        return None
    cells, occupied = [], set()
    for candidate, box in zip(candidates, boxes):
        left, right = _line_index(columns, box[0]), _line_index(columns, box[2])
        top, bottom = _line_index(rows, box[1]), _line_index(rows, box[3])
        if None in (left, right, top, bottom) or right <= left or bottom <= top:
            return None
        positions = {(row, column) for row in range(top, bottom) for column in range(left, right)}
        if positions & occupied:
            return None
        occupied |= positions
        cells.append(GridCell(top, left, bottom - top, right - left, candidate.text, candidate.shape_id))
    covered_rows = {row for row, _ in occupied}
    covered_columns = {column for _, column in occupied}
    if (len(occupied) < MIN_TILED_COVERAGE * row_count * column_count
            or len(covered_rows) != row_count or len(covered_columns) != column_count):
        return None
    return ShapeGrid(row_count, column_count, cells, union(boxes), columns, rows)


def _aligned(candidates, boxes):
    columns = _grid_lines([box[0] for box in boxes])
    rows = _grid_lines([box[1] for box in boxes])
    if len(rows) < MIN_GRID_ROWS or len(columns) < MIN_GRID_COLUMNS or len(rows) * len(columns) != len(candidates):
        return None
    cells, occupied = [], set()
    for candidate, box in zip(candidates, boxes):
        position = (_line_index(rows, box[1]), _line_index(columns, box[0]))
        if None in position or position in occupied:
            return None
        occupied.add(position)
        cells.append(GridCell(position[0], position[1], 1, 1, candidate.text, candidate.shape_id))
    span = union(boxes)
    column_edges = columns + [max(box[2] for box in boxes)]
    row_edges = rows + [max(box[3] for box in boxes)]
    return ShapeGrid(len(rows), len(columns), cells, span, column_edges, row_edges)


def detect_shape_grid(group, is_marker=lambda element: False):
    candidates = _candidates(group, is_marker)
    if not candidates or len(candidates) < MIN_GRID_CELLS or len(candidates) > MAX_GRID_CELLS:
        return None
    if any(candidate.inner is None for candidate in candidates):
        return None
    inner = [candidate.inner for candidate in candidates]
    if all(candidate.outer is not None for candidate in candidates):
        outer = [candidate.outer for candidate in candidates]
        grid = _tiled(candidates, outer)
        if grid is not None:
            return grid
        if outer == inner:
            return _aligned(candidates, inner)
    return _tiled(candidates, inner) or _aligned(candidates, inner)
