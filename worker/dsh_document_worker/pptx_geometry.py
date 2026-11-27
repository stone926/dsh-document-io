from dataclasses import dataclass, field
from math import cos, isfinite, radians, sin

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
ROTATION_UNITS_PER_DEGREE = 60000
IDENTITY = (1.0, 0.0, 0.0, 1.0, 0.0, 0.0)


def _truthy(value):
    return value in ("1", "true")


def _integer(node, name):
    try:
        return int(node.get(name))
    except (TypeError, ValueError):
        return None


def _frame(node):
    if node is None:
        return None
    offset, extent = node.find(A + "off"), node.find(A + "ext")
    if offset is None or extent is None:
        return None
    values = [_integer(offset, "x"), _integer(offset, "y"), _integer(extent, "cx"), _integer(extent, "cy")]
    if any(value is None for value in values) or values[2] < 0 or values[3] < 0:
        return None
    rotation = _integer(node, "rot")
    if node.get("rot") is not None and rotation is None:
        return None
    degrees = ((rotation or 0) % (360 * ROTATION_UNITS_PER_DEGREE)) / ROTATION_UNITS_PER_DEGREE
    return (*values, degrees, _truthy(node.get("flipH")), _truthy(node.get("flipV")))


def _transform_node(element):
    for path in (P + "spPr/" + A + "xfrm", P + "grpSpPr/" + A + "xfrm", P + "xfrm"):
        node = element.find(path)
        if node is not None:
            return node
    return None


def compose(outer, inner):
    a, b, c, d, e, f = outer
    g, h, i, j, k, m = inner
    return (a * g + c * h, b * g + d * h, a * i + c * j, b * i + d * j, a * k + c * m + e, b * k + d * m + f)


def apply(matrix, x, y):
    a, b, c, d, e, f = matrix
    return a * x + c * y + e, b * x + d * y + f


def _about_centre(width, height, rotation, flip_h, flip_v):
    cx, cy = width / 2, height / 2
    sx, sy = (-1.0 if flip_h else 1.0), (-1.0 if flip_v else 1.0)
    angle = radians(rotation)
    cosine, sine = cos(angle), sin(angle)
    a, b, c, d = cosine * sx, sine * sx, -sine * sy, cosine * sy
    return (a, b, c, d, cx - a * cx - c * cy, cy - b * cx - d * cy)


def group_matrix(element):
    node = element.find(P + "grpSpPr/" + A + "xfrm")
    if node is None:
        return IDENTITY
    frame = _frame(node)
    child_offset, child_extent = node.find(A + "chOff"), node.find(A + "chExt")
    if frame is None:
        return None
    if child_offset is None and child_extent is None:
        child = (frame[0], frame[1], frame[2], frame[3])
    elif child_offset is None or child_extent is None:
        return None
    else:
        child = (_integer(child_offset, "x"), _integer(child_offset, "y"),
                 _integer(child_extent, "cx"), _integer(child_extent, "cy"))
        if any(value is None for value in child) or child[2] < 0 or child[3] < 0:
            return None
    x, y, width, height, rotation, flip_h, flip_v = frame
    if (width and not child[2]) or (height and not child[3]):
        return None
    try:
        scale_x = width / child[2] if child[2] else 1.0
        scale_y = height / child[3] if child[3] else 1.0
        local = (scale_x, 0.0, 0.0, scale_y, -child[0] * scale_x, -child[1] * scale_y)
        placed = compose((1.0, 0.0, 0.0, 1.0, float(x), float(y)),
                         compose(_about_centre(width, height, rotation, flip_h, flip_v), local))
    except OverflowError:
        return None
    return placed if all(isfinite(value) for value in placed) else None


def group_transform(element):
    node = element.find(P + "grpSpPr/" + A + "xfrm")
    if node is None or any(node.get(key) not in (None, "0", "false") for key in ("rot", "flipH", "flipV")):
        return None
    if any(node.find(A + tag) is None for tag in ("off", "ext", "chOff", "chExt")):
        return None
    child_extent = node.find(A + "chExt")
    if not _integer(child_extent, "cx") or not _integer(child_extent, "cy"):
        return None
    matrix = group_matrix(element)
    if matrix is None or matrix[0] <= 0 or matrix[3] <= 0:
        return None
    return matrix[0], matrix[3], matrix[4], matrix[5]


@dataclass
class ShapeNode:
    shape: object
    box: tuple | None
    grid_trusted: bool
    parent: "ShapeNode | None" = None
    children: list = field(default_factory=list)

    @property
    def element(self):
        return self.shape._element

    @property
    def is_group(self):
        return self.element.tag == P + "grpSp"

    def leaves(self):
        if not self.is_group:
            yield self
        for child in self.children:
            yield from child.leaves()


def _own_frame(shape):
    transform = _transform_node(shape._element)
    if transform is not None:
        return _frame(transform)
    try:
        values = (shape.left, shape.top, shape.width, shape.height)
    except (AttributeError, KeyError, TypeError, ValueError, OverflowError):
        return None
    if any(value is None for value in values) or values[2] < 0 or values[3] < 0:
        return None
    return (*map(int, values), 0.0, False, False)


def _slide_box(frame, matrix):
    x, y, width, height, rotation, _, _ = frame
    try:
        placed = compose(matrix, compose((1.0, 0.0, 0.0, 1.0, float(x), float(y)),
                                         _about_centre(width, height, rotation, False, False)))
        corners = [apply(placed, px, py) for px, py in ((0, 0), (width, 0), (0, height), (width, height))]
    except OverflowError:
        return None
    xs, ys = [corner[0] for corner in corners], [corner[1] for corner in corners]
    box = (min(xs), min(ys), max(xs), max(ys))
    return box if all(isfinite(value) for value in box) else None


def shape_tree(shapes, matrix=IDENTITY, parent=None):
    nodes = []
    for shape in shapes:
        frame = _own_frame(shape)
        box = _slide_box(frame, matrix) if frame is not None and matrix is not None else None
        grid_trusted = (box is not None and box[0] < box[2] and box[1] < box[3]
                        and matrix[0] > 0 and matrix[3] > 0 and matrix[1] == matrix[2] == 0
                        and frame[4:] == (0.0, False, False))
        node = ShapeNode(shape, box, grid_trusted, parent)
        if node.is_group:
            local = group_matrix(shape._element) if matrix is not None else None
            node.children = shape_tree(shape.shapes, compose(matrix, local) if local is not None else None, node)
        nodes.append(node)
    return nodes


def union(boxes):
    boxes = [box for box in boxes if box is not None]
    if not boxes:
        return None
    return (min(box[0] for box in boxes), min(box[1] for box in boxes),
            max(box[2] for box in boxes), max(box[3] for box in boxes))


def bbox_record(box):
    return dict(l=box[0], t=box[1], r=box[2], b=box[3], coord_origin="TOPLEFT")
