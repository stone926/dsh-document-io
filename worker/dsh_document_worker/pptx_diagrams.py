from lxml import etree

DGM = "{http://schemas.openxmlformats.org/drawingml/2006/diagram}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
CONTENT_POINT_TYPES = frozenset({"node", "asst"})
MAX_DIAGRAM_POINTS = 5000
MAX_DIAGRAM_DEPTH = 9


def diagram_relationship(frame):
    for node in frame.iter(DGM + "relIds"):
        return node.get(R + "dm")
    return None


def _point_text(point):
    paragraphs = []
    for paragraph in point.iter(A + "p"):
        text = "".join(node.text or "" for node in paragraph.iter(A + "t")).strip()
        if text:
            paragraphs.append(text)
    return " ".join(paragraphs)


def _ordinal(connection):
    try:
        return int(connection.get("srcOrd", "0"))
    except ValueError:
        return 0


def diagram_outline(data):
    root = etree.fromstring(data, etree.XMLParser(resolve_entities=False, no_network=True))
    points = {}
    for point in root.iter(DGM + "pt"):
        if len(points) >= MAX_DIAGRAM_POINTS:
            break
        points[point.get("modelId")] = point
    children, has_parent = {}, set()
    for connection in root.iter(DGM + "cxn"):
        if connection.get("type", "parOf") != "parOf":
            continue
        source, target = connection.get("srcId"), connection.get("destId")
        if source in points and target in points:
            children.setdefault(source, []).append((_ordinal(connection), target))
            has_parent.add(target)
    outline, visited = [], set()

    roots = [identifier for identifier in points if identifier not in has_parent]
    for identifier in (*roots, *points):
        pending = [(identifier, 1)]
        while pending:
            identifier, depth = pending.pop()
            if identifier in visited:
                continue
            visited.add(identifier)
            point = points[identifier]
            text = _point_text(point) if point.get("type", "node") in CONTENT_POINT_TYPES else ""
            if text:
                outline.append((depth, text))
                depth = min(depth + 1, MAX_DIAGRAM_DEPTH)
            ordered = sorted(children.get(identifier, ()), key=lambda item: item[0], reverse=True)
            pending.extend((child, depth) for _, child in ordered)
    return outline
