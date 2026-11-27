from dataclasses import dataclass

from .exhaustion import handling_memory_exhaustion

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
BULLET_TAGS = {A + "buChar": "bullet", A + "buAutoNum": "number", A + "buBlip": "bullet"}
MAX_LIST_LEVEL = 8
DATE_FIELD_TYPES = frozenset({"datetime", *(f"datetime{number}" for number in range(1, 14))})


def paragraph_text(paragraph, line_break=" "):
    return "".join(line_break if child.tag == A + "br" else "".join(node.text or "" for node in child.iter(A + "t"))
                   for child in paragraph if child.tag in (A + "r", A + "br", A + "fld"))


def paragraph_level(paragraph):
    properties = paragraph.find(A + "pPr")
    try:
        level = int(properties.get("lvl", "0")) if properties is not None else 0
    except ValueError:
        level = 0
    return min(MAX_LIST_LEVEL, max(0, level))


def _marker(properties):
    if properties is None:
        return None, None
    if properties.find(A + "buNone") is not None:
        return False, None
    for tag, kind in BULLET_TAGS.items():
        if properties.find(tag) is not None:
            return True, kind
    return None, None


def _level_properties(list_style, level):
    return list_style.find(f"{A}lvl{level + 1}pPr") if list_style is not None else None


def _body_list_style(element):
    body = element.find(P + "txBody")
    return body.find(A + "lstStyle") if body is not None else None


class ListStyles:

    def __init__(self, slide):
        self.slide = slide
        self._master_styles = {}

    def _placeholder(self, shape):
        try:
            return shape.placeholder_format if shape.is_placeholder else None
        except (AttributeError, KeyError, TypeError, ValueError):
            if handling_memory_exhaustion():
                raise
            return None

    def _layout_placeholder(self, placeholder):
        try:
            return self.slide.slide_layout.placeholders.get(placeholder.idx)
        except (AttributeError, KeyError, TypeError, ValueError):
            if handling_memory_exhaustion():
                raise
            return None

    def _master_style(self, placeholder):
        from pptx.enum.shapes import PP_PLACEHOLDER
        try:
            kind = placeholder.type
        except (AttributeError, KeyError, TypeError, ValueError):
            if handling_memory_exhaustion():
                raise
            kind = None
        name = ("bodyStyle" if kind in (PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT)
                else "titleStyle" if kind in (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE) else "otherStyle")
        if name not in self._master_styles:
            try:
                styles = self.slide.slide_layout.slide_master._element.find(P + "txStyles")
            except (AttributeError, KeyError, TypeError, ValueError):
                if handling_memory_exhaustion():
                    raise
                styles = None
            self._master_styles[name] = styles.find(P + name) if styles is not None else None
        return self._master_styles[name]

    def _master_placeholder(self, placeholder):
        try:
            return self.slide.slide_layout.slide_master.placeholders.get(placeholder.type)
        except (AttributeError, KeyError, TypeError, ValueError):
            if handling_memory_exhaustion():
                raise
            return None

    def _inherited(self, placeholder, level):
        layout = self._layout_placeholder(placeholder)
        if layout is None:
            return None, None
        master = self._master_placeholder(placeholder)
        for properties in (_level_properties(_body_list_style(layout._element), level),
                           _level_properties(_body_list_style(master._element), level) if master is not None else None,
                           _level_properties(self._master_style(placeholder), level)):
            decided = _marker(properties)
            if decided[0] is not None:
                return decided
        return None, None

    def marker(self, shape, paragraph):
        level = paragraph_level(paragraph)
        decided, kind = _marker(paragraph.find(A + "pPr"))
        if decided is None:
            decided, kind = _marker(_level_properties(_body_list_style(shape._element), level))
        placeholder = self._placeholder(shape) if decided is None else None
        if placeholder is not None:
            decided, kind = self._inherited(placeholder, level)
        if decided is None:
            return level > 0, None
        return decided, kind


def auto_number_start(paragraph):
    node = paragraph.find(A + "pPr/" + A + "buAutoNum")
    try:
        return max(1, int(node.get("startAt", "1"))) if node is not None else 1
    except ValueError:
        return 1


@dataclass
class TextParagraph:
    number: int
    element: object
    text: str
    is_list: bool = False
    marker: str = "-"
    depth: int = 1


def shape_paragraphs(shape, styles):
    body = shape._element.find(P + "txBody")
    if body is None:
        return []
    result, open_lists = [], []
    for number, paragraph in enumerate(body.findall(A + "p"), 1):
        text = paragraph_text(paragraph, line_break="\n")
        if not text.strip():
            continue
        is_list, kind = styles.marker(shape, paragraph)
        if not is_list:
            open_lists.clear()
            result.append(TextParagraph(number, paragraph, text))
            continue
        level = paragraph_level(paragraph)
        while open_lists and open_lists[-1]["level"] > level:
            open_lists.pop()
        if not open_lists or level > open_lists[-1]["level"]:
            open_lists.append(dict(level=level, counter=0))
        current = open_lists[-1]
        marker = "-"
        if kind == "number":
            if current["counter"] == 0:
                current["counter"] = auto_number_start(paragraph) - 1
            current["counter"] += 1
            marker = f"{current['counter']}."
        else:
            current["counter"] = 0
        result.append(TextParagraph(number, paragraph, text, True, marker, len(open_lists)))
    return result


def is_title(shape):
    from pptx.enum.shapes import PP_PLACEHOLDER
    try:
        return shape.is_placeholder and shape.placeholder_format.type in (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE)
    except (AttributeError, KeyError, TypeError, ValueError):
        return False


def furniture_evidence(shape, paragraph, slide):
    try:
        placeholder = shape.placeholder_format if shape.is_placeholder else None
    except (AttributeError, KeyError, TypeError, ValueError):
        placeholder = None
    if placeholder is not None:
        from pptx.enum.shapes import PP_PLACEHOLDER
        roles = {PP_PLACEHOLDER.SLIDE_NUMBER: "slide-number", PP_PLACEHOLDER.FOOTER: "footer",
                 PP_PLACEHOLDER.HEADER: "header", PP_PLACEHOLDER.DATE: "date"}
        inherited_from = None
        try:
            if placeholder.element.get("type") is None:
                layout = slide.slide_layout.placeholders.get(placeholder.idx)
                if layout is not None:
                    placeholder = layout.placeholder_format
                    inherited_from = str(slide.slide_layout.part.partname).lstrip("/")
            role = roles.get(placeholder.type)
        except (AttributeError, KeyError, TypeError, ValueError):
            role = None
        if role:
            evidence = dict(kind="placeholder", role=role, placeholderType=placeholder.type.name)
            if inherited_from:
                evidence["inheritedFrom"] = inherited_from
            return evidence
    children = [child for child in paragraph if child.tag in (A + "r", A + "br", A + "fld")]
    fields = [child for child in children if child.tag == A + "fld"]
    if not fields or any("".join(node.text or "" for node in child.iter(A + "t")).strip()
                         for child in children if child.tag != A + "fld"):
        return None
    types = [field.get("type", "").lower() for field in fields]
    if all(kind == "slidenum" for kind in types):
        return dict(kind="field", role="slide-number", fieldTypes=types)
    if all(kind in DATE_FIELD_TYPES for kind in types):
        return dict(kind="field", role="date", fieldTypes=types)
    return None
