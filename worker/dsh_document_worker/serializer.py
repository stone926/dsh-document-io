import re
from dataclasses import dataclass, field

from . import PRESENTATION_PROVENANCE_UNIT, SERIALIZER_VERSION
from .errors import DocumentError

DISPLAY_CONTROLS = re.compile(
    r"[\x00-\x08\x0b-\x1f\x7f-\x9f\u061c\u200e\u200f\u202a-\u202e\u2066-\u2069\u2028\u2029]")
CONTINUATION_PREFIX = "[continued] "
LINE_PREFIX_RESERVE = 22
MAX_LIST_INDENT_LEVELS = 12
HEADING_LABELS = frozenset({"title", "section_header"})
TABLE_PLACEHOLDER = "[Table {reference}]"
FIGURE_PLACEHOLDER = "[Figure {reference}]"
LAYER_PREFIXES = {"notes": "[notes] "}
LABEL_PREFIXES = {"comment": "[comment] "}
SLIDE_MARKER_LABEL = "slide_marker"
SLIDE_NOTICE_LABEL = "slide_notice"
RESERVED_MARKER = re.compile(
    r"^[^\S\n]*\[(?:page|slide|sheet|workbook|formula|table|image|figure|media|textbox|labels|drawing|"
    r"chart|diagram|comment|footnote|endnote|note|small|code|continued|no extracted text)\b",
    re.IGNORECASE | re.MULTILINE,
)


def escape_source(text):
    text = str(text).replace("\r\n", "\n").replace("\r", "\n").expandtabs(4)
    return DISPLAY_CONTROLS.sub(lambda match: f"\\u{ord(match.group()):04x}", text)


def escape_source_markers(text):
    return RESERVED_MARKER.sub(lambda match: "\\" + match[0], text)


def slide_marker_text(page):
    return f"[Slide {page}]"


def slide_notice_text(page):
    return f'[no extracted text; view="image" page={page}]'


@dataclass
class _Entry:
    block_id: str
    locations: list
    text: str | None = None
    fields: dict = field(default_factory=dict)

    @property
    def page(self):
        return self.locations[0]["page"] if self.locations else None


class _ViewWriter:

    def __init__(self, max_line_chars, max_view_bytes):
        self.lines = []
        self.index = []
        self.total_bytes = 0
        self.chunk_units = max_line_chars - LINE_PREFIX_RESERVE
        self.max_view_bytes = max_view_bytes

    def append(self, text, block_id, locations, **fields):
        start = len(self.lines) + 1
        for original in text.split("\n"):
            for number, chunk in enumerate(self._chunks(original)):
                self._append_line((CONTINUATION_PREFIX if number else "") + chunk)
        entry = dict(startLine=start, endLine=len(self.lines), blockId=block_id, locations=locations)
        entry.update(fields)
        self.index.append(entry)

    def _chunks(self, line):
        chunks, chunk, units = [], "", 0
        for character in line:
            size = 2 if ord(character) > 0xffff else 1
            if units + size > self.chunk_units:
                chunks.append(chunk)
                chunk, units = "", 0
            chunk += character
            units += size
        chunks.append(chunk)
        return chunks

    def _append_line(self, line):
        self.total_bytes += len(line.encode("utf-8")) + 1
        if self.total_bytes > self.max_view_bytes:
            raise DocumentError("DOCUMENT_TOO_LARGE", "Complete text view exceeds its byte limit.", "serialize")
        self.lines.append(line)

    def text(self):
        return "\n".join(self.lines) + ("\n" if self.lines else "")



def _locations(item):
    locations = []
    for provenance in item.get("prov") or []:
        location = dict(page=provenance["page_no"])
        if provenance.get("bbox") is not None:
            location.update(bbox=provenance["bbox"], unit=PRESENTATION_PROVENANCE_UNIT, coordinateOrigin="TOPLEFT")
        locations.append(location)
    return locations


def _source_text(item):
    furniture = item.get("furniture") or {}
    text = str(furniture["slideNumber"]) if furniture.get("role") == "slide-number" else escape_source(item.get("text", ""))
    if not text.strip():
        return None
    label = item.get("label", "text")
    if item.get("content_layer") != "notes" and label != "list_item" and "\n" not in text:
        text = text.strip()
    text = escape_source_markers(text)
    if label in HEADING_LABELS:
        return "# " + text
    if label == "list_item":
        indent = "  " * min(MAX_LIST_INDENT_LEVELS, max(1, int(item.get("depth", 1))) - 1)
        return indent + escape_source(item.get("marker") or "-") + " " + text
    if label == "comment" and item.get("author"):
        return escape_source(item["author"]) + ": " + text
    return text


def _item_entry(item):
    reference, label = item["self_ref"], item.get("label", "text")
    layer = item.get("content_layer", "body")
    furniture = item.get("furniture")
    fields = dict(label=label, contentLayer=layer)
    if item.get("generated"):
        return _Entry(reference, _locations(item), item["text"], dict(fields, generated=True))
    if label == "table":
        text = TABLE_PLACEHOLDER.format(reference=reference)
    elif label == "picture":
        text = FIGURE_PLACEHOLDER.format(reference=reference)
    else:
        text = _source_text(item)
        if text is None:
            return _Entry(reference, _locations(item))
        if furniture is not None:
            text = f"[furniture: {furniture['role']}] " + text
            fields["sourceFurniture"] = furniture
        else:
            text = LABEL_PREFIXES.get(label, LAYER_PREFIXES.get(layer, "")) + text
    return _Entry(reference, _locations(item), text, fields)


def _write_slide_marker(writer, page):
    writer.append(slide_marker_text(page), f"slide:{page}:marker", [dict(page=page)],
                  label=SLIDE_MARKER_LABEL, contentLayer="body", generated=True)


def _write_empty_slide(writer, page):
    _write_slide_marker(writer, page)
    writer.append(slide_notice_text(page), f"slide:{page}:no-extracted-text", [dict(page=page)],
                  label=SLIDE_NOTICE_LABEL, contentLayer="body", generated=True)


def _write_slides(writer, entries, slide_count):
    slide_count = slide_count or 0
    with_lines = {entry.page for entry in entries if entry.text is not None and entry.page is not None}
    current_page, announced = None, 0

    def announce_empty_through(last):
        nonlocal announced
        for page in range(announced + 1, min(last, slide_count) + 1):
            if page not in with_lines:
                _write_empty_slide(writer, page)
        announced = max(announced, last)

    for entry in entries:
        if entry.text is None:
            continue
        if entry.page is not None and entry.page != current_page:
            announce_empty_through(entry.page - 1)
            current_page = entry.page
            announced = max(announced, current_page)
            _write_slide_marker(writer, current_page)
        writer.append(entry.text, entry.block_id, entry.locations, **entry.fields)
    announce_empty_through(slide_count)



def serialize_slides(items, slide_count, max_line_chars=1200, max_view_bytes=128 * 1024**2, suppressed=frozenset()):
    entries = [_item_entry(item) for item in items if item["self_ref"] not in suppressed]
    writer = _ViewWriter(max_line_chars, max_view_bytes)
    _write_slides(writer, entries, slide_count)
    return writer.text(), dict(serializerVersion=SERIALIZER_VERSION, totalLines=len(writer.lines), blocks=writer.index)
