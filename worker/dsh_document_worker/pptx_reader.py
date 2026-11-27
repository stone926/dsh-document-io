from dataclasses import dataclass, field
from itertools import islice

from lxml import etree

from . import PRESENTATION_STRUCTURE_SCHEMA
from .pptx_charts import chart_table, chart_title
from .pptx_compat import _is_object_marker
from .pptx_diagrams import diagram_outline, diagram_relationship
from .pptx_geometry import P, bbox_record, shape_tree, union
from .pptx_pictures import PictureStore, source_crop
from .pptx_shape_grid import detect_shape_grid
from .pptx_tables import native_table, table_cell, table_record
from .pptx_text import ListStyles, furniture_evidence, is_title, paragraph_text, shape_paragraphs
from .reading_order import reading_order
from .exhaustion import handling_memory_exhaustion

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
ROW_TOLERANCE = 45720
COMMENT_RELATIONSHIPS = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments",
    "http://schemas.microsoft.com/office/2018/10/relationships/comments",
)
AUTHOR_RELATIONSHIPS = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/commentAuthors",
    "http://schemas.microsoft.com/office/2018/10/relationships/authors",
)
MAX_MARKER_TITLE_CHARS = 120


def _local(tag):
    return tag.rsplit("}", 1)[-1] if isinstance(tag, str) else ""


@dataclass
class _Block:
    box: tuple | None
    items: list = field(default_factory=list)
    children: list | None = None
    title: bool = False


@dataclass
class PresentationReading:
    structure: dict
    sequence: list
    warnings: list
    picture_store: PictureStore
    shape_grids: int
    layers: set


class PresentationReader:
    def __init__(self, presentation, output, config, slide_limit):
        self.presentation = presentation
        self.config = config
        self.slide_limit = slide_limit
        self.pictures = PictureStore(output, config)
        self.texts, self.tables, self.picture_records = [], [], []
        self.sequence, self.warnings, self.layers = [], [], set()
        self.shape_grids = 0
        self.authors = None
        try:
            self.first_slide_number = int(presentation._element.get("firstSlideNum", "1"))
        except ValueError:
            self.first_slide_number = 1


    def _prov(self, box):
        return dict(page_no=self.page, **({"bbox": bbox_record(box)} if box is not None else {}))

    def _text(self, label, text, box, source_object, layer="body", **facts):
        item = dict(self_ref=f"#/texts/{len(self.texts)}", label=label, content_layer=layer, text=text,
                    prov=[self._prov(box)], sourceObject=source_object)
        item.update(facts)
        self.texts.append(item)
        self.layers.add(layer)
        return item

    def _table(self, table):
        table["self_ref"] = f"#/tables/{len(self.tables)}"
        self.tables.append(table)
        return table

    def _marker(self, kind, shape_id, text, box):
        return dict(self_ref=f"slide:{self.page}:shape:{shape_id}:{kind}", label="object_marker", content_layer="body",
                    text=text, prov=[self._prov(box)], generated=True)

    def _locator(self, shape):
        return f"{self.part}#shape-{shape.shape_id}"


    def _text_block(self, node, styles, furniture):
        shape = node.shape
        paragraphs = shape_paragraphs(shape, styles)
        if not paragraphs:
            return None
        if _is_object_marker(node.element):
            return _Block(node.box, [self._marker("embedded-object", shape.shape_id,
                                                  paragraphs[0].text, node.box)])
        locator = self._locator(shape)
        title = is_title(shape)
        items, heading = [], []
        for paragraph in paragraphs:
            source_object = f"{locator}/paragraph-{paragraph.number}"
            evidence = furniture_evidence(shape, paragraph.element, self.slide)
            if evidence is not None:
                evidence = dict(evidence, contentLayer="furniture", sourceObject=source_object,
                                slideNumber=self.page + self.first_slide_number - 1)
                furniture.append(self._text("paragraph", paragraph.text, node.box, source_object, "furniture", furniture=evidence))
            elif title and not paragraph.is_list:
                heading.append(paragraph)
            elif paragraph.is_list:
                items.append(self._text("list_item", paragraph.text, node.box, source_object,
                                        marker=paragraph.marker, depth=paragraph.depth))
            else:
                items.append(self._text("paragraph", paragraph.text, node.box, source_object))
        if heading:
            text = " ".join(paragraph.text.strip() for paragraph in heading)
            items.insert(0, self._text("title", text, node.box, f"{locator}/paragraph-{heading[0].number}"))
        return _Block(node.box, items, title=title) if items else None

    def _picture_block(self, node):
        shape = node.shape
        try:
            blob = shape.image.blob
        except (AttributeError, KeyError, ValueError, etree.LxmlError):
            if handling_memory_exhaustion():
                raise
            blob = None
        self.pictures.add(blob, source_crop(shape._element) if blob is not None else None)
        record = dict(self_ref=f"#/pictures/{len(self.picture_records)}", label="picture", content_layer="body",
                      prov=[self._prov(node.box)], sourceObject=self._locator(shape))
        description = shape._element.find(P + "nvPicPr/" + P + "cNvPr")
        if description is not None and description.get("descr"):
            record["description"] = description.get("descr")
        self.picture_records.append(record)
        self.layers.add("body")
        return _Block(node.box, [record])

    def _table_block(self, node):
        source_object = self._locator(node.shape) + "/table"
        if not node.grid_trusted:
            self.warnings.append(f"TABLE_GEOMETRY_UNVERIFIED: slide {self.page} {source_object} has no verified "
                                 "axis-aligned cell coordinates for positioned text association.")
        return _Block(node.box, [self._table(native_table(node.shape, self.page, node.box, source_object,
                                                         node.grid_trusted))])

    def _chart_block(self, node):
        shape = node.shape
        try:
            chart = shape.chart
        except (AttributeError, KeyError, ValueError, etree.LxmlError):
            if handling_memory_exhaustion():
                raise
            return _Block(node.box, [self._marker("chart", shape.shape_id, f'[chart; view="image" page={self.page}]', node.box)])
        title = " ".join(chart_title(chart).split())[:MAX_MARKER_TITLE_CHARS]
        marker = f'[chart{": " + title if title else ""}; view="image" page={self.page}]'
        items = [self._marker("chart", shape.shape_id, marker, node.box)]
        table = chart_table(chart, self.page, node.box, self._locator(shape) + "/chart")
        if table is not None:
            items.append(self._table(table))
        return _Block(node.box, items)

    def _diagram_block(self, node, relationship):
        shape = node.shape
        try:
            outline = diagram_outline(shape.part.related_part(relationship).blob)
        except (AttributeError, KeyError, ValueError, etree.LxmlError):
            if handling_memory_exhaustion():
                raise
            outline = []
        locator = self._locator(shape) + "/diagram"
        label = "diagram: text only" if outline else "diagram"
        items = [self._marker("diagram", shape.shape_id, f'[{label}; view="image" page={self.page}]', node.box)]
        for number, (depth, text) in enumerate(outline, 1):
            items.append(self._text("list_item", text, node.box, f"{locator}/point-{number}", marker="-", depth=depth))
        return _Block(node.box, items)

    def _grid_block(self, node, grid):
        locator = self._locator(node.shape)
        cells = [table_cell(cell.row, cell.column, cell.text, cell.row_span, cell.col_span,
                            sourceObject=f"{self.part}#shape-{cell.shape_id}", associationConfidence="shape-grid")
                 for cell in sorted(grid.cells, key=lambda cell: (cell.row, cell.column))]
        widths = [right - left for left, right in zip(grid.column_edges, grid.column_edges[1:])]
        heights = [bottom - top for top, bottom in zip(grid.row_edges, grid.row_edges[1:])]
        self.shape_grids += 1
        return _Block(grid.box, [self._table(table_record(
            self.page, grid.box, grid.rows, grid.columns, cells, locator + "/shape-grid",
            columnWidths=widths, rowHeights=heights, geometryTrusted=True,
            reconstruction=dict(method="shape-grid", cells=len(cells))))])

    def _blocks(self, nodes, styles, furniture):
        blocks = []
        for node in nodes:
            shape, tag = node.shape, node.element.tag
            block = None
            if node.is_group:
                grid = detect_shape_grid(node, _is_object_marker) if node.grid_trusted else None
                if grid is not None:
                    block = self._grid_block(node, grid)
                else:
                    children = self._blocks(node.children, styles, furniture)
                    if children:
                        block = _Block(node.box if node.box is not None else union([child.box for child in children]),
                                       children=children)
            elif tag == P + "graphicFrame":
                relationship = diagram_relationship(node.element)
                if getattr(shape, "has_table", False):
                    block = self._table_block(node)
                elif getattr(shape, "has_chart", False):
                    block = self._chart_block(node)
                elif relationship:
                    block = self._diagram_block(node, relationship)
                else:
                    block = _Block(node.box, [self._marker("drawing", shape.shape_id,
                                                          f'[drawing; view="image" page={self.page}]', node.box)])
            elif tag == P + "pic":
                block = self._picture_block(node)
            else:
                block = self._text_block(node, styles, furniture)
            if block is not None:
                blocks.append(block)
        return blocks

    def _ordered(self, blocks, top=False):
        if top:
            headings = [block for block in blocks if block.title]
            blocks = [block for block in blocks if not block.title]
        else:
            headings = []
        ordered = headings + [blocks[index] for index in reading_order([block.box for block in blocks], ROW_TOLERANCE)]
        items = []
        for block in ordered:
            items.extend(self._ordered(block.children) if block.children is not None else block.items)
        return items


    def _notes(self):
        if not self.slide.has_notes_slide:
            return []
        try:
            notes = self.slide.notes_slide
            frame = notes.notes_text_frame
        except (AttributeError, KeyError, ValueError, etree.LxmlError):
            if handling_memory_exhaustion():
                raise
            return []
        if frame is None:
            return []
        text = "\n".join(paragraph_text(paragraph, line_break="\n") for paragraph in frame._txBody.findall(A + "p"))
        if not text.strip():
            return []
        return [self._text("text", text, None, str(notes.part.partname).lstrip("/") + "#notes", "notes")]

    def _author_names(self):
        if self.authors is None:
            self.authors = {}
            try:
                for relationship in self.presentation.part.rels.values():
                    if relationship.reltype in AUTHOR_RELATIONSHIPS and not relationship.is_external:
                        root = etree.fromstring(relationship.target_part.blob, etree.XMLParser(resolve_entities=False, no_network=True))
                        for author in root:
                            if _local(author.tag) in ("cmAuthor", "author") and author.get("id") is not None:
                                self.authors[author.get("id")] = author.get("name", "")
            except (AttributeError, KeyError, ValueError, etree.LxmlError):
                if handling_memory_exhaustion():
                    raise
                self.authors = {}
        return self.authors

    def _comments(self):
        items = []
        try:
            relationships = [relationship for relationship in self.slide.part.rels.values()
                             if relationship.reltype in COMMENT_RELATIONSHIPS and not relationship.is_external]
        except (AttributeError, KeyError, ValueError, etree.LxmlError):
            if handling_memory_exhaustion():
                raise
            return items
        for relationship in relationships:
            try:
                part = relationship.target_part
                root = etree.fromstring(part.blob, etree.XMLParser(resolve_entities=False, no_network=True))
            except (AttributeError, KeyError, ValueError, etree.LxmlError):
                if handling_memory_exhaustion():
                    raise
                continue
            for number, comment in enumerate((node for node in root.iter() if _local(node.tag) == "cm"), 1):
                plain = next((node for node in comment if _local(node.tag) == "text"), None)
                body = next((node for node in comment if _local(node.tag) == "txBody"), None)
                if plain is not None:
                    text = (plain.text or "").strip()
                elif body is not None:
                    text = " ".join(filter(None, (paragraph_text(paragraph).strip() for paragraph in body.iter(A + "p"))))
                else:
                    text = ""
                if not text:
                    continue
                author = self._author_names().get(comment.get("authorId"), "")
                facts = {key: value for key, value in (("author", author), ("created", comment.get("dt") or comment.get("created"))) if value}
                items.append(self._text("comment", text, None, f"{str(part.partname).lstrip('/')}#comment-{number}", "notes", **facts))
        return items


    def _slide(self, page, slide):
        self.page, self.slide = page, slide
        self.part = str(slide.part.partname).lstrip("/")
        furniture = []
        blocks = self._blocks(shape_tree(slide.shapes), ListStyles(slide), furniture)
        self.sequence.extend(self._ordered(blocks, top=True))
        self.sequence.extend(self._notes())
        self.sequence.extend(self._comments())
        self.sequence.extend(furniture)

    def read(self):
        pages = {}
        size = dict(width=self.presentation.slide_width, height=self.presentation.slide_height)
        slide_ids = self.presentation._element.sldIdLst
        entries = slide_ids.sldId_lst if slide_ids is not None else ()
        for page, slide_id in enumerate(islice(entries, self.slide_limit), 1):
            slide = self.presentation.part.related_slide(slide_id.rId)
            pages[str(page)] = dict(page_no=page, size=size)
            self._slide(page, slide)
        structure = dict(schema=PRESENTATION_STRUCTURE_SCHEMA, pages=pages, texts=self.texts, tables=self.tables,
                         pictures=self.picture_records)
        return PresentationReading(structure, self.sequence, self.warnings, self.pictures, self.shape_grids, self.layers)


def read_presentation(source, output, config, slide_limit):
    from pptx import Presentation
    package = source if hasattr(source, "read") else str(source)
    return PresentationReader(Presentation(package), output, config, slide_limit).read()
