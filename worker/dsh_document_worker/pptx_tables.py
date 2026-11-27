from .pptx_geometry import bbox_record
from .pptx_text import paragraph_text
from .table_semantics import annotate_table_semantics

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"


def table_cell(row, column, text, row_span=1, col_span=1, **facts):
    cell = dict(row_span=row_span, col_span=col_span,
                start_row_offset_idx=row, end_row_offset_idx=row + row_span,
                start_col_offset_idx=column, end_col_offset_idx=column + col_span,
                text=text, rawText=text, column_header=row == 0, row_header=False, row_section=False)
    cell.update(facts)
    return cell


def table_record(page, box, rows, columns, cells, source_object, **facts):
    table = dict(label="table", content_layer="body",
                 prov=[dict(page_no=page, **({"bbox": bbox_record(box)} if box is not None else {}))],
                 data=dict(num_rows=rows, num_cols=columns, table_cells=cells), sourceObject=source_object)
    table.update(facts)
    return annotate_table_semantics(table)


def _cell_text(cell):
    body = cell._tc.find(A + "txBody")
    paragraphs = [paragraph_text(paragraph).strip() for paragraph in body.findall(A + "p")] if body is not None else []
    return "\n".join(text for text in paragraphs if text)


def _cell_images(cell, part):
    images = []
    for blip in cell._tc.iter(A + "blip"):
        rel_id = blip.get(R + "embed") or blip.get(R + "link")
        image = dict(relationshipId=rel_id)
        if rel_id and rel_id in part.rels:
            relationship = part.rels[rel_id]
            image["part"] = (str(relationship.target_ref) if relationship.is_external
                             else str(relationship.target_part.partname).lstrip("/"))
            image["external"] = relationship.is_external
        images.append(image)
    return images


def native_table(shape, page, box, source_object, geometry_trusted):
    native = shape.table
    rows, columns = len(native.rows), len(native.columns)
    cells = []
    for row in range(rows):
        for column in range(columns):
            source = native.cell(row, column)
            if source.is_spanned:
                continue
            text = _cell_text(source)
            facts = dict(sourceObject=f"{source_object}/r{row + 1}c{column + 1}")
            if text:
                facts["associationConfidence"] = "native-cell"
                if text.startswith("$") and text.endswith("$"):
                    facts["formulaSource"] = facts["sourceObject"]
            images = _cell_images(source, shape.part)
            if images:
                facts["imageSources"] = images
            cells.append(table_cell(row, column, text, source.span_height, source.span_width, **facts))
    return table_record(page, box, rows, columns, cells, source_object,
                        columnWidths=[column.width for column in native.columns],
                        rowHeights=[row.height for row in native.rows],
                        geometryTrusted=geometry_trusted)
