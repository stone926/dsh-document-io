from __future__ import annotations


IMAGE_CELL_MARKER = "[image cell]"


def annotate_table_semantics(table):
    images = []
    semantic_text = False
    for cell in (table.get("data") or {}).get("table_cells") or []:
        text = str(cell.get("text") or "")
        raw = str(cell.setdefault("rawText", "" if text == IMAGE_CELL_MARKER else text))
        has_text = bool(raw.strip())
        semantic_text = semantic_text or has_text
        sources = cell.get("imageSources") or []
        cell["visualOnly"] = bool(sources) and not has_text
        if sources:
            images.append(dict(row=cell["start_row_offset_idx"], column=cell["start_col_offset_idx"],
                               sourceObject=cell.get("sourceObject"), imageSources=sources))
            if not has_text:
                cell["text"] = IMAGE_CELL_MARKER
    table["imageCells"] = images
    table["visualOnly"] = bool(images) and not semantic_text
    return table
