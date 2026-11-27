from __future__ import annotations

from .table_semantics import IMAGE_CELL_MARKER, annotate_table_semantics


def _edges(start, end, count, weights):
    if not weights or len(weights) != count or min(weights) <= 0:
        weights = [1] * count
    result = [start]
    total = sum(weights)
    for value in weights:
        result.append(result[-1] + value * (end - start) / total)
    return result


def _fits(item, rect):
    return (item.get("coord_origin", "TOPLEFT") == "TOPLEFT"
            and item["r"] > item["l"] and item["b"] > item["t"]
            and item["l"] >= rect["l"] - 2 and item["r"] <= rect["r"] + 2
            and item["t"] >= rect["t"] - 2 and item["b"] <= rect["b"] + 2)


def _formula(item):
    text = str(item.get("text") or "").strip()
    return (text.startswith("$") and text.endswith("$")) or str(item.get("label") or "").lower() == "formula"


def _formula_fits(item, rect):
    x, y = (item["l"] + item["r"]) / 2, (item["t"] + item["b"]) / 2
    return (item.get("coord_origin", "TOPLEFT") == "TOPLEFT"
            and rect["l"] - 2 <= x <= rect["r"] + 2 and rect["t"] - 2 <= y <= rect["b"] + 2
            and 0 < item["r"] - item["l"] <= (rect["r"] - rect["l"]) * 1.15
            and 0 < item["b"] - item["t"] <= (rect["b"] - rect["t"]) * 1.6)


def fill_pptx_table_cells(raw):
    candidates = []
    for item in raw.get("texts") or []:
        text = str(item.get("text") or "").strip()
        prov = item.get("prov") or []
        if (not text or len(text) > 500 or len(prov) != 1 or not prov[0].get("bbox")
                or item.get("content_layer", "body") != "body"
                or item.get("label", "text") not in ("paragraph", "text", "formula")):
            continue
        candidates.append((item, prov[0].get("page_no"), prov[0]["bbox"]))
    slots = []
    for table in raw.get("tables") or []:
        data = table.get("data") or {}
        cells = data.setdefault("table_cells", [])
        rows, columns = int(data.get("num_rows") or 0), int(data.get("num_cols") or 0)
        prov = (table.get("prov") or [{}])[0]
        bbox, table_page = prov.get("bbox"), prov.get("page_no")
        if table.get("geometryTrusted") is False:
            continue
        if rows < 1 or columns < 1 or not bbox or bbox.get("coord_origin", "TOPLEFT") != "TOPLEFT":
            continue
        edges = _edges(bbox["l"], bbox["r"], columns, table.get("columnWidths"))
        row_edges = _edges(bbox["t"], bbox["b"], rows, table.get("rowHeights"))
        occupied = {}
        for cell in cells:
            r, c = cell["start_row_offset_idx"], cell["start_col_offset_idx"]
            for row in range(r, min(rows, r + int(cell.get("row_span") or 1))):
                for column in range(c, min(columns, c + int(cell.get("col_span") or 1))):
                    occupied[(row, column)] = cell
        for row in range(rows):
            for column in range(columns):
                cell = occupied.get((row, column))
                if cell:
                    if (row, column) != (cell["start_row_offset_idx"], cell["start_col_offset_idx"]):
                        continue
                    value = str(cell.get("rawText", cell.get("text")) or "").strip()
                    if value and value != IMAGE_CELL_MARKER:
                        continue
                row_span = int((cell or {}).get("row_span") or 1)
                col_span = int((cell or {}).get("col_span") or 1)
                rect = dict(l=edges[column], r=edges[min(columns, column + col_span)],
                            t=row_edges[row], b=row_edges[min(rows, row + row_span)])
                slots.append((table, cell, table_page, row, column, rect))
    associations, page_slots = {}, {}
    for index, slot in enumerate(slots):
        page_slots.setdefault(slot[2], []).append(index)
    for item, item_page, item_bbox in candidates:
        matches = [index for index in page_slots.get(item_page, ())
                   if _fits(item_bbox, slots[index][5]) or (_formula(item) and _formula_fits(item_bbox, slots[index][5]))]
        if len(matches) == 1:
            associations.setdefault(matches[0], []).append(item)
    filled, sources = 0, []
    for index, items in associations.items():
        if len(items) != 1:
            continue
        item = items[0]
        table, cell, _, row, column, rect = slots[index]
        if cell is None:
            cell = dict(row_span=1, col_span=1, start_row_offset_idx=row, end_row_offset_idx=row + 1,
                        start_col_offset_idx=column, end_col_offset_idx=column + 1,
                        column_header=False, row_header=False, row_section=False, fillable=False)
            table["data"]["table_cells"].append(cell)
        text = str(item["text"]).strip()
        source_ref = str(item.get("self_ref") or "")
        formula = _formula(item)
        confidence = "geometry-contained-unique" if _fits(item["prov"][0]["bbox"], rect) else "geometry-center-unique"
        cell.update(text=text, rawText=text, associationConfidence=confidence)
        if source_ref:
            cell.setdefault("sourceObject", source_ref)
            cell["textSource"] = source_ref
            if formula:
                cell["formulaSource"] = source_ref
            sources.append(source_ref)
            table.setdefault("formulaSources" if formula else "labelSources", []).append(source_ref)
        count_key = "formulaCells" if formula else "labelCells"
        table[count_key] = table.get(count_key, 0) + 1
        filled += 1
    for table in raw.get("tables") or []:
        annotate_table_semantics(table)
    return filled, sources
