from dsh_document_worker.pptx_table_fill import fill_pptx_table_cells


def test_fill_empty_cell_from_positioned_formula():
    raw = {
        "texts": [
            {"self_ref": "#/texts/0", "text": "$x+1$", "prov": [{"page_no": 1, "bbox": {"l": 50, "t": 10, "r": 70, "b": 20, "coord_origin": "TOPLEFT"}}]},
            {"text": "not a formula", "prov": [{"page_no": 1, "bbox": {"l": 10, "t": 30, "r": 30, "b": 40, "coord_origin": "TOPLEFT"}}]},
        ],
        "tables": [{
            "prov": [{"page_no": 1, "bbox": {"l": 0, "t": 0, "r": 100, "b": 100, "coord_origin": "TOPLEFT"}}],
            "data": {"num_rows": 2, "num_cols": 2, "table_cells": [
                {"start_row_offset_idx": 0, "start_col_offset_idx": 0, "text": "H", "row_span": 1, "col_span": 1},
            ]},
        }],
    }
    filled, sources = fill_pptx_table_cells(raw)
    assert filled == 1 and sources == ["#/texts/0"]
    table = raw["tables"][0]
    assert table["formulaCells"] == 1
    filled = [cell for cell in table["data"]["table_cells"] if cell["text"] == "$x+1$"]
    assert len(filled) == 1
    assert filled[0]["start_col_offset_idx"] == 1
    assert filled[0]["sourceObject"] == "#/texts/0"
    assert filled[0]["formulaSource"] == "#/texts/0"
    assert filled[0]["rawText"] == "$x+1$"
    assert filled[0]["associationConfidence"] == "geometry-contained-unique"
    assert filled[0]["start_row_offset_idx"] == 0


def test_does_not_fill_from_a_formula_that_spans_cells():
    raw = {
        "texts": [
            {"self_ref": "#/texts/0", "text": "$x+1$", "prov": [{"page_no": 1, "bbox": {"l": 0, "t": 0, "r": 100, "b": 50, "coord_origin": "TOPLEFT"}}]},
        ],
        "tables": [{
            "prov": [{"page_no": 1, "bbox": {"l": 0, "t": 0, "r": 100, "b": 100, "coord_origin": "TOPLEFT"}}],
            "data": {"num_rows": 2, "num_cols": 2, "table_cells": [
                {"start_row_offset_idx": 0, "start_col_offset_idx": 0, "text": "H", "row_span": 1, "col_span": 1},
            ]},
        }],
    }
    assert fill_pptx_table_cells(raw) == (0, [])
    assert raw["tables"][0]["data"]["num_rows"] == 2


def test_uses_actual_column_widths_for_cell_mapping():
    raw = {
        "texts": [
            {"self_ref": "#/texts/0", "text": "$x$", "prov": [{"page_no": 1, "bbox": {"l": 50, "t": 60, "r": 70, "b": 70, "coord_origin": "TOPLEFT"}}]},
        ],
        "tables": [{
            "prov": [{"page_no": 1, "bbox": {"l": 0, "t": 0, "r": 100, "b": 100, "coord_origin": "TOPLEFT"}}],
            "data": {"num_rows": 2, "num_cols": 2, "table_cells": [
                {"start_row_offset_idx": 0, "start_col_offset_idx": 0, "text": "H", "row_span": 1, "col_span": 1},
            ]},
        }],
    }
    raw["tables"][0]["columnWidths"] = [70, 30]
    filled, _ = fill_pptx_table_cells(raw)
    assert filled == 1
    cell = next(cell for cell in raw["tables"][0]["data"]["table_cells"] if cell["text"] == "$x$")
    assert cell["start_col_offset_idx"] == 0 and cell["start_row_offset_idx"] == 1


def test_explicit_empty_image_cell_accepts_a_unique_label_and_keeps_image_evidence():
    raw = {"texts": [{"self_ref": "#/texts/0", "text": "因素A", "prov": [{"page_no": 1,
        "bbox": dict(l=10, t=10, r=30, b=20)}]}], "tables": [{"data": {"num_rows": 1, "num_cols": 1,
        "table_cells": [dict(start_row_offset_idx=0, start_col_offset_idx=0, row_span=1, col_span=1,
                             text="[image cell]", rawText="", sourceObject="source-cell",
                             imageSources=[dict(part="ppt/media/image1.png")])]},
        "prov": [{"page_no": 1, "bbox": dict(l=0, t=0, r=100, b=100)}]}]}
    assert fill_pptx_table_cells(raw) == (1, ["#/texts/0"])
    table = raw["tables"][0]
    cell = table["data"]["table_cells"][0]
    assert cell["text"] == "因素A" and cell["rawText"] == "因素A"
    assert cell["sourceObject"] == "source-cell" and cell["textSource"] == "#/texts/0"
    assert not cell["visualOnly"] and len(table["imageCells"]) == 1
    assert "formulaSource" not in cell


def test_ambiguous_labels_are_not_arbitrarily_associated():
    raw = {"texts": [dict(self_ref=f"#/texts/{n}", text=f"label {n}",
        prov=[dict(page_no=1, bbox=dict(l=10, t=10, r=30, b=20))]) for n in range(2)],
        "tables": [dict(data=dict(num_rows=1, num_cols=1, table_cells=[]),
                        prov=[dict(page_no=1, bbox=dict(l=0, t=0, r=100, b=100))])]}
    assert fill_pptx_table_cells(raw) == (0, [])


def test_padded_formula_frames_keep_bounded_center_association():
    raw = {"texts": [dict(self_ref="#/texts/0", text="$x$",
        prov=[dict(page_no=1, bbox=dict(l=10, t=-10, r=30, b=60))])],
        "tables": [dict(data=dict(num_rows=2, num_cols=1, table_cells=[]),
                        prov=[dict(page_no=1, bbox=dict(l=0, t=0, r=100, b=100))])]}
    assert fill_pptx_table_cells(raw) == (1, ["#/texts/0"])
    cell = raw["tables"][0]["data"]["table_cells"][0]
    assert cell["associationConfidence"] == "geometry-center-unique"
    assert cell["start_row_offset_idx"] == 0


def test_nonempty_merged_cells_are_not_overwritten_or_filled_underneath():
    raw = {"texts": [dict(self_ref="#/texts/0", text="label",
        prov=[dict(page_no=1, bbox=dict(l=60, t=10, r=80, b=20))])],
        "tables": [dict(data=dict(num_rows=1, num_cols=2, table_cells=[dict(
            start_row_offset_idx=0, start_col_offset_idx=0, row_span=1, col_span=2, text="merged")]),
            prov=[dict(page_no=1, bbox=dict(l=0, t=0, r=100, b=100))])]}
    assert fill_pptx_table_cells(raw) == (0, [])
