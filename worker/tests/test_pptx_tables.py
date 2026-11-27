import io
import json

import pytest

from pptx import Presentation
from pptx.oxml.xmlchemy import OxmlElement
from PIL import Image

from dsh_document_worker.table_semantics import annotate_table_semantics


def _source(tmp_path):
    presentation = Presentation()
    slide = presentation.slides.add_slide(presentation.slide_layouts[6])
    shapes = []
    for row in range(3):
        shape = slide.shapes.add_table(1, 1, 100, 100 + row * 200, 100, 100)
        shape.table.cell(0, 0).text = "" if row == 1 else str(row)
        shapes.append(shape)
    stream = io.BytesIO()
    Image.new("RGB", (1, 1), "white").save(stream, "PNG")
    stream.seek(0)
    picture = slide.shapes.add_picture(stream, 0, 0)
    rel_id = picture._pic.blipFill.blip.rEmbed
    picture._element.getparent().remove(picture._element)
    fill = OxmlElement("a:blipFill")
    blip = OxmlElement("a:blip")
    blip.set("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed", rel_id)
    fill.append(blip)
    shapes[1].table.cell(0, 0)._tc.get_or_add_tcPr().append(fill)
    other_slide = presentation.slides.add_slide(presentation.slide_layouts[6])
    other_slide.shapes.add_table(1, 1, 100, 100, 100, 100).table.cell(0, 0).text = "later slide"
    path = tmp_path / "visual.pptx"
    presentation.save(path)
    return path


def _parse(source, tmp_path, backend, config):
    out = tmp_path / "parsed"
    result = backend.parse(source, "pptx", out, config)
    structure = json.loads((out / result["artifacts"]["document"]).read_text(encoding="utf-8"))
    view = (out / result["artifacts"]["view"]).read_text(encoding="utf-8").splitlines()
    return structure, view


def test_reads_native_image_table_with_source_order_and_relationship(tmp_path, backend, config):
    structure, view = _parse(_source(tmp_path), tmp_path, backend, config)
    assert [table["self_ref"] for table in structure["tables"]] == [f"#/tables/{n}" for n in range(4)]
    table = structure["tables"][1]
    assert table["visualOnly"] and len(table["imageCells"]) == 1
    cell = table["data"]["table_cells"][0]
    assert cell["text"] == "[image cell]" and cell["rawText"] == ""
    assert cell["imageSources"][0]["part"] == "ppt/media/image1.png"
    assert "slide1.xml#shape-" in cell["sourceObject"]
    assert structure["tables"][3]["data"]["table_cells"][0]["text"] == "later slide"
    assert view == ["[Slide 1]", "[Table #/tables/0]", "[Table #/tables/1]", "[Table #/tables/2]",
                    "[Slide 2]", "[Table #/tables/3]"]


def test_shared_semantics_distinguish_images_from_empty_cells_and_native_labels():
    table = dict(data=dict(table_cells=[dict(start_row_offset_idx=0, start_col_offset_idx=0,
        text="因素A", imageSources=[dict(part="image.png")]),
        dict(start_row_offset_idx=0, start_col_offset_idx=1, text="")]))
    annotate_table_semantics(table)
    assert not table["visualOnly"] and len(table["imageCells"]) == 1
    assert not table["data"]["table_cells"][0]["visualOnly"]
    assert table["data"]["table_cells"][1]["text"] == ""


def _group_source(tmp_path, rotation=None):
    presentation = Presentation()
    slide = presentation.slides.add_slide(presentation.slide_layouts[6])
    child = slide.shapes.add_table(1, 1, 100, 100, 100, 100)
    child.table.cell(0, 0).text = "group label"
    group = slide.shapes.add_group_shape()
    group._element.append(child._element)
    xfrm = group._element.grpSpPr.xfrm
    for node, values in ((xfrm.off, dict(x=1000, y=2000)), (xfrm.ext, dict(cx=200, cy=200)),
                         (xfrm.chOff, dict(x=100, y=100)), (xfrm.chExt, dict(cx=100, cy=100))):
        for key, value in values.items():
            node.set(key, str(value))
    if rotation:
        xfrm.set("rot", rotation)
    path = tmp_path / "grouped.pptx"
    presentation.save(path)
    return path


@pytest.mark.parametrize("rotation,geometry_trusted", [(None, True), ("5400000", False)])
def test_group_tables_propagate_slide_bounds_and_rotation(tmp_path, backend, config, rotation, geometry_trusted):
    structure, _ = _parse(_group_source(tmp_path, rotation), tmp_path, backend, config)
    table, = structure["tables"]
    assert table["geometryTrusted"] == geometry_trusted
    assert table["prov"][0]["bbox"] == dict(l=1000, t=2000, r=1200, b=2200, coord_origin="TOPLEFT")
    assert table["data"]["table_cells"][0]["text"] == "group label"


def _group_label_source(tmp_path, collision=False):
    presentation = Presentation()
    slide = presentation.slides.add_slide(presentation.slide_layouts[6])
    slide.shapes.add_table(1, 1, 0, 0, 100, 100)
    group = slide.shapes.add_group_shape()
    group.shapes.add_textbox(10, 10, 20, 10).text = "remote label"
    xfrm = group._element.grpSpPr.xfrm
    for node, values in ((xfrm.off, dict(x=1000, y=2000)), (xfrm.ext, dict(cx=100, cy=100)),
                         (xfrm.chOff, dict(x=0, y=0)), (xfrm.chExt, dict(cx=100, cy=100))):
        for key, value in values.items():
            node.set(key, str(value))
    if collision:
        slide.shapes.add_textbox(10, 10, 20, 10).text = "remote label"
    path = tmp_path / "group-label.pptx"
    presentation.save(path)
    return path


@pytest.mark.parametrize("collision", [False, True])
def test_grouped_text_uses_slide_space_even_when_identical_text_fills_a_cell(tmp_path, backend, config, collision):
    structure, view = _parse(_group_label_source(tmp_path, collision), tmp_path, backend, config)
    assert [item["prov"][0]["bbox"]["l"] for item in structure["texts"]] == ([1010, 10] if collision else [1010])
    assert view.count("remote label") == 1
    cell = structure["tables"][0]["data"]["table_cells"][0]
    assert cell["text"] == ("remote label" if collision else "")
    assert cell.get("textSource") == ("#/texts/1" if collision else None)
