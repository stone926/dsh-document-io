import json
from io import BytesIO
import posixpath
from random import Random
from zipfile import ZipFile

import pytest
from PIL import Image
from lxml import etree
from pptx import Presentation
from pptx.chart.data import BubbleChartData, CategoryChartData, XyChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.opc.constants import CONTENT_TYPE, RELATIONSHIP_TYPE
from pptx.opc.package import Part
from pptx.opc.packuri import PackURI
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches

from dsh_document_worker.errors import DocumentError


def textbox(slide, text, left, top, width=3, height=0.3):
    shape = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    shape.text = text
    return shape


def read_deck(presentation, tmp_path, backend, config):
    source, output = tmp_path / "source.pptx", tmp_path / "reading"
    presentation.save(source)
    result = backend.parse(source, "pptx", output, config)
    view = (output / result["artifacts"]["view"]).read_text(encoding="utf-8")
    index = json.loads((output / result["artifacts"]["index"]).read_bytes())
    return view.splitlines(), index, result, output


def wrap_shape_choice(shape, requires, namespaces, fallback):
    mc = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
    shape_element = shape._element
    alternate = etree.Element(mc + "AlternateContent", nsmap=namespaces)
    shape_element.getparent().replace(shape_element, alternate)
    etree.SubElement(alternate, mc + "Choice", Requires=requires).append(shape_element)
    if fallback is not None:
        etree.SubElement(alternate, mc + "Fallback").append(fallback._element)


@pytest.mark.parametrize("requires,strict,has_fallback", [
    ("chartAlias", False, False), ("chartAlias", False, True), ("a chartAlias", False, True),
    ("a", False, True), ("chartAlias", True, True),
])
def test_alternate_chart_preserves_supported_series_data(tmp_path, backend, config, requires, strict, has_fallback):
    presentation = Presentation()
    slide = presentation.slides.add_slide(presentation.slide_layouts[6])
    data = CategoryChartData()
    data.categories = ["Q1"]
    data.add_series("Sales", [42])
    shape = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(1), Inches(4), Inches(4), data)
    fallback = textbox(slide, "Chart placeholder", 1, 1) if has_fallback else None
    chart_namespace = "http://schemas.openxmlformats.org/drawingml/2006/chart"
    if strict:
        chart_reference = shape._element.find(".//{" + chart_namespace + "}chart")
        chart_namespace = "http://purl.oclc.org/ooxml/drawingml/chart"
        chart_reference.tag = "{" + chart_namespace + "}chart"
    wrap_shape_choice(shape, requires, {"chartAlias": chart_namespace}, fallback)

    lines, _, result, output = read_deck(presentation, tmp_path, backend, config)
    if strict:
        assert lines == ["[Slide 1]", "Chart placeholder"]
    else:
        assert lines == ["[Slide 1]", '[chart; view="image" page=1]', "[Table #/tables/0]"]
        document = json.loads((output / result["artifacts"]["document"]).read_bytes())
        table, = document["tables"]
        assert [cell["text"] for cell in table["data"]["table_cells"]] == ["", "Sales", "Q1", "42"]


def test_alternate_smartart_preserves_supported_outline(tmp_path, backend, config):
    presentation = Presentation()
    slide = presentation.slides.add_slide(presentation.slide_layouts[6])
    diagram_namespace = "http://schemas.openxmlformats.org/drawingml/2006/diagram"
    drawing_namespace = "http://schemas.openxmlformats.org/drawingml/2006/main"
    office_relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    parent = "{00000000-0000-0000-0000-000000000001}"
    child = "{00000000-0000-0000-0000-000000000002}"
    model = f'''<dgm:dataModel xmlns:dgm="{diagram_namespace}" xmlns:a="{drawing_namespace}">
      <dgm:ptLst>
        <dgm:pt modelId="{parent}"><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Plan</a:t></a:r></a:p></dgm:t></dgm:pt>
        <dgm:pt modelId="{child}"><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Execute</a:t></a:r></a:p></dgm:t></dgm:pt>
      </dgm:ptLst>
      <dgm:cxnLst><dgm:cxn modelId="{{00000000-0000-0000-0000-000000000003}}" type="parOf"
        srcId="{parent}" destId="{child}" srcOrd="0" destOrd="0"/></dgm:cxnLst>
    </dgm:dataModel>'''
    diagram = Part(PackURI("/ppt/diagrams/data1.xml"), CONTENT_TYPE.DML_DIAGRAM_DATA, slide.part.package, model.encode())
    relationship = slide.part.relate_to(diagram, RELATIONSHIP_TYPE.DIAGRAM_DATA)
    shape = slide.shapes.add_table(1, 1, Inches(1), Inches(1), Inches(4), Inches(4))
    graphic_data = shape._element.find(f".//{{{drawing_namespace}}}graphicData")
    graphic_data.set("uri", diagram_namespace)
    graphic_data.remove(graphic_data[0])
    etree.SubElement(graphic_data, f"{{{diagram_namespace}}}relIds").set(f"{{{office_relationships}}}dm", relationship)
    fallback = textbox(slide, "SmartArt placeholder", 1, 1)
    wrap_shape_choice(shape, "a smart", {"smart": diagram_namespace}, fallback)

    lines, index, _, _ = read_deck(presentation, tmp_path, backend, config)
    assert lines == ["[Slide 1]", '[diagram: text only; view="image" page=1]', "- Plan", "  - Execute"]
    assert len(index["blocks"]) == 4


def test_alternate_picture_is_retained_over_a_text_placeholder(tmp_path, backend, config):
    presentation = Presentation()
    slide = presentation.slides.add_slide(presentation.slide_layouts[6])
    image = BytesIO()
    Image.new("RGB", (2, 3), "blue").save(image, format="PNG")
    image.seek(0)
    picture = slide.shapes.add_picture(image, Inches(1), Inches(1))
    wrap_shape_choice(picture, "a", {}, textbox(slide, "Picture placeholder", 1, 1))

    lines, _, result, _ = read_deck(presentation, tmp_path, backend, config)
    assert lines == ["[Slide 1]", "[Figure #/pictures/0]"]
    assert "pictures" in result["artifacts"]


def test_notes_preserve_indent_blank_lines_and_soft_breaks(tmp_path, backend, config):
    presentation = Presentation()
    slide = presentation.slides.add_slide(presentation.slide_layouts[6])
    textbox(slide, "Body", 1, 1)
    notes = slide.notes_slide.notes_text_frame
    notes.text = "Syntax tree\n  Function\v    Return\n\n  Next\n"
    lines, index, _, _ = read_deck(presentation, tmp_path, backend, config)
    assert lines == ["[Slide 1]", "Body", "[notes] Syntax tree", "  Function", "    Return", "", "  Next", ""]
    note, = (item for item in index["blocks"] if item["contentLayer"] == "notes")
    assert (note["startLine"], note["endLine"]) == (3, 8)


def test_columns_read_in_order_with_atomic_shapes_and_emu_bounds(tmp_path, backend, config):
    presentation = Presentation()
    slide = presentation.slides.add_slide(presentation.slide_layouts[5])
    slide.shapes.title.text = "Slide title"
    textbox(slide, "Right two", 6, 4)
    textbox(slide, "Left two", 1, 4)
    textbox(slide, "Right one", 6, 2)
    textbox(slide, "Left one\v  continued", 1, 2)
    lines, index, _, _ = read_deck(presentation, tmp_path, backend, config)
    assert lines == ["[Slide 1]", "# Slide title", "Left one", "  continued", "Left two", "Right one", "Right two"]
    location, = index["blocks"][2]["locations"]
    assert location["page"] == 1 and location["unit"] == "emu"
    assert location["bbox"] == dict(l=Inches(1), t=Inches(2), r=Inches(4), b=Inches(2.3), coord_origin="TOPLEFT")


def test_slide_number_fields_keep_source_text_and_do_not_reclassify_body(tmp_path, backend, config):
    presentation = Presentation()
    presentation._element.set("firstSlideNum", "5")
    slide = presentation.slides.add_slide(presentation.slide_layouts[6])
    for prefix in ("", "See slide "):
        shape = textbox(slide, prefix, 1, 1)
        paragraph = shape.text_frame.paragraphs[0]
        field = OxmlElement("a:fld")
        field.set("id", "{9B9C7B80-483A-4D84-A181-87422ADCE27D}")
        field.set("type", "slidenum")
        text = OxmlElement("a:t")
        text.text = "99"
        field.append(text)
        paragraph._p.append(field)
    textbox(slide, "2", 1, 2)
    lines, index, result, output = read_deck(presentation, tmp_path, backend, config)
    assert lines == ["[Slide 1]", "See slide 99", "2", "[furniture: slide-number] 5"]
    evidence = index["blocks"][-1]["sourceFurniture"]
    assert evidence["sourceObject"].startswith("ppt/slides/slide1.xml#shape-")
    assert evidence["slideNumber"] == 5
    structure = json.loads((output / result["artifacts"]["document"]).read_bytes())
    item, = (item for item in structure["texts"] if item["content_layer"] == "furniture")
    assert item["text"] == "99"


def test_full_width_text_regions_preserve_internal_column_order(tmp_path, backend, config):
    presentation = Presentation()
    slide = presentation.slides.add_slide(presentation.slide_layouts[6])
    textbox(slide, "Right two", 6, 4)
    textbox(slide, "Left two", 1, 4)
    textbox(slide, "Right one", 6, 2)
    textbox(slide, "Left one", 1, 2)
    textbox(slide, "Caption", 1, 5, width=8)
    textbox(slide, "Intro", 1, 1, width=8)
    textbox(slide, "03", 9.5, 6, width=0.5)
    lines, _, _, _ = read_deck(presentation, tmp_path, backend, config)
    assert lines == ["[Slide 1]", "Intro", "Left one", "Left two", "Right one", "Right two", "Caption", "03"]


def test_reordered_slide_prefix_keeps_original_part_name_and_audit_location(tmp_path, backend, config):
    presentation = Presentation()
    for label in ("First \uf022", "Second \uf023"):
        slide = presentation.slides.add_slide(presentation.slide_layouts[6])
        textbox(slide, label, 1, 1)
    slide_ids = presentation._element.sldIdLst
    slide_ids.insert(0, slide_ids[1])
    slide_ids[1].set("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id", "omitted")

    lines, _, result, output = read_deck(presentation, tmp_path, backend, dict(config, maxDocumentPages=1))
    assert lines == ["[Slide 1]", "Second [U+F023]"]
    structure = json.loads((output / result["artifacts"]["document"]).read_bytes())
    assert structure["texts"][0]["sourceObject"].startswith("ppt/slides/slide2.xml#shape-")
    audit = json.loads((output / result["artifacts"]["compatibilityAudit"]).read_bytes())
    assert [(alert["part"], alert["slide"]) for alert in audit["alerts"]] == [("ppt/slides/slide2.xml", 1)]


def test_slide_prefix_keeps_dependencies_of_an_alternate_main_part(tmp_path, backend, config, monkeypatch):
    presentation = Presentation()
    omitted = presentation.slides.add_slide(presentation.slide_layouts[5])
    kept = presentation.slides.add_slide(presentation.slide_layouts[5])
    kept.shapes.title.text = "Selected slide"
    kept.notes_slide.notes_text_frame.text = "Selected notes"
    kept.shapes.title.click_action.target_slide = omitted
    pixels = BytesIO()
    Image.new("RGB", (2, 2), "blue").save(pixels, format="PNG")
    pixels.seek(0)
    kept.shapes.add_picture(pixels, Inches(1), Inches(2))
    presentation._element.sldIdLst.insert(0, presentation._element.sldIdLst[1])
    original = BytesIO()
    presentation.save(original)

    source = tmp_path / "relocated.pptx"
    main = "deck/entry.xml"
    main_rels = "deck/_rels/entry.xml.rels"
    omitted_members = {"ppt/slides/slide1.xml", "ppt/slides/_rels/slide1.xml.rels"}
    with ZipFile(original) as package, ZipFile(source, "w") as rewritten:
        for name in package.namelist():
            data = package.read(name)
            if name in omitted_members:
                data = b"<incomplete-part"
            elif name in {"[Content_Types].xml", "_rels/.rels"}:
                data = data.replace(b"ppt/presentation.xml", main.encode())
            elif name == "ppt/presentation.xml":
                name = main
            elif name == "ppt/_rels/presentation.xml.rels":
                name = main_rels
                root = etree.fromstring(data)
                for relation in root:
                    target = posixpath.normpath(posixpath.join("ppt", relation.get("Target")))
                    relation.set("Target", "/" + target if target.endswith("slide2.xml") else "../" + target)
                data = etree.tostring(root)
            rewritten.writestr(name, data)
    original_bytes = source.read_bytes()
    open_member = ZipFile.open

    def check_member(archive, name, mode="r", *args, **kwargs):
        assert mode != "r" or getattr(name, "filename", name) not in omitted_members
        return open_member(archive, name, mode, *args, **kwargs)

    monkeypatch.setattr(ZipFile, "open", check_member)
    output = tmp_path / "reading"
    result = backend.parse(source, "pptx", output, dict(config, maxDocumentPages=1))
    view = (output / result["artifacts"]["view"]).read_text(encoding="utf-8").splitlines()
    assert view == ["[Slide 1]", "# Selected slide", "[Figure #/pictures/0]", "[notes] Selected notes"]
    structure = json.loads((output / result["artifacts"]["document"]).read_bytes())
    assert structure["texts"][0]["sourceObject"].startswith("ppt/slides/slide2.xml#shape-")
    assert "pictures" in result["artifacts"]
    assert source.read_bytes() == original_bytes


def test_xml_budget_is_checked_before_decompressing_reachable_chart(tmp_path, backend, config, monkeypatch):
    presentation = Presentation()
    slide = presentation.slides.add_slide(presentation.slide_layouts[6])
    chart = CategoryChartData()
    chart.categories = ["A"]
    chart.add_series("Series", [5])
    slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(1), Inches(4), Inches(4), chart)
    original = BytesIO()
    presentation.save(original)

    source = tmp_path / "source.pptx"
    chart_part = "ppt/charts/chart1.xml"
    with ZipFile(original) as package, ZipFile(source, "w") as rewritten:
        for name in package.namelist():
            data = package.read(name)
            if name == chart_part:
                data += b"<!--" + b" " * 32768 + b"-->"
            rewritten.writestr(name, data)
    with ZipFile(source) as package:
        low_limit = max(info.file_size for info in package.infolist() if info.filename != chart_part)
        high_limit = package.getinfo(chart_part).file_size
    config_low = dict(config, maxXmlBytes=low_limit)
    config_high = dict(config, maxXmlBytes=high_limit)
    open_member = ZipFile.open

    def check_member(archive, name, mode="r", *args, **kwargs):
        assert mode != "r" or getattr(name, "filename", name) != chart_part
        return open_member(archive, name, mode, *args, **kwargs)

    with monkeypatch.context() as limited:
        limited.setattr(ZipFile, "open", check_member)
        with pytest.raises(DocumentError) as rejected:
            backend.parse(source, "pptx", tmp_path / "limited", config_low)
    assert rejected.value.code == "DOCUMENT_TOO_LARGE"
    output = tmp_path / "reading"
    result = backend.parse(source, "pptx", output, config_high)
    assert result["parserFingerprint"] != backend.health(config_low)["parseFingerprint"]
    assert "[Table #/tables/0]" in (output / result["artifacts"]["view"]).read_text(encoding="utf-8")


@pytest.mark.parametrize("chart_type,factory,dimensions", [
    (XL_CHART_TYPE.XY_SCATTER, XyChartData, ("X", "Y")),
    (XL_CHART_TYPE.BUBBLE, BubbleChartData, ("X", "Y", "Size")),
])
def test_point_chart_preserves_axes_of_each_series(tmp_path, backend, config, chart_type, factory, dimensions):
    presentation = Presentation()
    slide = presentation.slides.add_slide(presentation.slide_layouts[6])
    data = factory()
    for name, points in (("A", (3, 5, 7)), ("B", (13, 15, 17))):
        data.add_series(name).add_data_point(*points[:len(dimensions)])
    slide.shapes.add_chart(chart_type, Inches(1), Inches(1), Inches(4), Inches(4), data)
    view, _, result, output = read_deck(presentation, tmp_path, backend, config)
    assert view == ["[Slide 1]", '[chart; view="image" page=1]', "[Table #/tables/0]"]
    structure = json.loads((output / result["artifacts"]["document"]).read_bytes())
    table, = structure["tables"]
    expected = [f"{name} ({dimension})" for name in ("A", "B") for dimension in dimensions]
    expected += list(map(str, (3, 5, 7)[:len(dimensions)] + (13, 15, 17)[:len(dimensions)]))
    assert [cell["text"] for cell in table["data"]["table_cells"]] == expected


def test_chart_declared_point_expansion_is_bounded(tmp_path, backend, config):
    presentation = Presentation()
    slide = presentation.slides.add_slide(presentation.slide_layouts[6])
    data = CategoryChartData()
    data.categories = ["A", "C"]
    data.add_series("Series", [5, 9])
    shape = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(1), Inches(4), Inches(4), data)
    shape.chart._element.xpath(".//c:cat//c:ptCount")[0].set("val", "1000000000")
    view, _, result, output = read_deck(presentation, tmp_path, backend, config)
    assert view == ["[Slide 1]", '[chart; view="image" page=1]']
    assert json.loads((output / result["artifacts"]["document"]).read_bytes())["tables"] == []


def test_picture_artifacts_reuse_identical_crops_and_fit_total_budget(tmp_path, backend, config):
    presentation = Presentation()
    slide = presentation.slides.add_slide(presentation.slide_layouts[6])
    source = BytesIO()
    Image.frombytes("RGB", (160, 120), Random(12).randbytes(160 * 120 * 3)).save(source, format="PNG")
    original_size = source.tell()
    for index in range(3):
        source.seek(0)
        picture = slide.shapes.add_picture(source, Inches(index + 1), Inches(1))
        if index != 0:
            picture.crop_left = 0.5
    view, _, result, output = read_deck(presentation, tmp_path, backend, config)
    assert view == ["[Slide 1]", "[Figure #/pictures/0]", "[Figure #/pictures/1]", "[Figure #/pictures/2]"]
    manifest = json.loads((output / result["artifacts"]["pictures"]).read_bytes())
    assert manifest[0]["width"] == 160 and manifest[1]["width"] == 80
    assert manifest[1]["artifact"] == manifest[2]["artifact"] != manifest[0]["artifact"]

    budget = original_size + 500
    limited_path = tmp_path / "limited"
    limited_path.mkdir()
    _, _, limited, output = read_deck(presentation, limited_path, backend, dict(config, maxArtifactBytes=budget))
    manifest = json.loads((output / limited["artifacts"]["pictures"]).read_bytes())
    assert manifest[0]["reason"] == "embedded-image-total-byte-budget"
    assert manifest[1]["artifact"] == manifest[2]["artifact"]
    names = [*limited["artifacts"].values(), manifest[1]["artifact"]]
    assert sum((output / name).stat().st_size for name in names) <= budget
