import copy
import json
import zipfile
from io import BytesIO
from pathlib import Path
import pytest

from lxml import etree
from pptx import Presentation
from dsh_document_worker.pptx_compat import flatten_alternate_content, _ole_frames

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
A14 = "{http://schemas.microsoft.com/office/drawing/2010/main}"
M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"


def test_flatten_alternate_content_keeps_choice_and_math_text(tmp_path, backend, config):
    source = tmp_path / "source.pptx"
    presentation = Presentation()
    slide = presentation.slides.add_slide(presentation.slide_layouts[6])
    shape = slide.shapes.add_textbox(0, 0, 1000000, 500000)
    shape.text_frame.text = "FALLBACK"
    presentation.save(source)
    original = source.read_bytes()

    with zipfile.ZipFile(source) as archive:
        slide_xml = archive.read("ppt/slides/slide1.xml")
        entries = [(info, archive.read(info.filename)) for info in archive.infolist()]
    root = etree.fromstring(slide_xml)
    shape_node = next(root.iter(P + "sp"))
    parent = shape_node.getparent()
    index = parent.index(shape_node)
    alternate = etree.Element(MC + "AlternateContent", nsmap={"mc": "http://schemas.openxmlformats.org/markup-compatibility/2006"})
    choice = etree.SubElement(alternate, MC + "Choice", Requires="a14",
                              nsmap={"a14": "http://schemas.microsoft.com/office/drawing/2010/main"})
    chosen_shape = copy.deepcopy(shape_node)
    for text_node in chosen_shape.iter(A + "t"):
        text_node.text = "CHOICE"
    choice.append(chosen_shape)
    fallback = etree.SubElement(alternate, MC + "Fallback")
    fallback_shape = copy.deepcopy(shape_node)
    for text_node in fallback_shape.iter(A + "t"):
        text_node.text = "FALLBACK"
    fallback.append(fallback_shape)
    parent.remove(shape_node)
    parent.insert(index, alternate)

    chosen_paragraph = next(choice.iter(A + "p"))
    math = etree.SubElement(chosen_paragraph, A14 + "m",
                            nsmap={"m": "http://schemas.openxmlformats.org/officeDocument/2006/math"})
    math_run = etree.SubElement(math, M + "oMath")
    math_text = etree.SubElement(math_run, M + "t")
    math_text.text = "  MATH  "

    modified = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    rewritten = tmp_path / "alternate.pptx"
    with zipfile.ZipFile(rewritten, "w", zipfile.ZIP_DEFLATED) as archive:
        for info, data in entries:
            archive.writestr(info, modified if info.filename == "ppt/slides/slide1.xml" else data)
    rewritten.replace(source)
    source_bytes = source.read_bytes()

    prepared, branches, maths, partial = flatten_alternate_content(source, BytesIO())
    assert branches == 1 and maths == 1 and partial == 0
    assert source.read_bytes() == source_bytes
    with zipfile.ZipFile(prepared) as archive:
        assert b"AlternateContent" not in archive.read("ppt/slides/slide1.xml")
    text = Presentation(prepared).slides[0].shapes[0].text_frame.text
    assert "FALLBACK" not in text
    assert "MATH" in text
    assert "$MATH$" in text
    output = tmp_path / "parsed"
    backend.parse(source, "pptx", output, config)
    assert (output / "view.txt").read_text(encoding="utf-8").splitlines() == ["[Slide 1]", "CHOICE $MATH$"]


def test_direct_parse_reads_a_regular_text_grid(tmp_path, backend, config):
    source = tmp_path / "grouped.pptx"
    presentation = Presentation()
    slide = presentation.slides.add_slide(presentation.slide_layouts[6])
    group = slide.shapes.add_group_shape()
    for row in range(3):
        for column in range(2):
            box = group.shapes.add_textbox(column * 1000000, row * 400000, 900000, 300000)
            box.text_frame.text = f"{row}{column}"
    presentation.save(source)
    original = source.read_bytes()

    out = tmp_path / "out"
    result = backend.parse(source, "pptx", out, config)
    assert source.read_bytes() == original
    document = json.loads((out / result["artifacts"]["document"]).read_text(encoding="utf-8"))
    table, = document["tables"]
    assert table["reconstruction"]["method"] == "shape-grid"
    cells = table["data"]["table_cells"]
    assert [cell["text"] for cell in cells] == ["00", "01", "10", "11", "20", "21"]
    assert all(cell["sourceObject"].startswith(SLIDE_PART + "#shape-") for cell in cells)
    assert (out / "view.txt").read_text(encoding="utf-8").splitlines() == ["[Slide 1]", "[Table #/tables/0]"]


def test_empty_choice_uses_readable_fallback(tmp_path):
    source = tmp_path / "fallback.pptx"
    presentation = Presentation()
    slide = presentation.slides.add_slide(presentation.slide_layouts[6])
    shape = slide.shapes.add_textbox(0, 0, 1000000, 500000)
    shape.text_frame.text = "VISIBLE"
    presentation.save(source)
    with zipfile.ZipFile(source) as archive:
        slide_xml = archive.read("ppt/slides/slide1.xml")
        entries = [(info, archive.read(info.filename)) for info in archive.infolist()]
    root = etree.fromstring(slide_xml)
    shape_node = next(root.iter(P + "sp"))
    parent = shape_node.getparent()
    index = parent.index(shape_node)
    alternate = etree.Element(MC + "AlternateContent", nsmap={"mc": "http://schemas.openxmlformats.org/markup-compatibility/2006"})
    choice = etree.SubElement(alternate, MC + "Choice", Requires="a14",
                              nsmap={"a14": "http://schemas.microsoft.com/office/drawing/2010/main"})
    empty = copy.deepcopy(shape_node)
    for text_node in empty.iter(A + "t"):
        text_node.text = ""
    choice.append(empty)
    fallback = etree.SubElement(alternate, MC + "Fallback")
    fallback.append(copy.deepcopy(shape_node))
    parent.remove(shape_node)
    parent.insert(index, alternate)
    modified = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    rewritten = tmp_path / "fallback-rewritten.pptx"
    with zipfile.ZipFile(rewritten, "w", zipfile.ZIP_DEFLATED) as archive:
        for info, data in entries:
            archive.writestr(info, modified if info.filename == "ppt/slides/slide1.xml" else data)
    rewritten.replace(source)
    prepared, branches, maths, partial = flatten_alternate_content(source, BytesIO())
    assert branches == 1 and maths == 0 and partial == 0
    assert Presentation(prepared).slides[0].shapes[0].text_frame.text == "VISIBLE"


def test_symbol_pass_covers_slides_notes_and_keeps_unknowns_visible(tmp_path):
    source = tmp_path / "symbols.pptx"
    presentation = Presentation()
    slide = presentation.slides.add_slide(presentation.slide_layouts[6])
    shape = slide.shapes.add_textbox(0, 0, 1000000, 500000)
    shape.text_frame.text = "A\uf0aeB\t\uf0d8C"
    properties = shape.text_frame.paragraphs[0].runs[0]._r.get_or_add_rPr()
    etree.SubElement(properties, A + "sym", typeface="SymbolMT")
    notes = slide.notes_slide.notes_text_frame
    notes.text = "\uf047\uf0c6"
    etree.SubElement(notes.paragraphs[0].runs[0]._r.get_or_add_rPr(), A + "sym", typeface="Symbol")
    unknown = slide.shapes.add_textbox(0, 0, 1000000, 500000)
    unknown.text_frame.text = "\uf0ae"
    presentation.save(source)
    original = source.read_bytes()
    audit = {}
    target, branches, maths, partial = flatten_alternate_content(source, BytesIO(), audit)
    result = Presentation(target)
    assert result.slides[0].shapes[0].text == "A→B\t¬C"
    assert result.slides[0].shapes[1].text == "[U+F0AE]"
    assert result.slides[0].notes_slide.notes_text_frame.text == "Γ∅"
    assert source.read_bytes() == original and (branches, maths, partial) == (0, 0, 0)
    assert {entry["code"] for entry in audit["alerts"]} == {"SYMBOL_PUA_DECODED", "SYMBOL_PUA_UNMAPPED"}
    assert any("notesSlides" in entry["part"] for entry in audit["mappings"])
    assert audit["unmapped"][0]["sourceCodepoint"] == "U+F0AE"


def test_empty_omml_has_explicit_source_reason(tmp_path):
    source = tmp_path / "empty.pptx"
    xml = f'<p:sld xmlns:p="{P[1:-1]}" xmlns:a="{A[1:-1]}" xmlns:a14="{A14[1:-1]}" xmlns:m="{M[1:-1]}"><a:p><a:r><a:t>visible</a:t></a:r><a14:m><m:oMath><m:r><m:t/></m:r></m:oMath></a14:m></a:p></p:sld>'
    with zipfile.ZipFile(source, "w") as archive:
        archive.writestr("ppt/slides/slide1.xml", xml)
    audit = {}
    target, _, math_count, partial = flatten_alternate_content(source, BytesIO(), audit)
    with zipfile.ZipFile(target) as archive:
        output = archive.read("ppt/slides/slide1.xml").decode()
    assert "visible" in output and "[equation unavailable: source empty]" in output and "oMath" not in output
    assert math_count == 1 and partial == 0
    assert audit["alerts"][0]["code"] == "MATH_SOURCE_EMPTY"
    assert audit["alerts"][0]["sourceId"].endswith(":math:0")


def test_symbol_font_slot_inherits_independently_of_run_latin_font(tmp_path):
    source = tmp_path / "inherited-symbol.pptx"
    xml = f'<p:sld xmlns:p="{P[1:-1]}" xmlns:a="{A[1:-1]}"><a:p><a:pPr><a:defRPr><a:sym typeface="Symbol"/></a:defRPr></a:pPr><a:r><a:rPr><a:latin typeface="Arial"/></a:rPr><a:t>A\uf0aeB</a:t></a:r></a:p></p:sld>'
    with zipfile.ZipFile(source, "w") as archive:
        archive.writestr("ppt/slides/slide1.xml", xml)
    audit = {}
    target, *_ = flatten_alternate_content(source, BytesIO(), audit)
    with zipfile.ZipFile(target) as archive:
        root = etree.fromstring(archive.read("ppt/slides/slide1.xml"))
    assert next(root.iter(A + "t")).text == "A→B"
    assert not audit.get("unmapped")


@pytest.mark.parametrize('has_image', [True, False])
def test_empty_math_choice_retains_available_image_or_explicit_marker(tmp_path, has_image):
    source = tmp_path / "empty-fallback.pptx"
    xml = f'<p:sld xmlns:p="{P[1:-1]}" xmlns:a="{A[1:-1]}" xmlns:a14="{A14[1:-1]}" xmlns:m="{M[1:-1]}" xmlns:mc="{MC[1:-1]}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><mc:AlternateContent><mc:Choice Requires="a14"><p:sp><p:txBody><a:p><a14:m><m:oMath/></a14:m></a:p></p:txBody></p:sp></mc:Choice><mc:Fallback><p:sp><p:nvSpPr><p:cNvPr id="4" name="formula"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></a:xfrm><a:blipFill><a:blip r:embed="rId2"/></a:blipFill></p:spPr></p:sp></mc:Fallback></mc:AlternateContent></p:sld>'
    with zipfile.ZipFile(source, "w") as archive:
        archive.writestr("ppt/slides/slide1.xml", xml)
        archive.writestr('ppt/slides/_rels/slide1.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/formula.png"/></Relationships>')
        from PIL import Image
        from io import BytesIO
        pixels = BytesIO()
        Image.new('RGB', (1, 1), 'black').save(pixels, format='PNG')
        archive.writestr('ppt/media/formula.png', pixels.getvalue() if has_image else b'')
    audit = {}
    target, branches, maths, partial = flatten_alternate_content(source, BytesIO(), audit)
    with zipfile.ZipFile(target) as archive:
        root = etree.fromstring(archive.read("ppt/slides/slide1.xml"))
    assert not list(root.iter(M + "oMath"))
    if has_image:
        assert list(root.iter(P + 'pic'))
        assert root.find('.//' + P + 'blipFill/' + A + 'blip').get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed') == 'rId2'
        assert audit['alerts'][0]['fallback'] == 'embedded-image'
    else:
        assert not list(root.iter(P + 'pic'))
        assert next(root.iter(A + 't')).text == '[equation unavailable: source empty]'
        assert audit['alerts'][0]['fallback'] == 'image-part-empty-or-unavailable'
    assert branches == maths == 1 and partial == 0


def test_symbol_audit_uses_presentation_order_and_notes_relationship(tmp_path):
    source = tmp_path / "reordered.pptx"
    relationships = "http://schemas.openxmlformats.org/package/2006/relationships"
    office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    xml = f'<p:sld xmlns:p="{P[1:-1]}" xmlns:a="{A[1:-1]}"><a:p><a:r><a:rPr><a:sym typeface="Symbol"/></a:rPr><a:t>\uf0ae</a:t></a:r></a:p></p:sld>'
    with zipfile.ZipFile(source, "w") as archive:
        archive.writestr('ppt/presentation.xml', f'<p:presentation xmlns:p="{P[1:-1]}" xmlns:r="{office}"><p:sldIdLst><p:sldId id="257" r:id="second"/><p:sldId id="256" r:id="first"/></p:sldIdLst></p:presentation>')
        archive.writestr('ppt/_rels/presentation.xml.rels', f'<Relationships xmlns="{relationships}"><Relationship Id="first" Type="{office}/slide" Target="slides/slide1.xml"/><Relationship Id="second" Type="{office}/slide" Target="slides/slide99.xml"/></Relationships>')
        archive.writestr('ppt/slides/slide1.xml', xml)
        archive.writestr('ppt/slides/slide99.xml', xml)
        archive.writestr('ppt/notesSlides/notesSlide8.xml', xml)
        archive.writestr('ppt/notesSlides/_rels/notesSlide8.xml.rels', f'<Relationships xmlns="{relationships}"><Relationship Id="slide" Type="{office}/slide" Target="../slides/slide1.xml"/></Relationships>')
    audit = {}
    flatten_alternate_content(source, BytesIO(), audit)
    by_part = {entry['part']: entry['slide'] for entry in audit['alerts']}
    assert by_part == {'ppt/slides/slide99.xml': 1, 'ppt/slides/slide1.xml': 2, 'ppt/notesSlides/notesSlide8.xml': 2}


OLE_URI = "http://schemas.openxmlformats.org/presentationml/2006/ole"
FRAME_ID, FRAME_LEFT, FRAME_TOP, FRAME_WIDTH, FRAME_HEIGHT = 7, 914400, 1828800, 1828800, 457200
FALLBACK_TEXT_ID = 11
SIBLING_ID = 12
GROUP_ID = 13
SLIDE_PART = "ppt/slides/slide1.xml"


def _png_bytes():
    from io import BytesIO
    from PIL import Image
    pixels = BytesIO()
    Image.new("RGB", (4, 2), "black").save(pixels, format="PNG")
    return pixels.getvalue()


def _ole_frame(picture, program, alternate=True):
    frame = etree.Element(P + "graphicFrame")
    nonvisual = etree.SubElement(frame, P + "nvGraphicFramePr")
    etree.SubElement(nonvisual, P + "cNvPr", id=str(FRAME_ID), name="Object 7")
    etree.SubElement(nonvisual, P + "cNvGraphicFramePr")
    etree.SubElement(nonvisual, P + "nvPr")
    transform = etree.SubElement(frame, P + "xfrm")
    etree.SubElement(transform, A + "off", x=str(FRAME_LEFT), y=str(FRAME_TOP))
    etree.SubElement(transform, A + "ext", cx=str(FRAME_WIDTH), cy=str(FRAME_HEIGHT))
    data = etree.SubElement(etree.SubElement(frame, A + "graphic"), A + "graphicData", uri=OLE_URI)

    def ole_object(with_preview):
        node = etree.Element(P + "oleObj", name="Equation", progId=program)
        etree.SubElement(node, P + "embed")
        if with_preview and picture is not None:
            node.append(copy.deepcopy(picture))
        return node

    if alternate:
        content = etree.SubElement(data, MC + "AlternateContent")
        etree.SubElement(content, MC + "Choice", Requires="a14", nsmap={"a14": A14[1:-1]}).append(ole_object(False))
        etree.SubElement(content, MC + "Fallback").append(ole_object(True))
    else:
        data.append(ole_object(True))
    return frame


def _wrapped_ole_frame(picture, program, fallback_text=None, with_fallback=True):
    content = etree.Element(MC + "AlternateContent")
    etree.SubElement(content, MC + "Choice", Requires="a14", nsmap={"a14": A14[1:-1]}).append(_ole_frame(None, program, alternate=False))
    if not with_fallback:
        return content
    fallback = etree.SubElement(content, MC + "Fallback")
    if fallback_text is not None:
        fallback.append(fallback_text)
    if picture is not None:
        fallback.append(copy.deepcopy(picture))
    return content


def _alternate_content(choice, fallback=None):
    content = etree.Element(MC + "AlternateContent")
    etree.SubElement(content, MC + "Choice", Requires="a14", nsmap={"a14": A14[1:-1]}).extend(choice)
    if fallback is not None:
        etree.SubElement(content, MC + "Fallback").extend(fallback)
    return content


def _shape_like(template, shape_id, text):
    shape = copy.deepcopy(template)
    next(shape.iter(A + "t")).text = text
    next(shape.iter(P + "cNvPr")).set("id", str(shape_id))
    return shape


def _bare_frame(program):
    return _ole_frame(None, program, alternate=False)


def _group_shape(children, shape_id=GROUP_ID, bounds=None, child_bounds=None, rotation=None):
    frame_box = (FRAME_LEFT, FRAME_TOP, FRAME_WIDTH, FRAME_HEIGHT)
    group = etree.Element(P + "grpSp")
    nonvisual = etree.SubElement(group, P + "nvGrpSpPr")
    etree.SubElement(nonvisual, P + "cNvPr", id=str(shape_id), name=f"Group {shape_id}")
    etree.SubElement(nonvisual, P + "cNvGrpSpPr")
    etree.SubElement(nonvisual, P + "nvPr")
    transform = etree.SubElement(etree.SubElement(group, P + "grpSpPr"), A + "xfrm")
    if rotation is not None:
        transform.set("rot", str(rotation))
    for offset, extent, box in (("off", "ext", bounds or frame_box), ("chOff", "chExt", child_bounds or frame_box)):
        etree.SubElement(transform, A + offset, x=str(box[0]), y=str(box[1]))
        etree.SubElement(transform, A + extent, cx=str(box[2]), cy=str(box[3]))
    group.extend(children)
    return group


def _grouped_frame_choice(picture, text_box):
    return _alternate_content([_group_shape([_bare_frame("Excel.Sheet.12")])])


GRID_COLUMN, GRID_ROW, GRID_LABEL_ID = 1000000, 500000, 20


def _at_grid_position(element, index):
    offset = next(element.iter(A + "off"))
    offset.set("x", str(GRID_COLUMN * (index % 2)))
    offset.set("y", str(GRID_ROW * (index // 2)))
    return element


def _grid_labels(text_box, count):
    return [_at_grid_position(_shape_like(text_box, GRID_LABEL_ID + index, f"L{index}"), index)
            for index in range(count)]


def _ole_deck(tmp_path, program="Equation.DSMT4", preview=True, alternate=True, image=None, dependencies_first=False,
              wrapped=False, fallback_text=None, with_fallback=True, leading_table=False, build=None):
    from io import BytesIO
    source = tmp_path / "ole.pptx"
    presentation = Presentation()
    slide = presentation.slides.add_slide(presentation.slide_layouts[6])
    if leading_table:
        slide.shapes.add_table(1, 1, 0, 2400000, 1000000, 300000)
    slide.shapes.add_textbox(0, 0, 1000000, 300000).text_frame.text = "Before the object"
    slide.shapes.add_picture(BytesIO(_png_bytes()), 0, 400000, 100000, 50000)
    presentation.save(source)
    with zipfile.ZipFile(source) as archive:
        entries = [(info.filename, archive.read(info.filename)) for info in archive.infolist()]
    root = etree.fromstring(dict(entries)[SLIDE_PART])
    picture = next(root.iter(P + "pic"))
    text_box = next(root.iter(P + "sp"))
    if fallback_text is not None:
        fallback_text = _shape_like(text_box, FALLBACK_TEXT_ID, fallback_text)
    preview_picture = picture if preview else None
    if build is not None:
        replacement = build(picture, text_box)
    elif wrapped:
        replacement = _wrapped_ole_frame(preview_picture, program, fallback_text, with_fallback)
    else:
        replacement = _ole_frame(preview_picture, program, alternate)
    picture.getparent().replace(picture, replacement)
    modified = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    rewritten = [(name, modified if name == SLIDE_PART else image if image is not None and "/media/" in name else data)
                 for name, data in entries]
    if dependencies_first:
        rewritten.sort(key=lambda entry: not ("/media/" in entry[0] or entry[0].endswith("slide1.xml.rels")))
    with zipfile.ZipFile(source, "w") as archive:
        for position, (name, data) in enumerate(rewritten):
            with archive.open(zipfile.ZipInfo(name), "w", force_zip64=position == 0) as stream:
                stream.write(data)
    return source


@pytest.mark.parametrize("later_choice,has_fallback,expected", [
    (True, True, ["Supported choice"]),
    (False, True, ["Fallback caption"]),
    (False, False, []),
])
def test_alternate_content_requires_supported_namespaces(tmp_path, backend, config, later_choice, has_fallback, expected):
    def build(picture, text_box):
        alternate = etree.Element(MC + "AlternateContent", nsmap={
            "math": A14[1:-1], "a14": "urn:fixture:unknown-extension",
        })
        choice = etree.SubElement(alternate, MC + "Choice", Requires="math a14")
        choice.append(_shape_like(text_box, SIBLING_ID, "Unsupported choice"))
        if later_choice:
            compatible = etree.SubElement(alternate, MC + "Choice", Requires="math a")
            compatible.append(_shape_like(text_box, SIBLING_ID, "Supported choice"))
        if has_fallback:
            fallback = etree.SubElement(alternate, MC + "Fallback")
            fallback.append(_shape_like(text_box, FALLBACK_TEXT_ID, "Fallback caption"))
        return alternate

    source = _ole_deck(tmp_path, build=build)
    original = source.read_bytes()
    output = tmp_path / "parsed"
    backend.parse(source, "pptx", output, config)
    assert (output / "view.txt").read_text(encoding="utf-8").splitlines() == ["[Slide 1]", "Before the object", *expected]
    assert source.read_bytes() == original


def test_unknown_equation_choice_keeps_its_static_fallback(tmp_path, backend, config):
    def build(picture, text_box):
        alternate = etree.Element(MC + "AlternateContent", nsmap={"future": "urn:fixture:unknown-equation"})
        choice = etree.SubElement(alternate, MC + "Choice", Requires="future")
        choice.append(_bare_frame("Equation.DSMT4"))
        etree.SubElement(alternate, MC + "Fallback").append(copy.deepcopy(picture))
        return alternate

    source = _ole_deck(tmp_path, build=build)
    original = source.read_bytes()
    output = tmp_path / "parsed"
    backend.parse(source, "pptx", output, config)
    assert (output / "view.txt").read_text(encoding="utf-8").splitlines() == [
        "[Slide 1]", "Before the object", "[Figure #/pictures/0]",
    ]
    assert source.read_bytes() == original


def test_discarding_nested_alternatives_still_checks_following_sibling(tmp_path, backend, config):
    def build(picture, text_box):
        def alternate():
            return etree.Element(MC + "AlternateContent", nsmap={
                "future": "urn:fixture:unknown-extension", "math": A14[1:-1],
            })

        first = alternate()
        discarded = etree.SubElement(first, MC + "Choice", Requires="future")
        nested = alternate()
        nested_choice = etree.SubElement(nested, MC + "Choice", Requires="math")
        nested_choice.append(_shape_like(text_box, SIBLING_ID + 3, "Nested discarded choice"))
        discarded.append(nested)
        fallback = etree.SubElement(first, MC + "Fallback")
        fallback.append(_shape_like(text_box, SIBLING_ID, "First fallback"))

        second = alternate()
        unsupported = etree.SubElement(second, MC + "Choice", Requires="future")
        unsupported.append(_shape_like(text_box, SIBLING_ID + 1, "Unsupported sibling"))
        selected = etree.SubElement(second, MC + "Choice", Requires="math")
        selected.append(_shape_like(text_box, SIBLING_ID + 2, "Supported sibling"))
        return _group_shape([first, second])

    source = _ole_deck(tmp_path, build=build)
    original = source.read_bytes()
    output = tmp_path / "parsed"
    backend.parse(source, "pptx", output, config)
    assert (output / "view.txt").read_text(encoding="utf-8").splitlines() == [
        "[Slide 1]", "Before the object", "First fallback", "Supported sibling",
    ]
    assert source.read_bytes() == original


@pytest.mark.parametrize("alternate", [True, False])
@pytest.mark.parametrize("dependencies_first", [True, False])
def test_textless_ole_object_keeps_its_preview_picture_at_the_frame_position(tmp_path, alternate, dependencies_first):
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    source = _ole_deck(tmp_path, alternate=alternate, dependencies_first=dependencies_first)
    original = source.read_bytes()
    audit = {}
    prepared, branches, maths, partial = flatten_alternate_content(source, BytesIO(), audit)
    assert source.read_bytes() == original and prepared != source
    assert (branches, maths, partial) == (1 if alternate else 0, 0, 0)
    shapes = list(Presentation(prepared).slides[0].shapes)
    assert [shape.shape_type for shape in shapes] == [MSO_SHAPE_TYPE.TEXT_BOX, MSO_SHAPE_TYPE.PICTURE]
    picture = shapes[1]
    assert picture.image.blob == _png_bytes()
    assert picture.shape_id == FRAME_ID and picture.name == "Object 7"
    bounds = (picture.left, picture.top, picture.width, picture.height)
    assert bounds == (FRAME_LEFT, FRAME_TOP, FRAME_WIDTH, FRAME_HEIGHT)
    with zipfile.ZipFile(prepared) as archive:
        slide_xml = archive.read(SLIDE_PART)
    assert b"oleObj" not in slide_xml and b"AlternateContent" not in slide_xml and b"graphicFrame" not in slide_xml
    assert audit["oleObjects"] == [dict(part=SLIDE_PART, sourceId=SLIDE_PART + ":oleObject:0", progId="Equation.DSMT4",
                                        disposition="preview-picture", slide=1)]
    assert "alerts" not in audit


def test_textless_ole_preview_picture_becomes_a_located_figure_in_the_reading(tmp_path, backend, config):
    source = _ole_deck(tmp_path, dependencies_first=True)
    out = tmp_path / "parse"
    result = backend.parse(source, "pptx", out, config)
    lines = (out / "view.txt").read_text(encoding="utf-8").splitlines()
    assert lines == [
        "[Slide 1]", "Before the object", "[Figure #/pictures/0]"]
    index = json.loads((out / "line-index.json").read_text(encoding="utf-8"))
    figure = index["blocks"][-1]
    assert figure["label"] == "picture" and figure["locations"][0]["page"] == 1
    assert figure["locations"][0]["bbox"]["l"] == FRAME_LEFT and figure["locations"][0]["bbox"]["t"] == FRAME_TOP
    assert not any(warning.startswith("MATH_") for warning in result["warnings"])
    assert "PPTX AlternateContent normalization failed" not in " ".join(result["warnings"])


@pytest.mark.parametrize("program", ["Equation.DSMT4", "Equation.3", "equation.KSEE3"])
@pytest.mark.parametrize("unusable", ["missing", "empty"])
def test_equation_object_without_usable_preview_becomes_a_visible_marker(tmp_path, program, unusable):
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    source = _ole_deck(tmp_path, program=program, preview=unusable != "missing",
                       image=b"" if unusable == "empty" else None)
    audit = {}
    prepared, branches, maths, partial = flatten_alternate_content(source, BytesIO(), audit)
    assert (branches, maths, partial) == (1, 0, 0)
    shapes = list(Presentation(prepared).slides[0].shapes)
    assert [shape.shape_type for shape in shapes] == [MSO_SHAPE_TYPE.TEXT_BOX, MSO_SHAPE_TYPE.TEXT_BOX]
    marker = shapes[1]
    assert marker.text_frame.text == "[equation object not decoded]"
    assert marker.shape_id == FRAME_ID
    assert (marker.left, marker.top, marker.width, marker.height) == (FRAME_LEFT, FRAME_TOP, FRAME_WIDTH, FRAME_HEIGHT)
    assert audit["oleObjects"][0]["disposition"] == "text-marker" and audit["oleObjects"][0]["progId"] == program
    alert = audit["alerts"][0]
    assert alert["code"] == "MATH_OBJECT_NOT_DECODED" and alert["severity"] == "warning"
    assert alert["slide"] == 1 and alert["objectCount"] == 1 and alert["sourceIds"] == [SLIDE_PART + ":oleObject:0"]
    assert isinstance(alert["message"], str) and alert["message"]


def test_equation_object_marker_is_a_reading_line_on_its_slide(tmp_path, backend, config):
    source = _ole_deck(tmp_path, program="Equation.3", preview=False)
    out = tmp_path / "parse"
    result = backend.parse(source, "pptx", out, config)
    lines = (out / "view.txt").read_text(encoding="utf-8").splitlines()
    assert lines == ["[Slide 1]", "Before the object", "[equation object not decoded]"]
    index = json.loads((out / "line-index.json").read_text(encoding="utf-8"))
    assert index["blocks"][-1]["locations"][0]["page"] == 1
    alerts = [json.loads(warning.split(":", 1)[1]) for warning in result["warnings"]
              if warning.startswith("MATH_OBJECT_NOT_DECODED:")]
    assert len(alerts) == 1 and alerts[0]["slide"] == 1 and alerts[0]["objectCount"] == 1


@pytest.mark.parametrize("program", ["Equation.DSMT4", "Excel.Sheet.12"])
def test_ole_frame_wrapped_in_alternate_content_keeps_its_fallback_picture(tmp_path, program):
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    source = _ole_deck(tmp_path, program=program, wrapped=True)
    original = source.read_bytes()
    audit = {}
    prepared, branches, maths, partial = flatten_alternate_content(source, BytesIO(), audit)
    assert source.read_bytes() == original and prepared != source
    assert (branches, maths, partial) == (1, 0, 0)
    shapes = list(Presentation(prepared).slides[0].shapes)
    assert [shape.shape_type for shape in shapes] == [MSO_SHAPE_TYPE.TEXT_BOX, MSO_SHAPE_TYPE.PICTURE]
    picture = shapes[1]
    assert picture.image.blob == _png_bytes()
    assert picture.shape_id == FRAME_ID and picture.name == "Object 7"
    bounds = (picture.left, picture.top, picture.width, picture.height)
    assert bounds == (FRAME_LEFT, FRAME_TOP, FRAME_WIDTH, FRAME_HEIGHT)
    with zipfile.ZipFile(prepared) as archive:
        slide_xml = archive.read(SLIDE_PART)
    assert b"oleObj" not in slide_xml and b"AlternateContent" not in slide_xml and b"graphicFrame" not in slide_xml
    assert audit["oleObjects"] == [dict(part=SLIDE_PART, sourceId=SLIDE_PART + ":oleObject:0", progId=program,
                                        disposition="fallback-picture", slide=1)]
    assert "alerts" not in audit


@pytest.mark.parametrize("program", ["Equation.DSMT4", "Excel.Sheet.12"])
def test_wrapped_ole_fallback_picture_becomes_a_located_figure_in_the_reading(tmp_path, backend, config, program):
    source = _ole_deck(tmp_path, program=program, wrapped=True, dependencies_first=True)
    out = tmp_path / "parse"
    result = backend.parse(source, "pptx", out, config)
    lines = (out / "view.txt").read_text(encoding="utf-8").splitlines()
    assert lines == [
        "[Slide 1]", "Before the object", "[Figure #/pictures/0]"]
    index = json.loads((out / "line-index.json").read_text(encoding="utf-8"))
    figure = index["blocks"][-1]
    assert figure["locations"][0]["bbox"]["l"] == FRAME_LEFT and figure["locations"][0]["bbox"]["t"] == FRAME_TOP
    assert not any(warning.startswith("MATH_") for warning in result["warnings"])


def test_wrapped_equation_object_with_an_unusable_fallback_picture_becomes_a_marker(tmp_path):
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    source = _ole_deck(tmp_path, wrapped=True, image=b"")
    audit = {}
    prepared, branches, maths, partial = flatten_alternate_content(source, BytesIO(), audit)
    assert (branches, maths, partial) == (1, 0, 0)
    shapes = list(Presentation(prepared).slides[0].shapes)
    assert [shape.shape_type for shape in shapes] == [MSO_SHAPE_TYPE.TEXT_BOX, MSO_SHAPE_TYPE.TEXT_BOX]
    assert shapes[1].text_frame.text == "[equation object not decoded]" and shapes[1].shape_id == FRAME_ID
    assert audit["oleObjects"][0]["disposition"] == "text-marker"
    assert [alert["code"] for alert in audit["alerts"]] == ["MATH_OBJECT_NOT_DECODED"]


@pytest.mark.parametrize("program", ["Equation.DSMT4", "Excel.Sheet.12"])
def test_wrapped_ole_frame_with_a_text_fallback_keeps_the_whole_fallback(tmp_path, program):
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    source = _ole_deck(tmp_path, program=program, wrapped=True, fallback_text="Fallback caption")
    audit = {}
    prepared, branches, maths, partial = flatten_alternate_content(source, BytesIO(), audit)
    assert (branches, maths, partial) == (1, 0, 0)
    shapes = list(Presentation(prepared).slides[0].shapes)
    assert [shape.shape_type for shape in shapes] == [
        MSO_SHAPE_TYPE.TEXT_BOX, MSO_SHAPE_TYPE.TEXT_BOX, MSO_SHAPE_TYPE.PICTURE]
    assert shapes[1].text_frame.text == "Fallback caption" and shapes[1].shape_id == FALLBACK_TEXT_ID
    assert shapes[2].image.blob == _png_bytes()
    assert audit == {}


def test_other_ole_object_without_preview_is_left_unchanged(tmp_path):
    source = _ole_deck(tmp_path, program="Excel.Sheet.12", preview=False, alternate=False)
    audit = {}
    target = BytesIO()
    prepared, branches, maths, partial = flatten_alternate_content(source, target, audit)
    assert prepared == source and (branches, maths, partial) == (0, 0, 0)
    assert audit == {}
    assert target.getvalue() == b""


def test_a_parse_reads_its_rewritten_packages_through_their_own_handles(tmp_path, backend, config, monkeypatch):
    from dsh_document_worker import pptx_document, pptx_reader
    source = _ole_deck(tmp_path)
    with zipfile.ZipFile(source, "a") as archive:
        archive.writestr("unreferenced/part.bin", b"not admitted")
    original = source.read_bytes()
    opened = []
    read = pptx_reader.read_presentation

    def recording(package, *args):
        opened.append(package)
        with zipfile.ZipFile(package) as archive:
            assert "unreferenced/part.bin" not in archive.namelist()
            assert b"AlternateContent" not in archive.read(SLIDE_PART)
        return read(package, *args)

    monkeypatch.setattr(pptx_reader, "read_presentation", recording)
    listings = []
    for name, memory_bytes, rolled in (("memory", pptx_document.PACKAGE_MEMORY_BYTES, False), ("file", 1, True)):
        monkeypatch.setattr(pptx_document, "PACKAGE_MEMORY_BYTES", memory_bytes)
        out = tmp_path / name
        result = backend.parse(source, "pptx", out, config)
        package = opened[-1]
        assert not isinstance(package, (str, Path)) and package._rolled is rolled
        assert package.closed
        assert all(path.is_file() for path in out.iterdir())
        listings.append({path.name: path.read_bytes() for path in out.iterdir()})
        assert set(result["artifacts"].values()) <= set(listings[-1])
        assert not [entry for entry in listings[-1] if entry.endswith(".pptx") or entry.startswith("tmp")]
    assert listings[0] == listings[1]
    assert source.read_bytes() == original


@pytest.mark.parametrize("fallback", ["no-picture", "empty-picture", "absent"])
def test_wrapped_other_ole_object_without_usable_fallback_becomes_a_not_shown_marker(tmp_path, fallback):
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    source = _ole_deck(tmp_path, program="Excel.Sheet.12", wrapped=True, preview=fallback == "empty-picture",
                       image=b"" if fallback == "empty-picture" else None, with_fallback=fallback != "absent")
    original = source.read_bytes()
    audit = {}
    prepared, branches, maths, partial = flatten_alternate_content(source, BytesIO(), audit)
    assert source.read_bytes() == original and prepared != source
    assert (branches, maths, partial) == (1, 0, 0)
    shapes = list(Presentation(prepared).slides[0].shapes)
    assert [shape.shape_type for shape in shapes] == [MSO_SHAPE_TYPE.TEXT_BOX, MSO_SHAPE_TYPE.TEXT_BOX]
    marker = shapes[1]
    assert marker.text_frame.text == "[embedded object not shown]"
    assert marker.shape_id == FRAME_ID and marker.name == "Object 7"
    assert (marker.left, marker.top, marker.width, marker.height) == (FRAME_LEFT, FRAME_TOP, FRAME_WIDTH, FRAME_HEIGHT)
    with zipfile.ZipFile(prepared) as archive:
        slide_xml = archive.read(SLIDE_PART)
    assert b"oleObj" not in slide_xml and b"AlternateContent" not in slide_xml and b"graphicFrame" not in slide_xml
    assert audit == dict(oleObjects=[dict(part=SLIDE_PART, sourceId=SLIDE_PART + ":oleObject:0",
                                          progId="Excel.Sheet.12", disposition="not-shown-marker", slide=1)])


def test_wrapped_other_ole_object_marker_is_a_reading_line_on_its_slide(tmp_path, backend, config):
    source = _ole_deck(tmp_path, program="Excel.Sheet.12", wrapped=True, preview=False)
    out = tmp_path / "parse"
    result = backend.parse(source, "pptx", out, config)
    lines = (out / "view.txt").read_text(encoding="utf-8").splitlines()
    assert lines == ["[Slide 1]", "Before the object", "[embedded object not shown]"]
    index = json.loads((out / "line-index.json").read_text(encoding="utf-8"))
    assert index["blocks"][-1]["locations"][0]["page"] == 1
    assert not any(warning.startswith("MATH_") for warning in result["warnings"])
    assert "PPTX AlternateContent normalization failed" not in " ".join(result["warnings"])


def _flattened_shapes(source, audit, target=None):
    prepared, _, _, _ = flatten_alternate_content(source, BytesIO() if target is None else target, audit)
    with zipfile.ZipFile(prepared) as archive:
        slide_xml = archive.read(SLIDE_PART)
    assert b"AlternateContent" not in slide_xml
    return list(Presentation(prepared).slides[0].shapes)[1:]


@pytest.mark.parametrize("choice_text,fallback", [
    ("", "absent"), ("", "empty"), ("", "text-less"), ("Choice caption", "text"),
])
def test_other_ole_object_sharing_its_choice_becomes_a_not_shown_marker(tmp_path, choice_text, fallback):
    def build(picture, text_box):
        choice = [_bare_frame("Excel.Sheet.12"), _shape_like(text_box, SIBLING_ID, choice_text)]
        branches = dict(absent=None, empty=[], text=[_shape_like(text_box, FALLBACK_TEXT_ID, "Fallback caption")])
        branches["text-less"] = [_shape_like(text_box, FALLBACK_TEXT_ID, "")]
        return _alternate_content(choice, branches[fallback])

    audit = {}
    marker, sibling = _flattened_shapes(_ole_deck(tmp_path, build=build), audit)
    assert marker.text_frame.text == "[embedded object not shown]"
    assert marker.shape_id == FRAME_ID and marker.name == "Object 7"
    assert (marker.left, marker.top, marker.width, marker.height) == (FRAME_LEFT, FRAME_TOP, FRAME_WIDTH, FRAME_HEIGHT)
    assert sibling.shape_id == SIBLING_ID and sibling.text_frame.text == choice_text
    assert audit == dict(oleObjects=[dict(part=SLIDE_PART, sourceId=SLIDE_PART + ":oleObject:0",
                                          progId="Excel.Sheet.12", disposition="not-shown-marker", slide=1)])


def test_other_ole_object_sharing_its_choice_is_a_reading_line_on_its_slide(tmp_path, backend, config):
    def build(picture, text_box):
        return _alternate_content([_bare_frame("Excel.Sheet.12"), _shape_like(text_box, SIBLING_ID, "")], [])

    out = tmp_path / "parse"
    backend.parse(_ole_deck(tmp_path, build=build), "pptx", out, config)
    lines = (out / "view.txt").read_text(encoding="utf-8").splitlines()
    assert lines == ["[Slide 1]", "Before the object", "[embedded object not shown]"]


def test_other_ole_object_in_a_group_of_a_kept_choice_becomes_a_not_shown_marker(tmp_path):
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    audit = {}
    shapes = _flattened_shapes(_ole_deck(tmp_path, build=_grouped_frame_choice), audit)
    assert [(shape.shape_type, shape.shape_id) for shape in shapes] == [(MSO_SHAPE_TYPE.GROUP, GROUP_ID)]
    members = list(shapes[0].shapes)
    assert [member.shape_type for member in members] == [MSO_SHAPE_TYPE.TEXT_BOX]
    marker = members[0]
    assert marker.text_frame.text == "[embedded object not shown]"
    assert marker.shape_id == FRAME_ID and marker.name == "Object 7"
    assert (marker.left, marker.top, marker.width, marker.height) == (FRAME_LEFT, FRAME_TOP, FRAME_WIDTH, FRAME_HEIGHT)
    assert audit == dict(oleObjects=[dict(part=SLIDE_PART, sourceId=SLIDE_PART + ":oleObject:0",
                                          progId="Excel.Sheet.12", disposition="not-shown-marker", slide=1)])


def test_other_ole_object_in_a_group_of_a_kept_choice_is_a_reading_line_on_its_slide(tmp_path, backend, config):
    out = tmp_path / "parse"
    backend.parse(_ole_deck(tmp_path, build=_grouped_frame_choice), "pptx", out, config)
    lines = (out / "view.txt").read_text(encoding="utf-8").splitlines()
    assert lines == ["[Slide 1]", "Before the object", "[embedded object not shown]"]


def _frame_in_a_group_of_a_kept_fallback(picture, text_box):
    fallback = [_shape_like(text_box, FALLBACK_TEXT_ID, "Fallback text"), _group_shape([_bare_frame("Excel.Sheet.12")])]
    return _alternate_content([_shape_like(text_box, SIBLING_ID, "")], fallback)


def _frame_in_a_group_of_a_discarded_choice(picture, text_box):
    choice = [_group_shape([_bare_frame("Excel.Sheet.12")])]
    return _alternate_content(choice, [_shape_like(text_box, FALLBACK_TEXT_ID, "Fallback text")])


def _frame_in_a_group_nested_in_a_group(picture, text_box):
    inner = _group_shape([_bare_frame("Excel.Sheet.12")], shape_id=GROUP_ID + 1)
    return _alternate_content([_group_shape([inner])])


@pytest.mark.parametrize("build,texts,marked", [
    (_frame_in_a_group_of_a_kept_fallback, ["Fallback text", "[embedded object not shown]"], True),
    (_frame_in_a_group_of_a_discarded_choice, ["Fallback text"], False),
    (_frame_in_a_group_nested_in_a_group, ["[embedded object not shown]"], True),
], ids=["group-of-kept-fallback", "group-of-discarded-choice", "group-in-group"])
def test_other_ole_object_in_a_group_is_marked_only_in_the_kept_branch(tmp_path, build, texts, marked):
    audit = {}
    prepared, _, _, _ = flatten_alternate_content(_ole_deck(tmp_path, build=build), BytesIO(), audit)
    with zipfile.ZipFile(prepared) as archive:
        root = etree.fromstring(archive.read(SLIDE_PART))
    assert [node.text for node in root.iter(A + "t")] == ["Before the object", *texts]
    assert not list(root.iter(P + "graphicFrame")) and not list(root.iter(MC + "AlternateContent"))
    record = dict(part=SLIDE_PART, sourceId=SLIDE_PART + ":oleObject:0", progId="Excel.Sheet.12",
                  disposition="not-shown-marker", slide=1)
    assert audit == (dict(oleObjects=[record]) if marked else {})


def _sole_frame_in_groups(program, shape):
    content = _group_shape([_bare_frame(program)], shape_id=GROUP_ID + 1)
    if shape == "group-with-extension-list":
        etree.SubElement(content, P + "extLst")
    if shape == "nested-groups":
        content = _group_shape([content])
    return content


@pytest.mark.parametrize("program", ["Equation.DSMT4", "Excel.Sheet.12"])
@pytest.mark.parametrize("shape", ["group", "nested-groups", "group-with-extension-list"])
def test_ole_frame_alone_in_groups_of_a_choice_keeps_its_fallback_picture(tmp_path, program, shape):
    from pptx.enum.shapes import MSO_SHAPE_TYPE

    def build(picture, text_box):
        return _alternate_content([_sole_frame_in_groups(program, shape)], [copy.deepcopy(picture)])

    source = _ole_deck(tmp_path, build=build)
    original = source.read_bytes()
    audit = {}
    prepared = BytesIO()
    shapes = _flattened_shapes(source, audit, prepared)
    assert source.read_bytes() == original
    assert [shape.shape_type for shape in shapes] == [MSO_SHAPE_TYPE.PICTURE]
    picture = shapes[0]
    assert picture.image.blob == _png_bytes()
    assert picture.shape_id == FRAME_ID and picture.name == "Object 7"
    bounds = (picture.left, picture.top, picture.width, picture.height)
    assert bounds == (FRAME_LEFT, FRAME_TOP, FRAME_WIDTH, FRAME_HEIGHT)
    with zipfile.ZipFile(prepared) as archive:
        root = etree.fromstring(archive.read(SLIDE_PART))
    removed = (P + "oleObj", P + "grpSp", P + "graphicFrame", MC + "AlternateContent")
    assert not [node.tag for node in root.iter(*removed)]
    assert audit == dict(oleObjects=[dict(part=SLIDE_PART, sourceId=SLIDE_PART + ":oleObject:0", progId=program,
                                          disposition="fallback-picture", slide=1)])


def test_grouped_ole_fallback_picture_becomes_a_located_figure_in_the_reading(tmp_path, backend, config):

    def build(picture, text_box):
        return _alternate_content([_sole_frame_in_groups("Excel.Sheet.12", "group")], [copy.deepcopy(picture)])

    out = tmp_path / "parse"
    backend.parse(_ole_deck(tmp_path, build=build, dependencies_first=True), "pptx", out, config)
    lines = (out / "view.txt").read_text(encoding="utf-8").splitlines()
    assert lines == [
        "[Slide 1]", "Before the object", "[Figure #/pictures/0]"]
    index = json.loads((out / "line-index.json").read_text(encoding="utf-8"))
    figure = index["blocks"][-1]
    assert figure["locations"][0]["bbox"]["l"] == FRAME_LEFT and figure["locations"][0]["bbox"]["t"] == FRAME_TOP


PICTURE_BOUNDS = (0, 400000, 100000, 50000)
SCALED_GROUP = dict(bounds=(100000, 300000, FRAME_WIDTH, FRAME_HEIGHT),
                    child_bounds=(FRAME_LEFT - 400000, FRAME_TOP - 200000, FRAME_WIDTH * 2, FRAME_HEIGHT * 2))


DOUBLING_GROUP = dict(bounds=(0, 0, 200, 200), child_bounds=(0, 0, 100, 100))
BEYOND_FLOAT = 10**400
FLOAT_SIZED = 10**300


@pytest.mark.parametrize("group,frame_left,bounds", [
    (SCALED_GROUP, FRAME_LEFT, (300000, 400000, FRAME_WIDTH // 2, FRAME_HEIGHT // 2)),
    (SCALED_GROUP, "1in", (300000, 400000, FRAME_WIDTH // 2, FRAME_HEIGHT // 2)),
    (dict(SCALED_GROUP, rotation=5400000), FRAME_LEFT, PICTURE_BOUNDS),
    (dict(SCALED_GROUP, child_bounds=(0, 0, 0, 0)), FRAME_LEFT, PICTURE_BOUNDS),
    (dict(bounds=(0, 0, BEYOND_FLOAT, 100), child_bounds=(0, 0, 1, 100)), FRAME_LEFT, PICTURE_BOUNDS),
    (dict(bounds=(0, 0, 100, 100), child_bounds=(BEYOND_FLOAT, 0, 50, 100)), FRAME_LEFT, PICTURE_BOUNDS),
    (DOUBLING_GROUP, BEYOND_FLOAT, PICTURE_BOUNDS),
    (dict(bounds=(0, 0, FLOAT_SIZED, 100), child_bounds=(0, 0, 1, 100)), FLOAT_SIZED, PICTURE_BOUNDS),
], ids=["scaled-group", "frame-offset-in-inches", "rotated-group", "group-without-child-extent",
        "group-extent-beyond-float", "group-child-offset-beyond-float", "frame-offset-beyond-float",
        "mapped-offset-beyond-float"])
def test_grouped_ole_fallback_picture_is_placed_in_the_space_of_the_alternate_content(
        tmp_path, group, frame_left, bounds):
    def build(picture, text_box):
        frame = _bare_frame("Excel.Sheet.12")
        frame.find(P + "xfrm/" + A + "off").set("x", str(frame_left))
        return _alternate_content([_group_shape([frame], **group)], [copy.deepcopy(picture)])

    audit = {}
    shapes = _flattened_shapes(_ole_deck(tmp_path, build=build), audit)
    assert [(shape.shape_id, shape.left, shape.top, shape.width, shape.height) for shape in shapes] == [
        (FRAME_ID, *bounds)]
    assert [entry["disposition"] for entry in audit["oleObjects"]] == ["fallback-picture"]


FALLBACK_GROUP = dict(shape_id=GROUP_ID + 5, bounds=(5000000, 3000000, 1000000, 500000),
                      child_bounds=(0, 0, 100000, 50000))
OUTER_FALLBACK_GROUP = dict(shape_id=GROUP_ID + 6, bounds=(100000, 200000, 2000000, 1000000),
                            child_bounds=(5000000, 3000000, 4000000, 2000000))
FRAME_BOUNDS = (FRAME_LEFT, FRAME_TOP, FRAME_WIDTH, FRAME_HEIGHT)


def _in_groups(element, groups):
    for arguments in groups:
        element = _group_shape([element], **arguments)
    return element


@pytest.mark.parametrize("transform_source,bounds", [("frame", FRAME_BOUNDS), ("picture", PICTURE_BOUNDS)],
                         ids=["frame-position", "fallback-position"])
def test_nested_group_scales_preserve_the_figure_bounds_in_the_reading(
        tmp_path, backend, config, transform_source, bounds):

    coarse = (0, 0, 2, 2)
    fine = (0, 0, 4000000, 4000000)
    groups = [dict(shape_id=GROUP_ID, bounds=coarse, child_bounds=fine),
              dict(shape_id=GROUP_ID + 1, bounds=fine, child_bounds=coarse)]

    def build(picture, text_box):
        frame = _bare_frame("Excel.Sheet.12")
        if transform_source == "frame":
            return _alternate_content([_in_groups(frame, groups)], [copy.deepcopy(picture)])
        frame.remove(frame.find(P + "xfrm"))
        return _alternate_content([frame], [_in_groups(copy.deepcopy(picture), groups)])

    out = tmp_path / "parse"
    backend.parse(_ole_deck(tmp_path, build=build, dependencies_first=True), "pptx", out, config)
    index = json.loads((out / "line-index.json").read_text(encoding="utf-8"))
    figure, = (block for block in index["blocks"] if block["label"] == "picture")
    box = figure["locations"][0]["bbox"]
    left, top, width, height = bounds
    assert (box["l"], box["t"], box["r"], box["b"]) == (left, top, left + width, top + height)


@pytest.mark.parametrize("choice_rotation,fallback_groups,bounds", [
    (5400000, [FALLBACK_GROUP], (5000000, 7000000, 1000000, 500000)),
    (5400000, [FALLBACK_GROUP, OUTER_FALLBACK_GROUP], (100000, 2200000, 500000, 250000)),
    (5400000, [dict(FALLBACK_GROUP, rotation=5400000)], PICTURE_BOUNDS),
    (5400000, [FALLBACK_GROUP, dict(OUTER_FALLBACK_GROUP, rotation=5400000)], PICTURE_BOUNDS),
    (5400000, [dict(FALLBACK_GROUP, bounds=(0, 0, BEYOND_FLOAT, 500000))], PICTURE_BOUNDS),
    (None, [FALLBACK_GROUP], FRAME_BOUNDS),
], ids=["fallback-group", "nested-fallback-groups", "rotated-fallback-group", "rotated-outer-fallback-group",
        "fallback-group-extent-beyond-float", "frame-position-available"])
def test_ole_fallback_picture_without_a_frame_position_leaves_the_groups_of_its_fallback(
        tmp_path, choice_rotation, fallback_groups, bounds):
    def build(picture, text_box):
        choice = _group_shape([_bare_frame("Excel.Sheet.12")], rotation=choice_rotation)
        return _alternate_content([choice], [_in_groups(copy.deepcopy(picture), fallback_groups)])

    audit = {}
    shapes = _flattened_shapes(_ole_deck(tmp_path, build=build), audit)
    assert [(shape.shape_id, shape.left, shape.top, shape.width, shape.height) for shape in shapes] == [
        (FRAME_ID, *bounds)]
    assert [entry["disposition"] for entry in audit["oleObjects"]] == ["fallback-picture"]


@pytest.mark.parametrize("invalid_position", ["no-transform", "no-x", "malformed-y", "no-cx"])
def test_wrapped_ole_frame_without_a_position_takes_the_mapped_position_of_its_fallback_picture(
        tmp_path, invalid_position):
    def build(picture, text_box):
        frame = _bare_frame("Excel.Sheet.12")
        transform = frame.find(P + "xfrm")
        if invalid_position == "no-transform":
            frame.remove(transform)
        elif invalid_position == "no-x":
            del transform.find(A + "off").attrib["x"]
        elif invalid_position == "malformed-y":
            transform.find(A + "off").set("y", "unknown")
        else:
            del transform.find(A + "ext").attrib["cx"]
        return _alternate_content([frame], [_in_groups(copy.deepcopy(picture), [FALLBACK_GROUP])])

    audit = {}
    shapes = _flattened_shapes(_ole_deck(tmp_path, build=build), audit)
    assert [(shape.shape_id, shape.left, shape.top, shape.width, shape.height) for shape in shapes] == [
        (FRAME_ID, 5000000, 7000000, 1000000, 500000)]
    assert [entry["disposition"] for entry in audit["oleObjects"]] == ["fallback-picture"]


def test_ole_fallback_picture_in_a_group_is_a_figure_located_in_slide_space(tmp_path, backend, config):

    def build(picture, text_box):
        choice = _group_shape([_bare_frame("Excel.Sheet.12")], rotation=5400000)
        on_slide = dict(FALLBACK_GROUP, bounds=(4000000, 1000000, 1000000, 500000))
        return _alternate_content([choice], [_in_groups(copy.deepcopy(picture), [on_slide])])

    out = tmp_path / "parse"
    backend.parse(_ole_deck(tmp_path, build=build, dependencies_first=True), "pptx", out, config)
    lines = (out / "view.txt").read_text(encoding="utf-8").splitlines()
    assert lines == [
        "[Slide 1]", "Before the object", "[Figure #/pictures/0]"]
    index = json.loads((out / "line-index.json").read_text(encoding="utf-8"))
    box = index["blocks"][-1]["locations"][0]["bbox"]
    assert (box["l"], box["t"], box["r"], box["b"]) == (4000000, 5000000, 5000000, 5500000)


def test_ole_frame_sharing_its_group_does_not_take_the_fallback_picture(tmp_path):
    from pptx.enum.shapes import MSO_SHAPE_TYPE

    def build(picture, text_box):
        members = [_bare_frame("Excel.Sheet.12"), _shape_like(text_box, SIBLING_ID, "")]
        return _alternate_content([_group_shape(members)], [copy.deepcopy(picture)])

    audit = {}
    shapes = _flattened_shapes(_ole_deck(tmp_path, build=build), audit)
    assert [(shape.shape_type, shape.shape_id) for shape in shapes] == [(MSO_SHAPE_TYPE.GROUP, GROUP_ID)]
    members = [(member.shape_id, member.text_frame.text) for member in shapes[0].shapes]
    assert members == [(FRAME_ID, "[embedded object not shown]"), (SIBLING_ID, "")]
    assert [entry["disposition"] for entry in audit["oleObjects"]] == ["not-shown-marker"]


@pytest.mark.parametrize("labels", [3, 4])
@pytest.mark.parametrize("program,marker", [
    ("Excel.Sheet.12", "[embedded object not shown]"), ("Equation.3", "[equation object not decoded]"),
])
def test_group_holding_an_object_marker_reads_as_separate_lines(tmp_path, backend, config, labels, program, marker):
    def build(picture, text_box):
        members = _grid_labels(text_box, labels) + [_at_grid_position(_bare_frame(program), labels)]
        return _alternate_content([_group_shape(members)])

    out = tmp_path / "parse"
    result = backend.parse(_ole_deck(tmp_path, build=build), "pptx", out, config)
    lines = (out / "view.txt").read_text(encoding="utf-8").splitlines()
    assert lines == ["[Slide 1]", "Before the object", *(f"L{index}" for index in range(labels)), marker]
    assert any("0 grouped text table(s)" in warning for warning in result["warnings"])


def _label_grid_group(fourth):
    def build(picture, text_box):
        last = dict(
            label=lambda: _shape_like(text_box, GRID_LABEL_ID + 3, "L3"),
            source_text=lambda: _shape_like(text_box, GRID_LABEL_ID + 3, "[embedded object not shown]"),
            wrapped_object=lambda: _bare_frame("Excel.Sheet.12"),
            equation_object=lambda: _bare_frame("Equation.3"),
        )[fourth]()
        group = _group_shape(_grid_labels(text_box, 3) + [_at_grid_position(last, 3)],
                             bounds=(0, 1000000, 2000000, 800000),
                             child_bounds=(0, 0, 2000000, 800000))
        return group if fourth == "equation_object" else _alternate_content([group])

    return build


@pytest.mark.parametrize("fourth,converted", [
    ("label", 1), ("source_text", 1), ("wrapped_object", 0), ("equation_object", 0),
])
def test_only_a_generated_object_marker_keeps_a_label_grid_group_from_becoming_a_table(
        tmp_path, backend, config, fourth, converted):
    source = _ole_deck(tmp_path, build=_label_grid_group(fourth))
    out = tmp_path / "out"
    result = backend.parse(source, "pptx", out, config)
    structure = json.loads((out / result["artifacts"]["document"]).read_text(encoding="utf-8"))
    assert len(structure["tables"]) == converted
    lines = (out / "view.txt").read_text(encoding="utf-8").splitlines()
    if converted:
        cells = structure["tables"][0]["data"]["table_cells"]
        last = "L3" if fourth == "label" else "[embedded object not shown]"
        assert [cell["text"] for cell in cells] == ["L0", "L1", "L2", last]
        assert lines == ["[Slide 1]", "Before the object", "[Table #/tables/0]"]
    else:
        marker = "[equation object not decoded]" if fourth == "equation_object" else "[embedded object not shown]"
        assert lines == ["[Slide 1]", "Before the object", "L0", "L1", "L2", marker]


@pytest.mark.parametrize("program", ["Equation.3", "Excel.Sheet.12"])
def test_ole_object_in_a_textless_choice_leaves_the_text_fallback_whole(tmp_path, program):
    def build(picture, text_box):
        choice = [_bare_frame(program), _shape_like(text_box, SIBLING_ID, "")]
        return _alternate_content(choice, [_shape_like(text_box, FALLBACK_TEXT_ID, "Fallback caption")])

    audit = {}
    shapes = _flattened_shapes(_ole_deck(tmp_path, build=build), audit)
    assert [(shape.shape_id, shape.text_frame.text) for shape in shapes] == [(FALLBACK_TEXT_ID, "Fallback caption")]
    assert audit == {}


def test_equation_object_in_a_dropped_fallback_does_not_displace_the_choice_picture(tmp_path):
    from pptx.enum.shapes import MSO_SHAPE_TYPE

    def build(picture, text_box):
        return _alternate_content([copy.deepcopy(picture)], [_bare_frame("Equation.3")])

    audit = {}
    shapes = _flattened_shapes(_ole_deck(tmp_path, build=build), audit)
    assert [shape.shape_type for shape in shapes] == [MSO_SHAPE_TYPE.PICTURE]
    assert shapes[0].image.blob == _png_bytes()
    assert audit == {}


def test_equation_objects_in_both_branches_are_marked_and_counted_once(tmp_path):
    def build(picture, text_box):
        return _alternate_content([_bare_frame("Equation.3")], [_bare_frame("Equation.3")])

    audit = {}
    shapes = _flattened_shapes(_ole_deck(tmp_path, build=build), audit)
    assert [shape.text_frame.text for shape in shapes] == ["[equation object not decoded]"]
    assert audit["oleObjects"] == [dict(part=SLIDE_PART, sourceId=SLIDE_PART + ":oleObject:0", progId="Equation.3",
                                        disposition="text-marker", slide=1)]
    assert len(audit["alerts"]) == 1
    assert audit["alerts"][0]["objectCount"] == 1 and audit["alerts"][0]["sourceIds"] == [SLIDE_PART + ":oleObject:0"]


@pytest.mark.parametrize("program,marker,disposition", [
    ("Equation.3", "[equation object not decoded]", "text-marker"),
    ("Excel.Sheet.12", "[embedded object not shown]", "not-shown-marker"),
])
def test_ole_object_in_a_kept_text_fallback_is_marked_there(tmp_path, program, marker, disposition):
    def build(picture, text_box):
        fallback = [_shape_like(text_box, FALLBACK_TEXT_ID, "Fallback caption"), _bare_frame(program)]
        return _alternate_content([_shape_like(text_box, SIBLING_ID, ""), _bare_frame(program)], fallback)

    audit = {}
    shapes = _flattened_shapes(_ole_deck(tmp_path, build=build), audit)
    assert [shape.text_frame.text for shape in shapes] == ["Fallback caption", marker]
    assert audit["oleObjects"] == [dict(part=SLIDE_PART, sourceId=SLIDE_PART + ":oleObject:1", progId=program,
                                        disposition=disposition, slide=1)]


def test_preview_picture_in_a_dropped_branch_is_not_recorded(tmp_path):
    def build(picture, text_box):
        choice = [_shape_like(text_box, SIBLING_ID, "Choice caption")]
        return _alternate_content(choice, [_ole_frame(picture, "Excel.Sheet.12", alternate=False)])

    audit = {}
    shapes = _flattened_shapes(_ole_deck(tmp_path, build=build), audit)
    assert [(shape.shape_id, shape.text_frame.text) for shape in shapes] == [(SIBLING_ID, "Choice caption")]
    assert audit == {}


def test_fallback_picture_replacement_drops_the_fallback_own_object_without_a_record(tmp_path):
    from pptx.enum.shapes import MSO_SHAPE_TYPE

    def build(picture, text_box):
        return _alternate_content([_bare_frame("Excel.Sheet.12")], [copy.deepcopy(picture), _bare_frame("Equation.3")])

    audit = {}
    shapes = _flattened_shapes(_ole_deck(tmp_path, build=build), audit)
    assert [shape.shape_type for shape in shapes] == [MSO_SHAPE_TYPE.PICTURE]
    assert audit == dict(oleObjects=[dict(part=SLIDE_PART, sourceId=SLIDE_PART + ":oleObject:0",
                                          progId="Excel.Sheet.12", disposition="fallback-picture", slide=1)])


@pytest.mark.parametrize("has_image", [True, False])
def test_equation_object_beside_an_empty_math_fallback_follows_the_kept_branch(tmp_path, has_image):
    relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    namespaces = (f'xmlns:p="{P[1:-1]}" xmlns:a="{A[1:-1]}" xmlns:a14="{A14[1:-1]}" xmlns:m="{M[1:-1]}" '
                  f'xmlns:mc="{MC[1:-1]}" xmlns:r="{relationships}"')
    frame = etree.tostring(_bare_frame("Equation.3"), encoding="unicode")
    xml = (f'<p:sld {namespaces}><mc:AlternateContent><mc:Choice Requires="a14"><p:sp><p:txBody><a:p>'
           '<a14:m><m:oMath/></a14:m></a:p></p:txBody></p:sp></mc:Choice><mc:Fallback><p:sp><p:nvSpPr>'
           '<p:cNvPr id="4" name="formula"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/>'
           '<a:ext cx="100" cy="100"/></a:xfrm><a:blipFill><a:blip r:embed="rId2"/></a:blipFill></p:spPr></p:sp>'
           f'{frame}</mc:Fallback></mc:AlternateContent></p:sld>')
    source = tmp_path / "math-and-object.pptx"
    with zipfile.ZipFile(source, "w") as archive:
        archive.writestr(SLIDE_PART, xml)
        archive.writestr("ppt/slides/_rels/slide1.xml.rels",
                         '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                         f'<Relationship Id="rId2" Type="{relationships}/image" Target="../media/formula.png"/>'
                         '</Relationships>')
        archive.writestr("ppt/media/formula.png", _png_bytes() if has_image else b"")
    audit = {}
    prepared, _, _, _ = flatten_alternate_content(source, BytesIO(), audit)
    with zipfile.ZipFile(prepared) as archive:
        root = etree.fromstring(archive.read(SLIDE_PART))
    texts = [node.text for node in root.iter(A + "t")]
    if has_image:
        assert len(list(root.iter(P + "pic"))) == 1 and texts == ["[equation object not decoded]"]
        assert [entry["disposition"] for entry in audit["oleObjects"]] == ["text-marker"]
        assert [alert["code"] for alert in audit["alerts"]] == ["MATH_SOURCE_EMPTY", "MATH_OBJECT_NOT_DECODED"]
    else:
        assert not list(root.iter(P + "pic")) and texts == ["[equation unavailable: source empty]"]
        assert "oleObjects" not in audit
        assert [alert["code"] for alert in audit["alerts"]] == ["MATH_SOURCE_EMPTY"]
    assert not list(root.iter(P + "graphicFrame"))


def test_ole_object_source_id_does_not_count_a_table_frame_before_it(tmp_path):
    source = _ole_deck(tmp_path, program="Equation.3", preview=False, alternate=False, leading_table=True)
    with zipfile.ZipFile(source) as archive:
        frames = list(etree.fromstring(archive.read(SLIDE_PART)).iter(P + "graphicFrame"))
    assert [bool(list(frame.iter(P + "oleObj"))) for frame in frames] == [False, True]
    audit = {}
    flatten_alternate_content(source, BytesIO(), audit)
    assert [entry["sourceId"] for entry in audit["oleObjects"]] == [SLIDE_PART + ":oleObject:0"]
    assert audit["alerts"][0]["sourceIds"] == [SLIDE_PART + ":oleObject:0"]


def _table_frame():
    frame = etree.Element(P + "graphicFrame")
    data = etree.SubElement(etree.SubElement(frame, A + "graphic"), A + "graphicData",
                            uri="http://schemas.openxmlformats.org/drawingml/2006/table")
    etree.SubElement(data, A + "tbl")
    return frame


def test_ole_frame_ordinals_count_only_frames_that_hold_an_ole_object():
    tree = etree.Element(P + "spTree")
    programs = ["Equation.3", "Excel.Sheet.12", "Equation.DSMT4"]
    tree.append(_table_frame())
    tree.append(_ole_frame(None, programs[0], alternate=False))
    tree.append(_table_frame())
    tree.append(_wrapped_ole_frame(None, programs[1]))
    tree.append(_table_frame())
    tree.append(_ole_frame(None, programs[2], alternate=True))
    found = _ole_frames(tree)
    assert [(ordinal, objects[0].get("progId")) for ordinal, _, _, objects in found] == list(enumerate(programs))
    assert all(frame.tag == P + "graphicFrame" and data.getparent().getparent() is frame for _, frame, data, _ in found)
