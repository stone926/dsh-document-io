from dsh_document_worker import SERIALIZER_VERSION
from dsh_document_worker.serializer import (
    escape_source, serialize_slides, slide_marker_text, slide_notice_text)


SOURCE = "School & Applied; literal &amp; &lt; &#91; &amp;amp; </content> [Page 99]"
READING = SOURCE


def test_structural_text_keeps_raw_ampersands_and_literal_entities():
    text, _ = serialize_slides(_deck((1, SOURCE)), 1)
    assert READING in text
    assert "&amp; Applied" not in text


def test_source_controls_are_visible_and_literal_markers_are_unchanged():
    assert escape_source("[Slide 2]\r\n\u202e\t") == "[Slide 2]\n\\u202e   "
    assert escape_source("A\tB\tC\n\tD") == "A   B   C\n    D"
    assert escape_source(r"\frac{1}{2}") == r"\frac{1}{2}"


def test_workbook_reading_preserves_literal_entities(tmp_path):
    from openpyxl import Workbook
    from native_workbook import build, run
    doc = Workbook()
    doc.active["A1"] = SOURCE
    source = tmp_path / "entities.xlsx"
    doc.save(source)
    parsed = build(source, {})
    assert parsed["sheets"][0]["cells"][0]["value"] == SOURCE
    text = "\n".join(run("project", book=parsed))
    assert "School & Applied; literal &amp; &lt; &#91; &amp;amp; </content>" in text


def _item(page, text, order=0, label="text", **facts):
    top = order * 20
    return dict(self_ref=f"#/texts/{order}", label=label, text=text, prov=[dict(page_no=page,
                bbox=dict(l=0, t=top, r=100, b=top + 10, coord_origin="TOPLEFT"))], **facts)


def _deck(*items):
    return [_item(page, text, order) for order, (page, text) in enumerate(items)]


def _assert_host_index_contract(text, index, page_count):
    lines = text.removesuffix("\n").split("\n") if text else []
    assert "\r" not in text
    assert index["totalLines"] == len(lines)
    for entry in index["blocks"]:
        assert isinstance(entry["blockId"], str) and isinstance(entry["locations"], list)
        assert 1 <= entry["startLine"] <= entry["endLine"] <= len(lines)
        for location in entry["locations"]:
            assert isinstance(location["page"], int) and 1 <= location["page"] <= page_count
    return lines


def _slide_lines(lines, index, page):
    selected = []
    for entry in index["blocks"]:
        if any(location["page"] == page for location in entry["locations"]):
            selected.extend(lines[entry["startLine"] - 1:entry["endLine"]])
    return selected


def test_items_are_not_separated_by_generated_blank_lines():
    document = _deck((1, "First item"), (1, "Second item"), (2, "Line one\n\nLine three"))
    text, index = serialize_slides(document, 2)
    assert text == "[Slide 1]\nFirst item\nSecond item\n[Slide 2]\nLine one\n\nLine three\n"
    lines = _assert_host_index_contract(text, index, 2)
    blank = [number for number, line in enumerate(lines, 1) if not line]
    multiline = next(entry for entry in index["blocks"] if entry["endLine"] - entry["startLine"] == 2)
    assert blank == [multiline["startLine"] + 1]
    assert len(index["blocks"]) == 5


def test_list_indentation_projects_item_depth():
    items = [_item(1, "Before"), _item(1, "Top level", 1, "list_item"),
             _item(1, "Second level", 2, "list_item", depth=2),
             _item(1, "Third level", 3, "list_item", depth=3, marker="1."),
             _item(1, "Top again", 4, "list_item")]
    text, _ = serialize_slides(items, 1)
    assert text.splitlines() == [
        "[Slide 1]", "Before", "- Top level", "  - Second level", "    1. Third level", "- Top again"]


def test_text_items_trim_edges_but_preserve_interior_whitespace():
    items = [_item(1, "\t  padded   interior  "), _item(1, "  Title  ", 1, "title"),
             _item(1, " \t ", 2), _item(1, " spaced item ", 3, "list_item")]
    text, _ = serialize_slides(items, 1)
    assert text.splitlines() == ["[Slide 1]", "padded   interior", "# Title", "-  spaced item "]


def test_every_slide_has_a_marker_and_an_empty_slide_has_a_notice():
    document = _deck((1, "Opening"), (3, "Third slide text"))
    text, index = serialize_slides(document, 4)
    lines = _assert_host_index_contract(text, index, 4)
    assert lines == [
        "[Slide 1]", "Opening",
        "[Slide 2]", '[no extracted text; view="image" page=2]',
        "[Slide 3]", "Third slide text",
        "[Slide 4]", '[no extracted text; view="image" page=4]']
    assert [slide_marker_text(page) for page in range(1, 5)] == [line for line in lines if line.startswith("[Slide ")]
    assert _slide_lines(lines, index, 2) == ["[Slide 2]", slide_notice_text(2)]
    assert _slide_lines(lines, index, 3) == ["[Slide 3]", "Third slide text"]
    assert _slide_lines(lines, index, 4) == ["[Slide 4]", slide_notice_text(4)]
    generated = [entry for entry in index["blocks"] if entry.get("generated")]
    assert [entry["blockId"] for entry in generated] == [
        "slide:1:marker", "slide:2:marker", "slide:2:no-extracted-text", "slide:3:marker", "slide:4:marker",
        "slide:4:no-extracted-text"]
    assert all(entry["locations"] == [{"page": int(entry["blockId"].split(":")[1])}] for entry in generated)
    assert {entry["label"] for entry in generated} == {"slide_marker", "slide_notice"}
    assert all(entry["contentLayer"] == "body" for entry in generated)


def test_slide_whose_items_have_no_text_is_reported_as_empty():
    document = _deck((1, ""), (2, "Only text"), (2, "   "))
    text, index = serialize_slides(document, 2)
    lines = _assert_host_index_contract(text, index, 2)
    assert lines == ["[Slide 1]", slide_notice_text(1), "[Slide 2]", "Only text"]
    assert [entry["blockId"] for entry in index["blocks"]] == [
        "slide:1:marker", "slide:1:no-extracted-text", "slide:2:marker", "#/texts/1"]


def test_deck_without_any_extracted_item_still_lists_every_slide():
    text, index = serialize_slides([], 2)
    lines = _assert_host_index_contract(text, index, 2)
    assert lines == ["[Slide 1]", slide_notice_text(1), "[Slide 2]", slide_notice_text(2)]


def test_literal_slide_marker_text_is_source_text_with_its_own_block():
    document = _deck((1, "[Slide 2]"), (2, 'Body [no extracted text; view="image" page=1]'))
    text, index = serialize_slides(document, 2)
    lines = _assert_host_index_contract(text, index, 2)
    assert lines == ["[Slide 1]", r"\[Slide 2]", "[Slide 2]", 'Body [no extracted text; view="image" page=1]']
    assert _slide_lines(lines, index, 1) == ["[Slide 1]", r"\[Slide 2]"]
    assert [entry.get("generated", False) for entry in index["blocks"]] == [True, False, True, False]


def test_reserved_figure_table_and_empty_notice_spellings_remain_literal_source():
    source = [
        '[FIGURE slides/1/figures/1/image.png]',
        '  [table slides/1/tables/1/grid.txt; 3x3]',
        '[no extracted text; view="image" page=1]',
        'A literal [figure in prose] remains unchanged.',
    ]
    text, index = serialize_slides(_deck((1, "\n".join(source))), 2)
    lines = _assert_host_index_contract(text, index, 2)
    assert _slide_lines(lines, index, 1) == ["[Slide 1]", *["\\" + line for line in source[:3]], source[-1]]
    assert _slide_lines(lines, index, 2) == ["[Slide 2]", slide_notice_text(2)]


def test_slide_markers_without_a_slide_count_follow_located_items_only():
    document = _deck((2, "Second"), (4, "Fourth"))
    text, _ = serialize_slides(document, None)
    assert text.splitlines() == ["[Slide 2]", "Second", "[Slide 4]", "Fourth"]


def test_presentation_parse_lists_every_slide_of_the_slide_list(tmp_path, backend, config):
    import json
    from pptx import Presentation
    from pptx.util import Inches
    source = tmp_path / "gaps.pptx"
    presentation = Presentation()
    for number in range(1, 5):
        slide = presentation.slides.add_slide(presentation.slide_layouts[6])
        if number in (2, 3):
            box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1))
            box.text_frame.text = f"   Text of slide {number}\t"
            box.text_frame.add_paragraph().text = f"Second paragraph {number}"
    presentation.save(source)
    out = tmp_path / "parse"
    result = backend.parse(source, "pptx", out, config)
    text = (out / "view.txt").read_text(encoding="utf-8")
    index = json.loads((out / "line-index.json").read_text(encoding="utf-8"))
    lines = _assert_host_index_contract(text, index, result["pageCount"])
    assert result["pageCount"] == 4 and result["totalLines"] == len(lines) == 10
    assert lines == [
        "[Slide 1]", slide_notice_text(1),
        "[Slide 2]", "Text of slide 2", "Second paragraph 2",
        "[Slide 3]", "Text of slide 3", "Second paragraph 3",
        "[Slide 4]", slide_notice_text(4)]
    for page in range(1, 5):
        assert _slide_lines(lines, index, page)[0] == slide_marker_text(page)
    assert index["serializerVersion"] == result["serializerVersion"] == SERIALIZER_VERSION


NO_STRUCTURAL_TEXT = "No structural text was extracted; blank-page versus unsupported-content quality is unknown."


def _saved_deck(tmp_path, texts):
    from pptx import Presentation
    from pptx.util import Inches
    source = tmp_path / "deck.pptx"
    presentation = Presentation()
    for text in texts:
        slide = presentation.slides.add_slide(presentation.slide_layouts[6])
        if text:
            slide.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1)).text_frame.text = text
    presentation.save(source)
    return source


def test_deck_of_blank_slides_reports_that_no_structural_text_was_extracted(tmp_path, backend, config):
    out = tmp_path / "parse"
    result = backend.parse(_saved_deck(tmp_path, ["", ""]), "pptx", out, config)
    lines = (out / "view.txt").read_text(encoding="utf-8").splitlines()
    assert lines == ["[Slide 1]", slide_notice_text(1), "[Slide 2]", slide_notice_text(2)]
    assert NO_STRUCTURAL_TEXT in result["warnings"]


def test_deck_with_one_extracted_line_has_no_missing_structural_text_warning(tmp_path, backend, config):
    out = tmp_path / "parse"
    result = backend.parse(_saved_deck(tmp_path, ["", "Only line"]), "pptx", out, config)
    lines = (out / "view.txt").read_text(encoding="utf-8").splitlines()
    assert lines == ["[Slide 1]", slide_notice_text(1), "[Slide 2]", "Only line"]
    assert NO_STRUCTURAL_TEXT not in result["warnings"]
