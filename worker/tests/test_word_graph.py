from io import BytesIO
import json
from pathlib import Path
import zipfile
import pytest
from dsh_document_worker.errors import DocumentError
from word_package_reading import read_package

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
WS = "http://purl.oclc.org/ooxml/wordprocessingml/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
RS = "http://purl.oclc.org/ooxml/officeDocument/relationships/"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"


def xml_rel(values):
    return '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + ''.join(f'<Relationship Id="{rid}" Type="{typ}" Target="{target}"' + (' TargetMode="External"' if external else '') + '/>' for rid,typ,target,external in values) + '</Relationships>'


def package(tmp_path, body, *, main="word/document.xml", w=W, r=R, extra=None, rels=None, content_types=None, raw_document=None):
    source = tmp_path / "source.docx"
    extras = extra or {}
    types = {main: "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml", **(content_types or {})}
    data = {"[Content_Types].xml": '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="png" ContentType="image/png"/>' + ''.join(f'<Override PartName="/{name}" ContentType="{typ}"/>' for name,typ in types.items()) + '</Types>', "_rels/.rels":xml_rel([("main",r+"officeDocument",main,False)]),main:raw_document or f'<x:document xmlns:x="{w}" xmlns:w="{w}" xmlns:r="{r[:-1]}" xmlns:m="{M}" xmlns:mc="{MC}" xmlns:a="{A}" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"><x:body>{body}</x:body></x:document>', **extras}
    if rels:
        p = Path(main)
        data[str(p.parent / "_rels" / (p.name+".rels")).replace("\\","/")] = xml_rel(rels)
    with zipfile.ZipFile(source,"w",compression=zipfile.ZIP_DEFLATED) as archive:
        for name,value in data.items():
            archive.writestr(name,value)
    return source


def build(tmp_path, body, **kwargs):
    return read_package(package(tmp_path,body,**kwargs),tmp_path/"out",{})


def objects(graph, kind):
    return [o for o in graph["objects"] if o["kind"] == kind]


def text(graph, include_excluded=False):
    return ''.join(o["attributes"]["text"] for o in objects(graph,"text") if include_excluded or not o["attributes"].get("excludedFromDefault"))


def codes(graph):
    return {i["code"] for i in graph["issues"]}


@pytest.mark.parametrize("w,r",[(W,R),(WS,RS)])
def test_nonstandard_main_part_strict_and_fixed_source_paths(tmp_path,w,r):
    graph = build(tmp_path,'<x:p><x:pPr/><x:r><x:t>same</x:t><x:t>same</x:t></x:r></x:p><x:p/>',main="docs/main.xml",w=w,r=r)
    assert graph["source"]["mainPart"] == "docs/main.xml"
    assert [o["locator"]["nodePath"] for o in objects(graph,"text")] == [[0,0,1,0],[0,0,1,1]]
    assert [o["route"] for o in objects(graph,"paragraph")] == ["body/paragraphs/1","body/paragraphs/2"]
    assert text(graph) == "samesame"
    assert len({o["sourceId"] for o in graph["objects"]}) == len(graph["objects"])


def test_alternate_content_selects_one_branch_and_keeps_evidence(tmp_path):
    graph = build(tmp_path,'<x:p><mc:AlternateContent><mc:Choice Requires="a"><x:r><x:t>choice</x:t></x:r></mc:Choice><mc:Fallback><x:r><x:t>fallback</x:t></x:r></mc:Fallback></mc:AlternateContent></x:p>')
    assert text(graph) == "choice"
    assert len(graph["inventory"]["branches"]) == 1
    branch = graph["inventory"]["branches"][0]
    assert branch["selection"] == "supported-requires"
    assert branch["alternatives"][1]["disposition"] == "alternative-evidence"
    assert objects(graph,"text")[0]["locator"]["nodePath"] == [0,0,0,0,0,0]


def test_unsupported_compatibility_is_opaque_not_global_text_scan(tmp_path):
    graph = build(tmp_path,'<x:p><x:r><x:t>A</x:t></x:r><mc:AlternateContent><mc:Choice Requires="new" xmlns:new="urn:unsupported"><new:shape><x:t>do not flatten</x:t></new:shape></mc:Choice></mc:AlternateContent><x:r><x:t>B</x:t></x:r></x:p>')
    assert text(graph) == "AB"
    assert "COMPATIBILITY_UNRESOLVED" in codes(graph)
    assert len(objects(graph,"opaque")) == 1
    assert "do not flatten" in graph.xml(objects(graph,"opaque")[0])


def test_textboxes_have_independent_story_without_duplicate_text(tmp_path):
    graph = build(tmp_path,'<x:p><x:r><x:t>outside</x:t><x:pict><v:shape><v:textbox><x:txbxContent><x:p><x:r><x:t>inside</x:t></x:r></x:p></x:txbxContent></v:textbox></v:shape></x:pict></x:r></x:p>')
    assert text(graph) == "outsideinside"
    assert len(objects(graph,"textbox")) == 1
    assert [o["route"] for o in objects(graph,"paragraph")] == ["body/paragraphs/1","textboxes/1/paragraphs/1"]
    anchor = objects(graph,"textbox")[0]
    assert anchor["childIds"] == []
    story = next(s for s in graph["stories"] if s["id"] == anchor["attributes"]["storyRef"])
    assert story["kind"] == "textbox"
    assert len(story["rootIds"]) == 1


def test_floating_vml_textbox_records_source_paragraph_anchor(tmp_path):
    graph = build(tmp_path, '<x:p><x:r><x:pict><v:group style="position:absolute;top:12pt"><v:shape><v:textbox><x:txbxContent><x:p><x:r><x:t>label</x:t></x:r></x:p></x:txbxContent></v:textbox></v:shape></v:group></x:pict><x:t>question</x:t></x:r></x:p>')
    box = objects(graph, "textbox")[0]
    layout = box["attributes"]["layout"]
    assert layout["kind"] == "floating"
    assert layout["anchorParagraphId"] == objects(graph, "paragraph")[0]["sourceId"]
    assert layout["absolutePosition"] == "unverified"


def test_grouped_plot_keeps_one_residual_responsibility_and_all_textboxes(tmp_path):
    labels = ''.join(f'<v:shape type="#textbox"><v:textbox><x:txbxContent><x:p><x:r><x:t>{label}</x:t></x:r></x:p></x:txbxContent></v:textbox></v:shape>' for label in ('t','x','O','A'))
    geometry = '<v:shape path="m0,2000c66,1883,133,1767,200,1653e"/>' + ''.join(f'<v:line from="0,{i}" to="100,{i}"><v:stroke endarrow="block"/></v:line>' for i in range(8))
    graph = build(tmp_path,f'<x:p><x:r><x:pict><v:group>{geometry}{labels}</v:group></x:pict></x:r></x:p>')
    assert text(graph) == 'txOA'
    assert len(objects(graph,'textbox')) == 4
    residual = objects(graph,'opaque')
    assert len(residual) == 1
    obj = residual[0]
    entities = obj['attributes']['drawingResiduals']
    assert len(entities) == 9
    assert len({tuple(e['locator']['nodePath']) for e in entities}) == 9
    assert all(e['kind'] == 'vector-shape' for e in entities)
    assert 'c66,1883' in graph.xml(entities[0])
    assert 'endarrow="block"' in graph.xml(entities[-1])
    assert obj['attributes']['disposition'] == 'unresolved'
    assert graph['coverage']['dispositions']['unresolved'] == 1
    assert [i['code'] for i in graph['issues'] if i.get('sourceId') == obj['sourceId']] == ['DRAWING_CONTENT_UNSUPPORTED']


def test_picture_crop_fill_and_textbox_frame_are_not_residual_content(tmp_path):
    from PIL import Image
    image = BytesIO()
    Image.new('RGB',(2,2),'red').save(image,format='PNG')
    body = '<x:p><x:r><x:pict><v:group><v:shapetype id="box" path="m,l,21600r21600,l21600,xe"/><v:shape type="#box" path="m0,0l100,100e"><v:fill color="red"/><v:stroke endarrow="block"/><v:textbox><x:txbxContent><x:p><x:r><x:t>label</x:t></x:r></x:p></x:txbxContent></v:textbox></v:shape><v:shape><v:imagedata r:id="im" croptop="1000f"/><v:fill/><v:stroke/></v:shape></v:group></x:pict></x:r></x:p>'
    graph = build(tmp_path,body,extra={'word/media/a.png':image.getvalue()},rels=[('im',R+'image','media/a.png',False)])
    assert text(graph) == 'label'
    assert len(objects(graph,'picture')) == 1
    assert not objects(graph,'opaque')
    assert 'DRAWING_CONTENT_UNSUPPORTED' not in codes(graph)


def test_represented_shape_does_not_hide_separate_nested_connector(tmp_path):
    graph = build(tmp_path,'<x:p><x:r><x:pict><v:shape><v:textbox><x:txbxContent><x:p><x:r><x:t>A</x:t></x:r></x:p></x:txbxContent></v:textbox><v:line from="0,0" to="1,1"/></v:shape></x:pict></x:r></x:p>')
    assert text(graph) == 'A'
    entities = objects(graph,'opaque')[0]['attributes']['drawingResiduals']
    assert len(entities) == 1 and entities[0]['tag'].endswith('}line')


def test_drawingml_connector_chart_and_diagram_are_independent_from_textbox(tmp_path):
    body = '<x:p><x:r><x:drawing xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram"><wps:wsp><wps:spPr><a:prstGeom prst="rect"/><a:solidFill/></wps:spPr><wps:txbx><x:txbxContent><x:p><x:r><x:t>A</x:t></x:r></x:p></x:txbxContent></wps:txbx></wps:wsp><a:cxnSp><a:spPr><a:prstGeom prst="line"/></a:spPr></a:cxnSp><c:chart r:id="chart"/><dgm:relIds r:dm="diagram"/></x:drawing></x:r></x:p>'
    graph = build(tmp_path,body)
    assert text(graph) == 'A'
    assert len(objects(graph,'opaque')) == 1
    entities = objects(graph,'opaque')[0]['attributes']['drawingResiduals']
    assert [e['kind'] for e in entities] == ['vector-shape','chart','diagram']
    assert not any(e['tag'].endswith('}wsp') for e in entities)


def test_residual_payload_is_not_duplicated_or_taken_from_unselected_branch(tmp_path):
    body = '<x:p><x:r><x:drawing><mc:AlternateContent><mc:Choice Requires="a"><a:sp xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="chart"/></a:sp></mc:Choice><mc:Fallback><v:line from="0,0" to="1,1"/></mc:Fallback></mc:AlternateContent></x:drawing></x:r></x:p>'
    graph = build(tmp_path,body)
    assert len(objects(graph,'opaque')) == 1
    entities = objects(graph,'opaque')[0]['attributes']['drawingResiduals']
    assert len(entities) == 1
    assert entities[0]['tag'].endswith('}sp')
    assert 'chart' in graph.xml(entities[0])
    assert 'line' not in graph.xml(entities[0])


@pytest.mark.parametrize('empty_fallback',[False,True])
def test_unknown_drawing_branch_keeps_responsibility_but_empty_fallback_is_selected(tmp_path,empty_fallback):
    fallback = '<mc:Fallback/>' if empty_fallback else ''
    body = '<x:p><x:r><x:pict><v:group><v:shape><v:textbox><x:txbxContent><x:p><x:r><x:t>A</x:t></x:r></x:p></x:txbxContent></v:textbox></v:shape><mc:AlternateContent><mc:Choice Requires="future" xmlns:future="urn:future-drawing"><v:line from="0,0" to="1,1"/><x:t>unselected</x:t></mc:Choice>' + fallback + '</mc:AlternateContent></v:group></x:pict></x:r></x:p>'
    graph = build(tmp_path,body)
    assert text(graph) == 'A'
    assert len(objects(graph,'textbox')) == 1
    branch = graph['inventory']['branches'][0]
    if empty_fallback:
        assert branch['selection'] == 'fallback'
        assert not objects(graph,'opaque')
        assert graph['coverage']['dispositions'].get('unresolved',0) == 0
    else:
        assert branch['selection'] == 'unsupported-choice'
        assert 'selectedLocator' not in branch
        assert len(objects(graph,'opaque')) == 1
        residual = objects(graph,'opaque')[0]
        assert residual['attributes']['disposition'] == 'unresolved'
        assert graph['coverage']['dispositions']['unresolved'] == 1
        entities = residual['attributes']['drawingResiduals']
        assert len(entities) == 1
        assert entities[0]['kind'] == 'compatibility-unknown'
        assert entities[0]['tag'] == '{'+MC+'}AlternateContent'
        assert 'urn:future-drawing' in graph.xml(entities[0])
        assert 'from="0,0"' in graph.xml(entities[0])
        assert 'unselected' in graph.xml(entities[0])
        assert entities[0]['locator'] == branch['locator']


def test_notes_headers_comments_and_section_inheritance(tmp_path):
    extra = {"word/header.xml":f'<x:hdr xmlns:x="{W}"><x:p><x:r><x:t>header</x:t></x:r></x:p></x:hdr>',"word/notes.xml":f'<x:footnotes xmlns:x="{W}"><x:footnote x:id="-1" x:type="separator"><x:p/></x:footnote><x:footnote x:id="9"><x:p><x:r><x:t>note</x:t></x:r></x:p></x:footnote></x:footnotes>',"word/comments.xml":f'<x:comments xmlns:x="{W}"><x:comment x:id="2"><x:p><x:r><x:t>comment</x:t></x:r></x:p></x:comment></x:comments>'}
    rels = [("h",R+"header","header.xml",False),("n",R+"footnotes","notes.xml",False),("c",R+"comments","comments.xml",False)]
    graph = build(tmp_path,'<x:p><x:pPr><x:sectPr><x:headerReference x:type="default" r:id="h"/></x:sectPr></x:pPr><x:r><x:footnoteReference x:id="9"/><x:commentReference x:id="2"/></x:r></x:p><x:sectPr/>',extra=extra,rels=rels)
    header = next(s for s in graph["stories"] if s["kind"] == "header")
    assert header["attributes"]["usages"] == [{"section":1,"type":"default","inherited":False},{"section":2,"type":"default","inherited":True}]
    assert all(o["attributes"].get("storyRef") for o in objects(graph,"note"))
    assert next(s for s in graph["stories"] if s["kind"] == "footnote" and s["attributes"]["noteId"] == "-1")["attributes"]["excludedFromDefault"]


def test_rich_table_vertical_merge_and_nested_table_keep_source_blocks(tmp_path):
    graph = build(tmp_path,'<x:tbl><x:tblGrid><x:gridCol x:w="50"/><x:gridCol x:w="60"/></x:tblGrid><x:tr><x:tc><x:tcPr><x:gridSpan x:val="2"/><x:vMerge x:val="restart"/></x:tcPr><x:p><x:r><x:t>top</x:t></x:r></x:p><x:tbl><x:tr><x:tc><x:p><x:r><x:t>nested</x:t></x:r></x:p></x:tc></x:tr></x:tbl></x:tc></x:tr><x:tr><x:tc><x:tcPr><x:gridSpan x:val="2"/><x:vMerge/></x:tcPr><x:p/></x:tc></x:tr></x:tbl>')
    assert len(objects(graph,"table")) == 2
    outer = objects(graph,"table")[0]
    cells = [o for o in objects(graph,"cell") if o["attributes"]["tableId"] == outer["sourceId"]]
    assert cells[0]["attributes"]["rowSpan"] == 2
    assert cells[0]["attributes"]["columnSpan"] == 2
    assert cells[1]["attributes"]["mergeOriginId"] == cells[0]["sourceId"]
    assert [o["route"] for o in cells] == ["body/tables/1/cells/1","body/tables/1/cells/2"]
    assert text(graph) == "topnested"


def test_fields_preserve_cached_result_and_do_not_execute_instructions(tmp_path):
    graph = build(tmp_path,'<x:p><x:r><x:t>A</x:t><x:fldChar x:fldCharType="begin"/><x:instrText>INCLUDETEXT https://example.invalid</x:instrText><x:fldChar x:fldCharType="separate"/><x:t>cached</x:t><x:fldChar x:fldCharType="end"/><x:t>B</x:t></x:r><x:fldSimple x:instr="DATE"><x:r><x:t>yesterday</x:t></x:r></x:fldSimple></x:p>')
    assert text(graph) == "AcachedByesterday"
    fields = objects(graph,"field")
    assert len(fields) == 2
    assert fields[0]["attributes"]["instruction"] == "INCLUDETEXT https://example.invalid"
    assert all(f["attributes"]["executed"] is False for f in fields)
    assert all(f["attributes"]["resultStatus"] == "saved" for f in fields)
    byid = {o["sourceId"]:o for o in graph["objects"]}
    assert [byid[i]["attributes"]["text"] for i in fields[0]["childIds"]] == ["INCLUDETEXT https://example.invalid","cached"]
    assert "FIELD_RESULT_MISSING" not in codes(graph)


def test_missing_eq_gets_source_evidence_and_static_reading_without_execution(tmp_path):
    graph = build(tmp_path, '<x:p><x:r><x:t>before</x:t><x:fldChar x:fldCharType="begin"/><x:instrText>EQ \\x</x:instrText></x:r><x:r><x:instrText>\\to(z)</x:instrText><x:fldChar x:fldCharType="end"/><x:t>after</x:t></x:r></x:p>')
    field = objects(graph,"field")[0]
    assert field["attributes"]["fieldClass"] == "math"
    assert field["attributes"]["resultStatus"] == "missing"
    assert field["attributes"]["disposition"] == "represented"
    assert field["attributes"]["executed"] is False
    reps = [r for r in graph["representations"] if r["sourceId"] == field["sourceId"]]
    assert [(r["role"],r["text"]) for r in reps] == [("diagnostic",r"EQ \x\to(z)"),("reading",r"\overline{z}")]
    assert field["attributes"]["sourceXmlCompleteness"] == "full-span"
    assert "before" not in graph.xml(field) and "after" not in graph.xml(field)
    assert all(s in graph.xml(field) for s in ("begin","instrText","end","to(z)"))


def test_unsupported_eq_is_diagnostic_evidence_without_reading_admission(tmp_path):
    graph = build(tmp_path,'<x:p><x:fldSimple x:instr="EQ \\unknown(z)"/></x:p>')
    field = objects(graph,"field")[0]
    assert field["attributes"]["disposition"] == "unresolved"
    assert field["attributes"]["sourceXmlCompleteness"] == "full-subtree"
    rep = next(r for r in graph["representations"] if r["sourceId"] == field["sourceId"])
    assert rep["role"] == "diagnostic" and rep["kind"] == "text"
    assert rep["text"] == r"EQ \unknown(z)"
    assert rep["sourceCoverage"] == "partial"
    assert "EQ_FIELD_PARTIAL" in codes(graph)


def test_cached_eq_result_has_priority_over_static_interpretation(tmp_path):
    graph = build(tmp_path,'<x:p><x:fldSimple x:instr="EQ \\x\\to(z)"><x:r><x:t>cached</x:t></x:r></x:fldSimple></x:p>')
    field = objects(graph,"field")[0]
    assert field["attributes"]["fieldClass"] == "math"
    assert field["attributes"]["resultStatus"] == "saved"
    assert field["representationIds"] == []
    assert text(graph) == "cached"


def test_eq_overstrike_uses_instruction_run_scripts_not_argument_order(tmp_path):
    graph = build(tmp_path, '<x:p><x:r><x:t>z</x:t><x:fldChar x:fldCharType="begin"/><x:instrText>eq \\o\\al(</x:instrText></x:r>'
        '<x:r><x:rPr><x:vertAlign x:val="superscript"/></x:rPr><x:instrText>n</x:instrText></x:r>'
        '<x:r><x:instrText>,</x:instrText></x:r><x:r><x:rPr><x:vertAlign x:val="subscript"/></x:rPr><x:instrText>1</x:instrText></x:r>'
        '<x:r><x:instrText>)</x:instrText><x:fldChar x:fldCharType="end"/></x:r></x:p>')
    field = objects(graph, "field")[0]
    assert field["attributes"]["disposition"] == "represented"
    runs = field["attributes"]["instructionRuns"]
    assert [r["style"].get("vertAlign") for r in runs] == [None, "superscript", None, "subscript", None]
    assert all(r["sourceId"] in field["childIds"] for r in runs)
    rep = next(r for r in graph["representations"] if r["sourceId"] == field["sourceId"] and r["role"] == "reading")
    assert rep["kind"] == "latex" and rep["text"] == "{}^n_1"


@pytest.mark.parametrize("simple", [True, False])
def test_complete_parameterless_quote_is_empty_metadata(tmp_path, simple):
    field_xml = '<x:fldSimple x:instr=" QUOTE  "/>' if simple else '<x:r><x:fldChar x:fldCharType="begin"/><x:instrText> QUOTE </x:instrText><x:instrText> </x:instrText><x:fldChar x:fldCharType="end"/></x:r>'
    graph = build(tmp_path, '<x:p>' + field_xml + '</x:p>')
    field = objects(graph, "field")[0]
    assert field["attributes"]["disposition"] == "metadata"
    assert field["attributes"]["excludedFromDefault"]
    assert field["attributes"]["emptyDisplay"] is True
    assert field["representationIds"] == []
    assert "FIELD_RESULT_MISSING" not in codes(graph)
    assert "QUOTE" in graph.xml(field)


@pytest.mark.parametrize("field_xml", [
    '<x:fldSimple x:instr="REF"/>', '<x:fldSimple x:instr="QUOTE 65"/>',
    '<x:fldSimple x:instr="QUOTE &quot;visible&quot;"/>', '<x:fldSimple x:instr="QUOTE \\* MERGEFORMAT"/>',
    '<x:fldSimple x:instr="QUOTE&#x200e;"/>',
    '<x:r><x:fldChar x:fldCharType="begin"/><x:instrText>QUOTE</x:instrText></x:r>',
    '<x:r><x:fldChar x:fldCharType="begin"/><x:instrText>QUOTE</x:instrText><x:sym x:font="Symbol" x:char="F062"/><x:fldChar x:fldCharType="end"/></x:r>',
    '<x:r><x:fldChar x:fldCharType="begin"/><x:instrText> QUOTE </x:instrText></x:r><m:oMath><m:r><m:t>hν/c=mu</m:t></m:r></m:oMath><x:r><x:instrText> </x:instrText><x:fldChar x:fldCharType="end"/></x:r>',
    '<x:fldSimple x:instr="QUOTE"><x:fldSimple x:instr="REF"/></x:fldSimple>',
])
def test_other_missing_fields_do_not_inherit_empty_quote_exemption(tmp_path, field_xml):
    graph = build(tmp_path, '<x:p>' + field_xml + '</x:p>')
    field = objects(graph, "field")[0]
    assert field["attributes"]["disposition"] == "unresolved"
    assert "FIELD_RESULT_MISSING" in codes(graph)


def test_parameterless_quote_keeps_saved_result(tmp_path):
    graph = build(tmp_path, '<x:p><x:fldSimple x:instr="QUOTE"><x:r><x:t>visible cached result</x:t></x:r></x:fldSimple></x:p>')
    assert objects(graph, "field")[0]["attributes"]["resultStatus"] == "saved"
    assert text(graph) == "visible cached result"


def test_field_evidence_spans_paragraphs_without_adjacent_body_text(tmp_path):
    graph = build(tmp_path,'<x:p><x:r><x:t>before</x:t><x:fldChar x:fldCharType="begin"/><x:instrText>REF x</x:instrText></x:r></x:p><x:p><x:r><x:fldChar x:fldCharType="separate"/><x:t>cached</x:t><x:fldChar x:fldCharType="end"/><x:t>after</x:t></x:r></x:p>')
    field = objects(graph,"field")[0]
    assert field["attributes"]["fieldClass"] == "cross-reference"
    assert field["attributes"]["sourceXmlKind"] == "reserialized-field-span"
    assert "before" not in graph.xml(field) and "after" not in graph.xml(field)
    assert "cached" in graph.xml(field) and "REF x" in graph.xml(field)
    assert field["attributes"]["paragraphBoundaryStatus"] == "source-paragraphs"
    fragment = objects(graph,"field-fragment")[0]
    paragraphs = objects(graph,"paragraph")
    assert fragment["parentId"] == paragraphs[1]["sourceId"]
    assert fragment["attributes"]["paragraphId"] == paragraphs[1]["sourceId"]
    assert fragment["attributes"]["paragraphLocator"] == paragraphs[1]["locator"]
    assert fragment["attributes"]["locatorRole"] == "first-field-delimiter"
    assert fragment["locator"] == field["attributes"]["markers"][0]
    assert field["attributes"]["continuationSourceIds"] == [fragment["sourceId"]]
    byid = {o["sourceId"]:o for o in graph["objects"]}
    assert [byid[i]["attributes"]["text"] for i in fragment["childIds"]] == ["cached"]
    assert [byid[i]["attributes"].get("text") for i in paragraphs[1]["childIds"]] == [None,"after"]


def test_multiline_cached_field_keeps_physical_paragraphs_and_unique_ownership(tmp_path):
    graph = build(tmp_path,'<x:sdt><x:sdtContent><x:p><x:r><x:t>before</x:t><x:fldChar x:fldCharType="begin"/><x:instrText>REF target</x:instrText><x:fldChar x:fldCharType="separate"/><x:t>first</x:t></x:r></x:p><x:p><x:hyperlink x:anchor="target"><x:r><x:t>second</x:t><x:tab/><x:t>2</x:t><x:br/><x:t>line</x:t></x:r></x:hyperlink></x:p><x:p><x:r><x:t>last</x:t><x:fldChar x:fldCharType="end"/><x:t>after</x:t></x:r></x:p></x:sdtContent></x:sdt>')
    field = objects(graph,"field")[0]
    paragraphs = objects(graph,"paragraph")
    fragments = objects(graph,"field-fragment")
    assert len(fragments) == 2
    assert [f["parentId"] for f in fragments] == [p["sourceId"] for p in paragraphs[1:]]
    assert field["attributes"]["continuationSourceIds"] == [f["sourceId"] for f in fragments]
    assert field["attributes"]["executed"] is False
    byid = {o["sourceId"]:o for o in graph["objects"]}
    assert [byid[i]["attributes"].get("text") for i in field["childIds"]] == ["REF target","first"]
    assert [byid[i]["attributes"].get("text") for i in paragraphs[-1]["childIds"]] == [None,"after"]
    assert objects(graph,"link")[0]["parentId"] == fragments[0]["sourceId"]
    owned = [i for s in graph["stories"] for i in s["rootIds"]] + [i for o in graph["objects"] for i in o["childIds"]]
    assert len(owned) == len(set(owned)) == len(graph["objects"])
    for obj in graph["objects"]:
        seen = set()
        while obj:
            assert obj["sourceId"] not in seen
            seen.add(obj["sourceId"])
            obj = byid.get(obj["parentId"])
    assert not any(o["kind"] == "field-fragment" and "disposition" in o["attributes"] for o in graph["objects"])


def test_nested_field_continuations_keep_phases_and_distinct_fragment_ids(tmp_path):
    graph = build(tmp_path,'<x:p><x:r><x:fldChar x:fldCharType="begin"/><x:instrText>REF outer</x:instrText><x:fldChar x:fldCharType="separate"/><x:t>A</x:t><x:fldChar x:fldCharType="begin"/><x:instrText>REF </x:instrText></x:r></x:p><x:p><x:r><x:instrText>inner</x:instrText><x:fldChar x:fldCharType="separate"/><x:t>B</x:t></x:r></x:p><x:p><x:r><x:t>C</x:t><x:fldChar x:fldCharType="end"/><x:t>D</x:t></x:r><x:fldSimple x:instr="REF simple"><x:r><x:t>E</x:t></x:r></x:fldSimple><x:r><x:fldChar x:fldCharType="end"/><x:t>tail</x:t></x:r></x:p>')
    outer, inner, simple = objects(graph,"field")
    fragments = objects(graph,"field-fragment")
    assert len(fragments) == 4
    assert len({f["sourceId"] for f in fragments}) == 4
    assert inner["attributes"]["instruction"] == "REF inner"
    assert outer["attributes"]["nestedFieldSourceIds"] == [inner["sourceId"],simple["sourceId"]]
    assert fragments[1]["parentId"] == fragments[0]["sourceId"]
    assert fragments[3]["parentId"] == fragments[2]["sourceId"]
    assert text(graph) == "ABCDEtail"
    assert not fragments[1]["attributes"]["excludedFromDefault"]
    assert next(o for o in objects(graph,"text") if o["attributes"]["text"] == "inner")["attributes"]["excludedFromDefault"]


@pytest.mark.parametrize("wrapper", ["del", "hidden"])
def test_excluded_field_begin_keeps_continuation_cache_excluded(tmp_path, wrapper):
    begin = '<x:r>' + ('<x:rPr><x:vanish/></x:rPr>' if wrapper == "hidden" else '') + '<x:fldChar x:fldCharType="begin"/><x:instrText>REF hidden</x:instrText><x:fldChar x:fldCharType="separate"/><x:t>first</x:t></x:r>'
    if wrapper == "del":
        begin = '<x:del>' + begin + '</x:del>'
    graph = build(tmp_path,'<x:p>' + begin + '</x:p><x:p><x:r><x:t>last</x:t><x:fldChar x:fldCharType="end"/><x:t>tail</x:t></x:r></x:p>')
    field = objects(graph,"field")[0]
    fragment = objects(graph,"field-fragment")[0]
    assert field["attributes"]["excludedFromDefault"]
    assert fragment["attributes"]["excludedFromDefault"]
    assert fragment["attributes"]["fieldId"] == field["sourceId"]
    assert objects(graph,"text")[-1]["attributes"]["text"] == "tail"
    assert not objects(graph,"text")[-1]["attributes"]["excludedFromDefault"]


def test_cross_cell_field_keeps_partial_boundary_evidence(tmp_path):
    graph = build(tmp_path,'<x:tbl><x:tr><x:tc><x:p><x:r><x:fldChar x:fldCharType="begin"/><x:instrText>REF x</x:instrText><x:fldChar x:fldCharType="separate"/><x:t>A</x:t></x:r></x:p></x:tc><x:tc><x:p><x:r><x:t>B</x:t><x:fldChar x:fldCharType="end"/></x:r></x:p></x:tc></x:tr></x:tbl>')
    assert objects(graph,"field")[0]["attributes"]["paragraphBoundaryStatus"] == "partial"
    assert "FIELD_PARAGRAPH_SCOPE_UNRESOLVED" in codes(graph)
    assert objects(graph,"field-fragment")[0]["parentId"] == objects(graph,"paragraph")[1]["sourceId"]


def test_field_continuation_objects_respect_graph_budget(tmp_path):
    source = package(tmp_path,'<x:p><x:r><x:fldChar x:fldCharType="begin"/><x:instrText>REF x</x:instrText><x:fldChar x:fldCharType="separate"/><x:t>A</x:t></x:r></x:p><x:p><x:r><x:t>B</x:t><x:fldChar x:fldCharType="end"/></x:r></x:p>')
    graph = read_package(source,tmp_path/"full",{})
    count = len(graph["objects"])
    assert len(read_package(source,tmp_path/"exact",{"maxWordObjects":count})["objects"]) == count
    with pytest.raises(DocumentError) as exc:
        read_package(source,tmp_path/"limited",{"maxWordObjects":count-1})
    assert exc.value.code == "DOCUMENT_TOO_LARGE"


def test_end_only_field_fragment_uses_the_actual_delimiter_source_locator(tmp_path):
    graph = build(tmp_path,'<x:p><x:r><x:fldChar x:fldCharType="begin"/><x:instrText>REF x</x:instrText><x:fldChar x:fldCharType="separate"/><x:t>A</x:t></x:r></x:p><x:p><x:r><x:fldChar x:fldCharType="end"/><x:t>tail</x:t></x:r></x:p>')
    fragment = objects(graph,"field-fragment")[0]
    field = objects(graph,"field")[0]
    assert fragment["locator"] == field["attributes"]["sourceSpan"]["end"]
    assert fragment["attributes"]["paragraphLocator"] == objects(graph,"paragraph")[1]["locator"]
    assert fragment["attributes"]["locatorRole"] == "first-field-delimiter"
    assert fragment["attributes"]["delimiterKind"] == "end"
    assert fragment["attributes"]["delimiterFieldId"] == field["sourceId"]
    assert fragment["childIds"] == []


def test_empty_continuation_without_source_objects_or_delimiters_keeps_paragraph_locator(tmp_path):
    graph = build(tmp_path,'<x:p><x:r><x:fldChar x:fldCharType="begin"/><x:instrText>REF x</x:instrText><x:fldChar x:fldCharType="separate"/><x:t>A</x:t></x:r></x:p><x:p/><x:p><x:r><x:fldChar x:fldCharType="end"/></x:r></x:p>')
    empty, ended = objects(graph,"field-fragment")
    assert empty["locator"] == objects(graph,"paragraph")[1]["locator"]
    assert empty["childIds"] == []
    assert "locatorRole" not in empty["attributes"]
    assert ended["locator"] == objects(graph,"field")[0]["attributes"]["sourceSpan"]["end"]
    assert ended["attributes"]["locatorRole"] == "first-field-delimiter"


def test_hidden_outer_field_excludes_later_nested_fields_and_their_local_cache(tmp_path):
    graph = build(tmp_path,'<x:p><x:r><x:rPr><x:vanish/></x:rPr><x:fldChar x:fldCharType="begin"/><x:instrText>REF outer</x:instrText><x:fldChar x:fldCharType="separate"/></x:r></x:p><x:p><x:r><x:fldChar x:fldCharType="begin"/><x:instrText>REF inner</x:instrText><x:fldChar x:fldCharType="separate"/><x:t>INNER_SECRET</x:t></x:r></x:p><x:p><x:r><x:t>INNER_LAST</x:t><x:fldChar x:fldCharType="end"/><x:fldChar x:fldCharType="end"/><x:t>AFTER</x:t></x:r></x:p>')
    assert all(f["attributes"]["excludedFromDefault"] for f in objects(graph,"field"))
    assert all(f["attributes"]["excludedFromDefault"] for f in objects(graph,"field-fragment"))
    assert text(graph) == "AFTER"
    hidden_ids = {o["sourceId"] for o in objects(graph,"text") if o["attributes"]["text"].startswith("INNER_")}
    assert not any(r["sourceId"] in hidden_ids for r in graph["representations"])
    nested_fragments = [f for f in objects(graph,"field-fragment") if f["attributes"]["paragraphId"] == objects(graph,"paragraph")[2]["sourceId"]]
    assert len(nested_fragments) == 2
    assert nested_fragments[0]["locator"] == nested_fragments[1]["locator"] == next(o["locator"] for o in objects(graph,"text") if o["attributes"]["text"] == "INNER_LAST")


def test_instruction_nested_eq_and_hidden_eq_are_excluded(tmp_path):
    graph = build(tmp_path,'<x:p><x:r><x:fldChar x:fldCharType="begin"/><x:instrText>REF </x:instrText><x:fldChar x:fldCharType="begin"/><x:instrText>EQ \\f(1,2)</x:instrText><x:fldChar x:fldCharType="end"/><x:fldChar x:fldCharType="separate"/><x:t>cached</x:t><x:fldChar x:fldCharType="end"/></x:r><x:del><x:fldSimple x:instr="EQ \\f(1,2)"/></x:del></x:p>')
    fields = objects(graph,"field")
    assert all(f["attributes"].get("disposition") == "excluded" for f in fields[1:])
    assert not any(r["sourceId"] in {f["sourceId"] for f in fields[1:]} for r in graph["representations"])


def test_smart_tag_metadata_keeps_evidence_without_inline_responsibility(tmp_path):
    graph = build(tmp_path,'<x:p><x:r><x:t>lg(m²−</x:t></x:r><x:smartTag><x:smartTagPr><x:attr x:name="metadata" x:val="value"/></x:smartTagPr><x:r><x:t>2m−2)</x:t></x:r></x:smartTag></x:p>')
    assert text(graph) == "lg(m²−2m−2)"
    assert objects(graph,"opaque") == []
    assert graph["coverage"]["responsibilityCount"] == 2
    assert len(graph["inventory"]["metadata"]) == 1
    assert "metadata" in graph.xml(graph["inventory"]["metadata"][0])


def test_anomalous_smart_tag_property_content_stays_opaque(tmp_path):
    graph = build(tmp_path,'<x:p><x:smartTag><x:smartTagPr><x:r><x:t>visible anomaly</x:t></x:r></x:smartTagPr></x:smartTag></x:p>')
    assert len(objects(graph,"opaque")) == 1
    assert "visible anomaly" in graph.xml(objects(graph,"opaque")[0])
    assert "PROPERTY_CONTENT_UNSUPPORTED" in codes(graph)


def test_paragraph_tab_stops_are_metadata_but_run_tabs_and_anomalies_remain_content(tmp_path):
    graph = build(tmp_path, '<x:p><x:pPr><x:tabs><x:tab x:val="left" x:pos="240"/></x:tabs></x:pPr><x:r><x:t>A</x:t><x:tab/><x:t>B</x:t></x:r></x:p>')
    assert not objects(graph, "opaque")
    assert text(graph) == "A\tB"
    anomaly = build(tmp_path, '<x:p><x:pPr><x:tabs><x:tab x:val="left"><x:t>unexpected</x:t></x:tab></x:tabs></x:pPr></x:p>')
    assert len(objects(anomaly, "opaque")) == 1
    assert "unexpected" in anomaly.xml(objects(anomaly, "opaque")[0])


def test_unterminated_eq_retains_uncertain_span_as_diagnostic_source(tmp_path):
    graph = build(tmp_path,'<x:p><x:r><x:fldChar x:fldCharType="begin"/><x:instrText>EQ \\f(1,2)</x:instrText></x:r></x:p>')
    field = objects(graph,"field")[0]
    assert field["attributes"]["resultStatus"] == "unknown"
    assert field["attributes"]["sourceXmlCompleteness"] == "unterminated-span"
    assert "EQ" in graph.xml(field)
    rep = next(r for r in graph["representations"] if r["sourceId"] == field["sourceId"])
    assert rep["kind"] == "text" and rep["role"] == "diagnostic"
    assert {"EQ_FIELD_PARTIAL","FIELD_UNTERMINATED"} <= codes(graph)


@pytest.mark.parametrize("nontext", ['<x:sym x:font="Symbol" x:char="F0F0"/>','<x:sym x:font="Unknown" x:char="F062"/>','<x:sym x:font="Wingdings 2" x:char="F043"/>','<m:oMath><m:r><m:t>β</m:t></m:r></m:oMath>','<x:unknown><x:t>β</x:t></x:unknown>'])
def test_nontext_eq_instruction_never_admits_incomplete_text_as_math(tmp_path, nontext):
    graph = build(tmp_path,'<x:p><x:r><x:fldChar x:fldCharType="begin"/><x:instrText>EQ \\f(1,a</x:instrText>' + nontext + '<x:instrText>b)</x:instrText><x:fldChar x:fldCharType="end"/></x:r></x:p>')
    field = objects(graph,"field")[0]
    assert field["attributes"]["instruction"] == r"EQ \f(1,ab)"
    assert field["attributes"]["uninterpretedInstructionSourceIds"]
    assert field["attributes"]["disposition"] == "unresolved"
    assert field["attributes"]["eqConversion"]["status"] == "partial"
    reps = [r for r in graph["representations"] if r["sourceId"] == field["sourceId"]]
    assert [r["kind"] for r in reps] == ["text"]
    assert reps[0]["sourceCoverage"] == "partial"
    assert reps[0]["role"] == "diagnostic"
    assert "sym" in graph.xml(field) or "β" in graph.xml(field)


def test_verified_symbol_in_eq_instruction_keeps_source_identity_and_mapping(tmp_path):
    graph = build(tmp_path, '<x:p><x:r><x:fldChar x:fldCharType="begin"/><x:instrText>EQ \\f(1,a</x:instrText>'
        '<x:sym x:font="Symbol" x:char="F062"/><x:instrText>b)</x:instrText><x:fldChar x:fldCharType="end"/></x:r></x:p>')
    field, symbol = objects(graph, "field")[0], objects(graph, "symbol")[0]
    attrs = field["attributes"]
    assert attrs["instruction"] == r"EQ \f(1,ab)"
    assert attrs["eqInstruction"] == r"EQ \f(1,aβb)"
    assert attrs["eqConversion"]["text"] == r"\frac{1}{a\beta{}b}"
    assert attrs["disposition"] == "represented" and attrs["uninterpretedInstructionSourceIds"] == []
    mapping = attrs["instructionSymbolMappings"][0]
    assert mapping["sourceId"] == symbol["sourceId"] and mapping["text"] == "β"
    assert mapping["provenance"]["mapVersion"] == "reportlab-symbol-4.4.10-unicode-v2"
    assert 'char="F062"' in graph.xml(field)
    assert symbol["attributes"]["disposition"] == "excluded"


def test_eq_symbol_parentheses_and_script_preserve_corpus_fraction(tmp_path):
    graph = build(tmp_path, '<x:p><x:r><x:fldChar x:fldCharType="begin"/><x:instrText>eq \\f(i</x:instrText></x:r>'
        '<x:r><x:rPr><x:vertAlign x:val="superscript"/></x:rPr><x:instrText>3</x:instrText></x:r>'
        '<x:r><x:sym x:font="Symbol" x:char="F028"/><x:instrText>i＋1</x:instrText><x:sym x:font="Symbol" x:char="F029"/>'
        '<x:instrText>,i－1)</x:instrText><x:fldChar x:fldCharType="end"/></x:r></x:p>')
    attrs = objects(graph, "field")[0]["attributes"]
    assert attrs["eqInstruction"] == r"eq \f(i3\(i＋1\),i－1)"
    assert attrs["eqConversion"]["text"] == r"\frac{i^3(i＋1)}{i－1}"
    assert [m["eqLiteral"] for m in attrs["instructionSymbolMappings"]] == [r"\(", r"\)"]


@pytest.mark.parametrize("code,character", [("F02C", ","), ("F03B", ";")])
def test_eq_symbol_separators_are_literal_arguments(tmp_path, code, character):
    graph = build(tmp_path, '<x:p><x:r><x:fldChar x:fldCharType="begin"/><x:instrText>EQ \\f(a</x:instrText>'
        f'<x:sym x:font="Symbol" x:char="{code}"/><x:instrText>b,c)</x:instrText><x:fldChar x:fldCharType="end"/></x:r></x:p>')
    attrs = objects(graph, "field")[0]["attributes"]
    assert attrs["eqConversion"]["text"] == r"\frac{a" + character + r"b}{c}"


def test_eq_symbol_parentheses_keep_source_order_without_duplication_or_shift(tmp_path):
    graph = build(tmp_path, '<x:p><x:r><x:fldChar x:fldCharType="begin"/><x:instrText>eq \\f(</x:instrText>'
        '<x:sym x:font="Symbol" x:char="F028"/><x:instrText>1－4i</x:instrText><x:sym x:font="Symbol" x:char="F029"/>'
        '<x:sym x:font="Symbol" x:char="F028"/><x:instrText>1＋i</x:instrText><x:sym x:font="Symbol" x:char="F029"/>'
        '<x:instrText>＋2＋4i,3＋4i)</x:instrText><x:fldChar x:fldCharType="end"/></x:r></x:p>')
    attrs = objects(graph, "field")[0]["attributes"]
    assert attrs["instruction"] == r"eq \f(1－4i1＋i＋2＋4i,3＋4i)"
    assert attrs["eqInstruction"] == r"eq \f(\(1－4i\)\(1＋i\)＋2＋4i,3＋4i)"
    assert [m["eqLiteral"] for m in attrs["instructionSymbolMappings"]] == [r"\(", r"\)", r"\(", r"\)"]
    assert attrs["eqInstruction"].count(r"\(") == 2 and attrs["eqInstruction"].count(r"\)") == 2
    runs = attrs["eqInstructionRuns"]
    assert "".join(attrs["eqInstruction"][run["start"]:run["end"]] for run in runs) == attrs["eqInstruction"]
    assert runs[0]["start"] == 0 and runs[-1]["end"] == len(attrs["eqInstruction"])
    assert all(previous["end"] == current["start"] for previous, current in zip(runs, runs[1:]))
    assert attrs["eqConversion"]["status"] == "converted"
    assert attrs["eqConversion"]["text"] == r"\frac{(1－4i)(1＋i)＋2＋4i}{3＋4i}"
    assert attrs["disposition"] == "represented" and attrs["uninterpretedInstructionSourceIds"] == []


def test_unadmitted_eq_symbol_keeps_a_visible_placeholder_and_stays_partial(tmp_path):
    graph = build(tmp_path, '<x:p><x:r><x:fldChar x:fldCharType="begin"/><x:instrText>EQ \\f(1,a</x:instrText>'
        '<x:sym x:font="Unknown" x:char="F062"/><x:instrText>b)</x:instrText><x:fldChar x:fldCharType="end"/></x:r></x:p>')
    field = objects(graph, "field")[0]
    attrs = field["attributes"]
    symbol = objects(graph, "symbol")[0]
    assert attrs["instruction"] == r"EQ \f(1,ab)"
    assert attrs["eqInstruction"] == r"EQ \f(1,a\text{[symbol]}b)"
    assert attrs["instructionSymbolMappings"] == []
    assert attrs["uninterpretedInstructionSourceIds"] == [symbol["sourceId"]]
    runs = attrs["eqInstructionRuns"]
    assert "".join(attrs["eqInstruction"][run["start"]:run["end"]] for run in runs) == attrs["eqInstruction"]
    assert all(previous["end"] == current["start"] for previous, current in zip(runs, runs[1:]))
    assert attrs["eqConversion"]["status"] == "partial"
    assert "text" not in attrs["eqConversion"]
    assert {d["code"] for d in attrs["eqConversion"]["diagnostics"]} == {"EQ_SWITCH_UNSUPPORTED", "EQ_FIELD_STRUCTURE_UNRESOLVED"}
    assert attrs["disposition"] == "unresolved"
    assert [r["kind"] for r in graph["representations"] if r["sourceId"] == field["sourceId"]] == ["text"]


def test_simple_field_nested_eq_preserves_structure_as_partial_source(tmp_path):
    graph = build(tmp_path,'<x:p><x:fldSimple x:instr="EQ \\f(1,2)"><x:fldSimple x:instr="EQ \\r(x)"/></x:fldSimple></x:p>')
    outer, inner = objects(graph,"field")
    assert outer["attributes"]["nestedFieldSourceIds"] == [inner["sourceId"]]
    assert outer["attributes"]["disposition"] == "unresolved"
    assert outer["attributes"]["eqConversion"]["status"] == "partial"
    assert [r["kind"] for r in graph["representations"] if r["sourceId"] == outer["sourceId"]] == ["text"]
    assert inner["sourceId"] in outer["childIds"]
    assert "fldSimple" in graph.xml(outer) and "r(x)" in graph.xml(outer)


def test_nested_fields_and_missing_results_are_located(tmp_path):
    graph = build(tmp_path,'<x:p><x:r><x:fldChar x:fldCharType="begin"/><x:instrText>REF x</x:instrText><x:fldChar x:fldCharType="separate"/><x:t>outer</x:t><x:fldChar x:fldCharType="begin"/><x:instrText>DATE</x:instrText><x:fldChar x:fldCharType="end"/><x:fldChar x:fldCharType="end"/></x:r></x:p>')
    fields = objects(graph,"field")
    assert fields[1]["parentId"] == fields[0]["sourceId"]
    assert fields[1]["attributes"]["disposition"] == "unresolved"
    assert "FIELD_RESULT_MISSING" in codes(graph)


def test_revision_hidden_styles_and_superscript_are_kept_with_same_identity(tmp_path):
    styles = f'<x:styles xmlns:x="{W}"><x:docDefaults><x:rPrDefault><x:rPr><x:rFonts x:ascii="Calibri"/></x:rPr></x:rPrDefault></x:docDefaults><x:style x:styleId="base" x:type="paragraph"><x:rPr><x:b/><x:vertAlign x:val="superscript"/></x:rPr></x:style><x:style x:styleId="derived" x:type="paragraph"><x:basedOn x:val="base"/></x:style></x:styles>'
    graph = build(tmp_path,'<x:p><x:pPr><x:pStyle x:val="derived"/></x:pPr><x:r><x:t>2</x:t></x:r><x:del x:id="1"><x:r><x:delText>deleted</x:delText></x:r></x:del><x:ins x:id="2"><x:r><x:t>inserted</x:t></x:r></x:ins><x:r><x:rPr><x:vanish/></x:rPr><x:t>hidden</x:t></x:r></x:p>',extra={"word/styles.xml":styles},rels=[("s",R+"styles","styles.xml",False)])
    assert text(graph) == "2inserted"
    assert text(graph,True) == "2deletedinsertedhidden"
    leaf = objects(graph,"text")[0]
    assert leaf["attributes"]["style"]["vertAlign"] == "superscript"
    assert leaf["attributes"]["style"]["b"]
    assert leaf["attributes"]["style"]["effectiveFont"] == {"status":"resolved","name":"Calibri"}
    assert len(objects(graph,"text")) == 4


@pytest.mark.parametrize('num_fmt,text,markers', [
    ('japaneseCounting','%1、',['七、','八、']),
    ('chineseCounting','%1、',['七、','八、']),
    ('chineseCountingThousand','%1、',['七、','八、']),
    ('decimalEnclosedCircle','%1',['⑦','⑧']),
    ('decimalFullWidth','%1．',['７．','８．']),
])
def test_numbering_counts_interrupted_sequence_and_start_override(tmp_path,num_fmt,text,markers):
    numbering = f'<x:numbering xmlns:x="{W}"><x:abstractNum x:abstractNumId="5"><x:lvl x:ilvl="0"><x:start x:val="1"/><x:numFmt x:val="{num_fmt}"/><x:lvlText x:val="{text}"/></x:lvl></x:abstractNum><x:num x:numId="3"><x:abstractNumId x:val="5"/><x:lvlOverride x:ilvl="0"><x:startOverride x:val="7"/></x:lvlOverride></x:num></x:numbering>'
    p = '<x:p><x:pPr><x:numPr><x:numId x:val="3"/></x:numPr></x:pPr><x:r><x:t>item</x:t></x:r></x:p>'
    graph = build(tmp_path,p+'<x:p><x:r><x:t>prose</x:t></x:r></x:p>'+p,extra={"word/numbering.xml":numbering},rels=[("n",R+"numbering","numbering.xml",False)])
    paragraphs = objects(graph,"paragraph")
    assert paragraphs[0]["attributes"]["resolvedMarker"] == markers[0]
    assert paragraphs[2]["attributes"]["resolvedMarker"] == markers[1]
    assert [o["attributes"]["numbering"]["status"] for o in (paragraphs[0],paragraphs[2])] == ["resolved","resolved"]
    assert [o["attributes"]["disposition"] for o in (paragraphs[0],paragraphs[2])] == ["represented","represented"]


def test_letter_numbering_start_override_crosses_alphabet_boundary(tmp_path):
    numbering = f'<x:numbering xmlns:x="{W}"><x:abstractNum x:abstractNumId="5"><x:lvl x:ilvl="0"><x:start x:val="1"/><x:numFmt x:val="lowerLetter"/><x:lvlText x:val="%1)"/></x:lvl></x:abstractNum><x:num x:numId="3"><x:abstractNumId x:val="5"/><x:lvlOverride x:ilvl="0"><x:startOverride x:val="26"/></x:lvlOverride></x:num></x:numbering>'
    p = '<x:p><x:pPr><x:numPr><x:numId x:val="3"/></x:numPr></x:pPr><x:r><x:t>item</x:t></x:r></x:p>'
    graph = build(tmp_path,p+'<x:p><x:r><x:t>prose</x:t></x:r></x:p>'+p+p,extra={"word/numbering.xml":numbering},rels=[("n",R+"numbering","numbering.xml",False)])
    numbered = [o for o in objects(graph,"paragraph") if "numbering" in o["attributes"]]
    assert [o["attributes"]["resolvedMarker"] for o in numbered] == ["z)","aa)","bb)"]
    assert all(o["attributes"]["disposition"] == "represented" for o in numbered)
    assert graph["coverage"]["dispositions"] == {"represented":7}


@pytest.mark.parametrize('fmt,lvl_text,level,numid,extra_level,abstract_extra,code,marker,status', [
    ('koreanCounting','%1.','0','3','','','NUMBERING_FORMAT_UNSUPPORTED','[#1?].','partial'),
    ('decimal','%1.','9','3','','','NUMBERING_LEVEL_UNSUPPORTED',None,'unresolved'),
    ('decimal','%1.','0','missing','','','NUMBERING_REFERENCE_UNRESOLVED',None,'unresolved'),
    ('decimal','%1.','1','3','','','NUMBERING_REFERENCE_UNRESOLVED',None,'unresolved'),
    ('bullet','\uf0b7','0','3','','','NUMBERING_SYMBOL_UNRESOLVED','[U+F0B7]','partial'),
    ('decimal','%1.','0','3','','<x:numStyleLink x:val="linked"/>','NUMBERING_STYLE_LINK_UNSUPPORTED',None,'unresolved'),
    ('decimal','%1.','0','3','<x:isLgl/>','','NUMBERING_FORMAT_UNSUPPORTED',None,'unresolved'),
    ('decimal','%1.','0','3','<x:lvlPicBulletId x:val="1"/>','','NUMBERING_FORMAT_UNSUPPORTED',None,'unresolved'),
    ('decimal','%10.','0','3','','','NUMBERING_FORMAT_UNSUPPORTED','[#10?].','partial'),
])
def test_unresolved_automatic_marker_is_known_loss_and_coverage_responsibility(tmp_path,fmt,lvl_text,level,numid,extra_level,abstract_extra,code,marker,status):
    numbering = f'<x:numbering xmlns:x="{W}"><x:abstractNum x:abstractNumId="5">{abstract_extra}<x:lvl x:ilvl="0"><x:start x:val="1"/><x:numFmt x:val="{fmt}"/><x:lvlText x:val="{lvl_text}"/>{extra_level}</x:lvl></x:abstractNum><x:num x:numId="3"><x:abstractNumId x:val="5"/></x:num></x:numbering>'
    p = f'<x:p><x:pPr><x:numPr><x:ilvl x:val="{level}"/><x:numId x:val="{numid}"/></x:numPr></x:pPr><x:r><x:t>question text survives</x:t></x:r></x:p>'
    graph = build(tmp_path,p,extra={"word/numbering.xml":numbering},rels=[("n",R+"numbering","numbering.xml",False)])
    paragraph = objects(graph,"paragraph")[0]
    assert text(graph) == 'question text survives'
    assert paragraph["attributes"]["numbering"]["status"] == status
    assert paragraph["attributes"]["resolvedMarker"] == marker
    assert paragraph["attributes"]["disposition"] == 'unresolved'
    issues = [i for i in graph["issues"] if i["code"] == code]
    assert len(issues) == 1
    assert issues[0]["sourceId"] == paragraph["sourceId"]
    assert issues[0]["knownLoss"] is True
    assert graph["coverage"]["responsibilityCount"] == 2
    assert graph["coverage"]["dispositions"] == {"unresolved":1,"represented":1}


@pytest.mark.parametrize('fmt,font,text,marker', [
    ('bullet','Symbol','\uf0b7','•'),
    ('bullet','Wingdings','\uf0a7','▪'),
    ('bullet','Wingdings','\uf0d8','⮚'),
])
def test_bullet_symbol_resolves_from_the_locked_font_declaration(tmp_path,fmt,font,text,marker):
    numbering = f'<x:numbering xmlns:x="{W}"><x:abstractNum x:abstractNumId="5"><x:lvl x:ilvl="0"><x:start x:val="1"/><x:numFmt x:val="{fmt}"/><x:lvlText x:val="{text}"/><x:rPr><x:rFonts x:ascii="{font}" x:hAnsi="{font}" x:hint="default"/></x:rPr></x:lvl></x:abstractNum><x:num x:numId="3"><x:abstractNumId x:val="5"/></x:num></x:numbering>'
    p = '<x:p><x:pPr><x:numPr><x:numId x:val="3"/></x:numPr></x:pPr><x:r><x:t>listed item</x:t></x:r></x:p>'
    graph = build(tmp_path,p,extra={"word/numbering.xml":numbering},rels=[("n",R+"numbering","numbering.xml",False)])
    paragraph = objects(graph,"paragraph")[0]
    assert paragraph["attributes"]["resolvedMarker"] == marker
    assert paragraph["attributes"]["numbering"]["status"] == "resolved"
    assert paragraph["attributes"]["disposition"] == "represented"
    assert not [i for i in graph["issues"] if i["code"].startswith("NUMBERING_SYMBOL")]
    symbols = paragraph["attributes"]["numbering"]["provenance"]["symbols"]
    assert symbols[0]["font"] == font
    assert symbols[0]["mapVersion"] and len(symbols[0]["mapSha256"]) == 64


def test_unknown_format_keeps_sibling_arabic_markers_in_the_same_list(tmp_path):
    numbering = f'<x:numbering xmlns:x="{W}"><x:abstractNum x:abstractNumId="5"><x:lvl x:ilvl="0"><x:start x:val="1"/><x:numFmt x:val="decimal"/><x:lvlText x:val="%1."/></x:lvl><x:lvl x:ilvl="1"><x:start x:val="1"/><x:numFmt x:val="koreanCounting"/><x:lvlText x:val="%1.%2"/></x:lvl></x:abstractNum><x:num x:numId="3"><x:abstractNumId x:val="5"/></x:num></x:numbering>'
    outer = '<x:p><x:pPr><x:numPr><x:numId x:val="3"/></x:numPr></x:pPr><x:r><x:t>outer item</x:t></x:r></x:p>'
    inner = '<x:p><x:pPr><x:numPr><x:ilvl x:val="1"/><x:numId x:val="3"/></x:numPr></x:pPr><x:r><x:t>inner item</x:t></x:r></x:p>'
    graph = build(tmp_path,outer+inner,extra={"word/numbering.xml":numbering},rels=[("n",R+"numbering","numbering.xml",False)])
    markers = [(o["attributes"]["numbering"]["status"],o["attributes"]["resolvedMarker"]) for o in objects(graph,"paragraph")]
    assert markers == [("resolved","1."),("partial","1.[#2?]")]
    assert objects(graph,"paragraph")[0]["attributes"]["disposition"] == "represented"


@pytest.mark.parametrize('revision',['del','moveFrom'])
def test_unsupported_numbering_inside_deleted_paragraph_is_excluded(tmp_path,revision):
    graph = build(tmp_path,f'<x:{revision}><x:p><x:pPr><x:numPr><x:numId x:val="missing"/></x:numPr></x:pPr><x:r><x:delText>deleted</x:delText></x:r></x:p></x:{revision}>')
    paragraph = objects(graph,"paragraph")[0]
    assert paragraph["attributes"]["disposition"] == 'excluded'
    assert paragraph["attributes"]["excludedFromDefault"] is True
    assert graph["coverage"]["dispositions"] == {"excluded":2}
    issues = [issue for issue in graph['issues'] if issue['code'] == 'NUMBERING_REFERENCE_UNRESOLVED']
    assert len(issues) == 1
    assert issues[0]['knownLoss'] is False


def test_numid_zero_removes_inherited_numbering_without_marker_loss(tmp_path):
    styles = f'<x:styles xmlns:x="{W}"><x:style x:styleId="list"><x:pPr><x:numPr><x:numId x:val="missing"/></x:numPr></x:pPr></x:style></x:styles>'
    body = '<x:p><x:pPr><x:pStyle x:val="list"/><x:numPr><x:numId x:val="0"/></x:numPr></x:pPr><x:r><x:t>ordinary text</x:t></x:r></x:p>'
    graph = build(tmp_path,body,extra={"word/styles.xml":styles},rels=[("s",R+"styles","styles.xml",False)])
    assert 'numbering' not in objects(graph,'paragraph')[0]['attributes']
    assert not any(i['code'].startswith('NUMBERING_') for i in graph['issues'])
    assert graph['coverage']['dispositions'] == {'represented':1}


def test_omml_is_one_object_and_symbol_font_is_not_run_font(tmp_path):
    graph = build(tmp_path,'<x:p><x:r><x:rPr><x:rFonts x:ascii="Calibri"/></x:rPr><x:sym x:font="Symbol" x:char="F0CD"/></x:r><m:oMathPara><m:oMath><m:r><m:t>x</m:t></m:r><m:sSup><m:e><m:r><m:t>y</m:t></m:r></m:e></m:sSup></m:oMath></m:oMathPara></x:p>')
    assert len(objects(graph,"equation")) == 1
    equation = objects(graph,"equation")[0]
    assert equation["attributes"]["display"]
    assert equation["attributes"]["sourceText"] == "xy"
    assert "oMath" in graph.xml(equation)
    assert objects(graph,"symbol")[0]["attributes"]["font"] == "Symbol"
    assert objects(graph,"symbol")[0]["attributes"]["codePoint"] == 0xF0CD


def test_images_are_safe_static_pixels_and_occurrences_not_deduplicated(tmp_path):
    from PIL import Image
    img = BytesIO()
    Image.new("RGB",(2,3),"red").save(img,format="PNG")
    body = '<x:p><x:r><x:drawing><a:blip r:embed="im"/></x:drawing><x:drawing><a:blip r:embed="im"/></x:drawing></x:r></x:p>'
    graph = build(tmp_path,body,main="docs/main.xml",extra={"media/a.png":img.getvalue()},rels=[("im",R+"image","../media/a.png",False)])
    pics = objects(graph,"picture")
    assert len(pics) == 2
    assert pics[0]["sourceId"] != pics[1]["sourceId"]
    assert pics[0]["attributes"]["image"] == pics[1]["attributes"]["image"]
    artifact = pics[0]["attributes"]["image"]
    assert artifact["width"] == 2 and artifact["height"] == 3
    assert artifact["source"] == {"backend": "sharp", "part": "media/a.png"}
    assert "path" not in artifact
    assert graph["coverage"]["responsibilityCount"] == 2


def test_tiff_resolution_provenance_survives_graph_json_publication(tmp_path):
    from PIL import Image
    buffer = BytesIO()
    Image.new("RGB", (10, 10), "blue").save(buffer, format="TIFF", dpi=(300, 300))
    graph = build(tmp_path, '<x:p><x:r><x:t>adjacent</x:t><x:drawing><a:blip r:embed="im"/></x:drawing></x:r></x:p>',
                  extra={"word/media/a.tiff": buffer.getvalue()},
                  rels=[("im", R + "image", "media/a.tiff", False)],
                  content_types={"word/media/a.tiff": "image/tiff"})
    published = json.loads(json.dumps(graph, allow_nan=False))
    assert text(published) == "adjacent"
    image = objects(published, "picture")[0]["attributes"]["image"]
    assert image["sourceDpi"] == [300.0, 300.0]


def test_image_budget_is_object_failure_and_keeps_adjacent_plain_text(tmp_path):
    from PIL import Image
    img=BytesIO()
    Image.new("RGB",(20,20),"red").save(img,format="PNG")
    body='<x:p><x:r><x:t>before</x:t><x:drawing><a:blip r:embed="im"/></x:drawing><x:t>after</x:t></x:r></x:p>'
    source=package(tmp_path,body,extra={"word/media/a.png":img.getvalue()},rels=[("im",R+"image","media/a.png",False)])
    value=read_package(source,tmp_path/'budget-out',{"maxImagePixels":10})
    assert text(value)=="beforeafter"
    assert "IMAGE_BUDGET_EXCEEDED" in codes(value)
    assert objects(value,"picture")[0]["attributes"]["disposition"]=="unresolved"


def test_binary_inventory_reports_mislabelled_zip_as_format_error(tmp_path):
    from dsh_document_worker.word_protocol import legacy_inventory
    source=package(tmp_path,'<x:p/>')
    with pytest.raises(DocumentError) as error:
        legacy_inventory(source,{})
    assert error.value.code=="DOCUMENT_TYPE_MISMATCH"


def test_ole_external_links_and_unknown_part_are_ledgered_without_activation(tmp_path):
    body = '<x:p><x:r><x:object><o:OLEObject r:id="obj" ProgID="Unknown.App"/></x:object><x:drawing><a:blip r:link="ext"/></x:drawing></x:r><x:unknown><x:r><x:t>preserved opaque</x:t></x:r></x:unknown></x:p>'
    graph = build(tmp_path,body,extra={"word/embeddings/a.bin":b"not executable", "custom/extension.xml":"<unknown/>"},rels=[("obj",R+"oleObject","embeddings/a.bin",False),("ext",R+"image","https://example.invalid/image.png",True)])
    assert len(objects(graph,"object")) == 1
    assert len(objects(graph,"opaque")) == 1
    assert text(graph) == ""
    assert {"EMBEDDED_OBJECT_UNINTERPRETED","IMAGE_EXTERNAL_OR_MISSING","PACKAGE_PART_UNEXPLAINED"} <= codes(graph)
    assert objects(graph, "object")[0]["attributes"]["embeddedSources"][0]["encoding"] == "package-part"


@pytest.mark.parametrize("target",["../../outside.xml","%2e%2e/%2e%2e/outside.xml","https://example.invalid/a.xml","a\\b.xml"])
def test_internal_relationship_escape_is_rejected(tmp_path,target):
    source = package(tmp_path,'<x:p/>',rels=[("bad",R+"image",target,False)])
    with pytest.raises(DocumentError) as exc:
        read_package(source,tmp_path/"out",{})
    assert exc.value.code == "DOCUMENT_CORRUPT"


def test_dtd_and_xml_depth_are_rejected(tmp_path):
    source = package(tmp_path,"",raw_document=f'<!DOCTYPE doc [<!ENTITY secret "expanded">]><x:document xmlns:x="{W}"><x:body><x:p><x:r><x:t>&secret;</x:t></x:r></x:p></x:body></x:document>')
    with pytest.raises(DocumentError) as exc:
        read_package(source,tmp_path/"out",{})
    assert exc.value.code == "DOCUMENT_CORRUPT"
    source = package(tmp_path,'<x:p><x:r><x:t>x</x:t></x:r></x:p>')
    with pytest.raises(DocumentError) as exc:
        read_package(source,tmp_path/"out",dict(maxXmlDepth=3))
    assert exc.value.code == "DOCUMENT_TOO_LARGE"


def test_every_content_leaf_has_one_disposition_no_opaque_descendant_double_count(tmp_path):
    graph = build(tmp_path,'<x:p><x:r><x:t>A</x:t><x:sym x:font="Unknown" x:char="F001"/></x:r><x:unknown><x:r><x:t>opaque</x:t></x:r></x:unknown><m:oMath><m:r><m:t>z</m:t></m:r></m:oMath></x:p>')
    leaves = [o for o in graph["objects"] if "disposition" in o["attributes"]]
    assert len(leaves) == 4
    assert sum(graph["coverage"]["dispositions"].values()) == 4
    assert graph["coverage"]["semanticFidelity"] == "not-proven"
    assert all(o["attributes"]["disposition"] in ("represented","unresolved","excluded") for o in leaves)


def test_main_part_xml_content_type_not_extension(tmp_path):
    graph = build(tmp_path,'<x:p><x:r><x:t>safe</x:t></x:r></x:p>',main="content/document.part")
    assert text(graph) == "safe"
    assert graph["source"]["mainPart"] == "content/document.part"


def test_root_must_understand_is_not_silently_flattened(tmp_path):
    source = package(tmp_path,"",raw_document=f'<x:document xmlns:x="{W}" xmlns:mc="{MC}" xmlns:unknown="urn:unknown" mc:MustUnderstand="unknown"><x:body><x:p><x:r><x:t>uncertain</x:t></x:r></x:p></x:body></x:document>')
    graph = read_package(source,tmp_path/"out",{})
    assert text(graph) == ""
    assert "COMPATIBILITY_UNRESOLVED" in codes(graph)
    assert len(objects(graph,"opaque")) == 1
    assert "uncertain" in graph.xml(objects(graph,"opaque")[0])


def test_style_toggles_and_direct_formatting_have_different_semantics(tmp_path):
    styles = f'<x:styles xmlns:x="{W}"><x:style x:styleId="a" x:type="paragraph"><x:rPr><x:b/></x:rPr></x:style><x:style x:styleId="b" x:type="paragraph"><x:basedOn x:val="a"/><x:rPr><x:b/></x:rPr></x:style></x:styles>'
    graph = build(tmp_path,'<x:p><x:pPr><x:pStyle x:val="b"/></x:pPr><x:r><x:t>normal</x:t></x:r><x:r><x:rPr><x:b/></x:rPr><x:t>bold</x:t></x:r></x:p>',extra={"word/styles.xml":styles},rels=[("s",R+"styles","styles.xml",False)])
    leaves = objects(graph,"text")
    assert leaves[0]["attributes"]["style"]["b"] is False
    assert leaves[1]["attributes"]["style"]["b"] is True


def test_unsafe_saved_image_does_not_publish_svg_and_pixel_budget_is_explicit(tmp_path):
    graph = build(tmp_path,'<x:p><x:r><x:drawing><a:blip r:embed="im"/></x:drawing></x:r></x:p>',extra={"word/media/a.svg":'<svg xmlns="http://www.w3.org/2000/svg"><script>alert(1)</script></svg>'},content_types={"word/media/a.svg":"image/svg+xml"},rels=[("im",R+"image","media/a.svg",False)])
    assert "STATIC_IMAGE_UNAVAILABLE" in codes(graph)
    issue = next(i for i in graph["issues"] if i["code"] == "STATIC_IMAGE_UNAVAILABLE")
    assert issue["sourceId"] == objects(graph, "picture")[0]["sourceId"]
    assert issue["details"]["target"] == "word/media/a.svg"
    assert issue["details"]["failureStage"] and issue["details"]["failureReason"]
    assert not (tmp_path/"out/word-assets").exists()
    from PIL import Image
    data = BytesIO()
    Image.new("RGB",(3,3)).save(data,format="PNG")
    source = package(tmp_path,'<x:p><x:r><x:drawing><a:blip r:embed="im"/></x:drawing></x:r></x:p>',extra={"word/media/a.png":data.getvalue()},rels=[("im",R+"image","media/a.png",False)])
    limited=read_package(source,tmp_path/"limited",dict(maxImagePixels=4))
    assert "IMAGE_BUDGET_EXCEEDED" in codes(limited)
    assert not (tmp_path/"limited/word-assets").exists()


def test_structural_revisions_hmerge_and_missing_note_have_explicit_ledgers(tmp_path):
    graph = build(tmp_path,'<x:p><x:pPr><x:rPr><x:del x:id="1"/></x:rPr></x:pPr><x:r><x:t>paragraph</x:t><x:footnoteReference x:id="7"/></x:r></x:p><x:tbl><x:tr><x:trPr><x:del/></x:trPr><x:tc><x:tcPr><x:hMerge x:val="restart"/></x:tcPr><x:p/></x:tc></x:tr></x:tbl>')
    assert {"STRUCTURAL_REVISION_UNSUPPORTED","TABLE_HMERGE_UNSUPPORTED","NOTE_REFERENCE_UNRESOLVED"} <= codes(graph)


def test_content_control_link_and_controls_stay_in_source_order(tmp_path):
    graph = build(tmp_path,'<x:sdt><x:sdtPr><x:tag x:val="bound"/></x:sdtPr><x:sdtContent><x:p><x:r><x:t>A</x:t></x:r><x:hyperlink r:id="l"><x:r><x:t>link</x:t></x:r></x:hyperlink><x:r><x:tab/><x:noBreakHyphen/><x:softHyphen/><x:br/><x:t xml:space="preserve">  B  </x:t></x:r></x:p></x:sdtContent></x:sdt>',rels=[("l",R+"hyperlink","javascript:neverExecute",True)])
    assert text(graph) == "Alink\t\u2011\u00AD\n  B  "
    assert objects(graph,"content-control")[0]["route"] == "body/controls/1"
    assert objects(graph,"link")[0]["attributes"]["target"] == "javascript:neverExecute"
    assert objects(graph,"link")[0]["attributes"]["external"] is True


def test_unexpected_visible_content_inside_properties_never_disappears(tmp_path):
    graph = build(tmp_path,'<x:p><x:pPr><x:unknown><x:t>p-property</x:t></x:unknown></x:pPr><x:r><x:rPr><x:unknown><x:t>r-property</x:t></x:unknown></x:rPr><x:t>ordinary</x:t></x:r></x:p><x:sectPr><x:unknown><x:t>section-property</x:t></x:unknown></x:sectPr>')
    assert text(graph) == "ordinary"
    opaque = objects(graph,"opaque")
    assert len(opaque) == 3
    assert all(o["attributes"]["disposition"] == "unresolved" for o in opaque)
    assert "PROPERTY_CONTENT_UNSUPPORTED" in codes(graph)
    assert graph["coverage"]["responsibilityCount"] == 4


def test_special_table_nodes_are_opaque_responsibility_units(tmp_path):
    graph = build(tmp_path,'<x:tbl><x:tr><x:sdt><x:sdtContent><x:tc><x:p><x:r><x:t>row wrapped cell</x:t></x:r></x:p></x:tc></x:sdtContent></x:sdt></x:tr><x:unknown><x:t>table extension</x:t></x:unknown></x:tbl>')
    assert len(objects(graph,"opaque")) == 2
    assert text(graph) == ""
    assert graph["coverage"]["responsibilityCount"] == 2
    assert {"TABLE_ROW_CONTENT_UNSUPPORTED","TABLE_STRUCTURE_UNSUPPORTED"} <= codes(graph)


def accepted_texts(graph,obj):
    return [r["text"] for r in graph["representations"] if r.get("sourceId",r.get("ownerId")) == obj["sourceId"] and r.get("admission") == "accepted" and r.get("role") == "reading" and "text" in r]


@pytest.mark.parametrize("fonts,formatting,expected,slot",[
    ('x:ascii="Symbol" x:hAnsi="Arial"','',"Α[U+F061]Β","hAnsi"),
    ('x:ascii="Arial" x:hAnsi="Symbol"','',"AαB","hAnsi"),
    ('x:ascii="Symbol"','',"Α[U+F061]Β","hAnsi"),
    ('x:ascii="Symbol" x:hAnsi="Arial" x:eastAsia="Symbol" x:hint="eastAsia"','',"ΑαΒ","eastAsia"),
    ('x:ascii="Symbol" x:hAnsi="Symbol" x:eastAsia="Arial" x:hint="eastAsia"','',"Α[U+F061]Β","eastAsia"),
    ('x:ascii="Symbol" x:hAnsi="Symbol" x:cs="Arial"','<x:cs/>',"A[U+F061]B","cs"),
    ('x:ascii="Arial" x:hAnsi="Arial" x:cs="Symbol"','<x:rtl/>',"ΑαΒ","cs"),
    ('x:ascii="Arial" x:hAnsi="Symbol" x:hAnsiTheme="minorHAnsi"','',"A[U+F061]B","hAnsi"),
])
def test_real_graph_pua_font_slot_admission(tmp_path,fonts,formatting,expected,slot):
    graph = build(tmp_path,f'<x:p><x:r><x:rPr><x:rFonts {fonts}/>{formatting}</x:rPr><x:t>A\uf061B</x:t></x:r></x:p>')
    obj = objects(graph,"text")[0]
    assert obj["attributes"]["text"] == "A\uf061B"
    assert accepted_texts(graph,obj) == [expected]
    rep = next(r for r in graph["representations"] if r["sourceId"] == obj["sourceId"] and r["admission"] == "accepted")
    unresolved = rep["provenance"].get("unresolvedCharacters") or []
    pua_entry = next((entry for entry in unresolved if entry.get("scalarIndex") == 1), None)
    if pua_entry is None:
        pua_entry = next(mapping for mapping in rep["provenance"]["mappings"] if mapping["scalarIndex"] == 1)
    assert pua_entry["fontResolution"]["slot"] == slot


def test_real_graph_eastasia_and_cs_normal_character_context(tmp_path):
    graph = build(tmp_path,'<x:p><x:r><x:rPr><x:rFonts x:ascii="Ascii" x:hAnsi="Latin" x:eastAsia="CJK" x:cs="Arabic"/></x:rPr><x:t>中</x:t></x:r><x:r><x:rPr><x:rFonts x:ascii="Ascii" x:cs="Arabic"/><x:cs/></x:rPr><x:t>ع</x:t></x:r></x:p>')
    assert [o["attributes"]["style"]["effectiveFont"]["name"] for o in objects(graph,"text")] == ["CJK","Arabic"]


def test_real_graph_supplementary_pua_and_missing_complex_slot_are_unknown(tmp_path):
    graph = build(tmp_path,'<x:p><x:r><x:rPr><x:rFonts x:ascii="Symbol" x:hAnsi="Symbol"/></x:rPr><x:t>\U000F0061</x:t></x:r><x:r><x:rPr><x:rFonts x:ascii="Symbol" x:hAnsi="Symbol"/><x:cs/></x:rPr><x:t>\uf061</x:t></x:r></x:p>')
    leaves = objects(graph,"text")
    assert all(o["attributes"]["disposition"] == "unresolved" for o in leaves)
    assert accepted_texts(graph,leaves[0]) == ["[U+F0061]"]
    assert accepted_texts(graph,leaves[1]) == ["[U+F061]"]


def test_outer_field_instruction_excludes_nested_cache_and_nontext_subtrees(tmp_path):
    body = '<x:p><x:r><x:fldChar x:fldCharType="begin"/><x:instrText>IF </x:instrText><x:fldChar x:fldCharType="begin"/><x:instrText>MERGEFIELD FLAG</x:instrText><x:fldChar x:fldCharType="separate"/><x:t>SECRET_ARGUMENT</x:t><x:sym x:font="Symbol" x:char="F061"/><m:oMath><m:r><m:t>z</m:t></m:r></m:oMath><x:fldChar x:fldCharType="end"/><x:instrText> = 1 YES NO</x:instrText><x:fldChar x:fldCharType="separate"/><x:t>YES</x:t><x:fldChar x:fldCharType="end"/></x:r></x:p>'
    graph = build(tmp_path,body)
    assert text(graph) == "YES"
    fields = objects(graph,"field")
    assert fields[1]["attributes"]["excludedFromDefault"]
    assert fields[1]["attributes"]["resultStatus"] == "saved"
    assert objects(graph,"symbol")[0]["attributes"]["disposition"] == "excluded"
    assert objects(graph,"equation")[0]["attributes"]["disposition"] == "excluded"
    assert objects(graph,"symbol")[0]["representationIds"] == []
    assert not any("SECRET_ARGUMENT" in r.get("text","") for r in graph["representations"] if r["admission"] == "accepted")


@pytest.mark.parametrize("result",[
    '<x:sym x:font="Symbol" x:char="F061"/>',
    '<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>',
    '<x:drawing><a:blip r:link="im"/></x:drawing>',
    '<x:fldChar x:fldCharType="begin"/><x:instrText>REF x</x:instrText><x:fldChar x:fldCharType="separate"/><x:sym x:font="Symbol" x:char="F061"/><x:fldChar x:fldCharType="end"/>',
])
def test_complex_field_nontext_cached_result_is_saved(tmp_path,result):
    graph = build(tmp_path,f'<x:p><x:r><x:fldChar x:fldCharType="begin"/><x:instrText>REF x</x:instrText><x:fldChar x:fldCharType="separate"/>{result}<x:fldChar x:fldCharType="end"/></x:r></x:p>',rels=[("im",R+"image","https://example.invalid/image.png",True)])
    assert all(o["attributes"]["resultStatus"] == "saved" for o in objects(graph,"field"))
    assert "FIELD_RESULT_MISSING" not in codes(graph)
    assert all(o["attributes"]["resultSourceIds"] for o in objects(graph,"field"))


def test_nested_field_instruction_does_not_count_as_outer_saved_result(tmp_path):
    graph = build(tmp_path,'<x:p><x:r><x:fldChar x:fldCharType="begin"/><x:instrText>REF x</x:instrText><x:fldChar x:fldCharType="separate"/><x:fldChar x:fldCharType="begin"/><x:instrText>DATE</x:instrText><x:fldChar x:fldCharType="end"/><x:fldChar x:fldCharType="end"/></x:r></x:p>')
    assert all(o["attributes"]["resultStatus"] == "missing" for o in objects(graph,"field"))
    assert "FIELD_RESULT_MISSING" in codes(graph)


def test_reserialized_source_preserves_prefix_values_and_each_scope(tmp_path):
    from lxml import etree
    body = '<x:p mc:Ignorable="y" xmlns:y="urn:outer" mc:MustUnderstand="a"><mc:AlternateContent><mc:Choice Requires="a"><x:r><x:t>A</x:t></x:r></mc:Choice><mc:Fallback><y:extension xmlns:y="urn:inner" mc:Ignorable="y"/></mc:Fallback></mc:AlternateContent></x:p>'
    graph = build(tmp_path,body)
    paragraph = objects(graph,"paragraph")[0]
    fragment = etree.fromstring(graph.xml(paragraph).encode())
    assert fragment.nsmap["y"] == "urn:outer"
    assert fragment.nsmap[fragment.get("{"+MC+"}MustUnderstand")] == A
    choice = fragment.find("{"+MC+"}AlternateContent/{"+MC+"}Choice")
    assert choice.nsmap[choice.get("Requires")] == A
    extension = fragment.find("{"+MC+"}AlternateContent/{"+MC+"}Fallback/{urn:inner}extension")
    assert extension.nsmap[extension.get("{"+MC+"}Ignorable")] == "urn:inner"
    alternative = graph["inventory"]["branches"][0]["alternatives"][0]
    source_choice = etree.fromstring(graph.xml(alternative).encode())
    assert source_choice.nsmap[source_choice.get("Requires")] == A
    assert objects(graph,"text")[0]["locator"]["nodePath"] == [0,0,0,0,0,0]


def test_direct_underline_emphasis_and_strike_keep_character_ranges(tmp_path):
    graph = build(tmp_path,'<x:p><x:r><x:rPr><x:u x:val="single"/><x:em x:val="dot"/><x:strike/><x:dstrike/></x:rPr><x:t>甲词</x:t></x:r><x:r><x:rPr><x:u x:val="none"/><x:em x:val="none"/><x:strike x:val="0"/><x:dstrike x:val="false"/></x:rPr><x:t>乙词</x:t></x:r><x:r><x:t>普通</x:t></x:r></x:p>')
    leaves = objects(graph,"text")
    a,b,c = [o["attributes"]["style"] for o in leaves]
    assert (a["underline"],a["emphasisMark"],a["strike"],a["dstrike"]) == ("single","dot",True,True)
    assert (b["underline"],b["emphasisMark"],b["strike"],b["dstrike"]) == (False,False,False,False)
    assert "underline" not in c and "emphasisMark" not in c
    assert [o["attributes"]["text"] for o in leaves] == ["甲词","乙词","普通"]
    assert [o["locator"]["nodePath"] for o in leaves] == [[0,0,0,1],[0,0,1,1],[0,0,2,0]]


def test_inherited_underline_emphasis_none_is_not_replaced_by_base(tmp_path):
    styles = f'<x:styles xmlns:x="{W}"><x:docDefaults><x:rPrDefault><x:rPr><x:u x:val="single"/><x:em x:val="dot"/></x:rPr></x:rPrDefault></x:docDefaults><x:style x:styleId="base" x:type="paragraph"><x:rPr><x:u x:val="double"/><x:em x:val="circle"/><x:strike/><x:dstrike/></x:rPr></x:style><x:style x:styleId="off" x:type="paragraph"><x:basedOn x:val="base"/><x:rPr><x:u x:val="none"/><x:em x:val="none"/><x:dstrike x:val="0"/></x:rPr></x:style><x:style x:styleId="char" x:type="character"><x:rPr><x:u x:val="wave"/><x:em x:val="underDot"/></x:rPr></x:style></x:styles>'
    graph = build(tmp_path,'<x:p><x:pPr><x:pStyle x:val="off"/></x:pPr><x:r><x:t>继承关闭</x:t></x:r><x:r><x:rPr><x:rStyle x:val="char"/></x:rPr><x:t>字符覆盖</x:t></x:r><x:r><x:rPr><x:rStyle x:val="char"/><x:u x:val="none"/><x:em x:val="none"/><x:strike x:val="0"/></x:rPr><x:t>直接关闭</x:t></x:r></x:p>',extra={"word/styles.xml":styles},rels=[("s",R+"styles","styles.xml",False)])
    a,b,c = [o["attributes"]["style"] for o in objects(graph,"text")]
    assert a["underline"] is False and a["emphasisMark"] is False
    assert a["strike"] is True and a["dstrike"] is False
    assert b["underline"] == "wave" and b["emphasisMark"] == "underDot"
    assert c["underline"] is False and c["emphasisMark"] is False and c["strike"] is False


def test_continuous_runs_retain_the_same_marked_word_range(tmp_path):
    styles = f'<x:styles xmlns:x="{W}"><x:style x:styleId="marked" x:type="paragraph"><x:rPr><x:u x:val="words"/><x:em x:val="dot"/></x:rPr></x:style></x:styles>'
    graph = build(tmp_path,'<x:p><x:pPr><x:pStyle x:val="marked"/></x:pPr><x:r><x:t>加</x:t></x:r><x:r><x:t>点词</x:t></x:r><x:r><x:rPr><x:u x:val="none"/><x:em x:val="none"/></x:rPr><x:t>之后</x:t></x:r><x:r/></x:p>',extra={"word/styles.xml":styles},rels=[("s",R+"styles","styles.xml",False)])
    leaves = objects(graph,"text")
    assert len(leaves) == 3
    assert [o["attributes"]["style"]["underline"] for o in leaves] == ["words","words",False]
    assert [o["attributes"]["style"]["emphasisMark"] for o in leaves] == ["dot","dot",False]
    assert text(graph) == "加点词之后"


def test_underline_without_val_keeps_single_and_emphasis_enum_keeps_type(tmp_path):
    graph = build(tmp_path,'<x:p><x:r><x:rPr><x:u/><x:em x:val="comma"/></x:rPr><x:t>marked</x:t></x:r></x:p>')
    style = objects(graph,"text")[0]["attributes"]["style"]
    assert style["underline"] == "single"
    assert style["emphasisMark"] == "comma"


def test_tabs_and_split_superscript_runs_preserve_source_content(tmp_path):
    graph = build(tmp_path,'<x:p><x:r><x:t>10</x:t><x:tab/></x:r><x:r><x:rPr><x:vertAlign x:val="superscript"/></x:rPr><x:t>-</x:t></x:r><x:r><x:rPr><x:vertAlign x:val="superscript"/></x:rPr><x:t>5</x:t></x:r></x:p>')
    leaves = objects(graph, "text")
    assert [o["attributes"]["text"] for o in leaves] == ["10", "\t", "-", "5"]
    assert [o["attributes"]["style"]["vertAlign"] for o in leaves[-2:]] == ["superscript", "superscript"]
    assert ''.join(r["text"] for r in graph["representations"] if r.get("role") == "reading") == "10\t-5"
    assert "CONTROL_CHARACTERS_ESCAPED" not in codes(graph)


def test_ole_drawing_keeps_static_preview_and_textbox_content(tmp_path):
    from PIL import Image
    buffer = BytesIO()
    Image.new("RGB", (12, 10), "white").save(buffer, format="PNG")
    body = '<x:p><x:r><x:object><v:shape><v:imagedata r:id="preview"/><v:textbox><x:txbxContent><x:p><x:r><x:t>反应条件</x:t></x:r></x:p></x:txbxContent></v:textbox></v:shape><o:OLEObject r:id="ole" ProgID="Equation.3"/></x:object></x:r></x:p>'
    graph = build(tmp_path, body, extra={"word/media/preview.png": buffer.getvalue(), "word/embeddings/formula.bin": b"uninterpreted"}, rels=[("preview", R + "image", "media/preview.png", False), ("ole", R + "oleObject", "embeddings/formula.bin", False)])
    obj = objects(graph, "object")[0]
    assert obj["attributes"]["preview"]["width"] == 12
    assert text(graph) == "反应条件"
    assert len(objects(graph, "textbox")) == 1
    assert "EMBEDDED_MATH_DECODE_FAILED" in codes(graph)
    assert obj['attributes']['embeddedMath'][0]['errorType']
    from hashlib import sha256
    source=obj['attributes']['embeddedSources'][0]
    assert source['part']=='word/embeddings/formula.bin'
    assert source['encoding'] == 'package-part' and source['bytes'] == len(b'uninterpreted')
    assert source['sha256']==sha256(b'uninterpreted').hexdigest()
    assert source['origin']=='original' and source['packageSha256']==graph['source']['sha256']


def test_large_uninterpreted_payload_names_its_exact_package_bytes(tmp_path):
    from random import Random
    from hashlib import sha256
    payload=Random(17).randbytes(1024*1024+1)
    graph=build(tmp_path,'<x:p><x:r><x:object><o:OLEObject r:id="ole" ProgID="Unknown.Drawing"/></x:object></x:r></x:p>',
                extra={'word/embeddings/large.bin':payload},rels=[('ole',R+'oleObject','embeddings/large.bin',False)])
    source=objects(graph,'object')[0]['attributes']['embeddedSources'][0]
    assert source['encoding']=='package-part' and 'data' not in source
    with zipfile.ZipFile(tmp_path/'source.docx') as archive:
        assert archive.read(source['part']) == payload
    assert source['sha256']==sha256(payload).hexdigest()


def test_non_equation_ole_keeps_its_source_part_without_math_diagnostics(tmp_path):
    graph=build(tmp_path,'<x:p><x:r><x:object><o:OLEObject r:id="ole" ProgID="Excel.Sheet.12"/></x:object></x:r></x:p>',
                extra={'word/embeddings/workbook.bin': b'opaque spreadsheet'},
                rels=[('ole',R+'oleObject','embeddings/workbook.bin',False)])
    attrs=objects(graph,'object')[0]['attributes']
    assert attrs['embeddedMath']==[]
    assert attrs['embeddedObjects'][0]['code']=='EMBEDDED_OBJECT_UNINTERPRETED'
    with zipfile.ZipFile(tmp_path/'source.docx') as archive:
        assert archive.read(attrs['embeddedSources'][0]['part']) == b'opaque spreadsheet'
    assert 'MTEF' not in json.dumps(graph['issues'])
    assert 'EMBEDDED_OBJECT_UNINTERPRETED' in codes(graph)


@pytest.mark.parametrize('prog_id',['','Vendor.Unknown','PBrush'])
def test_missing_or_unknown_progid_uses_cfb_type_evidence_for_nonmath(tmp_path,prog_id):
    import struct
    import uuid
    from test_word_mtef import native_ole
    payload=bytearray(native_ole(b''))
    name=('\x01CompObj\0').encode('utf-16-le')
    payload[1152:1216]=name.ljust(64,b'\0')
    struct.pack_into('<H',payload,1216,len(name))
    payload[1104:1120]=uuid.UUID('0003000A-0000-0000-C000-000000000046').bytes_le
    def ansi(value):
        data=value.encode('ascii')+b'\0'
        return struct.pack('<I',len(data))+data
    compobj=b'\x01\x00\xfe\xff'+bytes(24)+ansi('Paintbrush Picture')+ansi('PBrush')+ansi('PBrush')
    payload[1536:5632]=compobj.ljust(4096,b'\0')
    graph=build(tmp_path,f'<x:p><x:r><x:object><o:OLEObject r:id="ole" ProgID="{prog_id}"/></x:object></x:r></x:p>',
                extra={'word/embeddings/object.bin':bytes(payload)},rels=[('ole',R+'oleObject','embeddings/object.bin',False)])
    attrs=objects(graph,'object')[0]['attributes']
    assert attrs['embeddedMath']==[]
    result=attrs['embeddedObjects'][0]
    assert result['code']=='EMBEDDED_OBJECT_UNINTERPRETED'
    assert result['typeEvidence']['compObjProgId']=='PBrush'
    assert result['typeEvidence']['rootClsid']=='0003000A-0000-0000-C000-000000000046'
    assert result['typeEvidence']['hasEquationNative'] is False
    assert 'MTEF' not in json.dumps(graph['issues'])


@pytest.mark.parametrize('prog_id',['','Vendor.Unknown'])
def test_unknown_progid_with_real_equation_native_stream_remains_decodable(tmp_path,prog_id):
    from test_word_mtef import native_ole,line,char
    payload=native_ole(line(char('x')))
    graph=build(tmp_path,f'<x:p><x:r><x:object><o:OLEObject r:id="ole" ProgID="{prog_id}"/></x:object></x:r></x:p>',
                extra={'word/embeddings/object.bin':payload},rels=[('ole',R+'oleObject','embeddings/object.bin',False)])
    attrs=objects(graph,'object')[0]['attributes']
    assert attrs['embeddedMath'][0]['text']=='x'
    assert attrs['embeddedMath'][0]['typeEvidence']['hasEquationNative'] is True
    assert 'embeddedObjects' not in attrs


def test_xml_budget_error_identifies_actual_member_size_and_limit(tmp_path):
    source=package(tmp_path,'<x:p><x:r><x:t>' + '字' * 800 + '</x:t></x:r></x:p>')
    with zipfile.ZipFile(source) as archive:
        actual=archive.getinfo('word/document.xml').file_size
    with pytest.raises(DocumentError) as caught:
        read_package(source,tmp_path/'out',{'maxXmlBytes': actual-1})
    assert caught.value.code=='DOCUMENT_TOO_LARGE'
    assert str(caught.value)==f'Word XML byte budget exceeded (actual={actual} bytes; limit={actual-1} bytes).'


def test_macro_word_main_part_and_vba_binary_retain_source_evidence(tmp_path):
    source = package(tmp_path, '<w:p><w:r><w:t>Saved macro document text</w:t></w:r></w:p>',
                     extra={'word/vbaProject.bin': b'original VBA source'},
                     rels=[('vba1', 'http://schemas.microsoft.com/office/2006/relationships/vbaProject', 'vbaProject.bin', False)],
                     content_types={'word/document.xml': 'application/vnd.ms-word.document.macroEnabled.main+xml',
                                    'word/vbaProject.bin': 'application/vnd.ms-office.vbaProject'})
    before = source.read_bytes()
    graph = read_package(source, tmp_path / 'out', {})
    assert text(graph) == 'Saved macro document text'
    part = next(part for part in graph['inventory']['parts'] if part['name'] == 'word/vbaProject.bin')
    assert part['contentType'] == 'application/vnd.ms-office.vbaProject'
    assert part['bytes'] == len(b'original VBA source')
    assert source.read_bytes() == before
