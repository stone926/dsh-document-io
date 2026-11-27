import hashlib
import json
from pathlib import Path
import zipfile
from xml.etree import ElementTree as ET

import pytest
from openpyxl import Workbook
from openpyxl.utils.datetime import MAC_EPOCH
from dsh_document_worker.errors import DocumentError
from native_workbook import build, run
from dsh_document_worker.validation import inspect_source


def rewrite(source, *, compression=zipfile.ZIP_DEFLATED, **parts):
    temporary = source.with_suffix(".tmp")
    with zipfile.ZipFile(source) as old, zipfile.ZipFile(temporary, "w", compression) as new:
        for entry in old.infolist():
            new.writestr(entry.filename, parts.pop(entry.filename, old.read(entry.filename)))
        for name, value in parts.items():
            new.writestr(name, value)
    temporary.replace(source)


def add_shared_strings(source, part, *, compression=zipfile.ZIP_DEFLATED):
    relationships = "xl/_rels/workbook.xml.rels"
    content_types = "[Content_Types].xml"
    with zipfile.ZipFile(source) as archive:
        rels = ET.fromstring(archive.read(relationships))
        types = ET.fromstring(archive.read(content_types))
    ET.SubElement(rels, "{http://schemas.openxmlformats.org/package/2006/relationships}Relationship", {
        "Id": "rIdSharedStrings",
        "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings",
        "Target": "sharedStrings.xml",
    })
    ET.SubElement(types, "{http://schemas.openxmlformats.org/package/2006/content-types}Override", {
        "PartName": "/xl/sharedStrings.xml",
        "ContentType": "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml",
    })
    rewrite(source, compression=compression, **{
        relationships: ET.tostring(rels), content_types: ET.tostring(types), "xl/sharedStrings.xml": part,
    })


@pytest.fixture
def workbook(tmp_path):
    source = tmp_path / "合成 fixture.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.title = " 预算 '表' "
    sheet["A1"], sheet["B1"], sheet["C1"] = "00123", False, 0
    sheet["D1"], sheet["E1"] = "=C1+2", "=SUM(C1:C1)"
    sheet["F1"], sheet["G1"] = "=1/0", "=" + '""'
    sheet["H1"], sheet["I1"] = "#DIV/0!", "x\n</content> [Sheet spoof] |" + "😀" * 1300
    sheet["A3"] = "Merged title"
    sheet.merge_cells("A3:D3")
    sheet.row_dimensions[1].hidden = True
    sheet.column_dimensions["B"].hidden = True
    sheet.auto_filter.ref = "A1:I2"
    sheet["A8"] = 60
    sheet["A8"].number_format = "yyyy-mm-dd"
    sheet["B8"] = 0.5
    sheet["B8"].number_format = "h:mm:ss"
    sheet["C8"] = 2.5
    sheet["C8"].number_format = "[h]:mm:ss"
    sheet["D8"] = 1234567890123456
    sheet["E8"] = "=A1"
    sheet["F8"] = "=C1"
    sheet["G8"] = "=C1"
    hidden = book.create_sheet("Hidden")
    hidden.sheet_state = "veryHidden"
    hidden["A1"] = "Stored hidden content"
    book.create_sheet("Empty")
    sparse = book.create_sheet("Sparse")
    sparse["XFD1048576"] = "Last cell"
    book.save(source)
    with zipfile.ZipFile(source) as archive:
        xml = archive.read("xl/worksheets/sheet1.xml")
    xml = xml.replace(b'<f>C1+2</f><v></v>', b'<f>C1+2</f><v>2</v>')
    xml = xml.replace(b'<f>SUM(C1:C1)</f><v></v>', b'<f>SUM(C1:C1)</f>')
    xml = xml.replace(b'<c r="F1"><f>1/0</f><v></v></c>', b'<c r="F1" t="e"><f>1/0</f><v>#DIV/0!</v></c>')
    xml = xml.replace(b'<c r="G1"><f>""</f><v></v></c>', b'<c r="G1" t="str"><f>""</f><v></v></c>')
    xml = xml.replace(b'<f>A1</f><v></v>', b'<f t="shared" si="0" ref="E8:F8">A1</f><v>0</v>')
    xml = xml.replace(b'<c r="F8"><f>C1</f><v></v></c>', b'<c r="F8"><f t="shared" si="0"/><v>0</v></c>')
    xml = xml.replace(b'<c r="G8"><f>C1</f><v></v></c>', b'<c r="G8"><f t="array" ref="G8:G10">C1</f><v>0</v></c>')
    rewrite(source, **{"xl/worksheets/sheet1.xml": xml})
    return source


def cellmap(book, index=0):
    return {c["address"]: c for c in book["sheets"][index]["cells"]}


def test_sparse_real_workbook_semantics(workbook, config):
    before = hashlib.sha256(workbook.read_bytes()).hexdigest()
    book = build(workbook, config)
    cells = cellmap(book)
    assert cells["A1"]["value"] == "00123"
    assert cells["B1"]["value"] is False and cells["C1"]["rawNumericText"] == "0"
    assert cells["D1"]["formula"] == "=C1+2"
    assert cells["D1"]["cached"] == dict(status="present", origin="source-file", freshness="unverified", kind="number", value="2", rawNumericText="2", numericEncoding="decimal-lexeme")
    assert cells["E1"]["cached"]["status"] == "missing"
    assert cells["F1"]["cached"]["status"] == "error"
    assert cells["G1"]["cached"]["status"] == "empty-result"
    assert cells["H1"]["kind"] == "error"
    assert cells["B1"]["hiddenRow"] and cells["B1"]["hiddenColumn"]
    assert "fictitious" in cells["A8"]["dateWarning"]
    assert cells["B8"]["normalizedValue"] == "12:00:00"
    assert "2 days" in cells["C8"]["normalizedValue"]
    assert cells["D8"]["value"] == "1234567890123456"
    assert cells["E8"]["formulaKind"] == "shared"
    assert cells["F8"]["formula"] == "=B1"
    assert cells["F8"]["formulaMetadata"]["si"] == "0"
    assert cells["F8"]["formulaCoverage"] == "expanded-from-shared-anchor"
    assert cells["G8"]["formulaKind"] == "array"
    assert book["sheets"][1]["state"] == "veryHidden" and not book["sheets"][1]["expanded"]
    assert book["sheets"][2]["cells"] == []
    assert book["sheets"][3]["contentRange"] == "XFD1048576"
    assert len(book["sheets"][3]["cells"]) == 1
    assert "😀" * 1300 in cells["I1"]["value"]
    assert "</content>" in cells["I1"]["value"]
    assert hashlib.sha256(workbook.read_bytes()).hexdigest() == before
    assert build(workbook, config) == book


def test_selection_hidden_and_partial_merge(workbook, config):
    hidden = build(workbook, config, {"sheet": "Hidden"}, "normalized-file")
    assert cellmap(hidden, 1)["A1"]["value"] == "Stored hidden content"
    selected = build(workbook, config, {"sheet": " 预算 '表' ", "range": "$b$3:$c$3"})
    assert selected["selection"]["range"] == "B3:C3"
    assert selected["sheets"][0]["cells"] == [] or all(c["kind"] == "blank" for c in selected["sheets"][0]["cells"])
    assert selected["sheets"][0]["merges"] == [dict(range="A3:D3", anchor="A3", anchorOutsideSelection=True)]
    with pytest.raises(DocumentError) as error:
        build(workbook, config, {"sheet": "预算 '表'"})
    assert error.value.reason == "sheet-not-found"


def test_shared_formula_anchor_outside_selection_expands_relative_and_absolute_refs(workbook, config):
    with zipfile.ZipFile(workbook) as archive:
        xml = archive.read("xl/worksheets/sheet1.xml")
    xml = xml.replace(b'<f t="shared" si="0" ref="E8:F8">A1</f>',
                      b'<f t="shared" si="0" ref="E8:F8">$A1+A$1+$A$1</f>')
    rewrite(workbook, **{"xl/worksheets/sheet1.xml": xml})

    parsed = build(workbook, config, {"sheet": " 预算 '表' ", "range": "F8"})
    cells = cellmap(parsed)
    assert set(cells) == {"F8"}
    follower = cells["F8"]
    assert follower["formula"] == "=$A1+B$1+$A$1"
    assert follower["formulaAnchor"] == "E8"
    assert follower["formulaRange"] == "E8:F8"
    assert follower["formulaMetadata"] == {"t": "shared", "si": "0"}
    assert follower["cached"]["status"] == "present"
    assert follower["cached"]["value"] == "0"


def test_shared_formula_missing_anchor_is_reported_without_inventing_expression(workbook, config):
    with zipfile.ZipFile(workbook) as archive:
        xml = archive.read("xl/worksheets/sheet1.xml")
    xml = xml.replace(b'<f t="shared" si="0" ref="E8:F8">A1</f>', b'<f>A1</f>')
    rewrite(workbook, **{"xl/worksheets/sheet1.xml": xml})

    follower = cellmap(build(workbook, config, {"sheet": " 预算 '表' ", "range": "F8"}))["F8"]
    assert "formula" not in follower
    assert follower["formulaMetadata"] == {"t": "shared", "si": "0"}
    assert follower["formulaCoverage"] == "shared-anchor-unavailable; expansion-not-performed"
    assert follower["cached"]["status"] == "present"


def test_shared_formula_expansion_respects_view_byte_budget(workbook, config):
    with zipfile.ZipFile(workbook) as archive:
        xml = archive.read("xl/worksheets/sheet1.xml")
    xml = xml.replace(b'<f t="shared" si="0" ref="E8:F8">A1</f>',
                      b'<f t="shared" si="0" ref="E8:F8">$A1+A$1+$A$1</f>')
    rewrite(workbook, **{"xl/worksheets/sheet1.xml": xml})

    with pytest.raises(DocumentError) as error:
        build(workbook, dict(config, maxViewBytes=8),
              {"sheet": " 预算 '表' ", "range": "F8"})
    assert error.value.code == "DOCUMENT_TOO_LARGE"
    assert error.value.reason == "workbook-budget-exceeded"
    assert "Expanded shared formulas" in str(error.value)


def test_shared_formula_expansion_budget_is_workbook_wide(tmp_path):
    source = tmp_path / "shared-formulas-two-sheets.xlsx"
    book = Workbook()
    book.active.title = "One"
    book.active["A1"] = "=C1+C2+C3"
    book.active["B1"] = "=D1+D2+D3"
    second = book.create_sheet("Two")
    second["A1"] = "=C1+C2+C3"
    second["B1"] = "=D1+D2+D3"
    book.save(source)
    with zipfile.ZipFile(source) as archive:
        first = archive.read("xl/worksheets/sheet1.xml")
        second_xml = archive.read("xl/worksheets/sheet2.xml")
    for name, xml in (("sheet1.xml", first), ("sheet2.xml", second_xml)):
        xml = xml.replace(b"<f>C1+C2+C3</f>",
                          b'<f t="shared" si="0" ref="A1:B1">C1+C2+C3</f>')
        xml = xml.replace(b"<f>D1+D2+D3</f>", b'<f t="shared" si="0"/>')
        assert b'<f t="shared" si="0" ref="A1:B1">C1+C2+C3</f>' in xml
        if name == "sheet1.xml":
            first = xml
        else:
            second_xml = xml
    rewrite(source, **{"xl/worksheets/sheet1.xml": first,
                       "xl/worksheets/sheet2.xml": second_xml})

    with pytest.raises(DocumentError) as error:
        build(source, {"maxViewBytes": 15})
    assert error.value.code == "DOCUMENT_TOO_LARGE"
    assert error.value.reason == "workbook-budget-exceeded"
    assert "Expanded shared formulas" in str(error.value)


@pytest.mark.parametrize("value,reason", [({"range": "A1"}, "sheet-required"), ({"sheet": " "}, "sheet-invalid"), ({"sheet": "S", "range": "B2:A1"}, "range-invalid"), ({"sheet": "S", "range": "A:A"}, "range-invalid"), ({"sheet": "S", "range": "S!A1"}, "range-invalid"), ({"sheet": "S", "range": "A0"}, "range-invalid"), ({"sheet": "S", "range": "XFE1"}, "range-invalid"), ({"sheet": "S", "range": "A1048577"}, "range-invalid"), ({"sheet": "S", "range": "A1,X2"}, "range-invalid"), ({"sheet": "S", "range": "A1:XFD1048576"}, "range-too-large")])
def test_selection_validation(value, reason):
    with pytest.raises(DocumentError) as error:
        run("select", selection=value)
    assert error.value.reason == reason


def test_budgets_fail_closed_and_can_recover(workbook):
    with pytest.raises(DocumentError) as error:
        build(workbook, dict(maxSelectedCells=1))
    assert error.value.reason == "workbook-budget-exceeded"
    selected = {"sheet": "Sparse", "range": "XFD1048576"}
    recovered = build(workbook, dict(maxSelectedCells=1), selected)
    assert recovered["selection"] == selected
    assert cellmap(recovered, 3)["XFD1048576"]["value"] == "Last cell"
    with pytest.raises(DocumentError):
        run("project", book=recovered, config=dict(maxViewBytes=32))


def test_bad_dimension_and_raw_external_formula_are_readable(workbook, config):
    with zipfile.ZipFile(workbook) as archive:
        xml = archive.read("xl/worksheets/sheet4.xml").replace(b'XFD1048576:XFD1048576', b'A1:A1')
        first = archive.read("xl/worksheets/sheet1.xml").replace(b'<f>C1+2</f>', b'<f>WEBSERVICE("https://example.invalid/")</f>')
    rewrite(workbook, **{"xl/worksheets/sheet4.xml": xml, "xl/worksheets/sheet1.xml": first})
    info = inspect_source(workbook, "xlsx", config)
    assert info["format"] == "xlsx"
    assert "externalFormula" not in info and "officeSafe" not in info
    parsed = build(workbook, config)
    assert cellmap(parsed)["D1"]["formula"].startswith("=WEBSERVICE")
    assert cellmap(parsed, 3)["XFD1048576"]["value"] == "Last cell"


def test_metadata_defers_content_xml_entities_to_actual_reader(workbook, config):
    with zipfile.ZipFile(workbook) as archive:
        data = archive.read("xl/workbook.xml")
    rewrite(workbook, **{"xl/workbook.xml": b'<!DOCTYPE x [<!ENTITY x "unsafe">]>' + data})
    with pytest.raises(DocumentError) as error:
        build(workbook, config)
    assert error.value.code == "DOCUMENT_CORRUPT"


def test_date_1904_and_inline_empty_string(tmp_path):
    source = tmp_path / "dates.xlsx"
    book = Workbook()
    book.epoch = MAC_EPOCH
    book.active["A1"] = 1
    book.active["A1"].number_format = "yyyy-mm-dd"
    book.active["B1"] = ""
    book.save(source)
    parsed = build(source, {})
    assert parsed["dateSystem"] == "1904"
    assert cellmap(parsed)["A1"]["normalizedValue"] == "1904-01-02T00:00:00"
    assert cellmap(parsed)["B1"]["kind"] == "string" and cellmap(parsed)["B1"]["value"] == ""


@pytest.mark.parametrize("kind", ["s", "b", "e", "d"])
def test_style_only_typed_cells_are_blank_not_corrupt(workbook, config, kind):
    import re
    with zipfile.ZipFile(workbook) as archive:
        xml = archive.read("xl/worksheets/sheet1.xml")
    xml = re.sub(b'<c r="A1"[^>]*>.*?</c>', lambda _: (
        b'<c r="A1" s="0" t="' + kind.encode() + b'"/>'), xml, count=1)
    rewrite(workbook, **{"xl/worksheets/sheet1.xml": xml})
    cell = cellmap(build(workbook, config))["A1"]
    assert cell["kind"] == "blank"
    assert "value" not in cell and "cached" not in cell


def test_numeric_lexeme_survives_insignificant_xml_whitespace(workbook, config):
    import re
    with zipfile.ZipFile(workbook) as archive:
        xml = archive.read("xl/worksheets/sheet1.xml")
    xml = re.sub(b'<c r="A1"[^>]*>.*?</c>', lambda _: (
        b'<c r="A1" s="0"><v> 00123 </v></c>'), xml, count=1)
    rewrite(workbook, **{"xl/worksheets/sheet1.xml": xml})
    cell = cellmap(build(workbook, config))["A1"]
    assert cell["kind"] == "number"
    assert cell["value"] == "00123" and cell["rawNumericText"] == "00123"


def test_saved_hyperlinks_keep_targets_and_internal_locations(tmp_path):
    from openpyxl.worksheet.hyperlink import Hyperlink
    source = tmp_path / "links.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.title = "Data"
    sheet["A1"] = "external"
    sheet["A1"].hyperlink = "https://example.invalid/path?q=1"
    sheet["B1"] = "internal"
    sheet["B1"].hyperlink = Hyperlink(ref="B1", location="'Second sheet'!A1", display="jump")
    book.create_sheet("Second sheet")["A1"] = "target"
    book.save(source)
    parsed = build(source, {})
    cells = cellmap(parsed)
    assert cells["A1"]["hyperlink"] == {"target": "https://example.invalid/path?q=1", "external": True}
    assert cells["B1"]["hyperlink"]["location"] == "'Second sheet'!A1"
    assert cells["B1"]["hyperlink"]["display"] == "jump"
    assert parsed["coverage"]["hyperlinks"] == "saved-targets-and-locations; not-followed"


def test_workbook_main_and_related_parts_are_resolved_from_relationships(workbook, tmp_path):
    target = tmp_path / "custom-main.xlsx"
    with zipfile.ZipFile(workbook) as old, zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as new:
        for entry in old.infolist():
            name, data = entry.filename, old.read(entry.filename)
            if name == "xl/workbook.xml":
                name = "xl/book.xml"
            elif name == "xl/_rels/workbook.xml.rels":
                name = "xl/_rels/book.xml.rels"
                data = data.replace(b'Target="sharedStrings.xml"', b'Target="strings.xml"')
                data = data.replace(b'Target="styles.xml"', b'Target="formats.xml"')
            elif name == "xl/sharedStrings.xml":
                name = "xl/strings.xml"
            elif name == "xl/styles.xml":
                name = "xl/formats.xml"
            elif name == "[Content_Types].xml":
                data = data.replace(b'/xl/workbook.xml', b'/xl/book.xml')
            elif name == "_rels/.rels":
                data = data.replace(b'Target="xl/workbook.xml"', b'Target="xl/book.xml"')
            new.writestr(name, data)
    parsed = build(target, {})
    cells = cellmap(parsed)
    assert cells["A1"]["value"] == "00123"
    assert cells["B1"]["value"] is False
    assert parsed["dateSystem"] == "1900"


def test_protocol_negotiation(backend, tmp_path):
    from dsh_document_worker.__main__ import dispatch
    with pytest.raises(DocumentError) as error:
        dispatch(backend, dict(protocolVersion=1, op="health"), tmp_path)
    assert error.value.code == "DOCUMENT_PROTOCOL_ERROR"


@pytest.mark.parametrize("kind", ["b", "s", "d", "e", "n", "str"])
@pytest.mark.parametrize("cache", [b"", b"<v/>"])
def test_formula_declared_type_without_cache_is_not_a_blank_or_corrupt(workbook, config, kind, cache):
    with zipfile.ZipFile(workbook) as archive:
        xml = archive.read("xl/worksheets/sheet1.xml")
    xml = xml.replace(b'<c r="D1"><f>C1+2</f><v>2</v></c>',
                      b'<c r="D1" t="' + kind.encode() + b'"><f>C1+2</f>' + cache + b'</c>')
    rewrite(workbook, **{"xl/worksheets/sheet1.xml": xml})
    cell = cellmap(build(workbook, config))["D1"]
    assert cell["kind"] == "formula" and cell["formula"] == "=C1+2"
    expected = "missing" if not cache else "empty-result" if kind == "str" else "unknown"
    assert cell["cached"]["status"] == expected
    if expected != "empty-result":
        assert "value" not in cell["cached"]


def test_date_formatted_formula_missing_cache_and_iso_time(tmp_path):
    import datetime
    source = tmp_path / "formula-date.xlsx"
    book = Workbook()
    book.iso_dates = True
    book.active["A1"] = "=1+1"
    book.active["A1"].number_format = "yyyy-mm-dd"
    book.active["B1"] = datetime.time(12, 34, 56)
    book.save(source)
    cells = cellmap(build(source, {}))
    assert cells["A1"]["kind"] == "formula" and cells["A1"]["cached"]["status"] == "unknown"
    assert "rawNumericText" not in cells["A1"]
    assert cells["B1"]["kind"] == "date" and cells["B1"]["value"] == "12:34:56"


def test_numeric_formula_caches_keep_excel_date_and_time_semantics(tmp_path):
    from openpyxl import load_workbook
    source = tmp_path / "schedule.xlsx"
    book = Workbook()
    sheet = book.active
    for address_, formula, fmt in [
        ("A1", "=DATE(2024,1,1)", "yyyy-mm-dd"),
        ("B1", "=TIME(12,0,0)", "hh:mm:ss"),
    ]:
        sheet[address_] = formula
        sheet[address_].number_format = fmt
    book.save(source)
    with zipfile.ZipFile(source) as archive:
        xml = archive.read("xl/worksheets/sheet1.xml")
    for formula, saved in [(b"DATE(2024,1,1)", b"45292"), (b"TIME(12,0,0)", b"0.5")]:
        empty = b"<f>" + formula + b"</f><v></v>"
        assert xml.count(empty) == 1
        xml = xml.replace(empty, b"<f>" + formula + b"</f><v>" + saved + b"</v>")
    rewrite(source, **{"xl/worksheets/sheet1.xml": xml})

    records = cellmap(build(source, {}))
    reference = load_workbook(source, data_only=True, read_only=True)
    try:
        for address_, lexeme in [("A1", "45292"), ("B1", "0.5")]:
            cache = records[address_]["cached"]
            assert cache["kind"] == "date" and cache["status"] == "present"
            assert cache["rawNumericText"] == lexeme
            assert cache["normalizedValue"] == reference.active[address_].value.isoformat()
    finally:
        reference.close()


def test_metadata_dom_is_bounded_during_streaming_not_after_build(workbook, config):
    with zipfile.ZipFile(workbook) as archive:
        styles = archive.read("xl/styles.xml")
    from defusedxml import ElementTree as ET
    tree = ET.fromstring(styles)
    namespace = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    formats = tree.find(namespace + "numFmts")
    for ident in range(200, 400):
        import xml.etree.ElementTree as normal_et
        formats.append(normal_et.Element(namespace + "numFmt", dict(numFmtId=str(ident), formatCode="0.00")))
    import xml.etree.ElementTree as normal_et
    rewrite(workbook, **{"xl/styles.xml": normal_et.tostring(tree)})
    with pytest.raises(DocumentError) as error:
        build(workbook, dict(config, maxWorkbookObjects=100))
    assert error.value.reason == "workbook-budget-exceeded"
    assert "metadata XML nodes" in str(error.value)


def test_defined_names_and_date_metadata_visible_in_virtual_text(tmp_path):
    from openpyxl.workbook.defined_name import DefinedName
    source = tmp_path / "named.xlsx"
    book = Workbook()
    book.epoch = MAC_EPOCH
    book.defined_names.add(DefinedName("SavedName", attr_text="'Sheet'!$A$1:$B$2"))
    book.save(source)
    ir = build(source, {})
    assert ir["dateSystem"] == "1904"
    assert any(name["name"] == "SavedName" and "$A$1:$B$2" in name["expression"] for name in ir["definedNames"])


def test_shared_string_count_and_xml_depth_are_actual_stream_budgets(workbook):
    shared = b'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>one</t></si><si><t>two</t></si></sst>'
    add_shared_strings(workbook, shared)
    with pytest.raises(DocumentError) as error:
        build(workbook, dict(maxSharedStrings=1))
    assert error.value.reason == "workbook-budget-exceeded" and "Shared strings" in str(error.value)
    with pytest.raises(DocumentError) as error:
        build(workbook, dict(maxXmlDepth=2))
    assert error.value.code == "DOCUMENT_TOO_LARGE"


def test_worksheet_extension_descendants_use_start_node_budget(workbook, config):
    assert build(workbook, dict(config, maxWorkbookObjects=1000))["sheets"]
    with zipfile.ZipFile(workbook) as archive:
        xml = archive.read("xl/worksheets/sheet1.xml")
    extension = b'<extLst><ext uri="synthetic"><x:items xmlns:x="urn:synthetic">' + b'<x:item/>' * 5000 + b'</x:items></ext></extLst>'
    rewrite(workbook, **{"xl/worksheets/sheet1.xml": xml.replace(b'</worksheet>', extension + b'</worksheet>')})
    with pytest.raises(DocumentError) as error:
        build(workbook, dict(config, maxWorkbookObjects=1000))
    assert error.value.reason == "workbook-budget-exceeded"
    assert "metadata XML nodes" in str(error.value)


@pytest.mark.parametrize("shared", [False, True])
def test_rich_string_node_overhead_has_per_record_budget(workbook, config, shared):
    runs = b'<r><t>x</t></r>' * 5000
    if shared:
        part = b'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si>' + runs + b'</si></sst>'
        add_shared_strings(workbook, part, compression=zipfile.ZIP_STORED)
    else:
        import re
        with zipfile.ZipFile(workbook) as archive:
            xml = archive.read("xl/worksheets/sheet1.xml")
        replacement = b'<c r="A1" t="inlineStr"><is>' + runs + b'</is></c>'
        xml = re.sub(b'<c r="A1"[^>]*>.*?</c>', lambda match: replacement, xml, count=1)
        rewrite(workbook, compression=zipfile.ZIP_STORED, **{"xl/worksheets/sheet1.xml": xml})
    with pytest.raises(DocumentError) as error:
        build(workbook, dict(config, maxWorkbookObjects=1000))
    assert error.value.reason == "workbook-budget-exceeded"
    assert "per-record object budget" in str(error.value)


def test_normalized_formula_policy_limits_claims_to_explicit_requests(workbook, config):
    result = run("parse", source=str(workbook), config=config, origin="normalized-file")
    assert "no explicit recalculation request" in result["book"]["formulaPolicy"]
    assert result["book"]["valueOrigin"] == "normalized-file"
    assert any("import/export may change caches" in warning for warning in result["warnings"])
    assert not any("no recalculation was performed" in warning for warning in result["warnings"])


def test_sparse_xml_cleanup_preserves_saved_filter_criteria(tmp_path):
    source = tmp_path / "filter.xlsx"
    book = Workbook()
    book.active.append(["Category"])
    book.active.append(["Selected"])
    book.active.auto_filter.ref = "A1:A2"
    book.active.auto_filter.add_filter_column(0, ["Selected"])
    book.save(source)
    parsed = build(source, dict(maxWorkbookObjects=1000))
    assert parsed["sheets"][0]["autoFilter"] == dict(range="A1:A2", savedCriteriaPresent=True, applied="not-reexecuted")


@pytest.mark.parametrize("shared", [False, True])
def test_cjk_phonetic_guides_are_not_concatenated_into_cell_values(workbook, shared):
    import re
    with zipfile.ZipFile(workbook) as archive:
        xml = archive.read("xl/worksheets/sheet1.xml")
    content = '<t>東京</t><rPh sb="0" eb="2"><t>とうきょう</t></rPh>'.encode("utf-8")
    if shared:
        replacement = b'<c r="A1" t="s"><v>0</v></c>'
        part = b'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si>' + content + b'</si></sst>'
        add_shared_strings(workbook, part)
    else:
        replacement = b'<c r="A1" t="inlineStr"><is>' + content + b'</is></c>'
    xml = re.sub(b'<c r="A1"[^>]*>.*?</c>', lambda match: replacement, xml, count=1)
    rewrite(workbook, **{"xl/worksheets/sheet1.xml": xml})
    parsed = build(workbook, {})
    assert cellmap(parsed)["A1"]["value"] == "東京"
    assert parsed["coverage"]["phoneticGuides"] == "not-interpreted; excluded-from-primary-values"
    text = "\n".join(run("project", book=parsed))
    assert "東京" in text and "とうきょう" not in text


def test_whole_sheet_extent_ignores_trailing_style_only_blank_records(tmp_path):
    source = tmp_path / "normalized-extent.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.title = "Data"
    sheet["A1"] = "content"
    sheet["B2"] = 1
    sheet["B1"].number_format = "0.00"
    sheet["IW727"].number_format = "0.00"
    book.save(source)

    parsed = build(source, {})
    sheet = parsed["sheets"][0]
    assert sheet["contentRange"] == "A1:B2"
    assert sheet["storedRange"] == "A1:IW727"
    assert sheet["trimmedStyleOnlyBlankCells"] == 1
    assert sheet["extentCoverage"] == "style-only-blank-records-outside-content-range-excluded"
    assert [cell["address"] for cell in sheet["cells"]] == ["A1", "B1", "B2"]
    assert next(cell for cell in sheet["cells"] if cell["address"] == "B1")["kind"] == "blank"

    selected = build(source, {}, {"sheet": "Data", "range": "A1:B2"})["sheets"][0]
    assert "trimmedStyleOnlyBlankCells" not in selected
    assert [cell["address"] for cell in selected["cells"]] == ["A1", "B1", "B2"]


def test_a_giant_trailing_merge_contributes_its_anchor_only(tmp_path):
    source = tmp_path / "giant-blank-merge.xlsx"
    book = Workbook()
    sheet = book.active
    sheet["A1"], sheet["K49"] = "intro", 1
    book.save(source)
    part = "xl/worksheets/sheet1.xml"
    with zipfile.ZipFile(source) as archive:
        xml = archive.read(part)
    xml = xml.replace(b"</sheetData>", b'</sheetData><mergeCells count="1"><mergeCell ref="L1:XFD1048576"/></mergeCells>')
    rewrite(source, **{part: xml})

    parsed = build(source, {})["sheets"][0]
    assert parsed["contentRange"] == "A1:L49"
    assert [cell["address"] for cell in parsed["cells"]] == ["A1", "K49"]
    assert parsed["merges"][0]["range"] == "L1:XFD1048576"
    assert parsed["merges"][0]["anchor"] == "L1"
