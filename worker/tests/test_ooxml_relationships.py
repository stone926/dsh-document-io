import json
import xml.etree.ElementTree as StdET
import zipfile

import pytest
from openpyxl import Workbook

from dsh_document_worker.errors import DocumentError
from dsh_document_worker.validation import inspect_source
from native_workbook import build


PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
OFFICE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
SHEET_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


@pytest.fixture
def workbook(tmp_path):
    path = tmp_path / "relationships.xlsx"
    book = Workbook()
    book.active["A1"] = "synthetic"
    book.save(path)
    return path


def rewrite(path, **parts):
    temporary = path.with_suffix(".tmp")
    with zipfile.ZipFile(path) as old, zipfile.ZipFile(temporary, "w", zipfile.ZIP_DEFLATED) as new:
        for entry in old.infolist():
            new.writestr(entry, parts.pop(entry.filename, old.read(entry.filename)))
        for name, value in parts.items():
            new.writestr(name, value)
    temporary.replace(path)


def add_workbook_relationship(path, relationship_id, relationship_type, target, mode=None):
    name = "xl/_rels/workbook.xml.rels"
    with zipfile.ZipFile(path) as archive:
        root = StdET.fromstring(archive.read(name))
    attrs = {"Id": relationship_id, "Type": relationship_type, "Target": target}
    if mode:
        attrs["TargetMode"] = mode
    StdET.SubElement(root, f"{{{PKG_REL}}}Relationship", attrs)
    StdET.register_namespace("", PKG_REL)
    rewrite(path, **{name: StdET.tostring(root, encoding="utf-8", xml_declaration=True)})


def add_workbook_reference(path, relationship_id):
    name = "xl/workbook.xml"
    with zipfile.ZipFile(path) as archive:
        root = StdET.fromstring(archive.read(name))
    ext_list = StdET.SubElement(root, f"{{{SHEET_NS}}}extLst")
    extension = StdET.SubElement(ext_list, f"{{{SHEET_NS}}}ext", {"uri": "urn:test:relationship-reference"})
    StdET.SubElement(extension, "{urn:test:extension}node", {f"{{{OFFICE_REL}}}id": relationship_id})
    StdET.register_namespace("", SHEET_NS)
    StdET.register_namespace("r", OFFICE_REL)
    rewrite(path, **{name: StdET.tostring(root, encoding="utf-8", xml_declaration=True)})


@pytest.mark.parametrize("relationship_type,target,mode", [
    ("urn:vendor:extension:sharedlinks", "NULL", None),
    (f"{OFFICE_REL}/worksheet", "worksheets/unused.xml", None),
    (f"{OFFICE_REL}/styles", "styles/missing.xml", None),
    ("urn:vendor:extension:resource", "../../../outside.xml", None),
    ("urn:vendor:extension:resource", "file%3a%2f%2fserver/resource.xml", None),
    ("urn:vendor:extension:resource", "https://example.invalid/target", "External"),
    ("urn:vendor:extension:resource", "missing.xml", "bogus"),
])
def test_non_format_relationships_are_deferred_to_actual_reader(workbook, relationship_type, target, mode):
    add_workbook_relationship(workbook, "rId900", relationship_type, target, mode)
    original = workbook.read_bytes()
    result = inspect_source(workbook, "xlsx", {})
    assert result['format'] == 'xlsx'
    assert 'officeSafe' not in result and 'externalRelationships' not in result
    assert 'relationshipDiagnostics' not in result
    assert workbook.read_bytes() == original


def test_duplicate_content_relationship_ids_do_not_gate_native_import(workbook):
    add_workbook_relationship(workbook, 'rId900', 'urn:test:resource', 'one.xml')
    add_workbook_relationship(workbook, 'rId900', 'urn:test:resource', 'two.xml')
    assert inspect_source(workbook, 'xlsx', {})['format'] == 'xlsx'


def test_missing_root_main_target_is_a_format_metadata_error(workbook):
    root_rels = '_rels/.rels'
    with zipfile.ZipFile(workbook) as archive:
        root = StdET.fromstring(archive.read(root_rels))
    for relationship in root:
        if relationship.attrib.get('Type') == f'{OFFICE_REL}/officeDocument':
            relationship.set('Target', 'xl/missing-workbook.xml')
    rewrite(workbook, **{root_rels: StdET.tostring(root, encoding='utf-8', xml_declaration=True)})
    with pytest.raises(DocumentError) as error:
        inspect_source(workbook, 'xlsx', {})
    assert error.value.code == 'DOCUMENT_CORRUPT'


def test_content_xml_corruption_is_an_actual_reader_failure(workbook, tmp_path):
    rewrite(workbook, **{'xl/worksheets/sheet1.xml': b'<worksheet>'})
    assert inspect_source(workbook, 'xlsx', {})['format'] == 'xlsx'
    with pytest.raises(DocumentError) as error:
        build(workbook, {})
    assert error.value.code == 'DOCUMENT_CORRUPT'


def test_unused_invalid_xml_is_deferred_without_reading_or_rewriting(workbook):
    rewrite(workbook, **{'custom/not-imported.xml': b'not xml', 'custom/_rels/unneeded.xml.rels': b'not xml'})
    original = workbook.read_bytes()
    assert inspect_source(workbook, 'xlsx', {})['format'] == 'xlsx'
    assert workbook.read_bytes() == original


def test_workbook_parse_can_read_unreferenced_vendor_relationship(workbook, tmp_path):
    add_workbook_relationship(workbook, 'rId900', 'http://www.wps.cn/officeDocument/2021/sharedlinks', 'NULL')
    book = build(workbook, {})
    assert book['sheets'][0]['cells'][0]['value'] == 'synthetic'
