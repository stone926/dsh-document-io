from pathlib import Path
import zipfile
import pytest
from dsh_document_worker.format_detection import detect_format
from dsh_document_worker.errors import DocumentError
from test_word_graph import package


def test_docx_named_doc_uses_opc_main_relationship(tmp_path):
    source = package(tmp_path, '<w:p><w:r><w:t>readable</w:t></w:r></w:p>', main='custom/body.xml')
    named_doc = tmp_path / 'misnamed.doc'
    source.rename(named_doc)
    assert detect_format(named_doc, {}) == {'format': 'docx'}


def test_binary_word_named_docx_and_nonzero_clsid_are_readable(tmp_path):
    fixture = Path(__file__).parents[2] / 'test/fixtures/office/simple.doc'
    data = bytearray(fixture.read_bytes())
    data[8:24] = bytes(range(16))
    source = tmp_path / 'misnamed.docx'
    source.write_bytes(data)
    assert detect_format(source, {}) == {'format': 'doc'}


def test_cfb_budget_counts_live_entries_like_source_inventory():
    from dsh_document_worker.word_protocol import legacy_inventory
    fixture = Path(__file__).parents[2] / 'test/fixtures/office/simple.doc'
    config = {'maxArchiveEntries': 6}
    assert legacy_inventory(fixture, config)['streams']
    assert detect_format(fixture, config)['format'] == 'doc'


def test_detector_does_not_gate_external_relationships(tmp_path):
    source = package(tmp_path, '<w:p/>', rels=[('link', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink', 'https://example.test', True)])
    assert detect_format(source, {})['format'] == 'docx'


def test_detector_limits_format_metadata(tmp_path):
    source = package(tmp_path, '<w:p/>')
    with pytest.raises(DocumentError) as caught:
        detect_format(source, {'maxXmlBytes': 10})
    assert caught.value.code == 'DOCUMENT_TOO_LARGE'


@pytest.mark.parametrize('metadata', ['default', 'encoded-part', 'large', 'fragment'])
def test_format_metadata_uses_the_word_parser_opc_rules(tmp_path, metadata):
    from word_package_reading import read_package
    source = package(tmp_path, '<w:p/>', main='custom/a body.xml')
    with zipfile.ZipFile(source) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    types = parts['[Content_Types].xml'].decode()
    if metadata == 'default':
        types = '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'
    elif metadata == 'encoded-part':
        types = types.replace('a body.xml', 'a%20body.xml')
    elif metadata == 'fragment':
        parts['_rels/.rels'] = parts['_rels/.rels'].replace(b'a body.xml', b'a body.xml#body')
    else:
        types = types.replace('</Types>', ' ' * (2 * 1024**2 + 1) + '</Types>')
    parts['[Content_Types].xml'] = types.encode()
    with zipfile.ZipFile(source, 'w') as archive:
        for name, data in parts.items():
            archive.writestr(name, data)
    assert read_package(source, tmp_path / 'out', {})['source']['format'] == 'docx'
    assert detect_format(source, {})['format'] == 'docx'


@pytest.mark.parametrize('fmt,standard,macro', [
    ('docx', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml', 'application/vnd.ms-word.document.macroEnabled.main+xml'),
    ('xlsx', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml', 'application/vnd.ms-excel.sheet.macroEnabled.main+xml'),
    ('pptx', 'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml', 'application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml'),
])
def test_macro_package_content_types_are_format_identity_without_admission_gate(documents, tmp_path, fmt, standard, macro):
    from dsh_document_worker.validation import inspect_source
    source = tmp_path / ('macros.' + fmt)
    fixture = documents.get(fmt)
    if fmt == 'xlsx':
        from openpyxl import Workbook
        fixture = tmp_path / 'workbook.xlsx'
        Workbook().save(fixture)
    with zipfile.ZipFile(fixture) as original, zipfile.ZipFile(source, 'w') as output:
        for entry in original.infolist():
            data = original.read(entry.filename)
            if entry.filename == '[Content_Types].xml':
                data = data.replace(standard.encode(), macro.encode())
            output.writestr(entry, data)
        output.writestr('custom/vbaProject.bin', b'original macro source bytes')
    before = source.read_bytes()
    assert detect_format(source, {})['format'] == fmt
    info = inspect_source(source, fmt, {})
    assert info['format'] == fmt and 'officeSafe' not in info and 'macros' not in info
    assert source.read_bytes() == before
