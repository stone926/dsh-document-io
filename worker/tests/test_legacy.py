from pathlib import Path
from io import BytesIO
import shutil
import struct
import pytest
from dsh_document_worker.errors import DocumentError
from dsh_document_worker.validation import inspect_source
from dsh_document_worker.word_protocol import legacy_inventory
from local_corpus import corpus_document

FIXTURES = Path(__file__).resolve().parents[2] / "test/fixtures/office"
PINNED_HASHES = {
    "simple.doc": "4876e828e62d490fa188c7c4e47013e2e0dfdf02f5903dfd374bc0d2b2049ca1",
    "SimpleWithFormula.xls": "73a99975b9ad250669bd49ffe2223ed50df8324775acfbc612740d38827913c9",
    "basic_test_ppt_file.ppt": "e8fd4c38ad72ce3735acbca0b60dd5870fb60f819c169e3947d166f4f1bcc79d",
}


def test_nonzero_cfb_header_clsid_preserves_reading_and_reports_recovery(tmp_path):
    data = bytearray((FIXTURES / 'simple.doc').read_bytes())
    data[8:24] = bytes(range(16))
    source = tmp_path / 'nonzero-clsid.doc'
    source.write_bytes(data)
    inspection = inspect_source(source, 'doc', {})
    inventory = legacy_inventory(source, {})
    assert 'officeSafe' not in inspection
    assert any('CLSID' in warning for warning in inspection['warnings'])
    assert any('CLSID' in warning for warning in inventory['warnings'])
    assert source.read_bytes() == data


@pytest.mark.parametrize("filename,fmt", [("simple.doc", "doc"), ("SimpleWithFormula.xls", "xls"), ("basic_test_ppt_file.ppt", "ppt")])
def test_real_cfb_fixture_metadata_and_original_unmodified(filename, fmt):
    import hashlib
    source = FIXTURES / filename
    assert source.is_file(), "Required licensed binary fixtures missing; this is not a passing skip"
    before = hashlib.sha256(source.read_bytes()).digest()
    assert before.hex() == PINNED_HASHES[filename], "Fixture must retain its pinned upstream bytes"
    result = inspect_source(source, fmt, {})
    assert result["format"] == fmt
    assert "officeSafe" not in result and "macros" not in result
    assert hashlib.sha256(source.read_bytes()).digest() == before
    if fmt == "ppt":
        assert result["slideCount"] == 2 and result["hiddenSlides"] == []
        assert result["mappingVersion"] == "ppt-live-persist-1"


@pytest.mark.parametrize("fmt,contents", [("xls", b"<html><table/></html>"), ("doc", b"{\\rtf1 fake}"), ("ppt", b"PK\x03\x04invalid")])
def test_renamed_non_binary_files_are_rejected(tmp_path, fmt, contents):
    source = tmp_path / ("renamed." + fmt)
    source.write_bytes(contents)
    with pytest.raises(DocumentError) as error:
        inspect_source(source, fmt, {})
    assert error.value.code in ("DOCUMENT_TYPE_MISMATCH", "DOCUMENT_CORRUPT")


@pytest.mark.parametrize("filename,stream,patch,code", [
    ("simple.doc", "WordDocument", "word-encryption", "DOCUMENT_ENCRYPTED"),
    ("SimpleWithFormula.xls", "Workbook", "biff-encryption", "DOCUMENT_ENCRYPTED"),
])
def test_real_cfb_encryption_patches_rejected(tmp_path, filename, stream, patch, code):
    import olefile
    import hashlib
    source = tmp_path / filename
    before = hashlib.sha256((FIXTURES / filename).read_bytes()).digest()
    assert source.resolve() != (FIXTURES / filename).resolve()
    shutil.copyfile(FIXTURES / filename, source)
    with olefile.OleFileIO(source, write_mode=True) as ole:
        data = bytearray(ole.openstream(stream).read())
        if patch == "word-encryption":
            flags = struct.unpack_from("<H", data, 10)[0] | 0x100
            struct.pack_into("<H", data, 10, flags)
        elif patch == "active-field":
            table_name = "1Table" if struct.unpack_from("<H", data, 10)[0] & 0x0200 else "0Table"
            table = ole.openstream(table_name).read()
            clx_offset = struct.unpack_from("<I", data, 154 + 33 * 8)[0]
            fc = struct.unpack_from("<I", table, clx_offset + 15)[0]
            assert fc & 0x40000000
            offset = (fc & 0x3FFFFFFF) // 2
            marker = b"\x13 DDEAUTO xx\x15"
            data[offset:offset + len(marker)] = marker
        elif patch == "biff-encryption":
            struct.pack_into("<H", data, 0, 0x2F)
        elif patch == "biff-external":
            struct.pack_into("<H", data, 0, 0x23)
        else:
            struct.pack_into("<H", data, 2, 0x0FD7)
        ole.write_stream(stream, bytes(data))
    assert hashlib.sha256((FIXTURES / filename).read_bytes()).digest() == before
    with pytest.raises(DocumentError) as error:
        inspect_source(source, source.suffix[1:], {})
    assert error.value.code == code


def test_cfb_wrong_type_and_corruption(tmp_path):
    source = FIXTURES / "simple.doc"
    assert inspect_source(source, "xls", {})["format"] == "doc"
    corrupted = tmp_path / "corrupt.doc"
    corrupted.write_bytes(source.read_bytes()[:512])
    with pytest.raises(DocumentError) as error:
        inspect_source(corrupted, "doc", {})
    assert error.value.code == "DOCUMENT_CORRUPT"


@pytest.mark.parametrize("size,digest", [
    pytest.param(27136, "fe6b375a6ffc80dc9468f20d5d357c05160a29baaa5cc5090a56ae6281781a8f", id="corpus-doc-1"),
    pytest.param(31232, "d253239028574171fe7afd83b477326b72b98d9b7eb54c2a7f9091f11fb6c569", id="corpus-doc-2"),
])
def test_real_recoverable_cfb_clsid_defect_is_reported_without_blocking_reading(size, digest):
    source = corpus_document("doc", size, digest)
    if source is None:
        pytest.skip("Local document corpus is unavailable")

    inventory = legacy_inventory(source, {})
    inspection = inspect_source(source, "doc", {})

    diagnostic = "incorrect CLSID in OLE header"
    assert any(diagnostic in warning for warning in inventory["warnings"])
    assert any(diagnostic in warning for warning in inspection["warnings"])
    assert inventory["streams"] and inspection["format"] == "doc"
    assert "officeSafe" not in inspection


def inspect_streams(tmp_path, monkeypatch, fmt, streams):
    import olefile
    source = tmp_path / ("synthetic." + fmt)
    header = bytearray(512)
    header[:8] = bytes.fromhex("d0cf11e0a1b11ae1")
    struct.pack_into("<H", header, 26, 3)
    struct.pack_into("<H", header, 30, 9)
    source.write_bytes(header)

    class Container:
        def __enter__(self):
            return self
        def __exit__(self, *args):
            return False
        def exists(self, path):
            return path in streams
        def listdir(self, **kwargs):
            return [[name] for name in streams]
        def get_size(self, path):
            return len(streams[path[0]])
        def openstream(self, path):
            return BytesIO(streams[path if isinstance(path, str) else path[0]])

    monkeypatch.setattr(olefile, "OleFileIO", lambda *args, **kwargs: Container())
    return inspect_source(source, fmt, {})


def test_doc_objects_and_cached_fields_are_unchanged_by_metadata_inspection(tmp_path, monkeypatch):
    from word_fixture import word
    document, table = word([('formula \x01\r\x13 DDEAUTO "source"\x14cached\x15\r', False)])
    streams = {'WordDocument': bytes(document), '0Table': bytes(table),
               'ObjectPool/_synthetic/Equation Native': b'saved equation',
               'ObjectPool/_synthetic/\x01Ole': bytes(20)}
    before = dict(streams)
    result = inspect_streams(tmp_path, monkeypatch, 'doc', streams)
    assert result['format'] == 'doc'
    assert 'officeSafe' not in result and 'legacyStaticImportRequired' not in result
    assert 'dde' not in result and 'macros' not in result
    assert streams == before


@pytest.mark.parametrize('stream', ['VBA/module', 'ObjectPool/_synthetic/\x01Ole10Native', 'ActiveX/control', '\x01Ole'])
def test_doc_macros_controls_and_objects_are_deferred_to_reader(tmp_path, monkeypatch, stream):
    from word_fixture import word
    document, table = word([('plain\r', False)], parts={85: b'control'})
    result = inspect_streams(tmp_path, monkeypatch, 'doc', {'WordDocument': bytes(document), '0Table': bytes(table), stream: b'bytes'})
    assert result['format'] == 'doc' and 'officeSafe' not in result


def biff(kind, payload=b""):
    return struct.pack("<HH", kind, len(payload)) + payload


def ppt(kind, payload=b"", flags=0):
    return struct.pack("<HHI", flags, kind, len(payload)) + payload


@pytest.mark.parametrize("fmt,stream,data", [
    ("xls", "Workbook", biff(0x0809, struct.pack("<HH", 0x0600, 5)) +
     biff(0x00BE, b"\x00\x00\x00\x00\x5c\x00\x5c\x00\x01\x00") + biff(0x000A)),
    ("xls", "Workbook", biff(0x0809, struct.pack("<HH", 0x0600, 5)) +
     biff(0x0204, b"http://example.invalid/ file://docs \\\\server DDEAUTO") + biff(0x000A)),
    ("ppt", "PowerPoint Document", ppt(0x040E, b'<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/>')),
    ("ppt", "PowerPoint Document", ppt(0x040F, b'<a:clrMap xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/>')),
    ("ppt", "PowerPoint Document", ppt(0x0FA8, b"https://example.invalid/ file://docs \\\\server DDEAUTO")),
    ("ppt", "PowerPoint Document", ppt(0x0409, ppt(0x040A, struct.pack("<I", 1)), 0xF)),
])
def test_ordinary_text_namespace_and_binary_values_are_not_resources(tmp_path, monkeypatch, fmt, stream, data):
    assert inspect_streams(tmp_path, monkeypatch, fmt, {stream: data})["format"] == fmt


@pytest.mark.parametrize("kind", [0x0023, 0x01B8, 0x00D3, 0x00EC, 0x005D, 0x0051, 0x0052, 0x00DC, 0x01AD, 0x0803, 0x080A, 0x0813, 0x0876])
def test_biff_resource_records_are_deferred_to_reader(tmp_path, monkeypatch, kind):
    data = biff(0x0809, struct.pack("<HH", 0x0600, 5)) + biff(kind) + biff(0x000A)
    assert inspect_streams(tmp_path, monkeypatch, "xls", {"Workbook": data})['format'] == 'xls'


@pytest.mark.parametrize("kind", [0x0BC1, 0x0FC3, 0x0FCC, 0x0FCE, 0x0FD3, 0x0FD7, 0x1005, 0x1010, 0x1011])
def test_ppt_resource_records_are_deferred_to_reader(tmp_path, monkeypatch, kind):
    result = inspect_streams(tmp_path, monkeypatch, "ppt", {"PowerPoint Document": ppt(kind)})
    assert result['format'] == 'ppt' and result['pageMapping'] == 'unavailable'
    assert result['warnings'] and 'officeSafe' not in result


@pytest.mark.parametrize("payload", [b"\x01\x00\x01\x04", b"\x01\x00\x01\x3a", b"\x01\x00"])
def test_biff_external_and_addin_supbook_are_deferred_to_reader(tmp_path, monkeypatch, payload):
    data = biff(0x0809, struct.pack("<HH", 0x0600, 5)) + biff(0x01AE, payload) + biff(0x000A)
    assert inspect_streams(tmp_path, monkeypatch, "xls", {"Workbook": data})['format'] == 'xls'


def test_pre_biff8_externsheet_is_deferred_to_reader(tmp_path, monkeypatch):
    data = biff(0x0809, struct.pack("<HH", 0x0500, 5)) + biff(0x0017, b"\x03\x00a.xls")
    assert inspect_streams(tmp_path, monkeypatch, "xls", {"Workbook": data})['format'] == 'xls'


@pytest.mark.parametrize("fmt,stream,data", [
    ("xls", "Workbook", biff(0x0809, struct.pack("<HH", 0x0600, 5)) + b"\x04\x02\xff\x7f"),
    ("xls", "Workbook", biff(0x0809, b"\x00")),
    ("ppt", "PowerPoint Document", b"\x00\x00\xa8\x0f\x01\x00\x00\x00"),
    ("ppt", "PowerPoint Document", ppt(0x03E8, b"\x00", 0xF)),
])
def test_truncated_record_lengths_are_rejected(tmp_path, monkeypatch, fmt, stream, data):
    with pytest.raises(DocumentError) as error:
        inspect_streams(tmp_path, monkeypatch, fmt, {stream: data})
    assert error.value.code == "DOCUMENT_CORRUPT"


def test_cfb_file_is_not_silently_padded(tmp_path):
    source = tmp_path / "unaligned.doc"
    source.write_bytes((FIXTURES / "simple.doc").read_bytes() + b"\x00")
    with pytest.raises(DocumentError) as error:
        inspect_source(source, "doc", {})
    assert error.value.code == "DOCUMENT_CORRUPT"
    assert error.value.reason == "legacy-container-alignment-invalid"


@pytest.mark.parametrize("version", [0x0, 0xF])
def test_ppt_custom_table_styles_package_is_an_atom_under_either_record_version(tmp_path, monkeypatch, version):
    package = bytes.fromhex("504b03041400060008000000") + bytes(64)
    assert struct.unpack_from("<HHI", package)[2] > len(package)
    data = ppt(0x03E8, ppt(0x0428, package, version) + ppt(0x03E9, bytes(4)), 0xF)
    assert inspect_streams(tmp_path, monkeypatch, "ppt", {"PowerPoint Document": data})["format"] == "ppt"


def test_ppt_container_with_the_same_body_under_another_type_is_rejected(tmp_path, monkeypatch):
    package = bytes.fromhex("504b03041400060008000000") + bytes(64)
    with pytest.raises(DocumentError) as error:
        inspect_streams(tmp_path, monkeypatch, "ppt", {"PowerPoint Document": ppt(0x03E8, ppt(0x0427, package, 0xF), 0xF)})
    assert error.value.code == "DOCUMENT_CORRUPT"


def test_ppt_encryption_record_after_a_table_styles_package_is_still_found(tmp_path, monkeypatch):
    package = bytes.fromhex("504b03041400060008000000") + bytes(64)
    data = ppt(0x03E8, ppt(0x0428, package, 0xF), 0xF) + ppt(0x2F14, bytes(8), 0xF)
    with pytest.raises(DocumentError) as error:
        inspect_streams(tmp_path, monkeypatch, "ppt", {"PowerPoint Document": data})
    assert error.value.code == "DOCUMENT_ENCRYPTED"


@pytest.mark.parametrize("action", range(8))
def test_ppt_interactive_actions_are_deferred_to_reader(tmp_path, monkeypatch, action):
    payload = bytes(8) + bytes((action,)) + bytes(7)
    assert inspect_streams(tmp_path, monkeypatch, "ppt", {"PowerPoint Document": ppt(0x0FF3, payload)})['format'] == 'ppt'


@pytest.mark.parametrize("kind", [0xF00B, 0xF121, 0xF122])
def test_ppt_officeart_links_are_deferred_to_reader(tmp_path, monkeypatch, kind):
    data = ppt(0x040C, ppt(kind, struct.pack("<HI", 0x0106, 8), 0x13), 0xF)
    assert inspect_streams(tmp_path, monkeypatch, "ppt", {"PowerPoint Document": data})['format'] == 'ppt'
