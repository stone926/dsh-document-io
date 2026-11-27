import hashlib
import struct
from pathlib import Path
import pytest
from dsh_document_worker.errors import DocumentError
from dsh_document_worker.legacy_container import FREE, END, FATSECT, SIGNATURE, prepare_legacy_container, prove_tail_padding
from dsh_document_worker.validation import inspect_source


def entry(name="", kind=0, *, child=FREE, left=FREE, right=FREE, start=0, size=0):
    result = bytearray(128)
    if kind:
        encoded = (name + "\0").encode("utf-16-le")
        result[:len(encoded)] = encoded
        struct.pack_into("<HBB", result, 64, len(encoded), kind, 1)
    struct.pack_into("<III", result, 68, left, right, child)
    struct.pack_into("<IQ", result, 116, start, size)
    return result


def container(*, regular=False):
    header = bytearray(512)
    header[:8] = SIGNATURE
    struct.pack_into("<HHHHH", header, 24, 0x3E, 3, 0xFFFE, 9, 6)
    struct.pack_into("<II", header, 44, 1, 1)
    struct.pack_into("<IIIII", header, 56, 4096, END if regular else 2, 0 if regular else 1, END, 0)
    struct.pack_into("<109I", header, 76, 0, *([FREE] * 108))
    workbook = struct.pack("<HHHHHH", 0x0809, 4, 0x0600, 5, 0x000A, 0)
    if regular:
        fat_values = [FATSECT, END] + list(range(3, 11)) + [END] + [FREE] * 117
        directory = entry("Root Entry", 5, child=1, start=END)
        directory += entry("Workbook", 2, start=2, size=4097)
        directory += entry() + entry()
        payload = workbook + bytes(4097 - len(workbook))
        return bytearray(header + struct.pack("<128I", *fat_values) + directory + payload + bytes(510))
    fat_values = [FATSECT, END, END, END] + [FREE] * 124
    directory = entry("Root Entry", 5, child=1, start=3, size=64)
    directory += entry("Workbook", 2, start=0, size=len(workbook))
    directory += entry() + entry()
    mini = struct.pack("<128I", END, *([FREE] * 127))
    return bytearray(header + struct.pack("<128I", *fat_values) + directory + mini + workbook + bytes(511 - len(workbook)))


def fat(data, sid, value):
    struct.pack_into("<I", data, 512 + sid * 4, value)


def mini(data, sid, value):
    struct.pack_into("<I", data, 512 + 2 * 512 + sid * 4, value)


def directory(data, ident, value):
    data[1024 + ident * 128:1024 + (ident + 1) * 128] = value


@pytest.mark.parametrize("regular", [False, True])
def test_safe_tail_padding_prepares_copy_without_changing_source_or_live_streams(tmp_path, regular):
    import olefile
    data = bytes(container(regular=regular))
    source = tmp_path / "source.xls"
    source.write_bytes(data)
    before = hashlib.sha256(data).hexdigest()
    with olefile.OleFileIO(source) as original:
        streams = {tuple(path): original.openstream(path).read() for path in original.listdir()}
    result = prepare_legacy_container(source, tmp_path / "prepared", "xls", {})
    assert result["modified"] and result["paddingBytes"] == 1
    assert result["sourceSha256"] == before and result["sourceSha256"] != result["preparedSha256"]
    assert source.read_bytes() == data
    prepared = tmp_path / "prepared" / result["artifacts"]["source"]
    assert prepared.read_bytes() == data + b"\0"
    with olefile.OleFileIO(prepared) as normalized:
        assert streams == {tuple(path): normalized.openstream(path).read() for path in normalized.listdir()}
    assert inspect_source(prepared, "xls", {})["format"] == "xls"
    with pytest.raises(DocumentError) as error:
        inspect_source(source, "xls", {})
    assert error.value.reason == "legacy-container-alignment-invalid"


def test_aligned_file_is_not_rewritten(tmp_path):
    source = tmp_path / "source.xls"
    source.write_bytes(container() + b"\0")
    result = prepare_legacy_container(source, tmp_path / "unused", "xls", {})
    assert result["modified"] is False and result["paddingBytes"] == 0 and result["artifacts"] == {}
    assert result["sourceSha256"] == result["preparedSha256"]
    assert not (tmp_path / "unused").exists()


@pytest.mark.parametrize("case", [
    "missing-live-byte", "FAT-partial", "directory-partial", "MiniFAT-partial", "DIFAT-partial",
    "FAT-cycle", "FAT-overlap", "FAT-invalid-ref", "FAT-extra-tail", "FAT-allocated-beyond-file",
    "FAT-duplicate", "mini-cycle", "mini-overlap", "mini-invalid-ref", "mini-hidden-allocation",
    "mini-beyond-root", "directory-unreachable", "directory-cycle", "directory-unused-ref",
    "metadata-count-mismatch", "free-partial-sector",
])
def test_ambiguous_or_live_truncation_is_never_padded(case):
    data = container()
    if case == "missing-live-byte":
        struct.pack_into("<Q", data, 1024 + 120, 512)
    elif case == "FAT-partial":
        struct.pack_into("<I", data, 76, 3)
    elif case == "directory-partial":
        struct.pack_into("<I", data, 48, 3)
    elif case == "MiniFAT-partial":
        struct.pack_into("<I", data, 60, 3)
    elif case == "DIFAT-partial":
        struct.pack_into("<II", data, 68, 3, 1)
    elif case == "FAT-cycle":
        fat(data, 3, 3)
    elif case == "FAT-overlap":
        directory(data, 1, entry("Workbook", 2, start=3, size=4096))
    elif case == "FAT-invalid-ref":
        fat(data, 3, 99)
    elif case == "FAT-extra-tail":
        fat(data, 3, 2)
    elif case == "FAT-allocated-beyond-file":
        fat(data, 4, END)
    elif case == "FAT-duplicate":
        struct.pack_into("<I", data, 44, 2)
        struct.pack_into("<I", data, 80, 0)
    elif case == "mini-cycle":
        mini(data, 0, 0)
    elif case == "mini-overlap":
        directory(data, 1, entry("Workbook", 2, start=0, size=12, right=2))
        directory(data, 2, entry("other", 2, start=0, size=12))
    elif case == "mini-invalid-ref":
        directory(data, 1, entry("Workbook", 2, start=127, size=12))
    elif case == "mini-hidden-allocation":
        struct.pack_into("<Q", data, 1024 + 120, 128)
        mini(data, 1, END)
    elif case == "mini-beyond-root":
        mini(data, 1, END)
    elif case == "directory-unreachable":
        directory(data, 2, entry("hidden", 2, start=END))
    elif case == "directory-cycle":
        directory(data, 1, entry("Workbook", 2, start=0, size=12, right=1))
    elif case == "directory-unused-ref":
        directory(data, 1, entry("Workbook", 2, start=0, size=12, right=2))
    elif case == "metadata-count-mismatch":
        struct.pack_into("<I", data, 64, 2)
    elif case == "free-partial-sector":
        data += b"\0\x01"
    with pytest.raises(DocumentError) as error:
        prove_tail_padding(data)
    assert error.value.code == "DOCUMENT_CORRUPT"
    assert error.value.reason == "legacy-container-padding-unproven"


def test_failed_proof_creates_no_artifact(tmp_path):
    data = container()
    fat(data, 3, 3)
    source = tmp_path / "bad.xls"
    source.write_bytes(data)
    output = tmp_path / "output"
    with pytest.raises(DocumentError):
        prepare_legacy_container(source, output, "xls", {})
    assert not output.exists() and source.read_bytes() == data


def test_unaligned_version4_is_not_repaired():
    data = container()
    struct.pack_into("<H", data, 26, 4)
    struct.pack_into("<H", data, 30, 12)
    with pytest.raises(DocumentError, match="version 3"):
        prove_tail_padding(data)


def test_prepare_does_not_overwrite_original_or_existing_artifact(tmp_path):
    source = tmp_path / "prepared.xls"
    source.write_bytes(container())
    with pytest.raises(DocumentError) as error:
        prepare_legacy_container(source, tmp_path, "xls", {})
    assert error.value.code == "DOCUMENT_INVALID_ARGUMENT"
    output = tmp_path / "output"
    output.mkdir()
    existing = output / "prepared.xls"
    existing.write_bytes(b"existing")
    with pytest.raises(FileExistsError):
        prepare_legacy_container(source, output, "xls", {})
    assert existing.read_bytes() == b"existing"


def test_prepare_dispatch_uses_controlled_paths(tmp_path):
    from dsh_document_worker.__main__ import dispatch
    from dsh_document_worker import PROTOCOL_VERSION
    source = tmp_path / "source.xls"
    source.write_bytes(container())
    request = dict(protocolVersion=PROTOCOL_VERSION, op="prepare_legacy", source=str(source.resolve()), outputDir=str((tmp_path / "output").resolve()), format="xls")
    result = dispatch(object(), request, tmp_path.resolve())
    assert result["modified"] and result["artifacts"]["source"] == "prepared.xls"
    request["outputDir"] = str(tmp_path.parent / "outside")
    with pytest.raises(DocumentError) as error:
        dispatch(object(), request, tmp_path.resolve())
    assert error.value.code == "DOCUMENT_INVALID_ARGUMENT"


def difat_container():
    sector_count = 109 * 128 + 1
    last = sector_count - 1
    header = container()[:512]
    struct.pack_into("<II", header, 44, 110, 111)
    struct.pack_into("<IIII", header, 60, 112, 1, 109, 1)
    struct.pack_into("<109I", header, 76, *range(109))
    values = [FREE] * (110 * 128)
    for sid in [*range(109), 110]:
        values[sid] = FATSECT
    values[109] = 0xFFFFFFFC
    values[111] = values[112] = values[last] = END
    result = bytearray(header + bytes(sector_count * 512 - 1))
    for index, sid in enumerate([*range(109), 110]):
        struct.pack_into("<128I", result, 512 + sid * 512, *values[index * 128:(index + 1) * 128])
    struct.pack_into("<128I", result, 512 + 109 * 512, 110, *([FREE] * 126), END)
    directory_data = entry("Root Entry", 5, child=1, start=last, size=64)
    directory_data += entry("Workbook", 2, start=0, size=12) + entry() + entry()
    result[512 + 111 * 512:512 + 112 * 512] = directory_data
    struct.pack_into("<128I", result, 512 + 112 * 512, END, *([FREE] * 127))
    return result


def test_external_difat_is_verified_without_unbounded_fat_expansion():
    data = difat_container()
    assert prove_tail_padding(data) == 1
    struct.pack_into("<I", data, 68, 109 * 128)
    with pytest.raises(DocumentError, match="metadata.*incomplete"):
        prove_tail_padding(data)


def test_redundant_fat_and_minifat_are_outside_narrow_proof_budget():
    data = difat_container()
    struct.pack_into("<I", data, 44, 1000)
    with pytest.raises(DocumentError, match="minimal proof"):
        prove_tail_padding(data)
    data = container()
    struct.pack_into("<I", data, 64, 3)
    with pytest.raises(DocumentError, match="minimal proof"):
        prove_tail_padding(data)


def test_inactive_directory_bytes_do_not_create_an_allocation():
    data = container()
    data[1024 + 2 * 128:1024 + 2 * 128 + 64] = b"deleted slot bytes".ljust(64, b"x")
    assert prove_tail_padding(data) == 1
