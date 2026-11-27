from copy import deepcopy
from hashlib import sha256
from pathlib import Path
import struct

import olefile
import pytest

from dsh_document_worker.word_binary import read_pieces
from dsh_document_worker.word_binary_fields import read_equation_fields
from dsh_document_worker.word_binary_styles import apply_field_visibility
from dsh_document_worker.word_binary_bookmarks import prepare_field_bookmarks
import dsh_document_worker.word_binary_bookmarks as bookmark_module
from test_word_binary_fields import native, source as binary_fixture
from test_word_binary_styles import with_visibility
from local_corpus import corpus_document, corpus_evidence


FREE, END, FAT, DIFSECT = 0xFFFFFFFF, 0xFFFFFFFE, 0xFFFFFFFD, 0xFFFFFFFC


def patterned(size):
    return (bytes(range(256)) * (size // 256 + 1))[:size]


def bookmark_tables(records, sentinel):
    starts = sorted(records, key=lambda r: r[1])
    ends = sorted(enumerate(starts), key=lambda r: (r[1][2], r[1][4] if len(r[1]) > 4 else r[0]))
    end_indexes = {start_index: end_index for end_index, (start_index, _) in enumerate(ends)}
    names = struct.pack("<HHH", 0xFFFF, len(starts), 0) + b"".join(struct.pack("<H", len(r[0])) + r[0].encode("utf-16le") for r in starts)
    bkf = struct.pack(f"<{len(starts) + 1}I", *[r[1] for r in starts], sentinel)
    bkf += b"".join(struct.pack("<HH", end_indexes[i], r[3]) for i, r in enumerate(starts))
    bkl = struct.pack(f"<{len(ends) + 1}I", *[r[2] for _, r in ends], sentinel)
    return names, bkf, bkl


def directory(name, kind, *, left=FREE, right=FREE, child=FREE, start=END, size=0, color=1):
    data = bytearray(128)
    encoded = (name + "\0").encode("utf-16le")
    data[:len(encoded)] = encoded
    struct.pack_into("<HBBIII", data, 64, len(encoded), kind, color, left, right, child)
    struct.pack_into("<IQ", data, 116, start, size)
    return data


def cfb_bytes(streams, *, physical_sectors=None, extra_storage=None):
    names = ["WordDocument", "0Table", "Extra", "ObjectPool/_700/Equation Native"]
    if extra_storage is not None:
        names.append(f"ObjectPool/_{extra_storage}/Equation Native")
    directory_sectors = 3 if extra_storage is not None else 2
    sector = 1 + directory_sectors
    chains = {}
    for name in names:
        size = len(streams[name])
        assert size >= 4096
        chains[name] = list(range(sector, sector + (size + 511) // 512))
        sector += len(chains[name])
    count = physical_sectors or sector
    assert sector <= count <= 128
    data = bytearray((count + 1) * 512)
    data[:8] = bytes.fromhex("d0cf11e0a1b11ae1")
    struct.pack_into("<HHHHH", data, 24, 0x3E, 3, 0xFFFE, 9, 6)
    struct.pack_into("<9I", data, 40, 0, 1, 1, 0, 4096, END, 0, END, 0)
    struct.pack_into("<109I", data, 76, 0, *([FREE] * 108))
    fat = [FREE] * 128
    fat[0] = FAT
    for index in range(directory_sectors):
        fat[1 + index] = 2 + index if index + 1 < directory_sectors else END
    for path, chain in chains.items():
        for i, sec in enumerate(chain):
            fat[sec] = chain[i + 1] if i + 1 < len(chain) else END
            chunk = streams[path][i * 512:(i + 1) * 512]
            data[(sec + 1) * 512:(sec + 1) * 512 + len(chunk)] = chunk
    struct.pack_into("<128I", data, 512, *fat)
    entries = [directory("Root Entry", 5, child=3),
               directory("WordDocument", 2, start=chains["WordDocument"][0], size=len(streams["WordDocument"])),
               directory("0Table", 2, left=4, start=chains["0Table"][0], size=len(streams["0Table"])),
               directory("ObjectPool", 1, left=2, right=1, child=5),
               directory("Extra", 2, start=chains["Extra"][0], size=len(streams["Extra"]), color=0),
               directory("_700", 1, child=6, right=7 if extra_storage is not None else FREE),
               directory("Equation Native", 2, start=chains["ObjectPool/_700/Equation Native"][0], size=len(streams["ObjectPool/_700/Equation Native"]))]
    if extra_storage is not None:
        native_path = f"ObjectPool/_{extra_storage}/Equation Native"
        entries.append(directory(f"_{extra_storage}", 1, child=8))
        entries.append(directory("Equation Native", 2, start=chains[native_path][0], size=len(streams[native_path])))
    data[1024:1024 + 128 * len(entries)] = b"".join(entries)
    return bytes(data), chains


def large_cfb_bytes(streams, *, padding_sectors=0, exact_fat=False):
    sector, chains = 3, {}
    for name in ("WordDocument", "0Table", "Extra", "ObjectPool/_700/Equation Native"):
        size = len(streams[name])
        assert size >= 4096
        chains[name] = list(range(sector, sector + (size + 511) // 512))
        sector += len(chains[name])
    base = sector
    fat_count, difat_count, padding = 1, 0, padding_sectors
    while True:
        total = base + padding + (fat_count - 1) + difat_count
        required_fat = -(-total // 128)
        required_difat = 0 if required_fat <= 109 else -(-(required_fat - 109) // 127)
        if required_fat <= fat_count and required_difat <= difat_count:
            gap = 128 * fat_count - total
            if not exact_fat or not gap:
                break
            if gap > 0:
                padding += gap
            else:
                fat_count += 1
            continue
        fat_count, difat_count = max(fat_count, required_fat), max(difat_count, required_difat)
    total = base + padding + (fat_count - 1) + difat_count
    fat_ids = [0, *range(base + padding, base + padding + fat_count - 1)]
    difat_ids = list(range(base + padding + fat_count - 1, total))
    assert len(fat_ids) == fat_count and len(difat_ids) == difat_count
    assert fat_count >= 109, "the fixture must fill the header DIFAT array"
    data = bytearray((total + 1) * 512)
    data[:8] = bytes.fromhex("d0cf11e0a1b11ae1")
    struct.pack_into("<HHHHH", data, 24, 0x3E, 3, 0xFFFE, 9, 6)
    struct.pack_into("<9I", data, 40, 0, fat_count, 1, 0, 4096, END, 0, difat_ids[0] if difat_ids else END, len(difat_ids))
    struct.pack_into("<109I", data, 76, *fat_ids[:109], *([FREE] * (109 - min(109, len(fat_ids)))))
    fat = [FREE] * (128 * fat_count)
    for sid in fat_ids:
        fat[sid] = FAT
    for sid in difat_ids:
        fat[sid] = DIFSECT
    fat[1], fat[2] = 2, END
    for path, chain in chains.items():
        for i, sec in enumerate(chain):
            fat[sec] = chain[i + 1] if i + 1 < len(chain) else END
            chunk = streams[path][i * 512:(i + 1) * 512]
            data[(sec + 1) * 512:(sec + 1) * 512 + len(chunk)] = chunk
    for ordinal, sid in enumerate(fat_ids):
        struct.pack_into("<128I", data, (sid + 1) * 512, *fat[ordinal * 128:(ordinal + 1) * 128])
    for index, sid in enumerate(difat_ids):
        slots = fat_ids[109 + 127 * index:109 + 127 * (index + 1)]
        values = [*slots, *([FREE] * (127 - len(slots))), difat_ids[index + 1] if index + 1 < len(difat_ids) else END]
        struct.pack_into("<128I", data, (sid + 1) * 512, *values)
    entries = [directory("Root Entry", 5, child=3),
               directory("WordDocument", 2, start=chains["WordDocument"][0], size=len(streams["WordDocument"])),
               directory("0Table", 2, left=4, start=chains["0Table"][0], size=len(streams["0Table"])),
               directory("ObjectPool", 1, left=2, right=1, child=5),
               directory("Extra", 2, start=chains["Extra"][0], size=len(streams["Extra"]), color=0),
               directory("_700", 1, child=6),
               directory("Equation Native", 2, start=chains["ObjectPool/_700/Equation Native"][0], size=len(streams["ObjectPool/_700/Equation Native"]))]
    data[1024:1024 + 128 * len(entries)] = b"".join(entries)
    return bytes(data), chains, dict(fatSectors=fat_count, difatSectors=difat_count, sectors=total, padding=padding)


def large_fixture_file(tmp_path, *, extra_bytes, padding_sectors=0, exact_fat=False):
    fixture = with_visibility()
    _, word, table, _ = fixture
    word = bytearray(word)
    table = bytearray(table)
    word.extend(b"\0" * (4096 - len(word)))
    table.extend(b"\0" * (4096 - len(table)))
    streams = {"WordDocument": bytes(word), "0Table": bytes(table), "Extra": patterned(extra_bytes),
               "ObjectPool/_700/Equation Native": native("x").ljust(4096, b"\0")}
    payload, chains, counts = large_cfb_bytes(streams, padding_sectors=padding_sectors, exact_fat=exact_fat)
    source = tmp_path / "original.doc"
    source.write_bytes(payload)
    digest = sha256(payload).hexdigest()
    with olefile.OleFileIO(source, write_mode=False, raise_defects=olefile.DEFECT_INCORRECT) as ole:
        parsed = read_pieces(bytes(word), bytes(table), {})
        fields = read_equation_fields(ole, bytes(word), bytes(table), parsed)["entries"]
        apply_field_visibility(bytes(word), bytes(table), parsed, fields)
    for field in fields:
        field.update(originalSha256=digest, sourceId=f'field-{field["beginCp"]}')
    return source, fields, streams, chains, counts


def fixture_file(tmp_path, *, bookmarks=(), table_size=4096, physical_sectors=None, text=None, two_fields=False, storages=(700, 700), native_sizes=(4096, 4096)):
    _, word, table, _ = with_visibility(text=text)
    if two_fields:
        template_word, template_table = bytes(word), bytes(table)
        text = "\x13 EMBED Equation.3 \x14\x01\x15" * 2 + "\r"
        _, word, table, _ = binary_fixture(storages, text=text)
        start, size = struct.unpack_from("<II", template_word, 154 + 1 * 8)
        struct.pack_into("<II", word, 154 + 1 * 8, len(table), size)
        table.extend(template_table[start:start + size])
        bte_start, _ = struct.unpack_from("<II", template_word, 154 + 13 * 8)
        old_page = struct.unpack_from("<I", template_table, bte_start + 8)[0]
        page = bytearray(template_word[old_page * 512:(old_page + 1) * 512])
        struct.pack_into("<I", page, 4, 2048 + 2 * len(text))
        pn = len(word) // 512
        word.extend(page)
        bte = struct.pack("<III", 2048, 2048 + 2 * len(text), pn)
        struct.pack_into("<II", word, 154 + 13 * 8, len(table), len(bte))
        table.extend(bte)
    main = struct.unpack_from("<I", word, 76)[0]
    if bookmarks:
        for index, payload in zip((21, 22, 23), bookmark_tables(bookmarks, main + 1)):
            struct.pack_into("<II", word, 154 + index * 8, len(table), len(payload))
            table.extend(payload)
    word.extend(b"\0" * (4096 - len(word)))
    table.extend(b"\0" * (table_size - len(table)))
    streams = {"WordDocument": bytes(word), "0Table": bytes(table), "Extra": b"preserve-me".ljust(4096, b"\xAB"),
               "ObjectPool/_700/Equation Native": native("x").ljust(native_sizes[0], b"\0")}
    extra_storage = storages[1] if two_fields and storages[1] != storages[0] else None
    if extra_storage is not None:
        streams[f"ObjectPool/_{extra_storage}/Equation Native"] = native("x").ljust(native_sizes[1], b"\0")
    payload, chains = cfb_bytes(streams, physical_sectors=physical_sectors, extra_storage=extra_storage)
    source = tmp_path / "original.doc"
    source.write_bytes(payload)
    digest = sha256(payload).hexdigest()
    with olefile.OleFileIO(source, write_mode=False, raise_defects=olefile.DEFECT_INCORRECT) as ole:
        parsed = read_pieces(word, table, {})
        fields = read_equation_fields(ole, word, table, parsed)["entries"]
        apply_field_visibility(word, table, parsed, fields)
    for field in fields:
        field.update(originalSha256=digest, sourceId=f'field-{field["beginCp"]}')
    return source, fields, streams, chains


def streams_from(path):
    with olefile.OleFileIO(path, write_mode=False, raise_defects=olefile.DEFECT_INCORRECT) as ole:
        return {"/".join(p): ole.openstream(p).read() for p in ole.listdir()}


def read_bookmarks(streams):
    word, table = streams["WordDocument"], streams["0Table"]
    parts = []
    for index in (21, 22, 23):
        start, size = struct.unpack_from("<II", word, 154 + index * 8)
        parts.append(table[start:start + size])
    names, starts, ends = parts
    count, cursor, decoded = struct.unpack_from("<H", names, 2)[0], 6, []
    for _ in range(count):
        size = struct.unpack_from("<H", names, cursor)[0]
        cursor += 2
        decoded.append(names[cursor:cursor + size * 2].decode("utf-16le"))
        cursor += size * 2
    start_cps = struct.unpack_from(f"<{count + 1}I", starts)
    end_cps = struct.unpack_from(f"<{count + 1}I", ends)
    rows = []
    for i, name in enumerate(decoded):
        end_index, flags = struct.unpack_from("<HH", starts, 4 * (count + 1) + i * 4)
        rows.append(dict(name=name, beginCp=start_cps[i], endCpExclusive=end_cps[end_index], flags=flags, endIndex=end_index))
    return rows, start_cps[-1], end_cps[-1]


@pytest.mark.parametrize("table_size,appended", [(4096, 1), (4097, 0)])
def test_prepared_copy_only_changes_fib_bookmarks_table_append_and_allocation(tmp_path, table_size, appended):
    source, fields, old_streams, _ = fixture_file(tmp_path, table_size=table_size)
    original = source.read_bytes()
    out = tmp_path / "prepared.doc"
    result = prepare_field_bookmarks(source, out, fields)
    assert result["schema"] == "doc-field-bookmarks-v1" and result["status"] == "prepared"
    assert result["allocation"]["appendedSectors"] == appended
    assert result["preparedSha256"] == sha256(out.read_bytes()).hexdigest()
    assert source.read_bytes() == original
    new_streams = streams_from(out)
    assert set(new_streams) == set(old_streams)
    assert new_streams["0Table"].startswith(old_streams["0Table"])
    diff = [i for i, (a, b) in enumerate(zip(old_streams["WordDocument"], new_streams["WordDocument"])) if a != b]
    assert diff and all(any(154 + pair * 8 <= i < 154 + (pair + 1) * 8 for pair in (21, 22, 23)) for i in diff)
    assert all(new_streams[p] == data for p, data in old_streams.items() if p not in ("WordDocument", "0Table"))
    rows, a, b = read_bookmarks(new_streams)
    marker = result["mapping"][0]
    assert rows == [dict(name=marker["name"], beginCp=fields[0]["beginCp"], endCpExclusive=fields[0]["endCp"] + 1, flags=0x4000, endIndex=0)]
    assert a == b == struct.unpack_from("<I", old_streams["WordDocument"], 76)[0] + 1
    assert set(marker) == {"name", "beginCp", "endCpExclusive", "fieldSourceId", "streamSha256", "storagePath"}


def test_old_crossing_empty_tied_and_nonzero_flags_bookmarks_are_preserved(tmp_path):
    text = "abcdefgh\x13 EMBED Equation.3 \x14\x01\x15\r"
    old = [("rangeA", 1, 6, 0x4012), ("rangeB", 1, 4, 0x0007), ("_empty", 3, 3, 0x4000), ("endTieA", 2, 6, 0, 0), ("endTieB", 4, 6, 0x4000, 1)]
    source, fields, before, _ = fixture_file(tmp_path, bookmarks=old, text=text)
    result = prepare_field_bookmarks(source, tmp_path / "prepared.doc", fields)
    assert result["changed"]
    rows, _, _ = read_bookmarks(streams_from(tmp_path / "prepared.doc"))
    original_rows, _, _ = read_bookmarks(before)
    preserved = [r for r in rows if r["name"] in {r[0] for r in old}]
    assert [(r["name"], r["beginCp"], r["endCpExclusive"], r["flags"]) for r in preserved] == [(r["name"], r["beginCp"], r["endCpExclusive"], r["flags"]) for r in original_rows]
    for cp in {r["endCpExclusive"] for r in original_rows}:
        assert [r["name"] for r in sorted(preserved, key=lambda r: r["endIndex"]) if r["endCpExclusive"] == cp] == [r["name"] for r in sorted(original_rows, key=lambda r: r["endIndex"]) if r["endCpExclusive"] == cp]


def test_candidate_boundary_tie_is_skipped_without_reordering_old_bookmarks(tmp_path):
    source, fields, _, _ = fixture_file(tmp_path, bookmarks=[("sameStart", 0, 2, 0x4000)])
    out = tmp_path / "prepared.doc"
    original = source.read_bytes()
    result = prepare_field_bookmarks(source, out, fields)
    assert not result["changed"] and result["status"] == "not-needed"
    assert result["diagnostics"][-1]["code"] == "DOC_BOOKMARK_ENDPOINT_TIE"
    assert not out.exists() and source.read_bytes() == original


@pytest.mark.parametrize("mutation", ["fPub", "column", "duplicate-end-index", "sentinel", "cbExtra", "duplicate-name", "name-length", "count", "mixed-empty"])
def test_unsupported_or_malformed_bookmarks_refuse_whole_preparation(tmp_path, mutation):
    source, fields, _, chains = fixture_file(tmp_path, bookmarks=[("a", 1, 3, 0), ("b", 2, 4, 0)], text="abcdef\x13 EMBED Equation.3 \x14\x01\x15\r")
    data = bytearray(source.read_bytes())
    streams = streams_from(source)
    word, table = bytearray(streams["WordDocument"]), bytearray(streams["0Table"])
    pairs = {i: struct.unpack_from("<II", word, 154 + i * 8) for i in (21, 22, 23)}
    if mutation in ("fPub", "column"):
        struct.pack_into("<H", table, pairs[22][0] + 12 + 2, 0x80 if mutation == "fPub" else 0x8201)
    elif mutation == "duplicate-end-index":
        struct.pack_into("<H", table, pairs[22][0] + 16, 0)
    elif mutation == "sentinel":
        struct.pack_into("<I", table, pairs[23][0] + 8, 0x7FFFFFFF)
    elif mutation == "cbExtra":
        struct.pack_into("<H", table, pairs[21][0] + 4, 2)
    elif mutation == "duplicate-name":
        table[pairs[21][0] + 12:pairs[21][0] + 14] = b"a\0"
    elif mutation == "name-length":
        struct.pack_into("<H", table, pairs[21][0] + 6, 0xFFFF)
    elif mutation == "count":
        struct.pack_into("<H", table, pairs[21][0] + 2, 0xFFFF)
    else:
        struct.pack_into("<I", word, 154 + 23 * 8 + 4, 0)
    for name, payload in (("WordDocument", word), ("0Table", table)):
        for i, sec in enumerate(chains[name]):
            data[(sec + 1) * 512:(sec + 2) * 512] = payload[i * 512:(i + 1) * 512]
    source.write_bytes(data)
    digest = sha256(data).hexdigest()
    for field in fields:
        field["originalSha256"] = digest
    out = tmp_path / "prepared.doc"
    result = prepare_field_bookmarks(source, out, fields)
    assert not result["changed"] and result["status"] == "unavailable" and result["diagnostics"]
    assert not out.exists() and source.read_bytes() == data


@pytest.mark.parametrize("mutation", ["fat-cycle", "stream-alias", "directory-cycle", "mini-fat-alias", "external-difat", "wrong-version", "out-of-file-chain", "fat-orphan"])
def test_malicious_or_unsupported_cfb_allocation_graph_cannot_be_written(tmp_path, mutation):
    source, fields, _, chains = fixture_file(tmp_path)
    data = bytearray(source.read_bytes())
    if mutation == "fat-cycle":
        struct.pack_into("<I", data, 512 + chains["0Table"][-1] * 4, chains["0Table"][0])
    elif mutation == "stream-alias":
        struct.pack_into("<I", data, 1024 + 2 * 128 + 116, chains["WordDocument"][0])
    elif mutation == "directory-cycle":
        struct.pack_into("<I", data, 1024 + 3 * 128 + 68, 3)
    elif mutation == "mini-fat-alias":
        struct.pack_into("<II", data, 60, chains["WordDocument"][0], 8)
    elif mutation == "external-difat":
        struct.pack_into("<II", data, 68, 1, 1)
    elif mutation == "wrong-version":
        struct.pack_into("<H", data, 26, 4)
    elif mutation == "out-of-file-chain":
        struct.pack_into("<I", data, 512 + chains["0Table"][-1] * 4, 1000)
    else:
        struct.pack_into("<I", data, 512 + 100 * 4, END)
    source.write_bytes(data)
    for field in fields:
        field["originalSha256"] = sha256(data).hexdigest()
    out = tmp_path / "prepared.doc"
    result = prepare_field_bookmarks(source, out, fields)
    assert not result["changed"] and result["diagnostics"] and not out.exists()
    assert source.read_bytes() == data


@pytest.mark.parametrize("config", [{"maxInputBytes": 1}, {"maxWordBookmarkAppendBytes": 1}, {"maxWordBookmarkPreparedBytes": 1}, {"maxWordBookmarkAppendSectors": 0}, {"maxWordBookmarks": 0}, {"maxWordBookmarkEquationTotalBytes": 1}, {"maxWordBookmarkFieldCandidates": 0}, {"maxWordTextPieces": 0}, {"maxWordBookmarkPathCharacters": 1}])
def test_input_output_and_work_budgets_refuse_without_creating_copy(tmp_path, config):
    source, fields, _, _ = fixture_file(tmp_path)
    original = source.read_bytes()
    out = tmp_path / "prepared.doc"
    result = prepare_field_bookmarks(source, out, fields, config)
    assert not result["changed"] and result["diagnostics"] and not out.exists()
    assert source.read_bytes() == original


def test_exhausted_fat_capacity_is_extended_with_a_new_fat_sector(tmp_path):
    source, fields, old_streams, chains = fixture_file(tmp_path, physical_sectors=128)
    original = source.read_bytes()
    assert len(original) // 512 - 1 == 128
    out = tmp_path / "prepared.doc"
    result = prepare_field_bookmarks(source, out, fields)
    assert result["changed"] and result["status"] == "prepared"
    assert result["allocation"]["appendedSectors"] == 1
    assert result["allocation"]["appendedFatSectors"] == 1 and result["allocation"]["appendedDifatSectors"] == 0
    assert source.read_bytes() == original
    prepared = out.read_bytes()
    assert len(prepared) == len(original) + 2 * 512
    assert struct.unpack_from("<I", prepared, 44)[0] == 2
    assert struct.unpack_from("<I", prepared, 68)[0] == END and struct.unpack_from("<I", prepared, 72)[0] == 0
    difat = struct.unpack_from("<109I", prepared, 76)
    assert difat[:2] == (0, 129) and set(difat[2:]) == {FREE}
    new_fat = struct.unpack("<128I", prepared[130 * 512:131 * 512])
    assert new_fat[0] == END and new_fat[1] == FAT and set(new_fat[2:]) == {FREE}
    assert struct.unpack_from("<I", prepared, 512 + chains["0Table"][-1] * 4)[0] == 128
    after = streams_from(out)
    assert set(after) == set(old_streams)
    assert after["0Table"].startswith(old_streams["0Table"])
    assert all(after[path] == data for path, data in old_streams.items() if path not in ("WordDocument", "0Table"))
    rows, _, _ = read_bookmarks(after)
    assert [r["beginCp"] for r in rows] == [f["beginCp"] for f in fields]


def test_external_difat_document_round_trips_with_every_stream_preserved(tmp_path):
    source, fields, old_streams, _, counts = large_fixture_file(tmp_path, extra_bytes=7_100_000)
    assert counts["fatSectors"] > 109 and counts["difatSectors"] == 1
    original = source.read_bytes()
    out = tmp_path / "prepared.doc"
    result = prepare_field_bookmarks(source, out, fields)
    assert result["changed"] and result["status"] == "prepared"
    assert result["allocation"]["appendedSectors"] == 1
    assert result["allocation"]["appendedFatSectors"] == 0 and result["allocation"]["appendedDifatSectors"] == 0
    assert source.read_bytes() == original
    after = streams_from(out)
    assert set(after) == set(old_streams)
    assert after["0Table"].startswith(old_streams["0Table"])
    assert all(after[path] == data for path, data in old_streams.items() if path not in ("WordDocument", "0Table"))
    assert after["Extra"] == old_streams["Extra"]
    rows, _, _ = read_bookmarks(after)
    assert [r["beginCp"] for r in rows] == [f["beginCp"] for f in fields]


def test_first_difat_sector_is_created_for_a_full_header_only_fat(tmp_path):
    source, fields, old_streams, _, counts = large_fixture_file(tmp_path, extra_bytes=7_074_304, exact_fat=True)
    assert counts["fatSectors"] == 109 and counts["difatSectors"] == 0
    assert counts["sectors"] == 128 * counts["fatSectors"]
    original = source.read_bytes()
    old_sectors = len(original) // 512 - 1
    assert struct.unpack_from("<I", original, 68)[0] == END and struct.unpack_from("<I", original, 72)[0] == 0
    out = tmp_path / "prepared.doc"
    result = prepare_field_bookmarks(source, out, fields)
    assert result["changed"] and result["status"] == "prepared"
    assert result["allocation"]["appendedFatSectors"] == 1 and result["allocation"]["appendedDifatSectors"] == 1
    prepared = out.read_bytes()
    assert source.read_bytes() == original
    assert len(prepared) == len(original) + 3 * 512
    assert struct.unpack_from("<I", prepared, 44)[0] == 110
    assert struct.unpack_from("<I", prepared, 68)[0] == old_sectors + 2
    assert struct.unpack_from("<I", prepared, 72)[0] == 1
    assert FREE not in struct.unpack_from("<109I", prepared, 76)[:109]
    slots = struct.unpack("<128I", prepared[(old_sectors + 3) * 512:(old_sectors + 4) * 512])
    assert slots[0] == old_sectors + 1 and slots[-1] == END and set(slots[1:-1]) == {FREE}
    after = streams_from(out)
    assert set(after) == set(old_streams)
    assert after["0Table"].startswith(old_streams["0Table"])
    assert all(after[path] == data for path, data in old_streams.items() if path not in ("WordDocument", "0Table"))
    assert after["Extra"] == old_streams["Extra"]
    rows, _, _ = read_bookmarks(after)
    assert [r["beginCp"] for r in rows] == [f["beginCp"] for f in fields]


def test_fat_and_difat_growth_write_new_sectors_into_the_allocation_tables(tmp_path):
    source, fields, old_streams, _, counts = large_fixture_file(tmp_path, extra_bytes=15_331_840, exact_fat=True)
    assert counts["sectors"] == 128 * counts["fatSectors"]
    assert counts["difatSectors"] == 1
    original = source.read_bytes()
    old_sectors = len(original) // 512 - 1
    out = tmp_path / "prepared.doc"
    result = prepare_field_bookmarks(source, out, fields)
    assert result["changed"] and result["status"] == "prepared"
    assert result["allocation"]["appendedSectors"] == 1
    assert result["allocation"]["appendedFatSectors"] == 1 and result["allocation"]["appendedDifatSectors"] == 1
    prepared = out.read_bytes()
    assert source.read_bytes() == original
    assert len(prepared) == len(original) + 3 * 512
    assert struct.unpack_from("<I", prepared, 44)[0] == counts["fatSectors"] + 1
    assert struct.unpack_from("<I", prepared, 72)[0] == counts["difatSectors"] + 1
    first_difat = struct.unpack_from("<I", prepared, 68)[0]
    assert first_difat == struct.unpack_from("<I", original, 68)[0]
    new_fat_id, new_difat_id = old_sectors + 1, old_sectors + 2
    assert struct.unpack_from("<I", prepared, (first_difat + 1) * 512 + 127 * 4)[0] == new_difat_id
    slots = struct.unpack("<128I", prepared[(new_difat_id + 1) * 512:(new_difat_id + 2) * 512])
    assert slots[0] == new_fat_id and slots[-1] == END and set(slots[1:-1]) == {FREE}
    fat_page = struct.unpack("<128I", prepared[(new_fat_id + 1) * 512:(new_fat_id + 2) * 512])
    assert fat_page[:2] == (END, FAT) and fat_page[2] == DIFSECT and set(fat_page[3:]) == {FREE}
    after = streams_from(out)
    assert set(after) == set(old_streams)
    assert after["0Table"].startswith(old_streams["0Table"])
    assert all(after[path] == data for path, data in old_streams.items() if path not in ("WordDocument", "0Table"))
    assert after["Extra"] == old_streams["Extra"]
    rows, _, _ = read_bookmarks(after)
    assert [r["beginCp"] for r in rows] == [f["beginCp"] for f in fields]


def test_bookmark_equation_total_default_is_document_scale():
    from dsh_document_worker.word_binary_bookmarks import DEFAULT_MAX_BOOKMARK_EQUATION_TOTAL_BYTES
    assert DEFAULT_MAX_BOOKMARK_EQUATION_TOTAL_BYTES == 128 * 1024**2


def test_cumulative_equation_budget_degrades_only_overflowing_candidates(tmp_path):
    source, fields, _, _ = fixture_file(tmp_path, two_fields=True, storages=(700, 701))
    assert [field["storagePath"] for field in fields] == ["ObjectPool/_700", "ObjectPool/_701"]
    original = source.read_bytes()
    out = tmp_path / "prepared.doc"
    result = prepare_field_bookmarks(source, out, fields, {"maxWordBookmarkEquationTotalBytes": 4096})
    assert result["changed"] and result["status"] == "prepared"
    assert [marker["storagePath"] for marker in result["mapping"]] == ["ObjectPool/_700"]
    accounting = result["candidateAccounting"]
    assert (accounting["candidateCount"], accounting["degradedCandidateCount"]) == (2, 1)
    assert accounting["degradedEquationTotalBytes"] == 4096
    assert accounting["rejectedEquationStreamCandidateCount"] == 0
    diagnostic = result["diagnostics"][0]
    assert diagnostic["code"] == "DOC_BOOKMARK_EQUATION_TOTAL_DEGRADED"
    assert diagnostic["details"]["stream"] == "ObjectPool/_701/Equation Native"
    assert diagnostic["details"]["budgetKey"] == "maxWordBookmarkEquationTotalBytes"
    assert (diagnostic["details"]["limit"], diagnostic["details"]["consumedBytes"], diagnostic["details"]["streamBytes"]) == (4096, 4096, 4096)
    assert diagnostic["details"]["fieldSourceId"] == fields[1]["sourceId"]
    loss = result["knownLosses"][0]
    assert loss["code"] == "DOC_BOOKMARK_CANDIDATES_DEGRADED" and loss["knownLoss"] is True
    assert loss["details"]["annotatedCount"] == 1
    assert loss["details"]["reasons"] == {"DOC_BOOKMARK_EQUATION_TOTAL_DEGRADED": 1}
    assert source.read_bytes() == original
    rows, _, _ = read_bookmarks(streams_from(out))
    assert [row["beginCp"] for row in rows] == [fields[0]["beginCp"]]
    default = prepare_field_bookmarks(source, tmp_path / "default.doc", fields)
    assert [marker["storagePath"] for marker in default["mapping"]] == ["ObjectPool/_700", "ObjectPool/_701"]


def test_single_stream_equation_budget_rejects_only_that_candidate(tmp_path):
    source, fields, _, _ = fixture_file(tmp_path, two_fields=True, storages=(700, 701), native_sizes=(4096, 5120))
    out = tmp_path / "prepared.doc"
    result = prepare_field_bookmarks(source, out, fields, {"maxWordBookmarkEquationBytes": 4096})
    assert result["changed"] and result["status"] == "prepared"
    assert [marker["storagePath"] for marker in result["mapping"]] == ["ObjectPool/_700"]
    accounting = result["candidateAccounting"]
    assert (accounting["degradedCandidateCount"], accounting["rejectedEquationStreamCandidateCount"]) == (0, 1)
    assert accounting["degradedEquationTotalBytes"] == 0
    diagnostic = result["diagnostics"][0]
    assert diagnostic["code"] == "DOC_BOOKMARK_EQUATION_STREAM_REJECTED"
    assert diagnostic["details"]["stream"] == "ObjectPool/_701/Equation Native"
    assert (diagnostic["details"]["streamBytes"], diagnostic["details"]["limit"]) == (5120, 4096)
    loss = result["knownLosses"][0]
    assert loss["details"]["rejectedEquationStreamCandidateCount"] == 1 and loss["details"]["annotatedCount"] == 1
    rows, _, _ = read_bookmarks(streams_from(out))
    assert [row["beginCp"] for row in rows] == [fields[0]["beginCp"]]


def test_candidate_budget_truncates_in_source_order_with_known_loss(tmp_path):
    source, fields, _, _ = fixture_file(tmp_path, two_fields=True)
    out = tmp_path / "prepared.doc"
    result = prepare_field_bookmarks(source, out, fields, {"maxWordBookmarkFieldCandidates": 1})
    assert result["changed"] and result["status"] == "prepared"
    assert [marker["beginCp"] for marker in result["mapping"]] == [fields[0]["beginCp"]]
    accounting = result["candidateAccounting"]
    assert (accounting["candidateLimit"], accounting["suppliedFieldCount"], accounting["candidateCount"]) == (1, 2, 2)
    assert (accounting["consideredCandidateCount"], accounting["omittedCandidateCount"], accounting["degradedCandidateCount"]) == (1, 1, 0)
    loss = result["knownLosses"][0]
    assert loss["code"] == "DOC_BOOKMARK_CANDIDATES_TRUNCATED" and loss["knownLoss"] is True
    assert loss["details"] == dict(budgetKey="maxWordBookmarkFieldCandidates", limit=1, omittedCandidateCount=1)
    assert result["diagnostics"][0]["code"] == "DOC_BOOKMARK_CANDIDATES_TRUNCATED"
    rows, _, _ = read_bookmarks(streams_from(out))
    assert [row["beginCp"] for row in rows] == [fields[0]["beginCp"]]


def test_visibility_degradation_skips_candidates_without_failing_preparation(tmp_path):
    source, fields, _, _ = fixture_file(tmp_path, two_fields=True)
    original = source.read_bytes()
    out = tmp_path / "prepared.doc"
    result = prepare_field_bookmarks(source, out, fields, {"maxWordFieldVisibilityPages": 0})
    assert result["status"] == "not-needed" and not result["changed"] and not out.exists()
    assert source.read_bytes() == original
    assert result["candidateAccounting"]["degradedCandidateCount"] == 2
    assert result["candidateAccounting"]["candidateCount"] == 2
    assert [entry["code"] for entry in result["diagnostics"]] == ["DOC_BOOKMARK_ADMISSION_DEGRADED"] * 2
    loss = result["knownLosses"][0]
    assert loss["code"] == "DOC_BOOKMARK_CANDIDATES_DEGRADED" and loss["knownLoss"] is True
    assert loss["details"] == dict(degradedCandidateCount=2, rejectedEquationStreamCandidateCount=0,
                                   candidateCount=2, annotatedCount=0, reasons={"DOC_BOOKMARK_ADMISSION_DEGRADED": 2})


@pytest.mark.parametrize("change", ["source-hash", "field-cp", "stream-hash", "source-id", "missing-cp"])
def test_hash_or_field_evidence_cannot_be_reused_for_different_identity(tmp_path, change):
    source, fields, _, _ = fixture_file(tmp_path)
    if change == "source-hash":
        fields[0]["originalSha256"] = "0" * 64
    elif change == "field-cp":
        fields[0]["endCp"] += 1
    elif change == "stream-hash":
        fields[0]["equation"]["streamSha256"] = "0" * 64
    elif change == "source-id":
        fields[0]["sourceId"] = None
    else:
        fields[0]["beginCp"] = None
    out = tmp_path / "prepared.doc"
    result = prepare_field_bookmarks(source, out, fields)
    assert not result["changed"] and result["diagnostics"] and not out.exists()


def test_same_source_path_and_existing_output_are_never_overwritten(tmp_path):
    source, fields, _, _ = fixture_file(tmp_path)
    original = source.read_bytes()
    assert not prepare_field_bookmarks(source, source, fields)["changed"]
    out = tmp_path / "prepared.doc"
    out.write_bytes(b"user-owned-existing-output")
    assert not prepare_field_bookmarks(source, out, fields)["changed"]
    assert out.read_bytes() == b"user-owned-existing-output" and source.read_bytes() == original


def test_ineligible_or_non_picture_saved_result_does_not_receive_marker(tmp_path):
    source, fields, _, _ = fixture_file(tmp_path, text="\x13 EMBED Equation.3 \x14result\x15\r")
    out = tmp_path / "prepared.doc"
    result = prepare_field_bookmarks(source, out, fields)
    assert result["status"] == "not-needed" and not result["changed"] and not out.exists()
    source, fields, _, _ = fixture_file(tmp_path)
    for change in ("admission", "diagnostic", "coverage"):
        selected = deepcopy(fields)
        if change == "admission":
            selected[0]["currentViewAdmission"] = "not-established"
        elif change == "diagnostic":
            selected[0]["equation"]["diagnostics"] = [{"code": "partial"}]
        else:
            selected[0]["equation"]["sourceCoverage"] = "partial"
        result = prepare_field_bookmarks(source, out, selected)
        assert result["status"] == "not-needed" and not out.exists()


def test_real_doc_preparation_appends_sectors_without_mutating_any_other_stream(tmp_path):
    baseline = corpus_evidence("DSH_DOCUMENT_LEGACY_EQUATION_EVIDENCE")
    if baseline is None:
        pytest.skip("Optional private real DOC evidence is unavailable")
    source = Path(baseline["source"])
    if not source.exists():
        pytest.skip("Optional private real DOC is unavailable")
    from dsh_document_worker.word_protocol import legacy_inventory
    original = source.read_bytes()
    old_streams = streams_from(source)
    inventory = legacy_inventory(source, {})
    out = tmp_path / "prepared.doc"
    result = prepare_field_bookmarks(source, out, inventory["fieldEvidence"]["entries"], expected_sha256=inventory["originalSha256"])
    assert result["changed"] and result["allocation"]["appendedSectors"] > 0
    assert result["originalSha256"] == baseline["sourceSha256"]
    bound = {m["beginCp"]: m for m in result["mapping"]}
    for target in baseline["equations"]:
        assert bound[target["beginCp"]]["streamSha256"] == target["originalEvidence"]["equationStreamSha256"]
    after = streams_from(out)
    assert set(after) == set(old_streams)
    assert after["1Table"].startswith(old_streams["1Table"])
    assert all(after[path] == data for path, data in old_streams.items() if path not in ("WordDocument", "1Table"))
    assert source.read_bytes() == original


def test_same_storage_occurrences_have_independent_hash_bookmarks(tmp_path):
    source, fields, _, _ = fixture_file(tmp_path, two_fields=True)
    result = prepare_field_bookmarks(source, tmp_path / "prepared.doc", fields)
    assert result["changed"] and len(result["mapping"]) == 2
    assert len({m["name"] for m in result["mapping"]}) == 2
    assert len({m["storagePath"] for m in result["mapping"]}) == 1
    assert [m["fieldSourceId"] for m in result["mapping"]] == [f["sourceId"] for f in fields]


def test_one_endpoint_tie_does_not_block_other_eligible_fields(tmp_path):
    source, fields, _, _ = fixture_file(tmp_path, bookmarks=[("startTie", 0, 1, 0)], two_fields=True)
    result = prepare_field_bookmarks(source, tmp_path / "prepared.doc", fields)
    assert result["changed"] and len(result["mapping"]) == 1
    assert result["mapping"][0]["fieldSourceId"] == fields[1]["sourceId"]
    assert result["diagnostics"][0]["details"]["fieldSourceId"] == fields[0]["sourceId"]


def test_every_changed_original_physical_byte_is_in_an_allowed_region(tmp_path):
    source, fields, old_streams, chains = fixture_file(tmp_path)
    original = source.read_bytes()
    out = tmp_path / "prepared.doc"
    result = prepare_field_bookmarks(source, out, fields)
    assert result["changed"]
    prepared, allowed = out.read_bytes(), set()
    for pair in (21, 22, 23):
        for offset in range(154 + pair * 8, 154 + (pair + 1) * 8):
            allowed.add((chains["WordDocument"][offset // 512] + 1) * 512 + offset % 512)
    allowed.update(range(1024 + 2 * 128 + 120, 1024 + 2 * 128 + 128))
    allocated = list(range(len(original) // 512 - 1, len(prepared) // 512 - 1))
    for sector in [chains["0Table"][-1], *allocated]:
        allowed.update(range(512 + sector * 4, 512 + sector * 4 + 4))
    assert all(i in allowed for i, (a, b) in enumerate(zip(original, prepared)) if a != b)
    assert prepared[:512] == original[:512]
    assert streams_from(out)["Extra"] == old_streams["Extra"]


def test_existing_mini_stream_and_minifat_data_are_preserved(tmp_path):
    source, fields, _, chains = fixture_file(tmp_path)
    data = bytearray(source.read_bytes())
    old_sectors = len(data) // 512 - 1
    data.extend(b"\0" * 1024)
    for sector in chains["Extra"]:
        struct.pack_into("<I", data, 512 + 4 * sector, FREE)
    struct.pack_into("<I", data, 512 + old_sectors * 4, END)
    struct.pack_into("<I", data, 512 + (old_sectors + 1) * 4, END)
    struct.pack_into("<II", data, 60, old_sectors + 1, 1)
    struct.pack_into("<IQ", data, 1024 + 116, old_sectors, 64)
    struct.pack_into("<IQ", data, 1024 + 4 * 128 + 116, 0, 11)
    data[(old_sectors + 1) * 512:(old_sectors + 1) * 512 + 11] = b"mini-source"
    struct.pack_into("<128I", data, (old_sectors + 2) * 512, END, *([FREE] * 127))
    source.write_bytes(data)
    for field in fields:
        field["originalSha256"] = sha256(data).hexdigest()
    before = streams_from(source)
    assert before["Extra"] == b"mini-source"
    out = tmp_path / "prepared.doc"
    result = prepare_field_bookmarks(source, out, fields)
    assert result["changed"]
    after = streams_from(out)
    assert after["Extra"] == before["Extra"]
    assert out.read_bytes()[(old_sectors + 1) * 512:(old_sectors + 3) * 512] == data[(old_sectors + 1) * 512:(old_sectors + 3) * 512]


def test_output_is_deterministic_for_source_identity_not_field_list_order(tmp_path):
    source, fields, _, _ = fixture_file(tmp_path, two_fields=True)
    a = prepare_field_bookmarks(source, tmp_path / "a.doc", fields)
    b = prepare_field_bookmarks(source, tmp_path / "b.doc", list(reversed(fields)))
    assert a["changed"] and b["changed"]
    assert a["mapping"] == b["mapping"] and a["preparedSha256"] == b["preparedSha256"]


@pytest.mark.parametrize("same_id", [True, False])
def test_duplicate_field_occurrence_is_rejected_even_with_different_source_id(tmp_path, same_id):
    source, fields, _, _ = fixture_file(tmp_path)
    duplicate = deepcopy(fields[0])
    if not same_id:
        duplicate["sourceId"] = "other-label-for-same-cp"
    out = tmp_path / "prepared.doc"
    result = prepare_field_bookmarks(source, out, [*fields, duplicate])
    assert not result["changed"] and result["diagnostics"][-1]["code"] == "DOC_BOOKMARK_FIELD_INVALID" and not out.exists()


def test_marker_name_collision_is_case_insensitive_without_name_guessing(tmp_path, monkeypatch):
    source, fields, _, _ = fixture_file(tmp_path, bookmarks=[("DSHeQ_" + "A" * 24, 1, 3, 0)])
    real_sha = sha256

    class IdentityDigest:
        def hexdigest(self):
            return "a" * 64

    monkeypatch.setattr(bookmark_module, "sha256", lambda value: IdentityDigest() if value.startswith(b'{"beginCp":') else real_sha(value))
    out = tmp_path / "prepared.doc"
    result = prepare_field_bookmarks(source, out, fields)
    assert not result["changed"] and result["diagnostics"][-1]["code"] == "DOC_BOOKMARK_NAME_COLLISION" and not out.exists()


def test_write_failure_removes_only_its_own_partial_output(tmp_path, monkeypatch):
    source, fields, _, _ = fixture_file(tmp_path)
    original = source.read_bytes()
    out = tmp_path / "prepared.doc"
    real_open = Path.open

    class FailedWriter:
        def __init__(self, handle):
            self.handle = handle

        def __enter__(self):
            return self

        def __exit__(self, *args):
            self.handle.close()

        def write(self, payload):
            self.handle.write(payload[:16])
            raise OSError("synthetic disk write failure")

    def open_path(path, *args, **kwargs):
        handle = real_open(path, *args, **kwargs)
        return FailedWriter(handle) if path == out and args == ("xb",) else handle

    monkeypatch.setattr(Path, "open", open_path)
    result = prepare_field_bookmarks(source, out, fields)
    assert result["status"] == "unavailable" and not result["changed"] and not out.exists()
    assert source.read_bytes() == original


@pytest.mark.parametrize("fields", [None, {}, [None], [{"originalSha256": []}]])
def test_malformed_evidence_is_unavailable_without_uncaught_type_errors(tmp_path, fields):
    source, _, _, _ = fixture_file(tmp_path)
    out = tmp_path / "prepared.doc"
    result = prepare_field_bookmarks(source, out, fields)
    assert not result["changed"] and result["diagnostics"] and not out.exists()


def test_live_piece_in_fib_patch_region_is_refused_even_outside_target_field(tmp_path):
    source, _, original_streams, _ = fixture_file(tmp_path)
    word, table = bytearray(original_streams["WordDocument"]), bytearray(original_streams["0Table"])
    total = struct.unpack_from("<I", word, 76)[0]
    struct.pack_into("<I", word, 76, total + 1)
    plc = struct.pack("<3I", 0, 1, total + 1) + struct.pack("<HIH", 0, 154 + 21 * 8, 0) + struct.pack("<HIH", 0, 2048, 0)
    clx = b"\x02" + struct.pack("<I", len(plc)) + plc
    struct.pack_into("<II", word, 154 + 33 * 8, len(table), len(clx))
    table.extend(clx)
    field_start, _ = struct.unpack_from("<II", word, 154 + 16 * 8)
    for i in range(4):
        value = struct.unpack_from("<I", table, field_start + i * 4)[0]
        struct.pack_into("<I", table, field_start + i * 4, value + 1)
    streams = {**original_streams, "WordDocument": bytes(word), "0Table": bytes(table)}
    payload, _ = cfb_bytes(streams)
    source.write_bytes(payload)
    parsed = read_pieces(word, table, {})
    with olefile.OleFileIO(source, write_mode=False) as ole:
        fields = read_equation_fields(ole, word, table, parsed)["entries"]
        apply_field_visibility(word, table, parsed, fields)
    assert fields[0]["mappingStatus"] == "mapped" and fields[0]["currentViewAdmission"] == "accepted"
    fields[0].update(sourceId="field-1", originalSha256=sha256(payload).hexdigest())
    out = tmp_path / "prepared.doc"
    result = prepare_field_bookmarks(source, out, fields)
    assert not result["changed"] and not out.exists() and source.read_bytes() == payload
    assert result["diagnostics"][-1]["code"] == "DOC_BOOKMARK_TEXT_OVERLAP"


def replace_directory_name(data, sid, name):
    encoded = (name + "\0").encode("utf-16le")
    assert len(encoded) <= 64
    start = 1024 + sid * 128
    data[start:start + 64] = encoded.ljust(64, b"\0")
    struct.pack_into("<H", data, start + 64, len(encoded))


def prepare_mutated_directory(tmp_path, mutation):
    source, fields, _, _ = fixture_file(tmp_path)
    data = bytearray(source.read_bytes())
    mutation(data)
    source.write_bytes(data)
    for field in fields:
        field["originalSha256"] = sha256(data).hexdigest()
    out = tmp_path / "prepared.doc"
    result = prepare_field_bookmarks(source, out, fields)
    assert source.read_bytes() == data
    return result, out, bytes(data)


def test_cfb_unicode_simple_uppercase_equivalent_siblings_are_not_unique(tmp_path):
    def duplicate(data):
        name = "Equat\u0131on Native"
        assert name.casefold() != "Equation Native".casefold()
        assert name.upper() == "Equation Native".upper()
        data[1024 + 7 * 128:1024 + 8 * 128] = directory(name, 1)
        struct.pack_into("<I", data, 1024 + 6 * 128 + 72, 7)
    result, out, _ = prepare_mutated_directory(tmp_path, duplicate)
    assert not result["changed"] and not out.exists()
    assert result["diagnostics"][-1]["code"] == "DOC_BOOKMARK_CFB_DIRECTORY_ORDER"


def test_unique_unicode_equivalent_native_stream_is_resolved_by_cfb_rules(tmp_path):
    result, out, data = prepare_mutated_directory(tmp_path, lambda data: replace_directory_name(data, 6, "Equat\u0131on Native"))
    assert result["changed"]
    assert out.read_bytes()[1024 + 6 * 128:1024 + 7 * 128] == data[1024 + 6 * 128:1024 + 7 * 128]


@pytest.mark.parametrize("descendant", [False, True])
def test_sibling_bst_order_checks_every_ancestor_bound(tmp_path, descendant):
    def bad_order(data):
        replace_directory_name(data, 4, "Z" * (11 if descendant else 13))
        if descendant:
            struct.pack_into("<II", data, 1024 + 2 * 128 + 68, FREE, 4)
    result, out, _ = prepare_mutated_directory(tmp_path, bad_order)
    assert not result["changed"] and not out.exists()
    assert result["diagnostics"][-1]["code"] == "DOC_BOOKMARK_CFB_DIRECTORY_ORDER"


def test_cfb_sort_compares_utf16_length_before_character_values(tmp_path):
    def length_first(data):
        data[1024 + 7 * 128:1024 + 8 * 128] = directory("Z", 1)
        struct.pack_into("<I", data, 1024 + 4 * 128 + 68, 7)
    result, out, data = prepare_mutated_directory(tmp_path, length_first)
    assert result["changed"]
    assert out.read_bytes()[1024 + 7 * 128:1024 + 8 * 128] == data[1024 + 7 * 128:1024 + 8 * 128]


def test_surrogate_units_are_not_uppercased_as_supplementary_scalars(tmp_path):
    def supplementary_names(data):
        replace_directory_name(data, 4, "\U00010400")
        data[1024 + 7 * 128:1024 + 8 * 128] = directory("\U00010428", 1)
        struct.pack_into("<I", data, 1024 + 4 * 128 + 72, 7)
    result, out, data = prepare_mutated_directory(tmp_path, supplementary_names)
    assert result["changed"]
    for sid in (4, 7):
        assert out.read_bytes()[1024 + sid * 128:1024 + (sid + 1) * 128] == data[1024 + sid * 128:1024 + (sid + 1) * 128]


@pytest.mark.parametrize("name", ["\u1f80xtra", "\u1f88xtra", "Ma\u00dfe"])
def test_full_uppercase_expansion_keeps_a_valid_directory_entry(tmp_path, name):
    result, out, data = prepare_mutated_directory(tmp_path, lambda data: replace_directory_name(data, 4, name))
    assert result["changed"]
    assert out.read_bytes()[1024 + 4 * 128:1024 + 5 * 128] == data[1024 + 4 * 128:1024 + 5 * 128]


def test_full_uppercase_expansion_still_detects_simple_uppercase_duplicates(tmp_path):
    def duplicate(data):
        replace_directory_name(data, 4, "\u1f80xtra")
        data[1024 + 7 * 128:1024 + 8 * 128] = directory("\u1f88xtra", 1)
        struct.pack_into("<I", data, 1024 + 4 * 128 + 72, 7)

    result, out, _ = prepare_mutated_directory(tmp_path, duplicate)
    assert not result["changed"] and not out.exists()
    assert result["diagnostics"][-1]["code"] == "DOC_BOOKMARK_CFB_DIRECTORY_ORDER"


def test_consecutive_red_nodes_in_sibling_tree_are_rejected(tmp_path):
    result, out, _ = prepare_mutated_directory(tmp_path, lambda data: data.__setitem__(1024 + 2 * 128 + 67, 0))
    assert not result["changed"] and not out.exists()
    assert result["diagnostics"][-1]["code"] == "DOC_BOOKMARK_CFB_DIRECTORY_COLOR"


def test_all_black_tree_does_not_require_equal_black_heights(tmp_path):
    result, out, data = prepare_mutated_directory(tmp_path, lambda data: data.__setitem__(1024 + 4 * 128 + 67, 1))
    assert result["changed"]
    assert out.read_bytes()[1024 + 4 * 128 + 67] == data[1024 + 4 * 128 + 67] == 1


def cached_picture_file(tmp_path, *, hidden=False, png_payload=None):
    from test_word_binary_styles import quote_with_visibility
    from test_word_binary_pictures import picture
    fixture = quote_with_visibility(styles={2: {"char": b"\x3c\x08\x01"}} if hidden else None)
    container, word, table, _ = fixture
    data = container.streams["Data"]
    if png_payload is not None:
        data = data[:64] + picture(png_payload)[0]
    word.extend(b"\0" * (4096 - len(word)))
    table.extend(b"\0" * (4096 - len(table)))
    streams = {"WordDocument": bytes(word), "0Table": bytes(table),
               "Extra": data.ljust(4096, b"!"),
               "ObjectPool/_700/Equation Native": native("unused").ljust(4096, b"\0")}
    payload, chains = cfb_bytes(streams)
    payload = bytearray(payload)
    replace_directory_name(payload, 4, "Data")
    source = tmp_path / "cached-picture.doc"
    source.write_bytes(payload)
    original_hash = sha256(payload).hexdigest()
    with olefile.OleFileIO(source, write_mode=False, raise_defects=olefile.DEFECT_INCORRECT) as ole:
        parsed = read_pieces(word, table, {})
        inventory = read_equation_fields(ole, word, table, parsed)
        assert not inventory["issues"]
        fields = inventory["entries"]
        visibility_issues = apply_field_visibility(word, table, parsed, fields)
        assert not visibility_issues
    assert len(fields) == 1 and fields[0]["mappingStatus"] == "mapped"
    assert fields[0]["currentViewAdmission"] == ("excluded" if hidden else "accepted")
    fields[0].update(originalSha256=original_hash, sourceId="source-cached-picture-1")
    return source, fields, streams_from(source), chains


def test_cached_picture_bookmark_is_reverified_and_preserves_exact_data_stream(tmp_path):
    source, fields, before, _ = cached_picture_file(tmp_path)
    original = source.read_bytes()
    field = fields[0]
    out = tmp_path / "prepared-picture.doc"
    result = prepare_field_bookmarks(source, out, fields, expected_sha256=sha256(original).hexdigest())
    assert result["status"] == "prepared" and result["changed"]
    assert source.read_bytes() == original
    after = streams_from(out)
    assert set(after) == set(before)
    assert after["Data"] == before["Data"]
    assert all(after[path] == value for path, value in before.items() if path not in ("WordDocument", "0Table"))
    assert after["0Table"].startswith(before["0Table"])
    word_changes = [i for i, (a, b) in enumerate(zip(before["WordDocument"], after["WordDocument"])) if a != b]
    assert word_changes and all(any(154 + pair * 8 <= i < 154 + (pair + 1) * 8 for pair in (21, 22, 23)) for i in word_changes)
    marker = result["mapping"][0]
    assert set(marker) == {"name", "beginCp", "endCpExclusive", "fieldSourceId", "sourceKind", "pictureSha256", "picLocation"}
    assert marker["name"].startswith("dshPic_")
    assert marker["sourceKind"] == "cached-picture"
    assert marker["pictureSha256"] == field["picture"]["sha256"]
    assert marker["picLocation"] == 64 and field["storagePath"] is None
    rows, sentinel_a, sentinel_b = read_bookmarks(after)
    assert rows == [dict(name=marker["name"], beginCp=field["beginCp"], endCpExclusive=field["endCp"] + 1, flags=0x4000, endIndex=0)]
    assert sentinel_a == sentinel_b == struct.unpack_from("<I", before["WordDocument"], 76)[0] + 1
    with olefile.OleFileIO(out, write_mode=False) as ole:
        parsed = read_pieces(after["WordDocument"], after["0Table"], {})
        current = read_equation_fields(ole, after["WordDocument"], after["0Table"], parsed)["entries"]
        assert not apply_field_visibility(after["WordDocument"], after["0Table"], parsed, current)
    assert current[0]["currentViewAdmission"] == "accepted"
    assert current[0]["picture"] == field["picture"]
    assert [current[0][key] for key in ("beginCp", "separatorCp", "endCp")] == [field[key] for key in ("beginCp", "separatorCp", "endCp")]


@pytest.mark.parametrize("mutation,code", [
    ("hash", "DOC_BOOKMARK_PICTURE_MISMATCH"),
    ("offset", "DOC_BOOKMARK_PICTURE_MISMATCH"),
    ("role-property", "DOC_BOOKMARK_PICTURE_MISMATCH"),
    ("role-range", "DOC_BOOKMARK_PICTURE_MISMATCH"),
    ("payload", "DOC_BOOKMARK_PICTURE_MISMATCH"),
    ("width", "DOC_BOOKMARK_PICTURE_MISMATCH"),
    ("cp", "DOC_BOOKMARK_FIELD_MISMATCH"),
    ("separator", "DOC_BOOKMARK_FIELD_MISMATCH"),
    ("source", "DOC_BOOKMARK_SOURCE_HASH_MISMATCH"),
    ("source-id", "DOC_BOOKMARK_FIELD_INVALID"),
])
def test_tampered_cached_picture_identity_cannot_create_bookmark(tmp_path, mutation, code):
    source, fields, _, _ = cached_picture_file(tmp_path)
    original = source.read_bytes()
    field, picture = fields[0], fields[0]["picture"]
    if mutation == "hash":
        picture["sha256"] = "0" * 64
    elif mutation == "offset":
        picture["provenance"]["picLocation"] += 1
    elif mutation == "role-property":
        picture["provenance"]["displayRole"]["properties"][0]["propertyId"] = 0x010F
    elif mutation == "role-range":
        picture["provenance"]["displayRole"]["properties"][0]["propertyRange"]["offset"] += 1
    elif mutation == "payload":
        picture["payloadBase64"] = "AAAA"
    elif mutation == "width":
        picture["width"] += 1
    elif mutation == "cp":
        field["endCp"] += 1
    elif mutation == "separator":
        field["separatorCp"] += 1
    elif mutation == "source":
        field["originalSha256"] = "0" * 64
    else:
        field["sourceId"] = None
    out = tmp_path / "rejected-picture.doc"
    result = prepare_field_bookmarks(source, out, fields)
    assert not result["changed"] and not out.exists()
    assert result["diagnostics"][-1]["code"] == code
    assert source.read_bytes() == original


@pytest.mark.parametrize("mutation", ["unknown-role", "other-role", "hidden", "unknown-admission", "unmapped"])
def test_ineligible_cached_picture_evidence_is_not_annotated(tmp_path, mutation):
    source, fields, _, _ = cached_picture_file(tmp_path)
    original = source.read_bytes()
    field = fields[0]
    if mutation == "unknown-role":
        field["picture"]["provenance"]["displayRole"]["status"] = "unverified"
    elif mutation == "other-role":
        field["picture"]["provenance"]["displayRole"]["role"] = "print-only"
    elif mutation == "hidden":
        field["currentViewAdmission"] = "excluded"
    elif mutation == "unknown-admission":
        field["currentViewAdmission"] = "not-established"
    else:
        field["mappingStatus"] = "unmapped"
    out = tmp_path / "ineligible-picture.doc"
    result = prepare_field_bookmarks(source, out, fields)
    assert result["status"] == "not-needed" and not result["changed"] and not out.exists()
    assert source.read_bytes() == original


def test_forged_accepted_picture_cannot_override_fresh_hidden_source_proof(tmp_path):
    source, fields, _, _ = cached_picture_file(tmp_path, hidden=True)
    original = source.read_bytes()
    fields[0].update(currentViewAdmission="accepted", currentViewVisibility="visible")
    fields[0]["visibilityEvidence"].update(status="accepted", currentViewVisibility="visible", excludedBy=[])
    out = tmp_path / "forged-visible.doc"
    result = prepare_field_bookmarks(source, out, fields)
    assert not result["changed"] and not out.exists()
    assert result["diagnostics"][-1]["code"] == "DOC_BOOKMARK_FIELD_MISMATCH"
    assert source.read_bytes() == original


def test_stale_cached_png_is_rejected_after_source_has_a_different_valid_png(tmp_path):
    from test_word_binary_pictures import png
    first, second = tmp_path / "first", tmp_path / "second"
    first.mkdir()
    second.mkdir()
    _, stale_fields, _, _ = cached_picture_file(first)
    alternate = png(raw=(b"\0" + b"\xaa\xbb\xcc" * 2) * 3)
    source, fresh_fields, _, _ = cached_picture_file(second, png_payload=alternate)
    assert stale_fields[0]["picture"]["sha256"] != fresh_fields[0]["picture"]["sha256"]
    stale_fields[0]["originalSha256"] = fresh_fields[0]["originalSha256"]
    original = source.read_bytes()
    out = tmp_path / "stale-asset.doc"
    result = prepare_field_bookmarks(source, out, stale_fields)
    assert not result["changed"] and not out.exists()
    assert result["diagnostics"][-1]["code"] == "DOC_BOOKMARK_PICTURE_MISMATCH"
    assert source.read_bytes() == original


def test_real_doc_cached_picture_markers_cover_only_freshly_accepted_source_pictures(tmp_path):
    evidence = corpus_evidence("DSH_DOCUMENT_LEGACY_PICTURE_EVIDENCE")
    digest = "963cbe6ae0fd7e4f73f86636a54a701801d336c4917867ccac3b959a6a949bdf"
    source = corpus_document("doc", 165888, digest)
    if source is None or evidence is None:
        pytest.skip("Optional private cached-picture DOC and evidence are unavailable")
    from dsh_document_worker.word_protocol import legacy_inventory
    original = source.read_bytes()
    documents = evidence["documents"]
    baseline = next((doc for doc in documents if doc.get("sourceSha256") == digest), None)
    assert baseline is not None and sha256(original).hexdigest() == baseline["sourceSha256"]
    inventory = legacy_inventory(source, {})
    fields = inventory["fieldEvidence"]["entries"]
    assert len(fields) == len(baseline["sourcePictureStructures"]) == 12
    expected = {picture["fieldBeginCp"]: picture for picture in baseline["sourcePictureStructures"]}
    for field in fields:
        assert field["picture"]["sha256"] == expected[field["beginCp"]]["embeddedBlip"]["sha256"]
    accepted = {field["beginCp"]: field for field in fields if field["currentViewAdmission"] == "accepted"}
    assert len(accepted) == 4
    before = streams_from(source)
    out = tmp_path / "real-cached-picture-prepared.doc"
    result = prepare_field_bookmarks(source, out, fields, expected_sha256=inventory["originalSha256"])
    assert result["changed"] and len(result["mapping"]) == 4
    assert {marker["beginCp"] for marker in result["mapping"]} == set(accepted)
    for marker in result["mapping"]:
        field = accepted[marker["beginCp"]]
        assert marker["name"].startswith("dshPic_")
        assert marker["pictureSha256"] == field["picture"]["sha256"]
        assert marker["picLocation"] == field["picture"]["provenance"]["picLocation"]
    after = streams_from(out)
    assert set(after) == set(before)
    assert after["1Table"].startswith(before["1Table"])
    assert all(after[path] == value for path, value in before.items() if path not in ("WordDocument", "1Table"))
    rows, _, _ = read_bookmarks({**after, "0Table": after["1Table"]})
    marker_rows = [row for row in rows if row["name"] in {marker["name"] for marker in result["mapping"]}]
    assert {row["beginCp"] for row in marker_rows} == set(accepted)
    assert all(row["endCpExclusive"] == accepted[row["beginCp"]]["endCp"] + 1 for row in marker_rows)
    assert source.read_bytes() == original
