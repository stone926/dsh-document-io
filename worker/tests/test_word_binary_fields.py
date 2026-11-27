from hashlib import sha256
from base64 import b64decode
from io import BytesIO
from pathlib import Path
import json
import struct

import pytest

from local_corpus import corpus_evidence
from word_fixture import word
from dsh_document_worker.word_binary import read_pieces
from dsh_document_worker.word_binary_fields import read_equation_fields


def native(text="x"):
    body = b"\x01\0" + b"".join(b"\x02\0\x82" + struct.pack("<H", ord(c)) for c in text) + b"\0\0"
    data = b"\x05\x01\x00\x06\x00DSMT6\x00\x00" + body
    header = bytearray(28)
    struct.pack_into("<H", header, 0, 28)
    struct.pack_into("<I", header, 8, len(data))
    return bytes(header) + data


class Container:
    def __init__(self, streams):
        self.streams, self.opened = streams, []

    def exists(self, name):
        return name in self.streams or any(p.startswith(name + "/") for p in self.streams)

    def get_type(self, name):
        return 2 if name in self.streams else 1 if self.exists(name) else 0

    def get_size(self, name):
        return len(self.streams[name])

    def openstream(self, name):
        self.opened.append(name)
        return BytesIO(self.streams[name])


def source(storage_ids=(700,), *, types=None, flags=None, field_bytes=None, text=None, sep_extra=b"", prm=0):
    if text is None:
        text = "".join("\x13 EMBED Equation.3 \x14\x01\x15" for _ in storage_ids)
    types = types or [0x3A] * len(storage_ids)
    controls = [(cp, ord(char)) for cp, char in enumerate(text) if ord(char) in (0x13, 0x14, 0x15)]
    rows, begin_index, end_index = [], 0, 0
    for cp, tag in controls:
        value = types[begin_index] if tag == 0x13 else (flags[end_index] if flags else 0x80) if tag == 0x15 else 0
        begin_index += tag == 0x13
        end_index += tag == 0x15
        rows.append(bytes((tag, value)))
    cp_values = [cp for cp, _ in controls] + [len(text) + 17]
    plc = struct.pack(f"<{len(cp_values)}I", *cp_values) + b"".join(rows) if field_bytes is None else field_bytes
    document, table = word([(text, False)], parts={16: plc})
    struct.pack_into("<I", document, 76, len(text))
    struct.pack_into("<H", table, 5 + 8 + 6, prm)
    fc_start = 2048
    page_number = (len(document) + 511) // 512
    document.extend(b"\0" * (page_number * 512 + 512 - len(document)))
    page = bytearray(512)
    run_count = len(text)
    assert run_count <= 101
    struct.pack_into(f"<{run_count + 1}I", page, 0, *range(fc_start, fc_start + 2 * (run_count + 1), 2))
    property_start = (4 * (run_count + 1) + run_count + 1) & ~1
    groups, locations, separator_index = {}, {}, 0
    for cp, char in enumerate(text):
        raw = b"\x55\x08\x01" if ord(char) in (0x13, 0x14, 0x15) else b""
        if ord(char) == 0x14:
            raw += b"\x0A\x08\x01\x56\x08\x01\x03\x6A" + struct.pack("<i", storage_ids[separator_index]) + sep_extra
            separator_index += 1
        if raw not in groups:
            assert property_start + 1 + len(raw) < 511
            groups[raw] = property_start // 2
            locations[raw] = property_start
            page[property_start] = len(raw)
            page[property_start + 1:property_start + 1 + len(raw)] = raw
            property_start = (property_start + 1 + len(raw) + 1) & ~1
        page[4 * (run_count + 1) + cp] = groups[raw]
    page[511] = run_count
    document[page_number * 512:(page_number + 1) * 512] = page
    bte = struct.pack("<III", fc_start, fc_start + len(text) * 2, page_number)
    struct.pack_into("<II", document, 154 + 12 * 8, len(table), len(bte))
    table.extend(bte)
    streams = {f"ObjectPool/_{number}/Equation Native": native(str(number)) for number in storage_ids}
    streams["ObjectPool/_999999/Equation Native"] = native("orphan")
    return Container(streams), document, table, dict(page=page_number, locations=locations, controls=controls)


def read(fixture, config=None, **options):
    ole, document, table, _ = fixture
    return read_equation_fields(ole, document, table, read_pieces(document, table, {}), config, **options)


def many_fields_fixture(count, storage=700, instruction=" EMBED Equation.3 ", per_page=30):
    text = ("\x13" + instruction + "\x14\x01\x15") * count + "\r"
    length, start = len(instruction) + 4, 2048
    stride = 2 * length
    controls = [(cp, ord(char)) for cp, char in enumerate(text) if ord(char) in (0x13, 0x14, 0x15)]
    rows = [bytes((tag, 0x3A if tag == 0x13 else 0x80 if tag == 0x15 else 0)) for _, tag in controls]
    plc = struct.pack(f"<{len(controls) + 1}I", *[cp for cp, _ in controls], len(text) + 17) + b"".join(rows)
    document, table = word([(text, False)], parts={16: plc})
    struct.pack_into("<I", document, 76, len(text))
    chunks = [b"\x55\x08\x01", b"\x55\x08\x01\x0A\x08\x01\x56\x08\x01\x03\x6A" + struct.pack("<i", storage)]
    edges = (0, 2 * (1 + len(instruction)), 2 * (2 + len(instruction)))
    pages = [(first, min(first + per_page, count)) for first in range(0, count, per_page)]
    first_page = (len(document) + 511) // 512
    document.extend(b"\0" * ((first_page + len(pages)) * 512 - len(document)))
    btes, fcs, pns = [], [], []
    for offset, (first, last) in enumerate(pages):
        ends = [start + field * stride + edge for field in range(first, last) for edge in edges]
        ends.append(start + last * stride)
        runs = 3 * (last - first)
        page = bytearray(512)
        struct.pack_into(f"<{len(ends)}I", page, 0, *ends)
        position = (4 * len(ends) + runs + 1) & ~1
        groups = {}
        for chunk in chunks:
            if chunk not in groups:
                groups[chunk] = position // 2
                page[position] = len(chunk)
                page[position + 1:position + 1 + len(chunk)] = chunk
                position = (position + 1 + len(chunk) + 1) & ~1
        for run in range(runs):
            page[4 * len(ends) + run] = groups[(chunks[0], chunks[1], chunks[0])[run % 3]]
        page[511] = runs
        assert position < 511
        document[(first_page + offset) * 512:(first_page + offset + 1) * 512] = page
        fcs.append(start + first * stride)
        pns.append(first_page + offset)
    fcs.append(start + count * stride)
    bte = struct.pack(f"<{len(fcs) + len(pns)}I", *fcs, *pns)
    struct.pack_into("<II", document, 154 + 12 * 8, len(table), len(bte))
    table.extend(bte)
    streams = {f"ObjectPool/_{storage}/Equation Native": native(str(storage))}
    return Container(streams), document, table, dict(pages=[first_page + offset for offset in range(len(pages))], fields=count)


def attach_cached_picture(fixture, *, cached_extra=b"", pic_location=64, field_type=35):
    from test_word_binary_pictures import picture
    ole, document, table, meta = fixture
    controls = meta["controls"]
    field_start, field_size = struct.unpack_from("<II", document, 154 + 16 * 8)
    field_count = (field_size - 4) // 6
    for index, (_, tag) in enumerate(controls):
        if tag == 0x13:
            table[field_start + (field_count + 1) * 4 + index * 2 + 1] = field_type
    page = bytearray(512)
    count = struct.unpack_from("<I", document, 76)[0]
    struct.pack_into(f"<{count + 1}I", page, 0, *range(2048, 2048 + 2 * (count + 1), 2))
    position = (4 * (count + 1) + count + 1) & ~1
    groups, locations = {}, {}
    cached_cps = {cp + 1 for cp, tag in controls if tag == 0x14}
    control_cps = {cp for cp, _ in controls}
    for cp in range(count):
        char = int.from_bytes(document[2048 + cp * 2:2050 + cp * 2], "little")
        raw = b"\x55\x08\x01" if cp in control_cps or char == 1 else b""
        if char == 1:
            raw += b"\x03\x6a" + struct.pack("<i", pic_location if cp in cached_cps else 0)
        if cp in cached_cps:
            raw += cached_extra
        if raw not in groups:
            assert position + 1 + len(raw) < 511
            groups[raw] = position // 2
            locations[raw] = position
            page[position] = len(raw)
            page[position + 1:position + 1 + len(raw)] = raw
            position = (position + 1 + len(raw) + 1) & ~1
        page[4 * (count + 1) + cp] = groups[raw]
    page[511] = count
    document[meta["page"] * 512:(meta["page"] + 1) * 512] = page
    meta["locations"] = locations
    ole.streams["Data"] = b"invalid instruction picture".ljust(64, b"!") + picture()[0]
    return fixture


def cached_picture_source(*, instruction=" QUOTE \x01 ", result="\x01", cached_extra=b"", field_type=35, flags=0x80):
    fixture = source(types=[field_type], text="\x13" + instruction + "\x14" + result + "\x15\r", flags=[flags])
    return attach_cached_picture(fixture, cached_extra=cached_extra, field_type=field_type)


def test_quote_cached_png_uses_result_cp_and_never_ole_storage_or_instruction_picture():
    from test_word_binary_pictures import png
    fixture = cached_picture_source()
    parsed = read(fixture)
    entry = parsed["entries"][0]
    assert not parsed["issues"]
    assert entry["sourceKind"] == "cached-picture" and entry["fieldTypeName"] == "QUOTE"
    assert entry["mappingStatus"] == "mapped"
    assert entry["storagePath"] is None and entry["equation"] is None
    assert entry["currentViewAdmission"] == "not-established"
    assert fixture[0].opened == ["Data"]
    asset = entry["picture"]
    assert asset["status"] == "ready" and asset["mediaType"] == "image/png"
    assert b64decode(asset["payloadBase64"], validate=True) == png()
    assert asset["sha256"] == sha256(png()).hexdigest()
    assert (asset["width"], asset["height"]) == (2, 3)
    assert asset["provenance"]["picLocation"] == 64
    assert asset["provenance"]["stream"] == "Data"
    role = asset["provenance"]["displayRole"]
    assert role["status"] == "verified" and role["role"] == "primary-display-pib"
    assert role["properties"][0]["propertyId"] == 0x0104
    assert role["properties"][0]["propertySource"] == "shapePrimaryOptions"
    assert role["properties"][0]["propertyRange"]["byteLength"] == 6
    assert entry["provenance"]["cachedPictureCharacter"]["cp"] == entry["cachedResultCpRange"][0]
    assert entry["instructionEvidence"]["text"] == " QUOTE \x01 "
    assert entry["instructionEvidence"]["semanticInterpretation"] == "none"
    json.dumps(parsed)


@pytest.mark.parametrize("extra", [b"\x55\x08\0", b"\x06\x08\x01", b"\x0a\x08\x01", b"\x56\x08\x01",
                                  b"\x55\x08\x80", b"\x06\x08\xff", b"\x33\x2a\0"])
def test_cached_picture_identity_rejects_binary_ole_and_unproved_special_state(extra):
    fixture = cached_picture_source(cached_extra=extra)
    parsed = read(fixture)
    assert parsed["entries"][0]["mappingStatus"] == "unmapped"
    assert parsed["entries"][0]["picture"] is None
    assert "Data" not in fixture[0].opened
    assert parsed["issues"]


@pytest.mark.parametrize("result", ["", "x", "\x01\x01", " \x01", "\x01 "])
def test_only_a_single_picture_character_saved_result_is_bound(result):
    parsed = read(cached_picture_source(result=result))
    assert parsed["entries"][0]["picture"] is None
    assert any(issue["code"] == "DOC_FIELD_PICTURE_RESULT_UNSUPPORTED" for issue in parsed["issues"])


@pytest.mark.parametrize("instruction,field_type", [(" INCLUDEPICTURE \x01 ", 35), (" QUOTE \x01 ", 36), (" QUOTED ", 35)])
def test_field_type_and_quote_keyword_are_both_required(instruction, field_type):
    fixture = cached_picture_source(instruction=instruction, field_type=field_type)
    assert read(fixture)["entries"][0]["picture"] is None
    assert fixture[0].opened == []


@pytest.mark.parametrize("config", [{"maxWordPictureDataBytes": 20}, {"maxWordFieldPictureTotalBytes": 100},
                                    {"maxWordFieldPictureResultBytes": 1}, {"maxWordFieldPictureInstructionCharacters": 3},
                                    {"maxWordPicturePixels": 1}])
def test_cached_picture_budget_failure_never_admits_partial_asset(config):
    parsed = read(cached_picture_source(), config)
    assert parsed["entries"][0]["mappingStatus"] == "unmapped"
    assert parsed["entries"][0]["picture"] is None
    assert any(issue["code"] == "DOC_FIELD_BUDGET_EXCEEDED" for issue in parsed["issues"])


def test_malformed_cached_png_retains_direct_cp_identity_diagnostic():
    fixture = cached_picture_source()
    fixture[0].streams["Data"] = fixture[0].streams["Data"][:-1]
    parsed = read(fixture)
    entry = parsed["entries"][0]
    assert entry["mappingStatus"] == "unmapped" and entry["picture"] is None
    assert "cachedPictureCharacter" in entry["provenance"]
    assert parsed["issues"][0]["code"] == "DOC_FIELD_PICTURE_INVALID"
    assert parsed["issues"][0]["details"]["stream"] == "Data"


@pytest.mark.parametrize("properties", [[], [0x010F], [0x0186], [0x01C5], [0x0585], [0x0104, 0x010F], [0x0104, 0x0104]])
def test_unique_asset_without_sole_display_pib_role_stays_evidence_only(properties):
    from test_word_binary_pictures import picture, record
    fixture = cached_picture_source()
    children = [record(0xF00A, 2, 75, b"\0" * 8),
                record(0xF00B, 3, len(properties), b"".join(struct.pack("<HI", value | 0xC000, 0xFFFFFFFF) for value in properties))]
    fixture[0].streams["Data"] = b"!" * 64 + picture(children=children)[0]
    result = read(fixture)
    entry = result["entries"][0]
    assert entry["picture"]["status"] == "ready"
    assert entry["picture"]["provenance"]["displayRole"]["status"] == "unverified"
    assert entry["mappingStatus"] == "unmapped"
    assert entry["currentViewAdmission"] == "not-established"
    assert result["issues"][0]["code"] == "DOC_FIELD_PICTURE_ROLE_UNVERIFIED"


def test_single_tertiary_pib_role_is_proved_by_its_exact_property_bytes():
    from test_word_binary_pictures import picture, record
    fixture = cached_picture_source()
    children = [record(0xF00A, 2, 75, b"\0" * 8), record(0xF00B, 3, 0, b""),
                record(0xF122, 3, 1, struct.pack("<HI", 0x8104, 0xFFFFFFFF))]
    fixture[0].streams["Data"] = b"!" * 64 + picture(children=children)[0]
    entry = read(fixture)["entries"][0]
    role = entry["picture"]["provenance"]["displayRole"]
    assert entry["mappingStatus"] == "mapped"
    assert role["properties"] == [dict(propertyId=0x0104, propertySource="shapeTertiaryOptions1",
        propertyRange=dict(offset=64 + 68 + 8 + 16 + 8 + 8, endExclusive=64 + 68 + 8 + 16 + 8 + 14, byteLength=6))]


def test_cross_table_duplicate_pib_is_not_treated_as_a_single_primary_picture():
    from test_word_binary_pictures import picture, record
    fixture = cached_picture_source()
    prop = struct.pack("<HI", 0x4104, 1)
    children = [record(0xF00A, 2, 75, b"\0" * 8), record(0xF00B, 3, 1, prop), record(0xF122, 3, 1, prop)]
    fixture[0].streams["Data"] = b"!" * 64 + picture(children=children)[0]
    entry = read(fixture)["entries"][0]
    assert entry["mappingStatus"] == "unmapped" and entry["picture"]["status"] == "ready"
    assert len(entry["picture"]["provenance"]["displayRole"]["properties"]) == 2


def test_repeated_picf_references_share_read_budget_but_bound_returned_output_independently():
    from test_word_binary_pictures import picture
    text = "\x13 QUOTE \x01 \x14\x01\x15" * 2 + "\r"
    fixture = attach_cached_picture(source((1, 2), text=text))
    result = read(fixture, {"maxWordFieldPictureTotalBytes": len(picture()[0])})
    assert all(entry["picture"]["status"] == "ready" for entry in result["entries"])
    assert fixture[0].opened == ["Data"]
    assert result["entries"][0]["picture"] is not result["entries"][1]["picture"]
    first_size = len(json.dumps(result["entries"][0]["picture"], ensure_ascii=False).encode("utf-8"))
    result = read(fixture, {"maxWordFieldPictureResultBytes": first_size})
    assert result["entries"][0]["picture"] is not None
    assert result["entries"][1]["picture"] is None


@pytest.mark.parametrize("value", [0, 1, 2, 4])
def test_picture_identity_allows_only_normative_font_substitution_categories(value):
    assert read(cached_picture_source(cached_extra=b"\x86\x2a" + bytes((value,))))["entries"][0]["picture"] is not None


@pytest.mark.parametrize("value", [3, 5, 255])
def test_invalid_font_substitution_category_is_not_ignored(value):
    assert read(cached_picture_source(cached_extra=b"\x86\x2a" + bytes((value,))))["entries"][0]["picture"] is None


def test_structure_beats_storage_order_and_repeated_bindings_are_independent():
    fixture = source((81, 23, 81))
    ole = fixture[0]
    ole.streams = dict(reversed(list(ole.streams.items())))
    parsed = read(fixture)
    assert [e["storagePath"] for e in parsed["entries"]] == ["ObjectPool/_81", "ObjectPool/_23", "ObjectPool/_81"]
    assert [e["equation"]["text"] for e in parsed["entries"]] == ["81", "23", "81"]
    assert ole.opened == ["ObjectPool/_81/Equation Native", "ObjectPool/_23/Equation Native"]
    assert parsed["entries"][0]["beginCp"] != parsed["entries"][2]["beginCp"]
    assert parsed["entries"][0]["equation"] is not parsed["entries"][2]["equation"]
    assert all(e["currentViewVisibility"] == "unknown" for e in parsed["entries"])
    assert not parsed["issues"]


def test_only_verified_separator_identity_is_used_not_cached_picture():
    fixture = source((23,))
    parsed = read(fixture)
    entry = parsed["entries"][0]
    assert entry["cachedResultCpRange"] == [entry["separatorCp"] + 1, entry["endCp"]]
    assert entry["locator"]["resultCpStart"] == entry["separatorCp"] + 1
    evidence = entry["provenance"]["controls"]["separatorCp"]
    assert evidence["fc"] == 2048 + entry["separatorCp"] * 2
    assert evidence["fcRange"] == [evidence["fc"], evidence["fc"] + 2]
    assert entry["equation"]["streamSha256"] == sha256(fixture[0].streams[entry["storagePath"] + "/Equation Native"]).hexdigest()


@pytest.mark.parametrize("size", [0,24,3276])
def test_complex_script_size_does_not_replace_object_identity(size):
    result=read(source((23,),sep_extra=struct.pack('<HH',0x4A61,size)))
    field=result['entries'][0]
    assert field['mappingStatus']=='mapped' and field['storagePath']=='ObjectPool/_23'
    assert field['equation']['text']=='23'
    assert not result['issues']


def test_invalid_complex_script_size_preserves_unmapped_evidence():
    result=read(source((23,),sep_extra=struct.pack('<HH',0x4A61,3277)))
    assert result['entries'][0]['mappingStatus']=='unmapped'
    assert result['issues'][-1]['code']=='DOC_FIELD_SPRM_INVALID'


@pytest.mark.parametrize("prm", [2, 1, 0xFFFE, 0xFFFF])
def test_unsupported_simple_or_complex_prm_does_not_guess_storage(prm):
    fixture = source(prm=prm)
    parsed = read(fixture)
    assert parsed["entries"][0]["mappingStatus"] == "unmapped"
    assert any(i["code"] == "DOC_FIELD_PRM_UNSUPPORTED" for i in parsed["issues"])
    assert not fixture[0].opened


@pytest.mark.parametrize("flags", [0x82, 0xA0, 0xC0, 0])
def test_private_zombie_and_inconsistent_field_flags_are_unbound(flags):
    parsed = read(source(flags=[flags]))
    assert parsed["entries"] and parsed["entries"][0]["mappingStatus"] == "unmapped"
    assert any(i["code"] in ("DOC_FIELD_UNSAFE_FLAGS", "DOC_FIELD_FLAGS_INVALID") for i in parsed["issues"])


def test_nested_fields_and_parent_are_both_retained_unbound():
    parsed = read(source((1, 2), flags=[0xC0, 0x80], text="\x13a\x13b\x14\x01\x15\x14\x01\x15"))
    assert len(parsed["entries"]) == 2
    assert all(e["mappingStatus"] == "unmapped" for e in parsed["entries"])
    assert all(e["diagnostics"] for e in parsed["entries"])


@pytest.mark.parametrize("field_bytes", [b"bad", struct.pack("<II", 0, 0) + b"\x13\x3A", struct.pack("<II", 0xFFFFFFFF, 0xFFFFFFFF) + b"\x13\x3A"])
def test_broken_plc_lengths_duplicate_cps_and_huge_coordinates(field_bytes):
    fixture = source(field_bytes=field_bytes)
    parsed = read(fixture)
    assert parsed["issues"] and not any(e["storagePath"] for e in parsed["entries"])
    assert not fixture[0].opened


def test_no_fields_never_enumerates_or_decodes_unused_storages():
    for plc in (b"", struct.pack("<I", 0)):
        fixture = source(field_bytes=plc)
        parsed = read(fixture)
        assert parsed["entries"] == [] and parsed["issues"] == []
        assert fixture[0].opened == []


@pytest.mark.parametrize("extra", [b"\x30\x4A\0\0", b"\x33\x2A\0", b"\x3F\xEA\0\0\0", b"\x01\xCA\xFF", b"\x03\x6A\x01"])
def test_unsupported_style_reset_variable_sprm_or_truncation_blocks_mapping(extra):
    parsed = read(source(sep_extra=extra))
    assert parsed["entries"][0]["mappingStatus"] == "unmapped"
    assert parsed["issues"]


def test_fkp_property_pointer_into_index_is_rejected():
    fixture = source()
    _, document, _, meta = fixture
    sep_cp = next(cp for cp, tag in meta["controls"] if tag == 0x14)
    index_base = 4 * (document[meta["page"] * 512 + 511] + 1)
    document[meta["page"] * 512 + index_base + sep_cp] = 1
    parsed = read(fixture)
    assert parsed["entries"][0]["mappingStatus"] == "unmapped"
    assert any(i["code"] == "DOC_FIELD_CHPX_INVALID" for i in parsed["issues"])


def test_missing_storage_and_missing_equation_are_different_evidence_states():
    fixture = source()
    fixture[0].streams.pop("ObjectPool/_700/Equation Native")
    parsed = read(fixture)
    assert parsed["entries"][0]["mappingStatus"] == "unmapped"
    fixture[0].streams["ObjectPool/_700/other"] = b"unused"
    parsed = read(fixture)
    assert parsed["entries"][0]["mappingStatus"] == "mapped"
    assert parsed["entries"][0]["equation"] is None
    assert parsed["issues"][-1]["code"] == "DOC_FIELD_EQUATION_STREAM_MISSING"


@pytest.mark.parametrize("config", [{"maxWordBinaryFields": 0}, {"maxWordFieldChpxPages": 0}, {"maxWordFieldPieceVisits": 0}, {"maxWordFieldEquationBytes": 1}, {"maxWordFieldEquationResultBytes": 1}])
def test_budgets_bound_work_or_output_and_keep_diagnostics(config):
    parsed = read(source(), config)
    assert any(i["code"] == "DOC_FIELD_BUDGET_EXCEEDED" for i in parsed["issues"])
    assert not any(e["equation"] for e in parsed["entries"])


def two_page_fixture(storage_ids=(700, 701)):
    fixture = source(storage_ids)
    ole, document, table, meta = fixture
    total = struct.unpack_from("<I", document, 76)[0]
    split = 2048 + 2 * (next(cp for cp, tag in meta["controls"] if tag == 0x15) + 1)
    first, second = meta["page"], meta["page"] + 1
    page = bytes(document[first * 512:(first + 1) * 512])
    document.extend(b"\0" * ((second + 1) * 512 - len(document)))
    document[second * 512:(second + 1) * 512] = page
    bte = struct.pack("<5I", 2048, split, 2048 + 2 * total, first, second)
    start, size = struct.unpack_from("<II", document, 154 + 12 * 8)
    assert size == 12 and start + size == len(table)
    table.extend(bytes(len(bte) - size))
    table[start:start + len(bte)] = bte
    struct.pack_into("<II", document, 154 + 12 * 8, start, len(bte))
    return fixture


def test_default_control_scan_budget_matches_the_input_scale():
    from dsh_document_worker import word_binary_fields
    assert word_binary_fields.DEFAULT_FIELD_CONTROL_SCAN_CHARACTERS == 100 * 1024**2
    assert word_binary_fields.DEFAULT_MAX_BINARY_FIELDS == 200000


def test_derived_record_and_visit_budgets_do_not_fire_before_the_field_budget():
    for count in (30, 200):
        fixture = many_fields_fixture(count)
        text = struct.unpack_from("<I", fixture[1], 76)[0]
        derived_visits = 3 * text + 16 * count
        parsed = read(fixture, {"maxWordBinaryFields": count})
        assert [entry["mappingStatus"] for entry in parsed["entries"]] == ["mapped"] * count
        assert [entry["equation"]["text"] for entry in parsed["entries"]] == ["700"] * count
        assert not [issue for issue in parsed["issues"] if issue["code"].startswith("DOC_FIELD_BUDGET")]
        boundary = read(fixture, {"maxWordBinaryFields": count, "maxWordFieldRecords": 3 * count - 1})
        assert boundary["issues"][0]["code"] == "DOC_FIELD_BUDGET_EXCEEDED"
        assert boundary["issues"][0]["details"]["structure"] == "PlcfldMom"
        assert not [entry for entry in boundary["entries"] if entry["mappingStatus"] == "mapped"]
        old = read(fixture, {"maxWordBinaryFields": count, "maxWordFieldPieceVisits": 10 * count})
        assert len([entry for entry in old["entries"] if entry["mappingStatus"] == "mapped"]) < count
        assert any(issue["code"] == "DOC_FIELD_BUDGET_EXCEEDED" for issue in old["issues"])
        assert derived_visits >= 29 * count


def test_control_scan_budget_degrades_only_fields_after_the_proved_prefix():
    count = 30
    fixture = many_fields_fixture(count)
    parsed = read(fixture, {"maxWordFieldControlScanCharacters": 100})
    admitted = [entry for entry in parsed["entries"] if entry["mappingStatus"] == "mapped"]
    assert 2 <= len(admitted) < count
    assert [entry["beginCp"] for entry in admitted] == [entry["beginCp"] for entry in parsed["entries"][:len(admitted)]]
    assert not [issue for issue in parsed["issues"] if issue["code"] == "DOC_FIELD_CONTROL_UNLISTED"]
    degraded = [issue for issue in parsed["issues"] if issue["code"] == "DOC_FIELD_BUDGET_EXCEEDED"]
    assert degraded and all(issue["details"].get("scanPrefixCharacters") == 100 for issue in degraded)
    assert all(entry["endCp"] is not None and entry["provenance"]["fieldBegin"] for entry in parsed["entries"])
    assert [entry["mappingStatus"] for entry in read(fixture)["entries"]] == ["mapped"] * count


def test_equation_total_budget_only_unbinds_the_overflowing_field():
    fixture = source((700, 7000))
    small = len(fixture[0].streams["ObjectPool/_700/Equation Native"])
    large = len(fixture[0].streams["ObjectPool/_7000/Equation Native"])
    assert small < large
    parsed = read(fixture, {"maxWordFieldEquationTotalBytes": large - 1})
    assert parsed["entries"][0]["equation"]["text"] == "700"
    assert parsed["entries"][1]["storagePath"] == "ObjectPool/_7000" and parsed["entries"][1]["equation"] is None
    assert any(issue["code"] == "DOC_FIELD_BUDGET_EXCEEDED" and issue["details"].get("bytes") == large for issue in parsed["issues"])


def test_decoded_equations_survive_a_later_cumulative_overflow():
    fixture = source((700, 7000, 700))
    small = len(fixture[0].streams["ObjectPool/_700/Equation Native"])
    large = len(fixture[0].streams["ObjectPool/_7000/Equation Native"])
    assert small < large
    parsed = read(fixture, {"maxWordFieldEquationTotalBytes": small})
    assert [entry["equation"] and entry["equation"]["text"] for entry in parsed["entries"]] == ["700", None, "700"]
    assert [entry["storagePath"] for entry in parsed["entries"]] == ["ObjectPool/_700", "ObjectPool/_7000", "ObjectPool/_700"]


def test_chpx_page_budget_only_unbinds_the_field_that_overflows_it():
    fixture = two_page_fixture()
    parsed = read(fixture, {"maxWordFieldChpxPages": 1})
    assert [entry["mappingStatus"] for entry in parsed["entries"]] == ["mapped", "unmapped"]
    assert parsed["entries"][0]["equation"]["text"] == "700"
    assert parsed["entries"][1]["equation"] is None and parsed["entries"][1]["provenance"]["fieldBegin"]
    assert any(issue["code"] == "DOC_FIELD_BUDGET_EXCEEDED" and issue["details"].get("maxPages") == 1 for issue in parsed["issues"])
    parsed = read(fixture)
    assert [entry["mappingStatus"] for entry in parsed["entries"]] == ["mapped", "mapped"]


def test_field_count_budget_only_unbinds_the_fields_beyond_it():
    fixture = source((700, 701))
    budget = {"maxWordBinaryFields": 1, "maxWordFieldRecords": 100, "maxWordFieldPieceVisits": 100}
    parsed = read(fixture, budget)
    assert [entry["mappingStatus"] for entry in parsed["entries"]] == ["mapped", "unmapped"]
    assert parsed["entries"][0]["equation"]["text"] == "700"
    capped = parsed["entries"][1]
    assert capped["equation"] is None and capped["storagePath"] is None
    assert capped["beginCp"] > parsed["entries"][0]["endCp"] and capped["endCp"] is not None
    assert capped["provenance"]["fieldBegin"]["recordIndex"] == 3
    assert capped["diagnostics"][-1]["code"] == "DOC_FIELD_BUDGET_EXCEEDED"
    assert any(issue["code"] == "DOC_FIELD_BUDGET_EXCEEDED" and issue["details"].get("maxFields") == 1 for issue in parsed["issues"])


def test_nesting_depth_budget_still_invalidates_every_candidate():
    fixture = source((1, 2), flags=[0xC0, 0x80], text="\x13a\x13b\x14\x01\x15\x14\x01\x15")
    parsed = read(fixture, {"maxWordFieldDepth": 1})
    assert [entry["mappingStatus"] for entry in parsed["entries"]] == ["unmapped"]
    assert parsed["issues"][-1]["code"] == "DOC_FIELD_BUDGET_EXCEEDED"
    assert parsed["issues"][-1]["details"] == {"depth": 1}


def test_structurally_broken_field_list_keeps_global_invalidation():
    fixture = source()
    struct.pack_into("<H", fixture[1], 2048, ord("X"))
    parsed = read(fixture)
    assert parsed["entries"] == []
    assert parsed["issues"][0]["code"] == "DOC_FIELD_CONTROL_INVALID"


def test_mapping_only_mode_performs_no_equation_read():
    fixture = source()
    parsed = read(fixture, decode_equations=False)
    assert parsed["entries"][0]["mapping"]["status"] == "mapped"
    assert parsed["entries"][0]["equation"] is None
    assert not fixture[0].opened


@pytest.mark.parametrize("flag", [0x100, 0x8000])
def test_independent_entry_point_rejects_encrypted_or_obfuscated_fib(flag):
    fixture = source()
    struct.pack_into("<H", fixture[1], 10, flag)
    parsed = read(fixture)
    assert not parsed["entries"]
    assert parsed["issues"][0]["code"] == "DOC_FIELD_ENCRYPTED"
    assert not fixture[0].opened


@pytest.mark.parametrize("field_type", [0x38, 0x57])
def test_link_and_control_are_bound_as_static_saved_data_without_activation(field_type):
    fixture = source(types=[field_type])
    parsed = read(fixture)
    assert parsed["entries"][0]["mappingStatus"] == "mapped"
    assert len(fixture[0].opened) == 1


@pytest.mark.parametrize("field_type", [0, 0xFF, 0x21])
def test_unknown_or_non_ole_type_is_never_inferred_from_instruction_text(field_type):
    fixture = source(types=[field_type])
    parsed = read(fixture)
    assert parsed["entries"][0]["mappingStatus"] == "unmapped"
    assert not fixture[0].opened


def test_bad_native_stream_keeps_storage_identity_without_inventing_math():
    fixture = source()
    fixture[0].streams["ObjectPool/_700/Equation Native"] = b"corrupt"
    parsed = read(fixture)
    assert parsed["entries"][0]["storagePath"] == "ObjectPool/_700"
    assert parsed["entries"][0]["mappingStatus"] == "mapped"
    assert parsed["entries"][0]["equation"] is None
    assert parsed["issues"][-1]["code"] == "DOC_FIELD_EQUATION_DECODE_FAILED"


def test_unlisted_field_control_inside_cached_range_is_not_trusted():
    fixture = source()
    cp = next(cp for cp, tag in fixture[3]["controls"] if tag == 0x14) + 1
    struct.pack_into("<H", fixture[1], 2048 + 2 * cp, 0x13)
    parsed = read(fixture)
    assert parsed["entries"][0]["mappingStatus"] == "unmapped"
    assert parsed["issues"][-1]["code"] == "DOC_FIELD_CONTROL_UNLISTED"


def test_unused_pn_high_bits_are_ignored_as_required_by_spec():
    fixture = source()
    bte_start = struct.unpack_from("<I", fixture[1], 154 + 12 * 8)[0]
    pn = fixture[3]["page"] | 0xFFC00000
    struct.pack_into("<I", fixture[2], bte_start + 8, pn)
    parsed = read(fixture)
    assert parsed["entries"][0]["mappingStatus"] == "mapped"
    assert parsed["entries"][0]["provenance"]["controls"]["separatorCp"]["pnRaw"] == pn


def test_supplementary_unicode_before_field_keeps_utf16_cp_identity():
    fixture = source(text="ab\x13 EMBED Equation.3 \x14\x01\x15")
    struct.pack_into("<HH", fixture[1], 2048, 0xD83D, 0xDE00)
    parsed = read(fixture)
    assert parsed["entries"][0]["beginCp"] == 2
    assert parsed["entries"][0]["provenance"]["controls"]["beginCp"]["fc"] == 2052
    assert parsed["entries"][0]["mappingStatus"] == "mapped"


def test_live_control_and_plc_disagreement_never_decodes():
    fixture = source()
    struct.pack_into("<H", fixture[1], 2048, ord("X"))
    parsed = read(fixture)
    assert parsed["issues"][0]["code"] == "DOC_FIELD_CONTROL_INVALID"
    assert not fixture[0].opened


def test_dirty_pcd_cannot_become_reliable_binding():
    fixture = source()
    struct.pack_into("<H", fixture[2], 5 + 8, 4)
    parsed = read(fixture)
    assert parsed["entries"][0]["mappingStatus"] == "unmapped"
    assert parsed["issues"][-1]["code"] == "DOC_FIELD_PCD_INVALID"


def test_unlisted_outer_private_field_does_not_make_nested_embed_active():
    text = "\x13 PRIVATE \x14\x13 EMBED Equation.3 \x14\x01\x15\x15"
    begin, sep, end = 11, 30, 32
    plc = struct.pack("<4I", begin, sep, end, len(text) + 1) + b"\x13\x3A\x14\0\x15\x80"
    fixture = source((72, 72), types=[0x4D, 0x3A], text=text, field_bytes=plc)
    parsed = read(fixture)
    assert parsed["entries"][0]["mappingStatus"] == "unmapped"
    assert parsed["issues"][-1]["code"] == "DOC_FIELD_CONTROL_UNLISTED"
    assert not fixture[0].opened


def test_read_only_real_doc_reproduces_two_hash_bound_missing_conditions():
    evidence = corpus_evidence("DSH_DOCUMENT_LEGACY_EQUATION_EVIDENCE")
    if evidence is None:
        pytest.skip("Optional private real-DOC evidence fixture is unavailable")
    path = Path(evidence["source"])
    if not path.exists():
        pytest.skip("Optional private real DOC is unavailable")
    import olefile
    before = sha256(path.read_bytes()).hexdigest()
    assert before == evidence["sourceSha256"]
    with olefile.OleFileIO(path, write_mode=False, raise_defects=olefile.DEFECT_FATAL) as ole:
        document = ole.openstream("WordDocument").read()
        table = ole.openstream("1Table" if struct.unpack_from("<H", document, 10)[0] & 0x0200 else "0Table").read()
        parsed = read_equation_fields(ole, document, table, read_pieces(document, table, {}))
    by_separator = {entry["separatorCp"]: entry for entry in parsed["entries"]}
    for target in evidence["equations"]:
        entry = by_separator[target["separatorCp"]]
        assert entry["mappingStatus"] == "mapped" and entry["diagnostics"] == []
        assert entry["storagePath"] == target["originalEvidence"]["objectStorage"]
        assert entry["equation"]["streamSha256"] == target["originalEvidence"]["equationStreamSha256"]
        assert entry["equation"]["text"] == target["originalEvidence"]["decodedLatex"]
        assert entry["equation"]["diagnostics"] == []
    assert sha256(path.read_bytes()).hexdigest() == before
