from pathlib import Path
import struct

import pytest

from local_corpus import corpus_evidence
from test_word_binary_fields import source, read, attach_cached_picture, many_fields_fixture
from dsh_document_worker.word_binary import read_pieces
try:
    from dsh_document_worker.word_binary_styles import apply_field_visibility, parse_lspd_operand, BinaryFieldVisibility, VisibilityUnknown
except ModuleNotFoundError:
    from word_binary_styles import apply_field_visibility, parse_lspd_operand, BinaryFieldVisibility, VisibilityUnknown


def sprm(opcode, value):
    sizes = {0: 1, 1: 1, 2: 2, 3: 4, 4: 2, 5: 2, 7: 3}
    return struct.pack("<H", opcode) + value.to_bytes(sizes[opcode >> 13], "little")


def style(index, kind=1, parent=0xFFF, char=b"", para=b"", revision=False, base_size=18):
    raw = bytearray(base_size)
    struct.pack_into("<HHH", raw, 0, 0xFFE, kind | (parent << 4), 2 if kind == 1 else 1)
    if revision and base_size == 18:
        struct.pack_into("<H", raw, 10, 0x1000)
    raw.extend(struct.pack("<H", 1) + b"s\0\0\0")
    payloads = [struct.pack("<H", index) + para, char] if kind == 1 else [char]
    for payload in payloads:
        raw.extend(struct.pack("<H", len(payload)) + payload + b"\0" * (len(payload) % 2))
    struct.pack_into("<H", raw, 6, len(raw))
    return struct.pack("<H", len(raw)) + raw


def many_field_visibility_fixture(count=1, per_page=30):
    fixture = many_fields_fixture(count, per_page=per_page)
    _, document, table, _ = fixture
    records = {2: style(2), 10: style(10, kind=2)}
    header = bytearray(20)
    struct.pack_into("<HHH", header, 0, 18, 15, 18)
    stsh = header + b"".join(records.get(index, b"\0\0") for index in range(15))
    struct.pack_into("<II", document, 154 + 1 * 8, len(table), len(stsh))
    table.extend(stsh)
    main_chars = struct.unpack_from("<I", document, 76)[0]
    pn = (len(document) + 511) // 512
    document.extend(b"\0" * ((pn + 1) * 512 - len(document)))
    page = bytearray(512)
    struct.pack_into("<II", page, 0, 2048, 2048 + 2 * main_chars)
    page[8] = 16
    payload = struct.pack("<H", 2)
    page[32:34] = bytes((0, len(payload) // 2))
    page[34:34 + len(payload)] = payload
    page[511] = 1
    document[pn * 512:(pn + 1) * 512] = page
    bte = struct.pack("<III", 2048, 2048 + 2 * main_chars, pn)
    struct.pack_into("<II", document, 154 + 13 * 8, len(table), len(bte))
    table.extend(bte)
    return fixture


def admit_all(fixture, config=None):
    parsed = read(fixture)
    _, document, table, _ = fixture
    issues = apply_field_visibility(document, table, read_pieces(document, table, {}), parsed["entries"], config)
    return parsed["entries"], issues


def with_visibility(*, paragraph_style=2, styles=None, direct_para=b"", base_size=18, text=None, empty_default_character=False, end_flags=0x80):
    fixture = source(text=text or "\x13 EMBED Equation.3 \x14\x01\x15\r", flags=[end_flags])
    _, document, table, _ = fixture
    styles = styles if styles is not None else {2: {}}
    records = {index: style(index, base_size=base_size, **options) for index, options in styles.items()}
    records.setdefault(10, style(10, kind=2, base_size=base_size))
    if empty_default_character:
        records[10] = b"\0\0"
    header = bytearray(20)
    struct.pack_into("<HHH", header, 0, 18, 15, base_size)
    stsh = header + b"".join(records.get(index, b"\0\0") for index in range(15))
    struct.pack_into("<II", document, 154 + 1 * 8, len(table), len(stsh))
    table.extend(stsh)
    pn = len(document) // 512
    document.extend(b"\0" * 512)
    page = bytearray(512)
    main_chars = struct.unpack_from("<I", document, 76)[0]
    struct.pack_into("<II", page, 0, 2048, 2048 + 2 * main_chars)
    page[8] = 16
    payload = struct.pack("<H", paragraph_style) + direct_para
    assert len(payload) % 2 == 0
    page[32:34] = bytes((0, len(payload) // 2))
    page[34:34 + len(payload)] = payload
    page[511] = 1
    document[pn * 512:(pn + 1) * 512] = page
    bte = struct.pack("<III", 2048, 2048 + 2 * main_chars, pn)
    struct.pack_into("<II", document, 154 + 13 * 8, len(table), len(bte))
    table.extend(bte)
    return fixture


def add_char_props(fixture, cps, properties):
    _, document, _, meta = fixture
    page_start = meta["page"] * 512
    page = bytearray(document[page_start:page_start + 512])
    count = page[511]
    end = max(pos + 1 + len(raw) for raw, pos in meta["locations"].items())
    groups = {}
    for cp in cps:
        po = page[4 * (count + 1) + cp] * 2
        raw = bytes(page[po + 1:po + 1 + page[po]]) + properties
        if raw not in groups:
            end = (end + 1) & ~1
            assert end + 1 + len(raw) < 511
            groups[raw] = end // 2
            page[end] = len(raw)
            page[end + 1:end + 1 + len(raw)] = raw
            end += 1 + len(raw)
        page[4 * (count + 1) + cp] = groups[raw]
    document[page_start:page_start + 512] = page


def admit(fixture, config=None):
    parsed = read(fixture)
    _, document, table, _ = fixture
    issues = apply_field_visibility(document, table, read_pieces(document, table, {}), parsed["entries"], config)
    return parsed["entries"][0], issues


def quote_with_visibility(**options):
    return attach_cached_picture(with_visibility(text="\x13 QUOTE \x01 \x14\x01\x15\r", **options))


def test_visibility_page_budget_degrades_only_the_entries_that_need_a_new_page():
    fixture = many_field_visibility_fixture(2, per_page=1)
    entries, issues = admit_all(fixture)
    assert [entry["currentViewAdmission"] for entry in entries] == ["accepted", "accepted"]
    assert not issues
    entries, issues = admit_all(fixture, {"maxWordFieldVisibilityPages": 2})
    assert [entry["currentViewAdmission"] for entry in entries] == ["accepted", "not-established"]
    assert entries[0]["currentViewVisibility"] == "visible"
    assert entries[0]["visibilityEvidence"]["status"] == "accepted"
    assert entries[1]["visibilityEvidence"]["status"] == "unknown"
    assert entries[1]["mappingStatus"] == "mapped"
    assert [issue["code"] for issue in issues] == ["DOC_FIELD_VISIBILITY_BUDGET_EXCEEDED"]
    assert issues[0]["details"]["maxPages"] == 2
    assert entries[1]["visibilityEvidence"]["diagnostics"][0]["details"]["maxPages"] == 2


def test_visibility_page_cache_default_is_twenty_thousand_pages():
    fixture = many_field_visibility_fixture(1)
    _, document, table, _ = fixture
    parsed = read_pieces(document, table, {})
    context = BinaryFieldVisibility(document, table, parsed, {})
    context.pages = {("papx", 10**6 + number): None for number in range(20000)}
    with pytest.raises(VisibilityUnknown) as error:
        context.analyze(read(fixture)["entries"][0])
    assert error.value.code == "DOC_FIELD_VISIBILITY_BUDGET_EXCEEDED"
    assert error.value.details["maxPages"] == 20000


def test_visibility_work_budget_degrades_per_entry_and_covers_many_fields():
    fixture = many_field_visibility_fixture(30)
    entries, issues = admit_all(fixture)
    assert [entry["currentViewAdmission"] for entry in entries] == ["accepted"] * 30
    assert not issues
    entries, issues = admit_all(fixture, {"maxWordFieldVisibilityWork": 5000})
    admitted = [entry for entry in entries if entry["currentViewAdmission"] == "accepted"]
    assert 0 < len(admitted) < 30
    assert entries[0]["currentViewAdmission"] == "accepted"
    assert issues and all(issue["code"] == "DOC_FIELD_VISIBILITY_BUDGET_EXCEEDED" for issue in issues)
    assert all(issue["details"]["maxWork"] == 5000 for issue in issues)


def test_visibility_work_budget_fallback_follows_the_live_main_story():
    fixture = many_field_visibility_fixture(1)
    _, document, table, _ = fixture
    parsed = read_pieces(document, table, {})
    assert BinaryFieldVisibility(document, table, dict(parsed, mainChars=10**7), {}).max_work == 16 * 10**7
    assert BinaryFieldVisibility(document, table, dict(parsed, mainChars=1), {}).max_work == 1_000_000
    assert BinaryFieldVisibility(document, table, parsed, {"maxWordFieldVisibilityWork": 500}).max_work == 500


def test_cached_png_identity_and_stored_result_visibility_are_independent():
    entry, issues = admit(quote_with_visibility())
    assert entry["sourceKind"] == "cached-picture"
    assert entry["picture"]["status"] == "ready"
    assert entry["currentViewAdmission"] == "accepted"
    assert entry["picture"]["provenance"]["displayRole"]["status"] == "verified"
    assert entry["visibilityEvidence"]["normalizedCorrespondence"] == "unknown"
    assert not issues


def test_hidden_cached_png_keeps_asset_without_current_content_admission():
    fixture = quote_with_visibility(styles={2: {"char": sprm(0x083C, 1)}})
    entry, issues = admit(fixture)
    assert entry["mappingStatus"] == "mapped" and entry["picture"]["status"] == "ready"
    assert entry["currentViewAdmission"] == "excluded"
    assert entry["currentViewVisibility"] == "excluded"
    assert not issues


def test_unknown_cached_png_visibility_keeps_source_asset():
    fixture = quote_with_visibility(direct_para=b"\x0d\xc6\0\0")
    entry, issues = admit(fixture)
    assert entry["picture"]["status"] == "ready" and entry["mappingStatus"] == "mapped"
    assert entry["currentViewAdmission"] == "not-established"
    assert issues[0]["code"] == "DOC_FIELD_VISIBILITY_SPRM_UNSUPPORTED"


def lsp(dya, multiple):
    return struct.pack("<HH", dya, multiple)


MULTIPLE_150 = lsp(360, 1)


@pytest.mark.parametrize("dya,multiple", [(0, 0), (0, 1), (0x7BC0, 1), (0x8440, 0), (0xFFFF, 1)])
def test_lspd_operand_structural_bounds_are_valid(dya, multiple):
    spacing = parse_lspd_operand(lsp(dya, multiple))
    assert spacing["dyaLineRaw"] == dya and spacing["fMultLinespace"] == multiple


@pytest.mark.parametrize("dya,multiple", [(0x7BC1, 1), (0x843F, 0), (360, 2), (360, 0xFFFF)])
def test_lspd_operand_outside_bounds_is_rejected(dya, multiple):
    with pytest.raises(ValueError):
        parse_lspd_operand(lsp(dya, multiple))


@pytest.mark.parametrize("operand", [b"", b"\0", b"\0\0", b"\0\0\0", b"\0\0\0\0\0"])
def test_lspd_operand_length_is_fixed(operand):
    with pytest.raises(ValueError):
        parse_lspd_operand(operand)


def test_lspd_modes_are_described_normatively():
    assert parse_lspd_operand(lsp(0x8440, 0)) == dict(dyaLineRaw=0x8440, fMultLinespace=0, mode="exact", twips=0x10000 - 0x8440)
    assert parse_lspd_operand(lsp(360, 1)) == dict(dyaLineRaw=360, fMultLinespace=1, mode="multiple", numerator=360, denominator=240)
    assert parse_lspd_operand(lsp(240, 0)) == dict(dyaLineRaw=240, fMultLinespace=0, mode="minimum", minimumTwips=240)


def test_valid_line_spacing_admits_cached_picture_of_ordinary_paragraph():
    entry, issues = admit(quote_with_visibility(direct_para=sprm(0x6412, 0x00010168)))
    assert entry["currentViewAdmission"] == "accepted" and entry["picture"]["status"] == "ready"
    properties = entry["visibilityEvidence"]["paragraph"]["papx"]["properties"]
    lspd = next(property for property in properties if property["opcode"] == "0x6412")
    assert lspd["lineSpacing"] == dict(dyaLineRaw=360, fMultLinespace=1, mode="multiple", numerator=360, denominator=240)
    assert not issues


def test_valid_line_spacing_does_not_override_inherited_hidden():
    fixture = quote_with_visibility(direct_para=sprm(0x6412, 0x00010168), styles={2: {"char": sprm(0x083C, 1)}})
    entry, issues = admit(fixture)
    assert entry["currentViewAdmission"] == "excluded" and entry["picture"]["status"] == "ready"
    assert not issues


def test_valid_line_spacing_does_not_override_deleted_field():
    fixture = quote_with_visibility(direct_para=sprm(0x6412, 0x00010168))
    first = read(fixture)["entries"][0]
    add_char_props(fixture, range(first["beginCp"], first["endCp"] + 1), sprm(0x0800, 1))
    entry, issues = admit(fixture)
    assert entry["currentViewAdmission"] == "excluded" and not issues


def test_valid_line_spacing_with_mixed_cached_result_stays_unknown():
    fixture = quote_with_visibility(direct_para=sprm(0x6412, 0x00010168))
    first = read(fixture)["entries"][0]
    add_char_props(fixture, [first["separatorCp"] + 1], sprm(0x083C, 1))
    entry, issues = admit(fixture)
    assert entry["currentViewAdmission"] == "not-established"
    assert issues[0]["code"] == "DOC_FIELD_VISIBILITY_MIXED"


@pytest.mark.parametrize("code", [7, 11, 12])
def test_valid_line_spacing_cannot_admit_structural_control_paragraphs(code):
    fixture = attach_cached_picture(with_visibility(text="\x13 QUOTE \x01 \x14\x01\x15" + chr(code) + "\r", direct_para=sprm(0x6412, 0x00010168)))
    entry, issues = admit(fixture)
    assert entry["currentViewAdmission"] == "not-established"
    assert issues[0]["code"] == "DOC_FIELD_VISIBILITY_PARAGRAPH_UNSUPPORTED"


def test_valid_line_spacing_with_unknown_variable_prl_stays_unknown():
    entry, issues = admit(quote_with_visibility(direct_para=sprm(0x6412, 0x00010168) + b"\x0d\xc6\0\0"))
    assert entry["currentViewAdmission"] == "not-established"
    assert issues[0]["code"] == "DOC_FIELD_VISIBILITY_SPRM_UNSUPPORTED"


def test_line_spacing_work_budget_is_unchanged():
    entry, issues = admit(quote_with_visibility(direct_para=sprm(0x6412, 0x00010168)), {"maxWordFieldVisibilityWork": 1})
    assert entry["currentViewAdmission"] == "not-established"
    assert issues[0]["code"] == "DOC_FIELD_VISIBILITY_BUDGET_EXCEEDED"


def test_repeated_valid_line_spacing_is_admitted():
    entry, issues = admit(quote_with_visibility(direct_para=sprm(0x6412, 0x00010168) + sprm(0x6412, 0x00010168)))
    assert entry["currentViewAdmission"] == "accepted" and not issues


@pytest.mark.parametrize("invalid_first", [True, False])
def test_any_invalid_line_spacing_operand_is_not_erased(invalid_first):
    invalid, valid = sprm(0x6412, 0x00017BC1), sprm(0x6412, 0x00010168)
    direct = invalid + valid if invalid_first else valid + invalid
    entry, issues = admit(quote_with_visibility(direct_para=direct))
    assert entry["currentViewAdmission"] == "not-established"
    assert issues[0]["code"] == "DOC_FIELD_VISIBILITY_SPRM_INVALID"


@pytest.mark.parametrize("opcode", [0x845D, 0x845E, 0x8460])
def test_logical_indentation_does_not_admit_inherited_hidden_bitmap(opcode):
    fixture = quote_with_visibility(direct_para=sprm(opcode, 120), styles={2: {"char": sprm(0x083C, 1)}})
    entry, issues = admit(fixture)
    assert entry["currentViewAdmission"] == "excluded" and entry["picture"]["status"] == "ready"
    assert not issues


@pytest.mark.parametrize("value", [0, 1, 2, 4])
def test_normative_font_substitution_is_inert_for_cached_png_visibility(value):
    fixture = quote_with_visibility()
    _, _, _, meta = fixture
    separator = next(cp for cp, tag in meta["controls"] if tag == 0x14)
    add_char_props(fixture, [separator + 1], sprm(0x2A86, value))
    entry, issues = admit(fixture)
    assert entry["currentViewAdmission"] == "accepted" and entry["picture"]["status"] == "ready"
    assert not issues


@pytest.mark.parametrize("base_size", [10, 18])
def test_arbitrary_paragraph_style_and_inert_parent_chain_can_be_accepted(base_size):
    fixture = with_visibility(styles={2: {"parent": 3, "char": sprm(0x4A43, 24)}, 3: {"para": sprm(0x2461, 0)}}, base_size=base_size)
    entry, issues = admit(fixture)
    assert entry["currentViewVisibility"] == "visible" and entry["currentViewAdmission"] == "accepted"
    assert [s["istd"] for s in entry["visibilityEvidence"]["paragraph"]["styleChain"]] == [2, 3]
    assert entry["visibilityEvidence"]["normalizedCorrespondence"] == "unknown"
    assert issues == []


@pytest.mark.parametrize("opcode", [0x083C])
def test_unambiguous_inherited_hidden_style_is_excluded(opcode):
    fixture = with_visibility(styles={2: {"parent": 3}, 3: {"char": sprm(opcode, 1)}})
    entry, issues = admit(fixture)
    assert entry["mappingStatus"] == "mapped"
    assert entry["currentViewAdmission"] == "excluded" and issues == []


@pytest.mark.parametrize("opcode", [0x0800, 0x0801, 0x0802, 0x0811, 0x0855, 0x080A, 0x0856, 0x6A03])
def test_style_cannot_inherit_prohibited_revision_or_identity_properties(opcode):
    fixture = with_visibility(styles={2: {"char": sprm(opcode, 1)}})
    entry, issues = admit(fixture)
    assert entry["currentViewVisibility"] == "unknown" and issues


def test_conflicting_inherited_style_declarations_are_unknown():
    fixture = with_visibility(styles={2: {"parent": 3, "char": sprm(0x083C, 0)}, 3: {"char": sprm(0x083C, 1)}})
    entry, issues = admit(fixture)
    assert entry["currentViewAdmission"] == "not-established"
    assert issues[-1]["code"] == "DOC_FIELD_VISIBILITY_STYLE_CONFLICT"


@pytest.mark.parametrize("styles", [{2: {"parent": 3}}, {2: {"parent": 2}}, {2: {"parent": 3}, 3: {"parent": 2}}, {2: {"parent": 3}, 3: {"kind": 2}}, {2: {"revision": True}}])
def test_missing_cycle_cross_kind_or_revision_style_cannot_be_admitted(styles):
    entry, issues = admit(with_visibility(styles=styles))
    assert entry["currentViewVisibility"] == "unknown" and issues


def test_hidden_instruction_does_not_hide_stored_formula_result():
    fixture = with_visibility()
    entry = read(fixture)["entries"][0]
    add_char_props(fixture, range(entry["beginCp"] + 1, entry["separatorCp"]), sprm(0x083C, 1))
    entry, issues = admit(fixture)
    assert entry["currentViewAdmission"] == "accepted" and issues == []
    assert any(run["effectiveFlags"]["hidden"] for run in entry["visibilityEvidence"]["directCharacterRuns"])


@pytest.mark.parametrize("opcode", [0x0802, 0x0811, 0x083C])
def test_hidden_entire_semantic_result_is_excluded(opcode):
    fixture = with_visibility()
    entry = read(fixture)["entries"][0]
    add_char_props(fixture, range(entry["separatorCp"], entry["endCp"]), sprm(opcode, 1))
    entry, issues = admit(fixture)
    assert entry["currentViewAdmission"] == "excluded" and issues == []


def test_hidden_cache_only_is_mixed_and_not_automatically_substituted():
    fixture = with_visibility()
    entry = read(fixture)["entries"][0]
    add_char_props(fixture, [entry["separatorCp"] + 1], sprm(0x083C, 1))
    entry, issues = admit(fixture)
    assert entry["currentViewVisibility"] == "unknown"
    assert issues[-1]["code"] == "DOC_FIELD_VISIBILITY_MIXED"


def test_deleted_revision_boundary_break_is_unknown():
    fixture = with_visibility()
    entry = read(fixture)["entries"][0]
    add_char_props(fixture, [entry["beginCp"]], sprm(0x0800, 1))
    entry, issues = admit(fixture)
    assert entry["currentViewAdmission"] == "not-established" and issues


def test_inserted_current_content_is_retained():
    fixture = with_visibility()
    entry = read(fixture)["entries"][0]
    add_char_props(fixture, range(entry["beginCp"], entry["endCp"] + 1), sprm(0x0801, 1))
    entry, issues = admit(fixture)
    assert entry["currentViewAdmission"] == "accepted" and issues == []


@pytest.mark.parametrize("end_flags", [0x80,0x84,0x88,0x8C,0x90,0x94,0x98,0x9C])
def test_result_editing_and_lock_flags_preserve_saved_content_with_freshness_evidence(end_flags):
    entry, issues = admit(with_visibility(end_flags=end_flags))
    assert entry["currentViewAdmission"] == "accepted" and not issues
    flags=entry["visibilityEvidence"]["savedResultFlags"]
    assert flags["raw"]==end_flags
    assert flags["resultsDirty"]==bool(end_flags & 4)
    assert flags["resultsEdited"]==bool(end_flags & 8)
    assert flags["locked"]==bool(end_flags & 16)


@pytest.mark.parametrize("end_flags", [0x81,0x82,0xA0,0xC0,0])
def test_display_inversion_private_zombie_nested_or_missing_separator_never_admits(end_flags):
    entry, _ = admit(with_visibility(end_flags=end_flags))
    assert entry["currentViewAdmission"] == "not-established"


@pytest.mark.parametrize("opcode", [0x840E,0x840F,0x8411])
@pytest.mark.parametrize("value", [0,720,0xFFD8])
def test_indentation_preserves_field_visibility_without_overriding_hidden_content(opcode,value):
    fixture=with_visibility(direct_para=sprm(opcode,value),end_flags=0x8C)
    entry,issues=admit(fixture)
    assert entry["currentViewAdmission"] == "accepted" and not issues
    add_char_props(fixture,range(entry["separatorCp"],entry["endCp"]),sprm(0x083C,1))
    entry,issues=admit(fixture)
    assert entry["currentViewAdmission"] == "excluded" and not issues


def test_invalid_complex_script_size_cannot_admit_cached_result():
    fixture=with_visibility()
    entry=read(fixture)["entries"][0]
    add_char_props(fixture,[entry["separatorCp"]+1],sprm(0x4A61,3277))
    entry,issues=admit(fixture)
    assert entry["currentViewAdmission"] == "not-established"
    assert issues[-1]["code"] == "DOC_FIELD_VISIBILITY_SPRM_INVALID"


@pytest.mark.parametrize("extra", [sprm(0x4A30, 10), sprm(0x2A33, 0), sprm(0x2A83, 1), sprm(0x083C, 0x80), sprm(0x083C, 0x81), b"\x47\xCA\0"])
def test_character_style_resets_walls_and_relative_toggles_remain_unknown(extra):
    fixture = with_visibility()
    entry = read(fixture)["entries"][0]
    add_char_props(fixture, [entry["separatorCp"] + 1], extra)
    entry, issues = admit(fixture)
    assert entry["currentViewVisibility"] == "unknown" and issues


@pytest.mark.parametrize("extra", [sprm(0x2416, 1), sprm(0x6649, 1), sprm(0x460B, 1), sprm(0x4600, 2)])
def test_table_list_and_style_replacement_paragraph_properties_remain_unknown(extra):
    extra += sprm(0x2461, 0) if len(extra) % 2 else b""
    fixture = with_visibility(direct_para=extra)
    entry, issues = admit(fixture)
    assert entry["currentViewVisibility"] == "unknown" and issues


@pytest.mark.parametrize("text", ["\x13 EMBED\x14\x01\r\x15\r", "x\x0b\x13 EMBED\x14\x01\x15\r", "\x13 EMBED\x14\x01\x15"])
def test_cross_paragraph_style_separator_and_missing_mark_are_unknown(text):
    entry, issues = admit(with_visibility(text=text))
    assert entry["currentViewVisibility"] == "unknown" and issues


@pytest.mark.parametrize("config", [{"maxWordFieldVisibilityWork": 0}, {"maxWordFieldStyleDepth": 0}, {"maxWordFieldVisibilityPages": 0}, {"maxWordFieldVisibilityEvidenceBytes": 1}])
def test_visibility_budgets_never_admit_on_partial_proof(config):
    entry, issues = admit(with_visibility(), config)
    assert entry["currentViewAdmission"] == "not-established" and issues


def test_default_character_style_that_modifies_visibility_is_unknown():
    fixture = with_visibility(styles={2: {}, 10: {"kind": 2, "char": sprm(0x083C, 1)}})
    entry, issues = admit(fixture)
    assert entry["currentViewVisibility"] == "unknown" and issues


def test_empty_normative_default_character_style_adds_no_properties():
    entry, issues = admit(with_visibility(empty_default_character=True))
    assert entry["currentViewAdmission"] == "accepted" and issues == []
    assert entry["visibilityEvidence"]["paragraph"]["defaultCharacterStyleChain"][0]["byteLength"] == 0


@pytest.mark.parametrize("mutation", ["style-length", "name-length", "upx-length", "style-count", "base-size", "papx-index-pointer", "papx-extended-size", "papx-run-end"])
def test_damaged_style_and_paragraph_structures_cannot_admit(mutation):
    fixture = with_visibility()
    _, document, table, _ = fixture
    stsh_start = struct.unpack_from("<I", document, 154 + 1 * 8)[0]
    style2 = stsh_start + 20 + 4
    if mutation == "style-length":
        struct.pack_into("<H", table, style2, 0xFFFF)
    elif mutation == "name-length":
        struct.pack_into("<H", table, style2 + 2 + 18, 0xFFFF)
    elif mutation == "upx-length":
        struct.pack_into("<H", table, style2 + 2 + 24, 0xFFFF)
    elif mutation == "style-count":
        struct.pack_into("<H", table, stsh_start + 2, 0xFFFF)
    elif mutation == "base-size":
        struct.pack_into("<H", table, stsh_start + 4, 12)
    else:
        bte_start = struct.unpack_from("<I", document, 154 + 13 * 8)[0]
        page_start = struct.unpack_from("<I", table, bte_start + 8)[0] * 512
        if mutation == "papx-index-pointer":
            document[page_start + 8] = 1
        elif mutation == "papx-extended-size":
            document[page_start + 33] = 0xFF
        else:
            struct.pack_into("<I", document, page_start + 4, struct.unpack_from("<I", document, page_start + 4)[0] - 2)
    entry, issues = admit(fixture)
    assert entry["currentViewAdmission"] == "not-established" and issues


def test_empty_entry_list_does_not_parse_irrelevant_formatting():
    assert apply_field_visibility(b"", b"", {}, []) == []


@pytest.mark.parametrize("hide_cache", [False, True])
def test_field_visibility_follows_live_cps_across_nonmonotonic_piece_fcs(hide_cache):
    fixture = with_visibility()
    original_entry = read(fixture)["entries"][0]
    if hide_cache:
        add_char_props(fixture, [original_entry["separatorCp"] + 1], sprm(0x083C, 1))
    _, document, table, meta = fixture
    total = struct.unpack_from("<I", document, 76)[0]
    split = original_entry["separatorCp"] + 1
    original_page = bytes(document[meta["page"] * 512:(meta["page"] + 1) * 512])
    prefix_fc = len(document)
    document.extend(document[2048:2048 + 2 * split])
    pn = (len(document) + 511) // 512
    document.extend(b"\0" * ((pn + 1) * 512 - len(document)))
    page = bytearray(original_page)
    for i in range(page[511] + 1):
        struct.pack_into("<I", page, i * 4, 2048 + 2 * i + prefix_fc - 2048)
    document[pn * 512:(pn + 1) * 512] = page
    bte = struct.pack("<5I", 2048, prefix_fc, prefix_fc + 2 * total, meta["page"], pn)
    struct.pack_into("<II", document, 154 + 12 * 8, len(table), len(bte))
    table.extend(bte)
    plc = struct.pack("<3I", 0, split, total) + struct.pack("<HIH", 0, prefix_fc, 0) + struct.pack("<HIH", 0, 2048 + 2 * split, 0)
    clx = b"\x02" + struct.pack("<I", len(plc)) + plc
    struct.pack_into("<II", document, 154 + 33 * 8, len(table), len(clx))
    table.extend(clx)
    entry, issues = admit(fixture)
    assert entry["mappingStatus"] == "mapped"
    assert entry["provenance"]["controls"]["beginCp"]["fc"] > entry["provenance"]["controls"]["endCp"]["fc"]
    if hide_cache:
        assert entry["currentViewVisibility"] == "unknown" and issues[-1]["code"] == "DOC_FIELD_VISIBILITY_MIXED"
    else:
        assert entry["currentViewAdmission"] == "accepted" and issues == []


def test_ascii_compressed_piece_uses_single_byte_control_and_paragraph_ranges():
    fixture = with_visibility()
    _, document, table, meta = fixture
    total = struct.unpack_from("<I", document, 76)[0]
    text = bytes(document[2048:2048 + 2 * total]).decode("utf-16le").encode("ascii")
    document[2048:2048 + total] = text
    struct.pack_into("<I", table, 5 + 8 + 2, (2048 * 2) | 0x40000000)
    for i in range(total + 1):
        struct.pack_into("<I", document, meta["page"] * 512 + i * 4, 2048 + i)
    for index in (12, 13):
        start = struct.unpack_from("<I", document, 154 + index * 8)[0]
        struct.pack_into("<I", table, start + 4, 2048 + total)
        if index == 13:
            pn = struct.unpack_from("<I", table, start + 8)[0]
            struct.pack_into("<I", document, pn * 512 + 4, 2048 + total)
    entry, issues = admit(fixture)
    assert entry["currentViewAdmission"] == "accepted" and issues == []
    evidence = entry["provenance"]["controls"]["separatorCp"]
    assert evidence["width"] == 1 and evidence["fcRange"] == [evidence["fc"], evidence["fc"] + 1]


def test_real_doc_visibility_generalizes_without_source_or_style_id_overrides():
    evidence = corpus_evidence("DSH_DOCUMENT_LEGACY_EQUATION_EVIDENCE")
    if evidence is None:
        pytest.skip("Optional real-DOC baseline is unavailable")
    if not Path(evidence["source"]).exists():
        pytest.skip("Optional private real DOC is unavailable")
    import olefile
    from hashlib import sha256
    before = sha256(Path(evidence["source"]).read_bytes()).hexdigest()
    with olefile.OleFileIO(evidence["source"], write_mode=False, raise_defects=olefile.DEFECT_FATAL) as ole:
        document = ole.openstream("WordDocument").read()
        table = ole.openstream("1Table").read()
        try:
            from dsh_document_worker.word_binary_fields import read_equation_fields
        except ModuleNotFoundError:
            from word_binary_fields import read_equation_fields
        pieces = read_pieces(document, table, {})
        parsed = read_equation_fields(ole, document, table, pieces)
        apply_field_visibility(document, table, pieces, parsed["entries"])
    targets = {e["separatorCp"] for e in evidence["equations"]}
    fields = [entry for entry in parsed["entries"] if entry["separatorCp"] in targets]
    assert len(fields) == len(targets)
    assert all(e["currentViewVisibility"] == "visible" and e["currentViewAdmission"] == "accepted" for e in fields)
    assert all(len(e["visibilityEvidence"]["directCharacterRuns"]) == 5 for e in fields)
    assert sha256(Path(evidence["source"]).read_bytes()).hexdigest() == before
