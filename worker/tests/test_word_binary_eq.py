from copy import deepcopy
from hashlib import sha256
from pathlib import Path
import json
import struct

import olefile
import pytest

from test_word_binary_fields import read, native
from local_corpus import corpus_document
from test_word_binary_styles import with_visibility, add_char_props as append_props, sprm
from test_word_binary_bookmarks import cfb_bytes, read_bookmarks, streams_from
from dsh_document_worker.word_binary import read_pieces
from dsh_document_worker.word_binary_fields import read_equation_fields
from dsh_document_worker.word_binary_styles import apply_field_visibility
from dsh_document_worker.word_binary_eq import instruction_sha256, HASH_ALGORITHM
from dsh_document_worker.word_binary_bookmarks import prepare_field_bookmarks


def add_char_props(fixture, cps, properties):
    append_props(fixture, cps, properties)
    _, word, _, meta = fixture
    page = word[meta['page'] * 512:(meta['page'] + 1) * 512]
    count = page[511]
    for cp in range(count):
        offset = page[4 * (count + 1) + cp] * 2
        raw = bytes(page[offset + 1:offset + 1 + page[offset]])
        meta['locations'][raw] = max(offset, meta['locations'].get(raw, -1))


def eq_fixture(instruction=r' EQ \F(v0,g) ', *, styles=None, direct_para=b'', field_types=None, end_flags=None):
    text = '\x13' + instruction + '\x15\r'
    placeholder = '\x13' + instruction.replace('\x13', ' ').replace('\x14', ' ').replace('\x15', ' ') + '\x15\r'
    fixture = with_visibility(text=placeholder, end_flags=0, styles=styles, direct_para=direct_para)
    _, word, table, _ = fixture
    word[2048:2048 + len(text) * 2] = text.encode('utf-16le')
    rows, cps, stack = [], [], []
    for cp, char in enumerate(text):
        if char not in '\x13\x14\x15':
            continue
        cps.append(cp)
        if char == '\x13':
            stack.append(False)
            value = (field_types or {}).get(cp, 49)
        elif char == '\x14':
            stack[-1] = True
            value = 0
        else:
            separator = stack.pop()
            value = (end_flags or {}).get(cp, (0x80 if separator else 0) | (0x40 if stack else 0))
        rows.append(bytes((ord(char), value)))
    plc = struct.pack(f'<{len(cps) + 1}I', *cps, len(text) + 17) + b''.join(rows)
    struct.pack_into('<II', word, 154 + 16 * 8, len(table), len(plc))
    table.extend(plc)
    added = [cp for cp in cps if placeholder[cp] not in '\x13\x14\x15']
    if added:
        add_char_props(fixture, added, sprm(0x0855, 1))
    ffns = []
    for name, charset in [('Times New Roman', 0), ('Symbol', 2), ('宋体', 134)]:
        value = bytearray(39)
        value[3] = charset
        value.extend((name + '\0').encode('utf-16le'))
        ffns.append(bytes((len(value),)) + value)
    fonts = struct.pack('<HH', len(ffns), 0) + b''.join(ffns)
    struct.pack_into('<II', word, 154 + 15 * 8, len(table), len(fonts))
    table.extend(fonts)
    return fixture


def admitted(fixture, **config):
    value = read(fixture, config)
    _, word, table, _ = fixture
    apply_field_visibility(word, table, read_pieces(word, table, {}), value['entries'], config)
    return value['entries'][0]


def test_eq_preserves_source_subscript_and_hashes_styled_instruction():
    fixture = eq_fixture()
    add_char_props(fixture, [fixture[1][2048:].decode('utf-16le', errors='ignore').find('0')], sprm(0x2A48, 2))
    entry = admitted(fixture)
    assert entry['sourceKind'] == 'eq-instruction' and entry['mappingStatus'] == 'mapped'
    assert entry['storagePath'] is None and entry['currentViewAdmission'] == 'accepted'
    assert entry['equation']['text'] == r'\frac{v_0}{g}'
    assert entry['instructionHashAlgorithm'] == HASH_ALGORITHM
    assert entry['instructionSha256'] == instruction_sha256(entry['instruction'], entry['instructionRuns'])
    assert ''.join(entry['instruction'][r['start']:r['end']] for r in entry['instructionRuns']) == entry['instruction']
    assert entry['instructionEvidence']['sourceCpRange'] == [0, len(entry['instruction']) + 2]


def test_source_symbol_and_unicode_are_interpreted_with_ffn_evidence():
    fixture = eq_fixture(r' EQ \F(m1,2() ')
    instruction = r' EQ \F(m1,2() '
    symbol_cp = 1 + instruction.rfind('(')
    add_char_props(fixture, [symbol_cp], sprm(0x6A09, 0xF0B40001))
    add_char_props(fixture, [1 + instruction.index('1')], sprm(0x2A48, 2))
    entry = admitted(fixture)
    assert '×' in entry['instruction'] and entry['equation']['text'] == r'\frac{m_1}{2\times}'
    symbol = next(c['symbol'] for c in entry['instructionEvidence']['characters'] if c.get('symbol'))
    assert symbol['font']['index'] == 1 and symbol['font']['name'] == 'Symbol'
    assert symbol['charCode'] == 'F0B4'
    unicode = admitted(eq_fixture(r' EQ \F(甲,乙) '))
    assert unicode['currentViewAdmission'] == 'accepted' and unicode['equation']['text'] == r'\frac{\text{甲}}{\text{乙}}'


@pytest.mark.parametrize('glyph,code', [(',',0xF02C),(';',0xF03B),('(',0xF028),(')',0xF029)])
def test_symbol_glyphs_cannot_become_eq_array_syntax(glyph,code):
    instruction=r' EQ \A(a(b,c) '
    fixture=eq_fixture(instruction)
    cp=1+instruction.index('(',instruction.index('(')+1)
    add_char_props(fixture,[cp],sprm(0x6A09,(code<<16)|1))
    entry=admitted(fixture)
    assert entry['equation']['status']=='ready'
    assert entry['equation']['text'].count(r'\\')==1
    assert '\\'+glyph in entry['instruction']
    run=next(run for run in entry['instructionRuns'] if run['sourceCpRange']==[cp,cp+1])
    assert entry['instruction'][run['start']:run['end']]=='\\'+glyph
    assert entry['instructionSha256']==instruction_sha256(entry['instruction'],entry['instructionRuns'])


@pytest.mark.parametrize('properties',[sprm(0x083A,1),sprm(0x083B,1),sprm(0x083B,0x81),sprm(0x4845,3169),sprm(0x4845,(-3169)&0xFFFF)])
def test_unimplemented_case_or_invalid_displacement_is_not_plain_source_text(properties):
    fixture=eq_fixture(r' EQ \F(v,g) ')
    add_char_props(fixture,[1+r' EQ \F(v,g) '.index('v')],properties)
    entry=admitted(fixture)
    assert entry['currentViewAdmission']=='not-established' and entry['equation'] is None


def test_invalid_line_spacing_operand_does_not_admit_eq_source():
    entry=admitted(eq_fixture(direct_para=sprm(0x6412,0x7BC1)))
    assert entry['currentViewAdmission']=='not-established' and entry['equation'] is None


@pytest.mark.parametrize('opcode', [0x0800, 0x0802, 0x0811, 0x083C])
def test_mixed_instruction_and_control_visibility_cannot_be_admitted(opcode):
    fixture = eq_fixture()
    add_char_props(fixture, [7], sprm(opcode, 1))
    entry = admitted(fixture)
    assert entry['mappingStatus'] == 'unmapped' and entry['currentViewAdmission'] == 'not-established'
    assert any(d['code'] == 'DOC_EQ_VISIBILITY_MIXED' for d in entry['diagnostics'])


def test_uniform_hidden_source_is_excluded_and_not_prepared():
    fixture = eq_fixture(styles={2: {'char': sprm(0x083C, 1)}})
    entry = admitted(fixture)
    assert entry['mappingStatus'] == 'mapped' and entry['currentViewAdmission'] == 'excluded'


@pytest.mark.parametrize('properties', [sprm(0x2A48, 3), sprm(0x4A4F, 99), sprm(0x2A33, 1)])
def test_unknown_script_font_or_reset_never_enters_eq_semantics(properties):
    fixture = eq_fixture()
    add_char_props(fixture, [7], properties)
    entry = admitted(fixture)
    assert entry['mappingStatus'] == 'unmapped' and entry['currentViewAdmission'] == 'not-established'


def test_explicit_position_retains_partial_math_instead_of_guessing_script():
    fixture = eq_fixture()
    add_char_props(fixture, [7], sprm(0x4845, 6))
    entry = admitted(fixture)
    assert entry['mappingStatus'] == 'mapped' and entry['currentViewAdmission'] == 'accepted'
    assert entry['equation']['status'] == 'partial' and 'text' not in entry['equation']


def test_nested_eq_has_source_parent_and_one_structurally_composed_instruction():
    instruction = ' EQ \\F(B2L2\x13 EQ \\R(2gh) \x15,R) '
    fixture = eq_fixture(instruction)
    value = read(fixture)
    fields = value['entries']
    assert len(fields) == 2
    assert fields[0]['parentBeginCp'] is None and fields[1]['parentBeginCp'] == 0
    assert fields[0]['containsNestedField'] and fields[1]['depth'] == 1
    assert fields[0]['instruction'] == ' EQ \\F(B2L2\\R(2gh) ,R) '
    assert fields[0]['equation']['text'] == r'\frac{B2L2\sqrt{2gh}}{R}'
    cps = [r['sourceCpRange'][0] for r in fields[0]['instructionRuns']]
    assert len(cps) == len(set(cps)) and cps == sorted(cps)
    assert all(r['end'] - r['start'] == 1 for r in fields[0]['instructionRuns'])


@pytest.mark.parametrize('prefix', [' EQ \\F(x', ' eq\t\\F(long', ' EQ \\A(first,'])
def test_three_level_eq_prefixes_use_only_their_own_contiguous_source_cps(prefix):
    instruction = prefix + '\x13 EQ \x13 EQ y \x15 z \x15,w) '
    fields = read(eq_fixture(instruction))['entries']
    assert len(fields) == 3
    outer, middle, inner = fields
    assert all(f['mappingStatus'] == 'mapped' and f['equation']['status'] == 'ready' for f in fields)
    assert middle['parentBeginCp'] == outer['beginCp'] and inner['parentBeginCp'] == middle['beginCp']
    assert '\x13' not in outer['instruction'] and '\x15' not in outer['instruction']
    assert 'y' in outer['equation']['text'] and 'z' in outer['equation']['text']
    controls = {f[key] for f in fields for key in ('beginCp', 'endCp')}
    assert not controls.intersection(r['sourceCpRange'][0] for r in outer['instructionRuns'])
    for proof in outer['instructionEvidence']['nestedComposition']:
        cps = proof['prefixCpRange']
        assert not controls.intersection(range(*cps))


def test_a_broken_local_keyword_cannot_use_descendant_letters_or_clear_independent_fields(tmp_path):
    instruction = ' EQ \\F(x\x13 E\x13 EQ Q \x15 z \x15,w) \x15 next \x13 EQ \\R(9) '
    fixture = eq_fixture(instruction)
    value = read(fixture)
    fields = value['entries']
    assert len(fields) == 4 and fields[0]['mappingStatus'] == 'unmapped'
    assert fields[-1]['parentBeginCp'] is None and fields[-1]['equation']['text'] == r'\sqrt{9}'
    assert any(d['code'] == 'DOC_EQ_NESTED_FIELD_UNSUPPORTED' for d in fields[0]['diagnostics'])
    source, _ = eq_file(tmp_path, instruction)
    from dsh_document_worker.word_protocol import legacy_inventory
    inventory = legacy_inventory(source, {})
    retained = inventory['fieldEvidence']['entries']
    assert len(retained) == 4 and retained[-1]['equation']['text'] == r'\sqrt{9}'


@pytest.mark.parametrize('outer,child', [
    (r'\A', 'a,b'), (r'\A', 'a;b'), (r'\F', 'a,b'), (r'\F', 'a;b'),
    (r'\A', 'a(b)'), (r'\A', ''),
])
def test_nested_root_literal_punctuation_cannot_become_parent_argument_syntax(outer, child):
    instruction = ' EQ ' + outer + '(x\x13 EQ ' + child + ' \x15,y) '
    entry = admitted(eq_fixture(instruction))
    assert entry['mappingStatus'] == 'mapped' and entry['currentViewAdmission'] == 'accepted'
    assert entry['equation']['status'] == 'partial' and 'text' not in entry['equation']
    assert any(d['code'] == 'DOC_EQ_NESTED_COMPOSITION_UNPROVED' for d in entry['equation']['diagnostics'])


@pytest.mark.parametrize('literal', [r'a\,b', r'a\;b', r'a\(b\)', r'a\\b'])
def test_nested_explicit_literal_escapes_preserve_parent_argument_boundaries(literal):
    entry = admitted(eq_fixture(' EQ \\F(x\x13 EQ ' + literal + ' \x15,y) '))
    assert entry['equation']['status'] == 'ready'
    assert not any(p.get('rootLiteralDelimiterCps') or p.get('unproved') for p in entry['instructionEvidence']['nestedComposition'])


def test_nested_complete_command_and_its_internal_separators_remain_composable():
    entry = admitted(eq_fixture(' EQ \\F(x\x13 EQ \\A(a,b) \x15,y) '))
    assert entry['equation']['status'] == 'ready'
    assert r'\begin{array}' in entry['equation']['text']


def test_child_cannot_complete_a_parent_switch_name_or_argument_delimiter():
    entry = admitted(eq_fixture(' EQ \\F\x13 EQ (x,y) \x15 '))
    assert entry['equation']['status'] == 'partial' and 'text' not in entry['equation']


@pytest.mark.parametrize('mode', ['other-type', 'cached-child', 'zombie-child', 'mixed-hidden', 'mixed-deleted'])
def test_unsafe_nested_fields_never_become_outer_eq_formulas(mode):
    inner = '\x13 EQ \\R(2) ' + ('\x14cached' if mode == 'cached-child' else '') + '\x15'
    instruction = ' EQ \\F(x' + inner + ',y) '
    child = 1 + instruction.index('\x13')
    child_end = 1 + instruction.index('\x15')
    fixture = eq_fixture(instruction, field_types={child: 35} if mode == 'other-type' else None,
                         end_flags={child_end: 0x42} if mode == 'zombie-child' else None)
    if mode.startswith('mixed-'):
        add_char_props(fixture, [child + 5], sprm(0x083C if mode == 'mixed-hidden' else 0x0800, 1))
    entry = admitted(fixture)
    assert entry['mappingStatus'] == 'unmapped' and entry['currentViewAdmission'] == 'not-established'
    assert entry['equation'] is None


def test_cached_eq_result_is_not_replaced_by_guessed_instruction_content():
    entry = admitted(eq_fixture(' EQ \\F(x,y) \x14cached'))
    assert entry['mappingStatus'] == 'unmapped'
    assert any(d['code'] == 'DOC_EQ_FIELD_FLAGS_UNSUPPORTED' for d in entry['diagnostics'])


def test_nested_prefix_style_is_not_silently_removed_from_semantics():
    instruction = ' EQ \\F(x\x13 EQ \\R(2) \x15,y) '
    fixture = eq_fixture(instruction)
    add_char_props(fixture, [1 + instruction.index('\x13') + 2], sprm(0x2A48, 1))
    entry = admitted(fixture)
    assert entry['currentViewAdmission'] == 'accepted' and entry['equation']['status'] == 'partial'
    assert 'text' not in entry['equation']
    assert any(d['code'] == 'DOC_EQ_NESTED_PREFIX_STYLE_UNSUPPORTED' for d in entry['equation']['diagnostics'])


@pytest.mark.parametrize('cp,properties', [(0, sprm(0x0855, 0)), (0, sprm(0x2A48, 1)), (7, sprm(0x080A, 1))])
def test_unproved_control_or_object_character_properties_are_rejected(cp, properties):
    fixture = eq_fixture()
    add_char_props(fixture, [cp], properties)
    entry = admitted(fixture)
    assert entry['mappingStatus'] == 'unmapped' and entry['currentViewAdmission'] == 'not-established'


def test_instruction_evidence_result_budget_does_not_leave_a_mapped_formula():
    entry = admitted(eq_fixture(), maxWordFieldEquationResultBytes=1)
    assert entry['mappingStatus'] == 'unmapped' and entry['equation'] is None
    assert 'instructionEvidence' not in entry


def eq_file(tmp_path, instruction=r' EQ \F(v0,g) '):
    fixture = eq_fixture(instruction)
    _, word, table, _ = fixture
    word.extend(b'\0' * max(0, 4096 - len(word)))
    table.extend(b'\0' * max(0, 4096 - len(table)))
    streams = {'WordDocument': bytes(word), '0Table': bytes(table), 'Extra': b'original'.ljust(4096, b'\0'),
               'ObjectPool/_700/Equation Native': native('unused').ljust(4096, b'\0')}
    payload, _ = cfb_bytes(streams)
    source = tmp_path / 'eq.doc'
    source.write_bytes(payload)
    entry = admitted(fixture)
    entry.update(sourceId='eq-field-0', originalSha256=sha256(payload).hexdigest())
    return source, entry


def test_eq_bookmarks_reverify_instruction_styles_and_preserve_other_streams(tmp_path):
    source, entry = eq_file(tmp_path)
    original = source.read_bytes()
    result = prepare_field_bookmarks(source, tmp_path / 'prepared.doc', [entry])
    assert result['status'] == 'prepared', result
    marker = result['mapping'][0]
    assert marker['sourceKind'] == 'eq-instruction' and marker['instructionSha256'] == entry['instructionSha256']
    assert 'streamSha256' not in marker and 'storagePath' not in marker
    assert source.read_bytes() == original
    streams = streams_from(tmp_path / 'prepared.doc')
    rows, _, _ = read_bookmarks(streams)
    assert rows[0]['beginCp'] == 0 and rows[0]['endCpExclusive'] == entry['endCp'] + 1
    assert streams['Extra'] == streams_from(source)['Extra']
    forged = deepcopy(entry)
    forged['instruction'] = forged['instruction'].replace('v0', 'x0')
    forged['instructionSha256'] = instruction_sha256(forged['instruction'], forged['instructionRuns'])
    rejected = prepare_field_bookmarks(source, tmp_path / 'forged.doc', [forged])
    assert rejected['status'] == 'unavailable'
    assert any(d['code'] == 'DOC_BOOKMARK_EQ_MISMATCH' for d in rejected['diagnostics'])


def test_partial_static_syntax_keeps_exact_position_bookmark(tmp_path):
    source, entry = eq_file(tmp_path, r' EQ \unknown(x) ')
    assert entry['equation']['status'] == 'partial'
    result = prepare_field_bookmarks(source, tmp_path / 'partial.doc', [entry])
    assert result['status'] == 'prepared' and result['mapping'][0]['sourceKind'] == 'eq-instruction'


@pytest.mark.parametrize('size,digest,top_count,expected', [
    pytest.param(304640, 'd9b0405376e706fe21737538cfe247c7c08c60bdf0b3ff35b697ef06d7f3cab2', 41,
                 {2320: r'\frac{1}{2}', 2994: r'\frac{v_0}{g}'}, id='corpus-doc-1'),
    pytest.param(218624, '6995ba1c9c4ea40d764338d8b4239fe4c53d2dabb9131386e8467f6e94b7da75', 30,
                 {356: r'\frac{h}{（m_{1}＋m_{2}－m_{3}）c^2}', 4188: r'\frac{mv_0}{∆t}'}, id='corpus-doc-2'),
])
def test_real_eq_styles_symbols_and_top_level_source_positions(tmp_path, size, digest, top_count, expected):
    source = corpus_document('doc', size, digest)
    if source is None:
        pytest.skip('Private read-only dataset is not present.')
    original = source.read_bytes()
    with olefile.OleFileIO(source) as ole:
        word, table = ole.openstream('WordDocument').read(), ole.openstream('1Table').read()
        parsed = read_pieces(word, table, {})
        result = read_equation_fields(ole, word, table, parsed, decode_equations=False)
        apply_field_visibility(word, table, parsed, result['entries'])
    fields = [e for e in result['entries'] if e.get('sourceKind') == 'eq-instruction']
    assert all(e['mappingStatus'] == 'mapped' and e['currentViewAdmission'] == 'accepted' for e in fields)
    top = [e for e in fields if e['depth'] == 0]
    assert len(top) == top_count
    by_cp = {e['beginCp']: e for e in fields}
    assert {cp: by_cp[cp]['equation']['text'] for cp in expected} == expected
    for e in result['entries']:
        e.update(originalSha256=sha256(original).hexdigest(), sourceId=f'field-{e["beginCp"]}')
    bookmarks = prepare_field_bookmarks(source, tmp_path / 'prepared.doc', result['entries'])
    assert bookmarks['status'] == 'prepared', bookmarks
    eq_markers = [m for m in bookmarks['mapping'] if m.get('sourceKind') == 'eq-instruction']
    assert len(eq_markers) == top_count
    assert source.read_bytes() == original
