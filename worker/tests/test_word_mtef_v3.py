import struct

import pytest

from dsh_document_worker.word_mtef import _latex, parse_mtef
from dsh_document_worker.word_mtef_v3 import LegacyReader


def char(text, face=3, flags=0):
    return bytes([2 | flags << 4, face + 128]) + struct.pack("<H", ord(text))


def line(content):
    return b"\x01" + content + b"\x00"


def template(selector, variation, *slots):
    return bytes([3, selector, variation, 0]) + b"".join(slots) + b"\x00"


def decode(body):
    reader = LegacyReader(bytes([3, 1, 1, 3, 0]) + body)
    reader.pos = 5
    nodes = reader.sequence()
    return reader, nodes, _latex(nodes, reader)


def test_legacy_function_face_uses_shared_semantic_operator_rendering():
    result = parse_mtef(bytes([3, 1, 1, 3, 0])+line(b''.join(char(c, face=2) for c in 'cos')+char('3', face=8))+b'\x00')
    assert result['text'] == r'\cos3'
    assert result['provenance']['mtefVersion'] == 3
    assert result['provenance']['readability']['sourceFunctions'][0]['name'] == 'cos'


def test_legacy_fraction_subscript_and_unicode_symbols():
    body = b"\x0a" + line(template(14, 0,
        line(char("y") + template(15, 1, line(char("1", face=8)), b"\x11")),
        line(char("y") + template(15, 1, line(char("2", face=8)), b"\x11")))) + b"\x00"
    reader, nodes, latex = decode(body)
    assert latex.startswith(r"\frac{")
    assert latex.count("y") == 2
    assert r"_{1}" in latex and r"_{2}" in latex
    assert reader.pos == len(reader.data)
    assert not reader.diagnostics
    assert nodes[0]["children"][0]["legacySelector"] == 14
    result = parse_mtef(bytes([3, 1, 1, 3, 0]) + body)
    assert result["text"] == r"\frac{y_1}{y_2}"
    assert result["sourceCoverage"] == "accounted"
    _, _, latex = decode(line(char("ρ", 4) + char("∉", 6)) + b"\x00")
    assert r"\rho" in latex and r"\notin" in latex


@pytest.mark.parametrize('glyph',['⋯','∘','∩','∪'])
def test_verified_mt_extra_unicode_subset_is_kept_but_other_font_positions_are_unresolved(glyph):
    reader,_,latex=decode(line(char(glyph,face=11))+b'\x00')
    assert 'MTEF' not in latex and not reader.diagnostics
    unknown,_,latex=decode(line(char('a',face=11)+char('∀',face=11))+b'\x00')
    assert 'font-position' in latex and any(i['code']=='MTEF_CHAR_ENCODING' for i in unknown.diagnostics)


def test_declared_times_new_roman_minus_is_text_but_webdings_remains_unverified():
    reader,_,latex=decode(b'\x08\x01\x00Times New Roman\x00'+line(char('-',face=-1))+b'\x00')
    assert latex=='-' and not reader.diagnostics
    reader,_,latex=decode(b'\x08\x01\x00Webdings\x00'+line(char('-',face=-1))+b'\x00')
    assert 'font-position' in latex and reader.diagnostics


def test_verified_big_operator_slots_and_arrow_caption_normalize_without_losing_children():
    for selector,glyph,macro in [(29,'∑',r'\sum'),(35,'∪',r'\bigcup')]:
        reader,_,latex=decode(template(selector,1,line(char('x')),line(char('0')),line(char('n')),char(glyph,face=11 if selector==35 else 6))+b'\x00')
        assert latex==macro+'_{0}^{n} x' and not reader.diagnostics
    reader,_,latex=decode(template(19,0,line(char('a')),char('→',face=6))+b'\x00')
    assert latex==r'\overset{a}{\rightarrow}' and not reader.diagnostics
    reader,_,latex=decode(template(19,0,line(char('a')),char('←',face=6))+b'\x00')
    assert 'MTEF' in latex and reader.diagnostics


@pytest.mark.parametrize('selector,wrong_glyph',[(29,'∏'),(35,'∩')])
def test_big_operator_rejects_mismatched_saved_glyph_and_missing_slots(selector,wrong_glyph):
    for body in (template(selector,1,line(char('x')),line(char('0')),line(char('n')),char(wrong_glyph,face=6)),
                 template(selector,1,line(char('x')))):
        reader,_,latex=decode(body+b'\x00')
        assert 'MTEF' in latex and 'x' in latex
        assert any(issue['code']=='MTEF_LEGACY_TEMPLATE_UNSUPPORTED' for issue in reader.diagnostics)
        assert r'\sum' not in latex and r'\bigcup' not in latex


@pytest.mark.parametrize('selector,glyph',[(29,'∑'),(35,'∪')])
def test_big_operator_accepts_empty_limit_lines_only_in_the_verified_layout(selector,glyph):
    face=11 if selector==35 else 6
    reader,_,latex=decode(template(selector,0,line(char('x')),line(char('0')),b'\x11',char(glyph,face=face))+b'\x00')
    assert not reader.diagnostics and '_{0}' in latex and '^{' not in latex
    reader,_,latex=decode(template(selector,2,line(char('x')),b'\x11',b'\x11',char(glyph,face=face))+b'\x00')
    assert not reader.diagnostics and '_{' not in latex and '^{' not in latex
    for body in (template(selector,0,line(char('x')),line(char('0')),line(char('n')),char(glyph,face=face)),
                 template(selector,2,line(char('x')),line(char('0')),b'\x11',char(glyph,face=face)),
                 template(selector,1,line(char('x')),line(char('0')),line(char('n')),line(char(glyph,face=face))),
                 template(selector,1,line(char('x')),line(char('0')),line(char('n')),char(glyph,face=face),line(char('z')))):
        reader,_,latex=decode(body+b'\x00')
        assert 'MTEF' in latex and reader.diagnostics


def test_normal_slash_fraction_and_upper_custom_operator_preserve_mathematical_structure():
    reader,_,latex=decode(template(41,0,line(char('a')),line(char('b')))+b'\x00')
    assert latex==r'\frac{a}{b}' and not reader.diagnostics
    assert 'diagonal fraction' in reader.layout_notes[0]
    reader,_,latex=decode(template(42,0,b'\x11',b'\x11',char('i'),char('R'))+b'\x00')
    assert latex==r'R^{i} ' and not reader.diagnostics
    reader,_,latex=decode(template(42,0,b'\x11',b'\x11',line(char('i')),line(char('R')))+b'\x00')
    assert latex==r'R^{i} ' and not reader.diagnostics
    for body in (template(42,0,b'\x11',b'\x11',char('i')),template(41,9,line(char('x')),line(char('y')))):
        reader,_,latex=decode(body+b'\x00')
        assert 'MTEF' in latex and reader.diagnostics


@pytest.mark.parametrize('trailer', [b'\x00\x09\x00', b'\x01\x19\x00'])
def test_legacy_post_end_bytes_are_source_bound_without_guessing_selection_or_padding(trailer):
    body=bytes([3,1,1,3,0])+b'\x0a'+line(char('x'))+b'\x00'
    result=parse_mtef(body+trailer)
    assert result['sourceCoverage']=='partial'
    assert result['text'].startswith('x') and 'trailing' in result['text']
    diagnostic=result['diagnostics'][0]
    assert diagnostic['code']=='MTEF_TRAILING_DATA'
    assert diagnostic['offset']==len(body)
    assert diagnostic['byteLength']==3 and diagnostic['previewHex']==trailer.hex()
    assert not result['provenance']['sourceFullyParsed']
    assert result['provenance']['mathematicalContent']=='partial'


def test_legacy_zero_only_storage_tail_retains_evidence_without_claiming_full_byte_parse():
    body=bytes([3,1,1,3,0])+b'\x0a'+line(char('x'))+b'\x00'
    result=parse_mtef(body+b'\x00\x00\x00')
    assert result['text']=='x' and not result['diagnostics']
    assert result['sourceCoverage']=='accounted'
    assert not result['provenance']['sourceFullyParsed']
    source=result['provenance']['ignoredZeroTailRange']
    assert source['offset']==len(body) and source['byteLength']==3
    assert source['previewHex']=='000000'


def test_legacy_embellishment_uses_high_tag_nibble_bit_two():
    reader, _, latex = decode(line(char("x", flags=2) + b"\x06\x09\x00" + char("z")) + b"\x00")
    assert latex == r"\hat{x}z"
    assert not reader.diagnostics


@pytest.mark.parametrize("offset", [b"\x81\x7f", b"\x80\x80" + struct.pack("<hh", 512, -256)])
def test_legacy_nudge_and_null_line_do_not_consume_following_records(offset):
    reader, nodes, latex = decode(b"\x81" + offset + char("x") + b"\x00\x11" + line(char("z")) + b"\x00")
    assert latex == "xz"
    assert len(nodes) == 3
    assert not nodes[1]["children"]
    assert not reader.diagnostics


def test_legacy_ruler_and_variable_size_records_preserve_alignment():
    ruler = b"\x02" + bytes([0, 40, 0, 2, 80, 0])
    sizes = b"\x09\x65" + struct.pack("<h", -320) + b"\x09\x64\x00" + struct.pack("<h", 200) + b"\x09\x00\x80"
    reader, _, latex = decode(sizes + b"\x61\x20\x00" + ruler + char("a") + b"\x00\x00")
    assert latex == "a"
    assert reader.pos == len(reader.data)
    assert not reader.diagnostics


def test_legacy_matrix_partition_bytes_are_not_cells():
    cells = [line(char(text)) for text in "1234"]
    reader, _, latex = decode(bytes([5, 1, 2, 1, 2, 2, 0x40, 0]) + b"".join(cells) + b"\x00\x00")
    assert latex == r"\begin{matrix}1 & 2\\3 & 4\end{matrix}"
    assert [issue["code"] for issue in reader.diagnostics] == ["MTEF_MATRIX_PARTITIONS"]


def test_unverified_template_preserves_children_in_partial_latex():
    reader, nodes, latex = decode(template(41, 9, line(char("x")), line(char("y"))) + b"\x00")
    assert nodes[0]["legacySelector"] == 41
    assert "x ; y" in latex
    assert "MTEF" in latex and "template" in latex and "141" in latex
    assert {issue["code"] for issue in reader.diagnostics} == {"MTEF_LEGACY_TEMPLATE_UNSUPPORTED", "MTEF_LATEX_PARTIAL"}


@pytest.mark.parametrize("font_name", [b"Symbol", b"Unidentified glyph font"])
def test_explicit_font_index_is_visible_without_a_verified_font_encoding(font_name):
    reader, _, latex = decode(b"\x08\x03\x00" + font_name + b"\x00" + line(char("a", face=-3)) + b"\x00")
    assert reader.fonts[3]["name"] == font_name.decode("ascii")
    assert "font-position" in latex and "97" in latex
    assert any(issue["code"] == "MTEF_CHAR_ENCODING" for issue in reader.diagnostics)


@pytest.mark.parametrize("body", [b"\x08\x03\x00No terminator", b"\x01\x02\x83", b"\x01\x00", b"\x31\x00"])
def test_legacy_truncation_and_unknown_flags_stop_with_bounded_diagnostics(body):
    reader, nodes, _ = decode(body)
    assert reader.stopped
    assert reader.diagnostics
    assert any(node["tag"] == "unknown" or node.get("children") for node in nodes)


def test_legacy_nested_content_hits_the_shared_reader_depth_budget():
    reader, _, _ = decode(b"\x01" * 98 + char("x") + b"\x00" * 99)
    assert reader.stopped
    assert any(issue["code"] == "MTEF_BUDGET_EXCEEDED" for issue in reader.diagnostics)
