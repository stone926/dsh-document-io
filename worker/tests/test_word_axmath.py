from hashlib import sha256
import math
import struct

import pytest

from dsh_document_worker.word_axmath import AxMathError, decode_axmath, parse_axmath_contents


def cstring(text):
    count = len(text.encode("utf-16-le"))//2
    length = bytes([count]) if count < 255 else b"\xff"+struct.pack("<H", count)
    return b"\xff\xfe\xff"+length+text.encode("utf-16-le")


def node(kind, glyph=0, rows=(), *, flags=0, style=0, tail=b""):
    header = b"\x01"+struct.pack("<IBHIII", kind, style, glyph, 0, flags, len(rows))
    return header+b"".join(b"\0"*19+row+b"\0" for row in rows)+tail


def char(text, upright=False):
    return b"".join(node(1 if upright else 2, ord(c)) for c in text)


def contents(body, font="Times New Roman|Times New Roman"):
    return cstring(font)+cstring("*AMS/LaTeX 标准数学公式字体")+b"\0"*392+b"\x01"+b"\0"*22+body+b"\0\0"+struct.pack("<ff", 40, 20)


def visible(result):
    return result["text"].replace(r"\ ", " ").replace(r"\_", "_")


def test_axmath_upright_names_and_prose_merge_without_guessing_function_role():
    result = parse_axmath_contents(contents(char('cos', upright=True)+char('汉字')))
    assert result['text'] == r'\mathrm{cos}\text{汉字}'
    assert result['sourceCoverage'] == 'accounted'
    assert result['provenance']['readability']['changes'] == {'merge-mathrm': 2, 'merge-text': 1}


def storage(data, name="Contents"):
    assert len(data) >= 4096
    sectors = math.ceil(len(data)/512)
    assert sectors+2 < 128
    header = bytearray(512)
    header[:8] = bytes.fromhex("d0cf11e0a1b11ae1")
    struct.pack_into("<HHHH", header, 24, 0x3E, 3, 0xFFFE, 9)
    struct.pack_into("<H", header, 32, 6)
    struct.pack_into("<IIIIIIIII", header, 40, 0, 1, 1, 0, 4096, 0xFFFFFFFE, 0, 0xFFFFFFFE, 0)
    struct.pack_into("<109I", header, 76, 0, *([0xFFFFFFFF]*108))
    fat_entries = [0xFFFFFFFD, 0xFFFFFFFE]+list(range(3, sectors+2))+[0xFFFFFFFE]
    fat = struct.pack("<128I", *fat_entries, *([0xFFFFFFFF]*(128-len(fat_entries))))
    directory = bytearray(512)
    for i, (entry_name, kind, start, size, child) in enumerate([
        ("Root Entry", 5, 0xFFFFFFFE, 0, 1), (name, 2, 2, len(data), 0xFFFFFFFF),
    ]):
        offset = i*128
        encoded = (entry_name+"\0").encode("utf-16-le")
        directory[offset:offset+len(encoded)] = encoded
        struct.pack_into("<HBBIII", directory, offset+64, len(encoded), kind, 1, 0xFFFFFFFF, 0xFFFFFFFF, child)
        struct.pack_into("<IQ", directory, offset+116, start, size)
    return bytes(header)+fat+bytes(directory)+data.ljust(sectors*512, b"\0")


def test_cfb_stream_provenance_and_font_label_is_not_formula():
    body = char("F")+node(0x419)+char("qE")
    data = contents(body, font="Times New Roman;"*300)
    payload = storage(data)
    result = decode_axmath(payload)
    assert result["text"] == "F=qE"
    assert result["sourceCoverage"] == "accounted"
    assert result["provenance"]["stream"] == "Contents"
    assert result["provenance"]["streamSha256"] == sha256(data).hexdigest()
    assert result["provenance"]["objectSha256"] == sha256(payload).hexdigest()
    assert result["provenance"]["sourceFullyParsed"]
    assert result["provenance"]["consumedBytes"] == len(data)
    assert result["provenance"]["mathematicalEquivalence"] == "not-independently-verified"
    assert "LaTeX" not in result["text"]


@pytest.mark.parametrize('code',[0x7f,0x85])
def test_control_characters_are_partial_with_axmath_reason(code):
    result=parse_axmath_contents(contents(char('a')+node(2,code)+char('b')))
    assert result['sourceCoverage']=='partial' and result['provenance']['fallbackRequired']
    assert result['diagnostics'][0]['code']=='AXMATH_LATEX_PARTIAL'
    assert f'U+{code:04X}' in result['diagnostics'][0]['message']
    assert result['text'].startswith('a') and result['text'].endswith('b')


def test_word_graph_axmath_reading_retains_exact_payload_and_preview(tmp_path):
    from test_word_graph import build,objects,R
    from zipfile import ZipFile
    from io import BytesIO
    from PIL import Image
    payload=storage(contents(char('x')+node(0x419)+node(0x80,rows=(char('a'),char('b'))),font='Times New Roman;'*300))
    image=BytesIO();Image.new('RGB',(10,10),'white').save(image,format='PNG')
    graph=build(tmp_path,'<x:p><x:r><x:object><v:shape><v:imagedata r:id="im"/></v:shape><o:OLEObject r:id="math" ProgID="Equation.AxMath"/></x:object></x:r></x:p>',
                rels=[('math',R+'oleObject','embeddings/math.bin',False),('im',R+'image','media/preview.png',False)],
                extra={'word/embeddings/math.bin':payload,'word/media/preview.png':image.getvalue()})
    obj=objects(graph,'object')[0]
    reps=[rep for rep in graph['representations'] if rep['sourceId']==obj['sourceId']]
    assert any(rep['kind']=='latex' and rep['text']==r'x=\frac{a}{b}' for rep in reps)
    assert any(rep['kind']=='static-image' for rep in reps)
    with ZipFile(tmp_path / 'source.docx') as archive:
        assert archive.read(obj['attributes']['embeddedSources'][0]['part']) == payload
    assert obj['attributes']['embeddedMath'][0]['provenance']['stream']=='Contents'
    assert obj['attributes']['embeddedMath'][0]['provenance']['part']=='word/embeddings/math.bin'


def test_fraction_root_fences_and_visual_script_slot_order():
    power = node(0xAF, rows=(char("3", True), char("2", True)))
    left = char("G")+node(0x80, rows=(char("Mm")+node(0xAE, rows=(char("2", True),)), char("r")+power))
    right = char("m")+node(0xAE, rows=(char("2", True),))
    right += node(0x151, rows=(node(0x80, rows=(node(0x88, rows=(char("2π", True),)), char("T")+node(0xAE, rows=(char("2", True),)))),))
    right += node(0xAD, rows=(char("2", True),))+char("r")+node(0xAE, rows=(char("2", True),))
    result = parse_axmath_contents(contents(left+node(0x419)+right))
    assert result["sourceCoverage"] == "accounted"
    assert r"\frac{Mm_2}{r^3_2}" in result["text"]
    assert r"\sqrt{2\pi}" in result["text"]
    assert r"}^{2}r_2" in result["text"]
    assert result["provenance"]["records"][str(0x80)] == 2


def test_left_nuclear_scripts_and_absolute_value_keep_slot_order():
    body = node(0xBF, rows=(char("240", True), char("94", True)))+char("Pu", True)
    body += node(0x419)+node(0x155, rows=(char("x"),))+node(0x428)+char("1", True)
    result = parse_axmath_contents(contents(body))
    assert result["text"] == r"{}^{240}_{94}\mathrm{Pu}=\left|x\right|\ll1"
    assert result["sourceCoverage"] == "accounted"


def test_outline_reads_explicit_unicode_not_library_index_or_font_label():
    body = b"\x01"+struct.pack("<IBHIII", 6, 0, 0x1B3, 0, 0, 2)
    body += struct.pack("<ffBffB", 0, 0, 0, 1, 1, 1)
    body += struct.pack("<8fHI", 1, 2, 3, 0, 0, 1, 0, 0, ord("v"), 0)
    result = parse_axmath_contents(contents(body+node(0xAE, rows=(char("0", True),))))
    assert result["text"] == "v_0"
    assert result["sourceCoverage"] == "accounted"


def test_unknown_symbol_and_unknown_template_are_visible_and_preserve_known_children():
    body = char("x")+node(0x499)+node(0x199, rows=(char("ab"),))+char("y")
    result = parse_axmath_contents(contents(body))
    assert result["sourceCoverage"] == "partial"
    assert "AxMath symbol 0x499" in visible(result)
    assert "AxMath template 0x199" in visible(result)
    assert result["text"].endswith("{ab}y")
    assert result["provenance"]["sourceFullyParsed"]
    assert result["provenance"]["fallbackRequired"]


def test_unknown_record_without_children_is_skipped_and_later_content_decodes():
    data = contents(char("x")+node(9)+char("y"))
    result = parse_axmath_contents(data)
    offset = result["provenance"]["headerBytes"]+20
    assert result["sourceCoverage"] == "partial"
    assert result["text"].startswith("x") and result["text"].endswith("y")
    assert "AxMath record 0x9" in visible(result)
    diagnostic = result["diagnostics"][0]
    assert diagnostic["code"] == "AXMATH_RECORD_UNSUPPORTED"
    assert diagnostic["offset"] == offset and diagnostic["recordStatus"] == "skipped-record"
    assert result["provenance"]["sourceFullyParsed"]
    assert result["provenance"]["uninterpretedRanges"] == [dict(
        offset=offset, byteLength=20, sha256=sha256(data[offset:offset+20]).hexdigest(),
        previewHex=data[offset:offset+20].hex(), previewTruncated=False, recordStatus="skipped-record")]


def test_unknown_record_declaring_children_stops_at_its_own_offset():
    data = contents(char("x")+node(9, rows=(char("a"),))+char("y"))
    _assert_unknown_record_failure(data)


def test_unknown_record_followed_by_an_unreadable_marker_stops_at_its_own_offset():
    data = contents(char("x")+node(9)+b"\x02"+char("y"))
    _assert_unknown_record_failure(data)


def _assert_unknown_record_failure(data):
    result = parse_axmath_contents(data)
    offset = result["provenance"]["headerBytes"]+20
    assert result["sourceCoverage"] == "partial"
    assert result["text"].startswith("x")
    assert not result["text"].endswith("y")
    assert result["diagnostics"][0]["code"] == "AXMATH_RECORD_UNSUPPORTED"
    assert result["diagnostics"][0]["offset"] == offset
    assert result["provenance"]["uninterpretedRanges"][0]["offset"] == offset
    assert not result["provenance"]["sourceFullyParsed"]


@pytest.mark.parametrize("kind", [0x80, 0xAF])
def test_truncated_nested_template_retains_prefix_without_index_error(kind):
    data = contents(char("a")+node(kind, rows=(char("x"), char("y"))))
    header = parse_axmath_contents(data)["provenance"]["headerBytes"]
    result = parse_axmath_contents(data[:header+20+20+19+20])
    assert result["sourceCoverage"] == "partial"
    assert "a" in result["text"]
    assert "AXMATH_INVALID_DATA" in visible(result)
    assert "missing template slot" in visible(result)


def test_changed_root_layout_cannot_be_recovered_by_searching_later_bytes():
    data = bytearray(contents(char("x")))
    header = parse_axmath_contents(data)["provenance"]["headerBytes"]
    data[header-1] = 1
    result = parse_axmath_contents(bytes(data))
    assert result["sourceCoverage"] == "partial"
    assert "AXMATH_LAYOUT_UNSUPPORTED" in visible(result)
    assert result["provenance"]["records"] == {}
    assert not result["provenance"]["sourceFullyParsed"]


@pytest.mark.parametrize("suffix", [b"\0", b"junk"])
def test_any_trailing_bytes_are_explicit_uninterpreted_ranges(suffix):
    data = contents(char("x"))
    result = parse_axmath_contents(data+suffix)
    assert result["sourceCoverage"] == "partial"
    assert result["provenance"]["uninterpretedRanges"][0]["offset"] == len(data)
    assert not result["provenance"]["sourceFullyParsed"]


def test_variant_spacing_and_unresolved_unicode_do_not_silently_disappear():
    body = node(0x65, glyph=1)+char("\ue123")+node(0x419, flags=8)+char("a")
    result = parse_axmath_contents(contents(body))
    assert result["sourceCoverage"] == "partial"
    assert "spacing variant" in visible(result)
    assert "U+E123" in result["text"]
    assert "unrecognized node style/flags" in visible(result)
    assert result["text"].endswith("a")


def test_known_template_character_data_is_explicitly_partial():
    result = parse_axmath_contents(contents(node(0x88, glyph=ord("y"), rows=(char("x"),))))
    assert result["sourceCoverage"] == "partial"
    assert r"\sqrt{x}" in result["text"]
    assert "template with unexpected character data" in visible(result)


def test_missing_stream_and_size_budget_are_explicit_errors():
    data = contents(char("x"), font="Times New Roman;"*300)
    with pytest.raises(AxMathError) as missing:
        decode_axmath(storage(data, "Other"))
    assert missing.value.code == "AXMATH_STREAM_MISSING"
    with pytest.raises(AxMathError) as large:
        parse_axmath_contents(b"x"*1_000_001)
    assert large.value.code == "AXMATH_BUDGET_EXCEEDED"


def test_empty_equation_and_bad_known_slot_count_require_fallback():
    result = parse_axmath_contents(contents(b""))
    assert result["text"] == r"\text{[AxMath empty equation]}"
    assert result["sourceCoverage"] == "partial"
    body = char("a")+node(0x80, rows=(char("x"),))+char("b")
    result = parse_axmath_contents(contents(body))
    assert "AXMATH_TEMPLATE_UNSUPPORTED" in visible(result)
    assert result["sourceCoverage"] == "partial"
    assert not result["provenance"]["sourceFullyParsed"]
