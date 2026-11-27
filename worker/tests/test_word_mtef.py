import struct
from hashlib import sha256
import pytest
from dsh_document_worker.word_mtef import parse_mtef, decode_equation_native, Reader


def char(value,face=3,flags=0):
    return bytes([2,flags,face+128])+struct.pack('<H',ord(value))


def line(data):
    return b'\x01\x00'+data+b'\x00'


def template(selector,variation,*slots):
    return bytes([3,0,selector,variation,0])+b''.join(slots)+b'\x00'


def mtef(body):
    return b'\x05\x01\x00\x06\x00DSMT6\x00\x00'+body+b'\x00'


def future_record(tag,payload):
    assert len(payload)<255
    return bytes([tag,len(payload)])+payload


CORPUS_FUTURE_RECORD_MTEF=bytes.fromhex(
    "050100060944534d54360001662954655820496e707574204c616e677561676500683d5c66726163"
    "7b317d7b327d677b747d5e7b327d001357696e416c6c4261736963436f6465506167657300110554"
    "696d6573204e657720526f6d616e00110353796d626f6c001105436f7572696572204e6577001104"
    "4d54204578747261001357696e416c6c436f64655061676573001106cbcecce500120008210a5f45"
    "8f442f4150f4100f475f4150f21f1e4150f4150f4100f445f425f48f425f4100f4100f435f4100"
    "f48f45f42a5f48f48f4100f4100f40f48f417f48f4100f412a5f445f45f45f45f45f410f0c0100"
    "010001020202020002000101010003000100040005000a010010000000000000000f010200836800"
    "0204863d003d03000b00000f0001000f010200883100000f0001000f010200883200000002008367"
    "0002008374000f0003001c00000b010101000f01020088320000000000")


def native_ole(body):
    data=mtef(body)
    native=struct.pack('<HIHI4I',28,0x20000,0xC1,len(data),0,0,0,0)+data
    assert len(native)<4096
    header=bytearray(512)
    header[:8]=bytes.fromhex('d0cf11e0a1b11ae1')
    struct.pack_into('<HHHH',header,24,0x3e,3,0xfffe,9)
    struct.pack_into('<H',header,32,6)
    struct.pack_into('<IIIIIIIII',header,40,0,1,1,0,4096,0xfffffffe,0,0xfffffffe,0)
    struct.pack_into('<109I',header,76,0,*([0xffffffff]*108))
    fat=struct.pack('<128I',0xfffffffd,0xfffffffe,*range(3,10),0xfffffffe,*([0xffffffff]*118))
    directory=bytearray(512)
    for index,(name,kind,start,size,child) in enumerate([('Root Entry',5,0xfffffffe,0,1),('Equation Native',2,2,4096,0xffffffff)]):
        offset=index*128
        encoded=(name+'\0').encode('utf-16-le')
        directory[offset:offset+len(encoded)]=encoded
        struct.pack_into('<HBBIII',directory,offset+64,len(encoded),kind,1,0xffffffff,0xffffffff,child)
        struct.pack_into('<IQ',directory,offset+116,start,size)
    return bytes(header)+fat+bytes(directory)+native.ljust(4096,b'\0')


def test_native_storage_fraction_and_source_provenance():
    body=line(template(11,0,line(char('x')),line(char('2'))))
    result=decode_equation_native(native_ole(body))
    assert result['text']==r'\frac{x}{2}'
    assert result['provenance']['stream']=='Equation Native'
    assert result['provenance']['streamOffset']==28
    assert result['sourceCoverage']=='accounted'
    assert result['provenance']['mathematicalContent']=='decoded'
    assert result['provenance']['sourceFullyParsed']
    assert not result['provenance']['fallbackRequired']


def test_fully_parsed_metadata_only_source_stays_explicitly_empty_with_fallback():
    metadata=b'\x13WinCodePages\0\x11\x01Symbol\0\x12\x00\x00\x00\x00\x0a'
    result=decode_equation_native(native_ole(metadata))
    assert result['text']==r'\text{[MTEF empty equation]}'
    assert result['sourceCoverage']=='partial'
    assert result['provenance']['mathematicalContent']=='empty-source'
    assert result['provenance']['sourceFullyParsed']
    assert result['provenance']['uninterpretedRanges']==[]
    assert result['provenance']['fallbackRequired']
    diagnostic=result['diagnostics'][0]
    assert diagnostic['code']=='MTEF_EMPTY_OUTPUT'
    assert diagnostic['reason']=='empty-source' and diagnostic['parsedRecordCount']==4
    assert diagnostic['streamOffset']==28+result['provenance']['consumedBytes']


def test_decode_failure_keeps_unparsed_record_range_and_is_not_empty_source():
    prefix=mtef(line(char('x')))[:-1]
    data=prefix+b'\x02\x00\x83'
    result=parse_mtef(data)
    assert result['provenance']['mathematicalContent']=='partial'
    assert not result['provenance']['sourceFullyParsed']
    source=result['provenance']['uninterpretedRanges'][0]
    assert source['offset']==len(prefix)
    assert source['previewHex']==data[source['offset']:].hex()
    assert source['sha256']==sha256(data[source['offset']:]).hexdigest()
    assert 'MTEF' in result['text'] and 'x' in result['text']


def test_trailing_source_evidence_is_bounded_and_unknown_bytes_stay_partial():
    trailer=bytes(range(1,65))
    data=mtef(line(char('x')))+trailer
    result=parse_mtef(data)
    assert result['sourceCoverage']=='partial'
    diagnostic=next(d for d in result['diagnostics'] if d['code']=='MTEF_TRAILING_DATA')
    assert diagnostic['byteLength']==len(trailer)
    assert diagnostic['previewHex']==trailer[:32].hex() and diagnostic['previewTruncated']
    assert diagnostic['sha256']==sha256(trailer).hexdigest()
    assert result['provenance']['uninterpretedRanges']==[{k:v for k,v in diagnostic.items() if k not in ('code','message')}]


def test_ruler_nudge_and_matrix_partition_do_not_shift_content():
    ruler=b'\x01\x00\x20\x00'
    body=b'\x01\x0a\x81\x7f'+ruler+char('a')+b'\x00'
    result=parse_mtef(mtef(body))
    assert result['text']=='a' and not result['diagnostics']
    matrix=bytes([5,0,1,2,1,2,2,0,0])+b''.join(line(char(x)) for x in '1234')+b'\x00'
    assert parse_mtef(mtef(matrix))['text']==r'\begin{matrix}1 & 2\\3 & 4\end{matrix}'


def test_extended_integers_and_metadata_records_preserve_alignment():
    reader=Reader(b'\xff'+struct.pack('<H',32768-129)+b'\xff'+struct.pack('<H',300))
    assert reader.sint()==-129 and reader.uint()==300
    records=b'\x08\x01\x03'+b'\x09\x65\x80\xff'+b'\x09\x64\x01\xc8\x00'+b'\x09\x01\x80'
    assert parse_mtef(mtef(records+line(char('x'))))['text']=='x'


def test_macro_boundaries_and_prime_then_script_are_valid_groups():
    prime=char('x',flags=1)+bytes([6,0,5,0])
    script=template(28,0,b'\x01\x01',line(char('2')))
    result=parse_mtef(mtef(line(char('Δ')+char('E')+prime+script)))
    assert r'\Delta{}E' in result['text']
    assert r'{x^{\prime}}^2' in result['text']
    assert r'x^{\prime}^2' not in result['text']


def test_source_function_face_is_whitelisted_and_variable_products_stay_plain():
    body = line(b''.join(char(c, face=2) for c in 'sin')+char('3', face=8)+char('7', face=8)+char('°'))
    result = parse_mtef(mtef(body))
    assert result['text'] == r'\sin37°'
    assert result['provenance']['readability']['sourceFunctions'][0]['basis'] == 'MTEF fnFUNCTION=2'
    assert result['sourceCoverage'] == 'accounted'
    for face, expected in ((1, r'\mathrm{sin}'), (3, 'sin'), (2, r'\mathrm{foosin}')):
        source = 'foosin' if face == 2 else 'sin'
        result = parse_mtef(mtef(line(b''.join(char(c, face=face) for c in source))))
        assert result['text'] == expected
        assert result['provenance']['readability']['sourceFunctions'] == []
    for name in ('cosο', 'log10'):
        result = parse_mtef(mtef(line(b''.join(char(c, face=2) for c in name))))
        assert result['provenance']['readability']['sourceFunctions'] == []
        assert r'\cos' not in result['text'] and r'\log' not in result['text']


def test_function_start_boundaries_and_scripts_retain_source_roles():
    chars = b''.join(char(c, face=2, flags=2 if index == 3 else 0) for index, c in enumerate('sincos'))
    assert parse_mtef(mtef(line(chars)))['text'] == r'\sin\cos'
    script = template(28, 0, b'\x01\x01', line(char('2')))
    result = parse_mtef(mtef(line(b''.join(char(c, face=2) for c in 'cos')+script+char('x'))))
    assert result['text'] == r'{\cos}^{2}x'


def test_text_face_numbers_greek_and_prose_avoid_redundant_math_font_groups():
    body = line(b''.join(char(c, face=1) for c in '1.02π汉字'))
    result = parse_mtef(mtef(body))
    assert result['text'] == r'1.02\mathrm{\pi}\text{汉字}'
    assert result['sourceCoverage'] == 'accounted'


def test_infix_terminators_keep_source_operators_and_script_attachment():
    subscript = lambda digit: template(27, 0, line(char(digit)), b'\x01\x01')
    body = line(char('z')+subscript('1')+char('±')+char('z')+subscript('2')+char('⇔')+char('a'))
    result = parse_mtef(mtef(body))
    assert result['text'] == r'z_1\pm z_2\Leftrightarrow a'
    assert result['sourceCoverage'] == 'accounted'
    assert result['provenance']['readability']['changes']['replace-infix-terminator'] == 2


def test_upright_pi_keeps_its_source_font_and_script_nucleus():
    square = template(28, 0, b'\x01\x01', line(char('2')))
    result = parse_mtef(mtef(line(char('π', face=1)+square)))
    assert result['text'] == r'{\mathrm{\pi}}^2'
    assert result['sourceCoverage'] == 'accounted'
    assert result['provenance']['readability']['sourceFunctions'] == []


def test_documented_nonmarking_mtcode_spacing_is_not_guessed_as_a_glyph():
    result=parse_mtef(mtef(line(char('\uef02',24)+char('\uef04',24)+char('\uef08',24))))
    assert result['text']==r'\,\mspace{6mu}'
    assert result['sourceCoverage']=='accounted'
    spacing=b''.join(char(code,24) for code in ('\uef03','\uef05','\uef06','\uef22'))
    wider=parse_mtef(mtef(line(char('a')+spacing+char('b'))))
    assert wider['text']==r'a\:\quad \qquad \!b'


def test_one_point_kern_emits_nothing_and_never_joins_a_control_word_to_a_letter():
    kern=char('\uef08',24)
    for body,expected in [
            (char('\u2192')+kern+char('x'), r'\to x'),
            (char('\u2192')+kern+kern+kern+char('x'), r'\to x'),
            (char('\u03b1')+kern+char('x'), r'\alpha{}x'),
            (char('\u03b1')+kern+char('\u03b2'), r'\alpha\beta'),
            (char('\u2192')+kern+char('2'), r'\to2'),
            (char('a')+kern+char('b'), 'ab'),
            (char('U',1)+kern+char('\u2192')+kern+char('T',1)+char('h',1), r'\mathrm{U}\to\mathrm{Th}')]:
        result=parse_mtef(mtef(line(body)))
        assert result['text']==expected
        assert 'hspace' not in result['text'] and result['sourceCoverage']=='accounted'
    assert parse_mtef(mtef(line(char('x')+kern)))['provenance']['version']=='mtef-static-latex-v4'


def test_one_point_kern_before_a_script_leaves_the_script_on_its_identifier():
    square=template(28,0,b'\x01\x01',line(char('2')))
    kern=char('\uef08',24)
    plain=parse_mtef(mtef(line(char('x')+square)))['text']
    assert plain==r'x^2'
    for body in (char('x')+kern+square, char('x')+kern+kern+square):
        result=parse_mtef(mtef(line(body)))
        assert result['text']==plain
        assert result['sourceCoverage']=='accounted'
    greek=parse_mtef(mtef(line(char('\u03b1')+kern+square)))['text']
    assert greek==parse_mtef(mtef(line(char('\u03b1')+square)))['text']
    leading=parse_mtef(mtef(line(kern+square)))['text']
    assert leading==parse_mtef(mtef(line(square)))['text']


def test_equation_of_one_point_kerns_only_is_an_empty_source():
    result=parse_mtef(mtef(line(char('\uef08',24)+char('\uef08',24))))
    assert result['text']==r'\text{[MTEF empty equation]}'
    assert result['provenance']['mathematicalContent']=='empty-source'
    assert [item['code'] for item in result['diagnostics']]==['MTEF_EMPTY_OUTPUT']


def test_piece_joiner_terminates_a_control_word_before_a_letter_piece():
    from dsh_document_worker.word_mtef import join_pieces
    assert join_pieces([r'\rightarrow','','x'])==r'\rightarrow{}x'
    assert join_pieces([r'\rightarrow','','\u03bf'])=='\\rightarrow{}\u03bf'
    assert join_pieces([r'\rightarrow','','2'])==r'\rightarrow2'
    assert join_pieces([r'\rightarrow','',r'\alpha{}'])==r'\rightarrow\alpha{}'
    assert join_pieces([r'\to{}','','x'])==r'\to{}x'
    assert join_pieces([r'\quad ','x'])==r'\quad x'
    assert join_pieces(['a\\\\','','x'])=='a\\\\x'
    assert join_pieces(['','',''])==''


def test_arrow_template_before_a_letter_keeps_its_control_word_boundary():
    arrow=template(14,0,b'\x01\x01',b'\x01\x01',char('→',6))
    kern=char('',24)
    for body in (char('a')+arrow+char('b'), char('a')+arrow+kern+char('b')):
        result=parse_mtef(mtef(line(body)))
        assert result['text']==r'a\rightarrow{}b'
        assert result['sourceCoverage']=='accounted'
    assert parse_mtef(mtef(line(char('a')+arrow+kern+char('2'))))['text']==r'a\rightarrow2'


def test_saved_fence_and_vector_glyphs_are_not_mistaken_for_extra_content():
    fence=template(4,3,line(char('x')),char('\uec07',22),char('\uec08',22))
    vector=template(31,2,line(char('x')),char('\u20d7',22))
    for node in (fence,vector):
        result=parse_mtef(mtef(node))
        assert result['sourceCoverage']=='accounted'


def test_arc_template_requires_verified_variation_and_saved_arc_glyph():
    result=parse_mtef(mtef(template(34,0,line(char('A')+char('B')),char('⌢',22))))
    assert result['text']==r'\overset{\frown}{AB}' and result['sourceCoverage']=='accounted'
    for arc in (template(34,1,line(char('A')),char('⌢',22)),template(34,0,line(char('A')),char('⌣',22)),template(34,0,line(char('A')))):
        result=parse_mtef(mtef(arc))
        assert result['sourceCoverage']=='partial' and 'MTEF' in result['text']
    extra=parse_mtef(mtef(template(34,0,line(char('A')),char('⌢',22),line(char('x')))))
    assert extra['sourceCoverage']=='partial' and 'extra' in extra['text'] and 'x' in extra['text']


def test_root_degree_brackets_and_directional_templates_keep_semantics():
    simple_root=template(10,1,line(char('x')),line(char('3')))
    assert parse_mtef(mtef(simple_root))['text']==r'\sqrt[3]{x}'
    root=template(10,1,line(char('x')),line(char('a')+char(']')+char('b')))
    assert parse_mtef(mtef(root))['text']==r'\sqrt[{a]b}]{x}'
    for variation,expected in [(9,'∲'),(13,'∳'),(6,'∯')]:
        result=parse_mtef(mtef(template(15,variation,line(char('x')))))
        assert expected in result['text']
    white=parse_mtef(mtef(template(8,3,line(char('x')))))
    assert '⟦' in white['text'] and '⟧' in white['text']
    harpoon=parse_mtef(mtef(template(31,10,line(char('x')))))
    assert r'\rightharpoonup' in harpoon['text']


def test_observed_big_operator_lower_upper_order_and_bidirectional_arrows():
    result=parse_mtef(mtef(template(16,0x70,line(char('x')),line(char('0')),line(char('n')),char('∑',6))))
    assert r'\sum_0^n' in result['text']
    assert result['sourceCoverage']=='accounted'
    result=parse_mtef(mtef(template(15,0x19,line(char('x')),line(char('b')),b'\x01\x01',char('∫',6))))
    assert '∲_b' in result['text']
    result=parse_mtef(mtef(template(14,0x34,line(char('c')),b'\x01\x01',char('↔',6))))
    assert r'\overset{c}{\leftrightarrow}' in result['text']
    result=parse_mtef(mtef(template(25,1,line(char('x')),line(char('y')))))
    assert result['sourceCoverage']=='partial' and r'\overbrace' not in result['text']


def test_unknown_template_and_header_options_are_explicit_not_silently_accepted():
    node=bytes([3,0,11,0,255])+line(char('a'))+line(char('b'))+b'\x00'
    result=parse_mtef(mtef(node))
    assert result['sourceCoverage']=='partial' and 'options' in result['text']
    data=bytearray(mtef(line(char('a'))));data[11]=128
    result=parse_mtef(bytes(data))
    assert result['sourceCoverage']=='partial' and 'option' in result['text']


@pytest.mark.parametrize('body',[line(char('a')+bytes([20])),line(char('a')+bytes([100,3])+b'xyz'),template(11,64,line(char('a')),line(char('b'))),b'\x01\x00\x02\x00'])
def test_unknown_truncated_or_variant_content_remains_visible_and_source_bound(body):
    result=parse_mtef(mtef(body))
    assert result['sourceCoverage']=='partial'
    assert result['diagnostics'] and all(isinstance(issue['offset'],int) for issue in result['diagnostics'])
    assert 'MTEF' in result['text']


def test_future_record_is_skipped_by_its_declared_length_and_later_math_decodes():
    payload=b'TeX Input Language\0h=\\frac{1}{2}g{t}^{2}\0'
    result=parse_mtef(mtef(future_record(102,payload)+line(char('x'))))
    assert result['text']==r'\text{[MTEF\ record\ 102]}x'
    assert result['provenance']['sourceFullyParsed'] and result['provenance']['consumedBytes']==result['provenance']['bytes']
    assert result['sourceCoverage']=='partial'
    skipped=next(d for d in result['diagnostics'] if d['code']=='MTEF_UNKNOWN_RECORD')
    assert skipped['offset']==12 and skipped['recordStatus']=='skipped-record' and skipped['recordTag']==102
    assert skipped['payloadOffset']==14 and skipped['payloadByteLength']==len(payload)
    assert result['provenance']['uninterpretedRanges']==[dict(
        offset=14,byteLength=len(payload),sha256=sha256(payload).hexdigest(),
        previewHex=payload[:32].hex(),previewTruncated=True,recordStatus='skipped-record',recordTag=102)]


def test_corpus_future_record_still_yields_the_following_formula_bytes():
    result=parse_mtef(CORPUS_FUTURE_RECORD_MTEF)
    assert result['text']==r'\text{[MTEF\ record\ 102]}h=\frac{1}{2}gt^2'
    assert result['provenance']['sourceFullyParsed']
    assert result['provenance']['records']['102']==1
    assert result['provenance']['uninterpretedRanges']==[dict(
        offset=14,byteLength=41,
        sha256=sha256(CORPUS_FUTURE_RECORD_MTEF[14:55]).hexdigest(),
        previewHex=CORPUS_FUTURE_RECORD_MTEF[14:46].hex(),previewTruncated=True,
        recordStatus='skipped-record',recordTag=102)]


def test_consecutive_future_records_each_skip_their_own_length():
    first, second = b'preview-A\0', b'preview-B\0'
    data=mtef(future_record(102,first)+future_record(150,second)+line(char('x')))
    result=parse_mtef(data)
    assert result['text']==r'\text{[MTEF\ record\ 102]}\text{[MTEF\ record\ 150]}x'
    assert result['provenance']['sourceFullyParsed']
    assert result['provenance']['consumedBytes']==len(data)
    assert [d['recordTag'] for d in result['diagnostics'] if d['code']=='MTEF_UNKNOWN_RECORD']==[102,150]
    assert [d['offset'] for d in result['diagnostics'] if d['code']=='MTEF_UNKNOWN_RECORD']==[12,24]
    assert result['provenance']['uninterpretedRanges']==[
        dict(offset=14,byteLength=len(first),sha256=sha256(first).hexdigest(),
             previewHex=first[:32].hex(),previewTruncated=False,recordStatus='skipped-record',recordTag=102),
        dict(offset=26,byteLength=len(second),sha256=sha256(second).hexdigest(),
             previewHex=second[:32].hex(),previewTruncated=False,recordStatus='skipped-record',recordTag=150)]


@pytest.mark.parametrize('invalid',[20,48,99])
def test_future_record_boundary_rejects_a_byte_outside_every_record_start(invalid):
    data=mtef(future_record(102,b'preview')+bytes([invalid])+line(char('x')))
    result=parse_mtef(data)
    assert not result['provenance']['sourceFullyParsed']
    assert any(d['code']=='MTEF_UNKNOWN_RECORD_BOUNDARY' for d in result['diagnostics'])
    assert result['provenance']['uninterpretedRanges']==[dict(
        offset=12,byteLength=len(data)-12,sha256=sha256(data[12:]).hexdigest(),
        previewHex=data[12:44].hex(),previewTruncated=len(data)-12>32)]


def test_future_record_without_a_readable_following_tag_stops_at_its_own_offset():
    data=mtef(future_record(102,b'preview')+b'\x30'+line(char('Q')+char('Z')))
    result=parse_mtef(data)
    assert not result['provenance']['sourceFullyParsed']
    assert 'QZ' not in result['text']
    boundary=next(d for d in result['diagnostics'] if d['code']=='MTEF_UNKNOWN_RECORD_BOUNDARY')
    assert boundary['offset']==12
    assert 'recordStatus' not in boundary
    source=result['provenance']['uninterpretedRanges'][0]
    assert source['offset']==12 and source['byteLength']==len(data)-12
    assert source['sha256']==sha256(data[12:]).hexdigest()
    assert 'recordStatus' not in source


def test_future_record_whose_declared_length_overruns_the_source_stops():
    data=mtef(bytes([102,0x50])+b'abc')
    result=parse_mtef(data)
    assert not result['provenance']['sourceFullyParsed']
    assert any(d['code']=='MTEF_INVALID_DATA' for d in result['diagnostics'])
    source=result['provenance']['uninterpretedRanges'][0]
    assert source['offset']==12 and source['byteLength']==len(data)-12
    assert source['sha256']==sha256(data[12:]).hexdigest()


def test_word_graph_extracts_ole_math_without_activation_and_keeps_preview_fallback(tmp_path):
    from test_word_graph import build,objects,R
    from PIL import Image
    from io import BytesIO
    image=BytesIO();Image.new('RGB',(10,10),'white').save(image,format='PNG')
    graph=build(tmp_path,'<x:p><x:r><x:object><v:shape><v:imagedata r:id="im"/></v:shape><o:OLEObject r:id="math" ProgID="Equation.DSMT4"/></x:object></x:r></x:p>',
                rels=[('math',R+'oleObject','embeddings/math.bin',False),('im',R+'image','media/preview.png',False)],
                extra={'word/embeddings/math.bin':native_ole(line(template(11,0,line(char('x')),line(char('2'))))),'word/media/preview.png':image.getvalue()})
    obj=objects(graph,'object')[0]
    reps=[rep for rep in graph['representations'] if rep['sourceId']==obj['sourceId']]
    assert any(rep['kind']=='latex' and rep['text']==r'\frac{x}{2}' for rep in reps)
    assert any(rep['kind']=='static-image' for rep in reps)
    assert obj['attributes']['disposition']=='represented'
    evidence=obj['attributes']['embeddedMath'][0]
    assert evidence['provenance']['part']=='word/embeddings/math.bin'
    assert not any(issue['code']=='EMBEDDED_OBJECT_UNINTERPRETED' for issue in graph['issues'])


def test_embedded_equation_retains_word_run_script_context(tmp_path):
    from test_word_graph import build,objects,R
    graph=build(tmp_path,'<x:p><x:r><x:rPr><x:vertAlign x:val="superscript"/></x:rPr><x:object><o:OLEObject r:id="math" ProgID="Equation.DSMT4"/></x:object></x:r></x:p>',
                rels=[('math',R+'oleObject','embeddings/math.bin',False)],extra={'word/embeddings/math.bin':native_ole(line(char('2')))})
    assert objects(graph,'object')[0]['attributes']['style']['vertAlign']=='superscript'


def test_explicit_latex_inspection_preserves_excluded_omml_without_evaluating_fields(tmp_path):
    from test_word_graph import build,objects
    graph=build(tmp_path,'<x:p><x:r><x:fldChar x:fldCharType="begin"/><x:instrText>QUOTE </x:instrText></x:r><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath><x:r><x:fldChar x:fldCharType="end"/></x:r></x:p>')
    eq=objects(graph,'equation')[0]
    assert eq['attributes']['excludedFromDefault']
    rep=next(r for r in graph['representations'] if r['sourceId']==eq['sourceId'] and r['role']=='reading')
    assert rep['kind']=='latex' and rep['text']=='x'
    assert eq['attributes']['disposition']=='excluded' and eq['attributes']['excludedFromDefault']
