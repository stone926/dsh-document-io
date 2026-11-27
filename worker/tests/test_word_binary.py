from io import BytesIO
import struct

import pytest

from dsh_document_worker.errors import DocumentError
from dsh_document_worker.word_binary import scan_binary, read_pieces
from word_fixture import word


def binary_source(tmp_path, monkeypatch, pieces, *, patch=None, parts=None):
    import olefile
    document, table = word(pieces, parts=parts)
    struct.pack_into('<I',document,76,sum(len(text) for text,_ in pieces))
    if patch:
        patch(document,table)
    streams={'WordDocument':bytes(document),'0Table':bytes(table),
             'ObjectPool/_source/Contents':b'unverified orphan object source'}
    source=tmp_path/'source.doc'
    source.write_bytes(bytes.fromhex('d0cf11e0a1b11ae1')+bytes(document)+bytes(table))

    class Container:
        parsing_issues=[]
        def __enter__(self):return self
        def __exit__(self,*args):return False
        def exists(self,name):return name in streams
        def listdir(self,**kwargs):return [[name] for name in streams]
        def get_type(self,path):return 2
        def get_size(self,path):return len(streams[path[0]])
        def openstream(self,name):return BytesIO(streams[name])
    monkeypatch.setattr(olefile,'OleFileIO',lambda *args,**kwargs:Container())
    return source,document,table


def body_text(graph):
    objects={obj['sourceId']:obj for obj in graph['objects']}
    return ''.join(rep['text'] for rep in graph['representations']
                   if not objects[rep['sourceId']]['attributes'].get('excludedFromDefault')
                   and (not objects[rep['sourceId']]['attributes'].get('generatedDiagnostic')
                        or objects[rep['sourceId']]['kind']=='opaque'))


def test_original_main_text_has_exact_piece_offsets_and_normalization_failure(tmp_path,monkeypatch):
    source,document,_=binary_source(tmp_path,monkeypatch,[('正文\r',False),('ascii\r',True)])
    before=source.read_bytes()
    graph=scan_binary(source,tmp_path,{},dict(code='NORMALIZE_FAILED',reason='active-controls',message='Cannot convert cached source.'))
    assert body_text(graph)=='正文ascii'
    assert graph['source']['format']=='doc' and graph['source']['origin']=='original-binary'
    assert graph['source']['sha256']==graph['source']['originalSha256']
    texts=[o for o in graph['objects'] if o['kind']=='text' and not o['attributes'].get('generatedDiagnostic')]
    assert texts[0]['locator']['ranges']==[dict(pieceIndex=0,offset=2048,byteLength=4)]
    assert texts[1]['locator']['ranges']==[dict(pieceIndex=1,offset=2054,byteLength=5)]
    assert texts[1]['locator']['cpStart']==3
    assert graph['issues'][1]['details']['failure']['code']=='NORMALIZE_FAILED'
    assert source.read_bytes()==before
    assert graph['coverage']['sourceCoverage']=='partial'
    assert not any('orphan object source' in rep['text'] for rep in graph['representations'])
    banner=next(o for o in graph['objects'] if o['kind']=='text' and o['attributes'].get('generatedDiagnostic'))
    assert 'NORMALIZE_FAILED: Cannot convert cached source.' in banner['attributes']['text']
    assert banner['locator']['kind']=='generated-diagnostic'
    assert 'cpStart' not in banner['locator'] and 'ranges' not in banner['locator']
    assert banner['attributes']['disposition']=='unresolved'
    assert all(rep['sourceCoverage']=='accounted' for rep in graph['representations'] if rep['sourceId'] in {o['sourceId'] for o in texts})
    from dsh_document_worker.word_protocol import publish
    assert publish(graph,tmp_path/'published',{})['format']=='doc'


def test_nested_fields_keep_only_saved_results_and_never_activate_links(tmp_path,monkeypatch):
    text='start\x13 IF \x13 DDEAUTO source\x14nested\x15 = 1\x14visible\x13 HYPERLINK target\x14link\x15\x15end\r'
    source,_,_=binary_source(tmp_path,monkeypatch,[(text[:15],True),(text[15:],False)])
    graph=scan_binary(source,tmp_path,{})
    assert body_text(graph)=='startvisiblelinkend'
    instructions=[o for o in graph['objects'] if o['attributes'].get('fieldInstruction')]
    assert instructions and any('DDEAUTO' in o['attributes']['text'] for o in instructions)
    assert all(o['attributes']['excludedFromDefault'] for o in instructions)


def test_inline_objects_unknown_controls_and_table_boundaries_remain_visible(tmp_path,monkeypatch):
    source,_,_=binary_source(tmp_path,monkeypatch,[('A\x01B\x08C\x02D\x07E\x85F\r',False)])
    graph=scan_binary(source,tmp_path,{})
    text=body_text(graph)
    assert 'inline object' not in text and '[DOC control 0x02]' in text and '[DOC table boundary]' in text
    assert '[DOC control 0x85]' in text
    objects=[o for o in graph['objects'] if o['kind']=='object']
    assert [o['locator']['cpStart'] for o in objects]==[1,3]
    assert all(o['attributes']['disposition']=='unresolved' for o in objects)
    assert all(not o['representationIds'] for o in objects), 'object diagnostics must not masquerade as source reading text'
    assert 'Unmapped inline objects' in graph['issues'][0]['message']
    partial_ids={rep['sourceId'] for rep in graph['representations'] if rep['sourceCoverage']=='partial'}
    assert all(o['attributes']['disposition']=='unresolved' for o in graph['objects'] if o['sourceId'] in partial_ids)


@pytest.mark.parametrize('admission,expected', [('accepted','x_1+x_2=18'),('excluded',None),('not-established',None)])
def test_source_mapped_equation_replaces_only_its_proven_saved_result(tmp_path,monkeypatch,admission,expected):
    from hashlib import sha256
    value='A\x13 EMBED Equation.3 \x14\x01\x15B\r'
    source,_,_=binary_source(tmp_path,monkeypatch,[(value,False)])
    separator=value.index('\x14'); end=value.index('\x15')
    field=dict(originalSha256=sha256(source.read_bytes()).hexdigest(),mappingStatus='mapped',currentViewAdmission=admission,
        separatorCp=separator,endCp=end,cachedResultCpRange=[separator+1,end],route='legacy/fields/1',
        equation=dict(text='x_1+x_2=18',status='ready',diagnostics=[],provenance=dict(backend='fixture-mtef')))
    graph=scan_binary(source,tmp_path,{},field_evidence=dict(entries=[field]))
    equations=[r for r in graph['representations'] if r['kind']=='latex']
    assert [r['text'] for r in equations]==([expected] if expected else [])
    object_=next(o for o in graph['objects'] if o['kind']=='object')
    assert object_['locator']['cpStart']==separator+1 and object_['locator']['cpEnd']==end
    assert object_['attributes']['disposition']==('represented' if expected else 'excluded' if admission=='excluded' else 'unresolved')
    assert not any('inline object at CP' in r.get('text','') for r in graph['representations'])


@pytest.mark.parametrize('mutation', ['accepted', 'excluded', 'unknown', 'wrong-source', 'duplicate', 'wrong-hash', 'pixel-budget'])
def test_cached_picture_is_bound_to_original_character_and_remains_pixels(tmp_path, monkeypatch, mutation):
    from hashlib import sha256
    from test_word_field_pictures import fixture
    value = 'A\x13 QUOTE \x01 \x14\x01\x15B\r'
    source, _, _ = binary_source(tmp_path, monkeypatch, [(value, False)])
    _, field, _, _ = fixture()
    separator, end = value.index('\x14'), value.index('\x15')
    field.update(originalSha256=sha256(source.read_bytes()).hexdigest(), beginCp=1,
                 separatorCp=separator, endCp=end, cachedResultCpRange=[separator+1, end])
    entries = [field]
    if mutation == 'excluded': field['currentViewAdmission'] = 'excluded'
    if mutation == 'unknown': field['currentViewAdmission'] = 'not-established'
    if mutation == 'wrong-source': field['originalSha256'] = '0'*64
    if mutation == 'duplicate': entries.append(dict(field))
    if mutation == 'wrong-hash': field['picture']['sha256'] = '0'*64
    graph = scan_binary(source, tmp_path, {'maxImagePixels': 1} if mutation == 'pixel-budget' else {},
                        field_evidence=dict(entries=entries))
    previews = [r for r in graph['representations'] if r['kind'] == 'static-image']
    assert len(previews) == (1 if mutation == 'accepted' else 0)
    assert not any(r['kind'] == 'latex' for r in graph['representations'])
    actual = next(o for o in graph['objects'] if o['locator'].get('cpStart') == separator+1
                  and o['kind'] in ('object', 'picture'))
    assert actual['locator']['cpEnd'] == end
    if mutation == 'accepted':
        assert actual['kind'] == 'picture' and actual['attributes']['disposition'] == 'represented'
        assert (tmp_path / previews[0]['artifact']['path']).read_bytes()
        assert previews[0]['provenance']['originalSha256'] == sha256(source.read_bytes()).hexdigest()
        assert any(i['code'] == 'DRAWING_LAYOUT_NOT_RECONSTRUCTED' and i['knownLoss'] is False for i in graph['issues'])
    else:
        assert actual['attributes']['disposition'] == ('excluded' if mutation == 'excluded' else 'unresolved')
        assert not list(tmp_path.rglob('*.png'))
    visible = ''.join(r.get('text', '') for r in graph['representations']
                      if r['sourceId'] in {o['sourceId'] for o in graph['objects']
                          if o['kind'] == 'text' and not o['attributes'].get('excludedFromDefault')
                          and not o['attributes'].get('generatedDiagnostic')})
    assert visible == 'AB'


@pytest.mark.parametrize('admission,partial', [('accepted',False),('accepted',True),('excluded',False),('not-established',False)])
def test_original_eq_without_saved_result_is_visible_only_after_source_admission(tmp_path,monkeypatch,admission,partial):
    from hashlib import sha256
    value='A\x13 EQ \\f(v0,g) \x15B\r'
    source,_,_=binary_source(tmp_path,monkeypatch,[(value,False)])
    field=dict(sourceId='legacy-field-1',sourceKind='eq-instruction',fieldType=49,depth=0,
        originalSha256=sha256(source.read_bytes()).hexdigest(),mappingStatus='mapped',currentViewAdmission=admission,
        beginCp=1,separatorCp=None,endCp=value.index('\x15'),cachedResultCpRange=None,route='legacy/fields/1',
        instruction=r'EQ \f(v0,g)',locator={'kind':'doc-binary-field','cpStart':1},
        equation=dict(text=r'\frac{v_0}{g}',status='partial' if partial else 'ready',
                      sourceCoverage='partial' if partial else 'accounted',diagnostics=[],provenance={}))
    graph=scan_binary(source,tmp_path,{},field_evidence=dict(entries=[field]))
    equations=[r for r in graph['representations'] if r['kind']=='latex']
    assert [r['text'] for r in equations]==([r'\frac{v_0}{g}'] if admission=='accepted' and not partial else [])
    assert 'EQ' not in body_text(graph)
    inserted=[o for o in graph['objects'] if o['kind']=='field']
    assert len(inserted)==(0 if admission=='not-established' else 1)
    if inserted:
        assert inserted[0]['attributes']['disposition']==('excluded' if admission=='excluded' else 'unresolved' if partial else 'represented')
        assert inserted[0]['locator']['originalField']==field['locator']


@pytest.mark.parametrize('mutation', ['wrong-source','duplicate-cp','multi-character-result','outer-instruction'])
def test_field_evidence_cannot_replace_a_different_or_unadmitted_source_range(tmp_path,monkeypatch,mutation):
    from hashlib import sha256
    value='A\x13 EMBED Equation.3 \x14\x01\x15B\r'
    if mutation=='outer-instruction': value='\x13 PRIVATE '+value+'\x14visible\x15'
    source,_,_=binary_source(tmp_path,monkeypatch,[(value,False)])
    separator=value.index('\x14'); end=value.index('\x15')
    field=dict(originalSha256=sha256(source.read_bytes()).hexdigest(),mappingStatus='mapped',currentViewAdmission='accepted',
        separatorCp=separator,endCp=end,cachedResultCpRange=[separator+1,end],equation=dict(text='must-not-adopt',status='ready',diagnostics=[]))
    entries=[field]
    if mutation=='wrong-source': field['originalSha256']='0'*64
    if mutation=='duplicate-cp': entries.append(dict(field))
    if mutation=='multi-character-result': field.update(endCp=end+1,cachedResultCpRange=[separator+1,end+1])
    graph=scan_binary(source,tmp_path,{},field_evidence=dict(entries=entries))
    assert not any(r['kind']=='latex' for r in graph['representations'])


def test_utf16_surrogate_pair_split_across_text_pieces_preserves_both_source_ranges(tmp_path,monkeypatch):
    def patch(document,table):document[2048:2052]=struct.pack('<HH',0xD83D,0xDE00)
    source,_,_=binary_source(tmp_path,monkeypatch,[('a',False),('b',False)],patch=patch)
    graph=scan_binary(source,tmp_path,{})
    assert body_text(graph)=='😀'
    text=next(o for o in graph['objects'] if o['kind']=='text')
    assert text['locator']['cpEnd']==2
    assert text['locator']['ranges']==[dict(pieceIndex=0,offset=2048,byteLength=2),dict(pieceIndex=1,offset=2050,byteLength=2)]


def test_non_ascii_compressed_bytes_do_not_silently_claim_an_encoding(tmp_path,monkeypatch):
    source,_,_=binary_source(tmp_path,monkeypatch,[('café\r',True)])
    graph=scan_binary(source,tmp_path,{})
    assert body_text(graph)=='caf[DOC byte 0xE9]'
    assert any(i['code']=='DOC_COMPRESSED_ENCODING_UNVERIFIED' for i in graph['issues'])


@pytest.mark.parametrize('text',['before\x14after\r','before\x15after\r','before\x13 unclosed instruction'])
def test_malformed_fields_remain_visible_without_reading_instruction_as_result(tmp_path,monkeypatch,text):
    source,_,_=binary_source(tmp_path,monkeypatch,[(text,False)])
    graph=scan_binary(source,tmp_path,{})
    assert 'before' in body_text(graph) and 'field' in body_text(graph)
    assert 'unclosed instruction' not in body_text(graph)
    assert any(i['code']=='DOC_FIELD_CONTROL_INVALID' for i in graph['issues'])


@pytest.mark.parametrize('patch',[
    lambda d,t:struct.pack_into('<H',d,2,0x42),
    lambda d,t:struct.pack_into('<I',d,154+33*8,len(t)+1),
    lambda d,t:struct.pack_into('<I',t,15,0x40000000|len(d)*2),
])
def test_unknown_fib_and_invalid_piece_ranges_preserve_diagnosis_without_scanning_bytes(tmp_path,monkeypatch,patch):
    source,_,_=binary_source(tmp_path,monkeypatch,[('must not guess\r',False)],patch=patch)
    graph=scan_binary(source,tmp_path,{})
    assert 'must not guess' not in body_text(graph)
    assert 'binary text unavailable' in body_text(graph)
    assert any(i['code']=='DOC_BINARY_TEXT_UNAVAILABLE' for i in graph['issues'])
    assert graph['coverage']['dispositions']=={'unresolved':1}


def test_other_stories_are_explicitly_outside_main_reading(tmp_path,monkeypatch):
    source,_,_=binary_source(tmp_path,monkeypatch,[('body\rheader\r',False)],patch=lambda d,t:struct.pack_into('<I',d,76,5))
    graph=scan_binary(source,tmp_path,{})
    assert body_text(graph)=='body'
    assert any(i['code']=='DOC_BINARY_OTHER_STORIES' for i in graph['issues'])


def test_input_and_text_budgets_and_encryption_remain_errors(tmp_path,monkeypatch):
    source,document,table=binary_source(tmp_path,monkeypatch,[('source\r',False)])
    with pytest.raises(DocumentError) as error:scan_binary(source,tmp_path,{'maxInputBytes':1})
    assert error.value.code=='DOCUMENT_TOO_LARGE'
    with pytest.raises(DocumentError) as error:read_pieces(document,table,{'maxWordTextCharacters':1})
    assert error.value.code=='DOCUMENT_TOO_LARGE'
    source,_,_=binary_source(tmp_path,monkeypatch,[('source\r',False)],patch=lambda d,t:struct.pack_into('<H',d,10,0x100))
    with pytest.raises(DocumentError) as error:scan_binary(source,tmp_path,{})
    assert error.value.code=='DOCUMENT_ENCRYPTED'


def test_fatal_cfb_corruption_is_not_recovered_as_guessed_text(tmp_path):
    source=tmp_path/'corrupt.doc';source.write_bytes(bytes.fromhex('d0cf11e0a1b11ae1')+b'truncated')
    with pytest.raises(DocumentError) as error:scan_binary(source,tmp_path,{})
    assert error.value.code=='DOCUMENT_CORRUPT'


def test_non_cfb_signature_is_reported_as_wrong_format(tmp_path):
    source=tmp_path/'renamed.doc';source.write_bytes(b'PK\x03\x04not binary Word')
    with pytest.raises(DocumentError) as error:scan_binary(source,tmp_path,{})
    assert error.value.code=='DOCUMENT_TYPE_MISMATCH'
