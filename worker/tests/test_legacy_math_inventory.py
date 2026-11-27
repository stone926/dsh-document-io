from base64 import b64decode
from hashlib import sha256
import math
import struct

import olefile

from dsh_document_worker.word_mtef import decode_equation_native_stream
from dsh_document_worker.word_protocol import legacy_inventory
from test_legacy_container import entry, FREE, END, FATSECT, SIGNATURE
from test_word_mtef import mtef, line, char
from test_word_axmath import contents, char as axchar


def native(body):
    data=mtef(body)
    return struct.pack('<HIHI4I',28,0x20000,0xC1,len(data),0,0,0,0)+data


def compobj(progid,user_type='Equation',clipboard=None):
    def string(text):
        value=text.encode('latin1')+b'\0'
        return struct.pack('<I',len(value))+value
    return b'\x01\x00\xfe\xff'+bytes(24)+string(user_type)+(string(clipboard) if clipboard else bytes(4))+string(progid)+struct.pack('<I',0x71B239F4)+bytes(12)


def doc_storage(objects, *, word_document=b'original Word source', table=None):
    descriptions=[dict(name='Root Entry',kind=5,child=1),dict(name='WordDocument',kind=2,right=2,data=word_document),
                  dict(name='ObjectPool',kind=1)]
    if table is not None:
        descriptions[2]['right']=3
        descriptions.append(dict(name='0Table',kind=2,data=table))
    previous=None
    for name,streams in objects.items():
        storage=len(descriptions)
        if previous is None:descriptions[2]['child']=storage
        else:descriptions[previous]['right']=storage
        descriptions.append(dict(name=name,kind=1,child=storage+1))
        previous=storage
        for index,(stream_name,data) in enumerate(streams.items()):
            descriptions.append(dict(name=stream_name,kind=2,data=data,right=len(descriptions)+1 if index<len(streams)-1 else FREE))
    directory_sectors=math.ceil(len(descriptions)/4)
    sectors,stream_data=1+directory_sectors,[]
    fat=[FATSECT]+list(range(2,directory_sectors+1))+[END]
    directory=b''
    for item in descriptions:
        start,size=END,0
        if item['kind']==2:
            data=item['data'].ljust(4096,b'\0')
            count=math.ceil(len(data)/512)
            start,size=sectors,len(data)
            fat+=list(range(sectors+1,sectors+count))+[END]
            sectors+=count
            stream_data.append(data.ljust(count*512,b'\0'))
        directory+=entry(item['name'],item['kind'],child=item.get('child',FREE),right=item.get('right',FREE),start=start,size=size)
    assert sectors<=128
    header=bytearray(512);header[:8]=SIGNATURE
    struct.pack_into('<HHHHH',header,24,0x3E,3,0xFFFE,9,6)
    struct.pack_into('<II',header,44,1,1)
    struct.pack_into('<IIIII',header,56,4096,END,0,END,0)
    struct.pack_into('<109I',header,76,0,*([FREE]*108))
    return bytes(header)+struct.pack('<128I',*fat,*([FREE]*(128-len(fat))))+directory.ljust(directory_sectors*512,b'\0')+b''.join(stream_data)


def test_exact_native_stream_helper_does_not_fabricate_an_object_cfb_digest():
    stream=native(line(char('x')))
    result=decode_equation_native_stream(stream)
    assert result['text']=='x' and result['provenance']['streamOffset']==28
    assert result['provenance']['streamSha256']==sha256(stream).hexdigest()
    assert 'objectSha256' not in result['provenance']


def test_unterminated_field_keeps_completed_and_partial_source_evidence(tmp_path):
    from test_word_binary_fields import source as field_source
    complete='\x13 EMBED Equation.3 \x14\x01\x15'
    container,document,table,_=field_source((31,32),text=complete+'\x13 EMBED Equation.3 \x14\x01')
    objects={f'_{number}':{'Equation Native':container.streams[f'ObjectPool/_{number}/Equation Native']} for number in (31,32)}
    source=tmp_path/'unterminated.doc'
    source.write_bytes(doc_storage(objects,word_document=bytes(document),table=bytes(table)))
    inventory=legacy_inventory(source,{})
    evidence=inventory['fieldEvidence']
    assert len(evidence['entries'])==2
    first,partial=evidence['entries']
    assert first['endCp']==len(complete)-1
    assert first['locator']['sourceSha256']==inventory['originalSha256']
    assert partial['beginCp']==len(complete) and partial['endCp'] is None
    assert partial['originalSha256']==inventory['originalSha256']
    assert partial['mappingStatus']=='unmapped' and partial['currentViewAdmission']=='not-established'
    assert any(issue['code']=='DOC_FIELD_CONTROL_INVALID' and 'unterminated field' in issue['message'] for issue in evidence['issues'])
    assert all(issue['code']!='DOC_FIELD_INVENTORY_UNAVAILABLE' for issue in evidence['issues'])
    assert len(inventory['objects'])==2


def test_original_doc_math_storage_evidence_is_readable_without_claiming_live_body_mapping(tmp_path):
    stream=native(line(char('x')))
    payload=doc_storage({'_math':{'Equation Native':stream},'_bad':{'Equation Native':b'broken source'}})
    source=tmp_path/'source.doc';source.write_bytes(payload)
    inventory=legacy_inventory(source,{})
    good=next(o for o in inventory['objects'] if o['locator']['storage']=='ObjectPool/_math')
    bad=next(o for o in inventory['objects'] if o['locator']['storage']=='ObjectPool/_bad')
    result=good['embeddedMath'][0]
    assert result['text']=='x' and result['status']=='ready'
    assert result['scope']=='original-storage-evidence'
    provenance=result['provenance']
    assert provenance['path']=='ObjectPool/_math/Equation Native'
    assert provenance['originalSha256']==sha256(payload).hexdigest()
    assert 'objectSha256' not in provenance
    with olefile.OleFileIO(source) as ole:stored=ole.openstream('ObjectPool/_math/Equation Native').read()
    evidence=good['embeddedSources'][0]
    assert b64decode(evidence['data'])==stored
    assert evidence['sha256']==sha256(stored).hexdigest()
    assert bad['embeddedMath'][0]['status']=='unavailable' and bad['embeddedSources'][0]['encoding']=='base64'
    assert inventory['liveObjectCount'] is None and inventory['mapping']=='unknown'
    assert good['activity']=='unknown' and good['mapping']=='unknown' and good['normalizedLinks']==[]
    assert source.read_bytes()==payload


def test_contents_is_decoded_as_axmath_only_with_structured_matching_progid(tmp_path):
    data=contents(axchar('a'),font='Times New Roman;'*300)
    payload=doc_storage({'_ax':{'Contents':data,'\x01CompObj':compobj('Equation.AxMath','Formule é quation','Équation Clipboard')},
                         '_other':{'Contents':data,'\x01CompObj':compobj('ChemDraw.Document','Equation.AxMath')}})
    source=tmp_path/'sources.doc';source.write_bytes(payload)
    inventory=legacy_inventory(source,{})
    ax=next(o for o in inventory['objects'] if o['locator']['storage']=='ObjectPool/_ax')
    other=next(o for o in inventory['objects'] if o['locator']['storage']=='ObjectPool/_other')
    assert ax['embeddedMath'][0]['text']=='a'
    assert ax['embeddedMath'][0]['provenance']['backend']=='axmath-static-latex'
    assert ax['embeddedMath'][0]['provenance']['streamOffset']==0
    assert not other['embeddedMath'] and not other['embeddedSources']


def test_inline_source_budget_retains_digest_and_original_path_without_refusing_other_storages(tmp_path):
    payload=doc_storage({'_one':{'Equation Native':native(line(char('a')))},'_two':{'Equation Native':native(line(char('b')))}})
    source=tmp_path/'sources.doc';source.write_bytes(payload)
    inventory=legacy_inventory(source,{'maxArtifactBytes':16384})
    assert sorted(o['embeddedMath'][0]['text'] for o in inventory['objects'])==['a','b']
    evidence=[o['embeddedSources'][0] for o in inventory['objects']]
    assert [s['encoding'] for s in evidence].count('base64')==1
    withheld=next(s for s in evidence if s['encoding']=='original-source')
    assert len(withheld['sha256'])==64 and withheld['path'].startswith('ObjectPool/')
    assert withheld['originalSha256']==inventory['originalSha256']


def test_one_unreadable_math_stream_does_not_refuse_other_storage_evidence(tmp_path,monkeypatch):
    payload=doc_storage({'_bad':{'Equation Native':native(line(char('a')))},'_good':{'Equation Native':native(line(char('b')))}})
    source=tmp_path/'sources.doc';source.write_bytes(payload)
    real=olefile.OleFileIO
    class Proxy:
        def __init__(self,*args,**kwargs):self.ole=real(*args,**kwargs)
        def __enter__(self):return self
        def __exit__(self,*args):self.ole.close()
        def __getattr__(self,name):return getattr(self.ole,name)
        def openstream(self,path):
            if '/'.join(path)=='ObjectPool/_bad/Equation Native':raise OSError('Synthetic read failure')
            return self.ole.openstream(path)
    monkeypatch.setattr(olefile,'OleFileIO',Proxy)
    inventory=legacy_inventory(source,{})
    bad=next(o for o in inventory['objects'] if o['locator']['storage']=='ObjectPool/_bad')
    good=next(o for o in inventory['objects'] if o['locator']['storage']=='ObjectPool/_good')
    assert good['embeddedMath'][0]['text']=='b'
    assert bad['embeddedMath'][0]['status']=='unavailable'
    assert bad['embeddedSources'][0]['encoding']=='original-source'
    assert bad['embeddedSources'][0]['originalSha256']==inventory['originalSha256']
