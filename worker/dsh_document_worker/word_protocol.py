import hashlib
import importlib.metadata
import json
import platform
import struct
from base64 import b64encode
from pathlib import Path
from .errors import DocumentError
from .exhaustion import handling_memory_exhaustion


def health():
    from . import PROTOCOL_VERSION
    extra_files = ('omml_latex.py', 'latex_readability.py', 'symbol_maps.py', 'symbol_maps.json', 'worker_input.py')
    binary_files = ['word_artifacts.py', 'word_axmath.py', 'word_context.py', 'word_eq.py', 'word_field_pictures.py',
                    'word_materializers.py', 'word_mtef.py', 'word_mtef_v3.py', 'word_protocol.py']
    files = [Path(__file__).with_name(name) for name in (*extra_files, *binary_files)]
    files.extend(Path(__file__).parent.glob('word_binary*.py'))
    versions = {name: importlib.metadata.version(name) for name in ('defusedxml', 'olefile', 'Pillow')}
    recipe = dict(schema='word-graph-v1', modules={p.name: hashlib.sha256(p.read_bytes()).hexdigest() for p in sorted(files)},
                  python=platform.python_version(), versions=versions)
    return dict(protocolVersion=PROTOCOL_VERSION, parseFingerprint=hashlib.sha256(json.dumps(recipe, sort_keys=True).encode()).hexdigest(),
                serializerVersion='word-projector-v1', word=recipe, modelsRequired=False)


def legacy_inventory(source, config):
    try:
        return _legacy_inventory(source, config)
    except DocumentError:
        raise
    except Exception as error:
        raise DocumentError('DOCUMENT_CORRUPT', 'Original DOC container metadata is invalid; binary source inventory could not be completed.', 'inspect', reason='original-doc-inventory-invalid') from error


def _legacy_inventory(source, config):
    import olefile
    from .worker_input import cfb_recovery_warnings
    records = []
    if source.stat().st_size > config.get('maxInputBytes', 100 * 1024**2):
        raise DocumentError('DOCUMENT_TOO_LARGE', 'Original DOC exceeds its inventory byte budget.')
    with source.open('rb') as stream:
        magic=stream.read(8)
    if magic != bytes.fromhex('d0cf11e0a1b11ae1'):
        raise DocumentError('DOCUMENT_TYPE_MISMATCH', 'The .doc source is not a binary Word CFB container; verify its actual format (a ZIP/OOXML source belongs to DOCX).')
    with source.open('rb') as stream:
        original_sha256=hashlib.file_digest(stream,'sha256').hexdigest()
    with olefile.OleFileIO(source, write_mode=False, raise_defects=olefile.DEFECT_FATAL) as ole:
        paths = ole.listdir(streams=True, storages=True)
        if len(paths) > config.get('maxArchiveEntries', 10000):
            raise DocumentError('DOCUMENT_TOO_LARGE', 'Original DOC inventory exceeds its directory budget.')
        if not ole.exists('WordDocument'):
            raise DocumentError('DOCUMENT_TYPE_MISMATCH', 'CFB does not contain a Word document stream.')
        stream_inventory=[]
        object_streams={}
        total=0
        for path in paths:
            if ole.get_type(path)!=2:
                continue
            size=ole.get_size(path)
            total+=size
            if size>64*1024**2 or total>config.get('maxUncompressedBytes',256*1024**2):
                raise DocumentError('DOCUMENT_TOO_LARGE','Original DOC streams exceed their inventory byte budget.')
            item=dict(path='/'.join(path),bytes=size)
            stream_inventory.append(item)
            if path[0]=='ObjectPool' and len(path)>2:
                object_streams.setdefault(tuple(path[:2]),[]).append((path,item))
        inline_remaining=min(32*1024**2,config.get('maxArtifactBytes',256*1024**2)//4)

        def read_math_stream(entry,size):
            nonlocal inline_remaining
            digest=hashlib.sha256()
            chunks=[] if size<=1_000_028 else None
            read_bytes=0
            with ole.openstream(entry) as stream:
                while chunk:=stream.read(65536):
                    read_bytes+=len(chunk)
                    if read_bytes>size:
                        raise ValueError('Stored stream exceeds its declared size.')
                    digest.update(chunk)
                    if chunks is not None:
                        chunks.append(chunk)
            if read_bytes!=size:
                raise ValueError('Stored stream is truncated.')
            data=b''.join(chunks) if chunks is not None else None
            evidence=dict(path='/'.join(entry),storage='/'.join(entry[:2]),stream=entry[-1],origin='original-binary',
                          originalSha256=original_sha256,bytes=size,sha256=digest.hexdigest(),mediaType='application/octet-stream')
            if data is not None and size<=inline_remaining:
                evidence.update(encoding='base64',data=b64encode(data).decode('ascii'))
                inline_remaining-=size
            else:
                evidence.update(encoding='original-source',reason='Exact stream bytes remain in the identified original DOC; inline source evidence exceeds its per-stream or total budget.')
            return data,evidence
        for path in paths:
            if path[0] != 'ObjectPool' or len(path) != 2:
                continue
            stream_entries=object_streams.get(tuple(path),[])
            streams=[item for _entry,item in stream_entries]
            record=dict(sourceId=f'legacy-object-{len(records)+1}', route=f'legacy/objects/{len(records)+1}',
                                locator=dict(kind='doc-binary', storage='/'.join(path)), streams=streams,
                                activity='unknown', normalizedLinks=[], mapping='unknown',
                                interpretation='Original binary storage evidence; live usage and body occurrence mapping are unverified.',
                                embeddedMath=[],embeddedSources=[])
            for entry,item in stream_entries:
                native=entry[-1].casefold()=='equation native'
                axmath=False
                if not native and entry[-1].casefold()=='contents':
                    metadata_path=entry[:-1]+['\x01CompObj']
                    if ole.exists(metadata_path) and ole.get_size(metadata_path)<=4096:
                        try:
                            metadata=ole.openstream(metadata_path).read(4097)
                            axmath=(_compobj_prog_id(metadata) or '').casefold()=='equation.axmath'
                        except Exception:
                            if handling_memory_exhaustion():
                                raise
                if not native and not axmath:
                    continue
                source_evidence=None
                provenance=dict(path='/'.join(entry),storage='/'.join(path),stream=entry[-1],originalSha256=original_sha256,
                                sourceKind='original-doc-stream',activation='none',liveUsage='unverified',mapping='unknown')
                try:
                    data,source_evidence=read_math_stream(entry,item['bytes'])
                    record['embeddedSources'].append(source_evidence)
                    if data is None:
                        if native:
                            from .word_mtef import MtefError
                            raise MtefError('Equation source stream exceeds the 1 MB interpretation budget.',code='MTEF_BUDGET_EXCEEDED')
                        from .word_axmath import AxMathError
                        raise AxMathError('Equation source stream exceeds the 1 MB interpretation budget.',code='AXMATH_BUDGET_EXCEEDED')
                    if native:
                        from .word_mtef import decode_equation_native_stream
                        result=decode_equation_native_stream(data)
                    else:
                        from .word_axmath import parse_axmath_contents
                        result=parse_axmath_contents(data)
                        result['provenance'].update(stream='Contents',streamOffset=0,streamBytes=len(data),streamSha256=source_evidence['sha256'])
                        for diagnostic in result['diagnostics']:
                            diagnostic['streamOffset']=diagnostic['offset']
                    result['provenance'].update(provenance)
                    result.update(path='/'.join(entry),scope='original-storage-evidence',status='partial' if result['diagnostics'] else 'ready')
                except Exception as error:
                    if handling_memory_exhaustion():
                        raise
                    result=dict(path='/'.join(entry),scope='original-storage-evidence',status='unavailable',
                                code=getattr(error,'code','MTEF_DECODE_FAILED' if native else 'AXMATH_DECODE_FAILED'),
                                message=str(error)[:500],offset=getattr(error,'offset',None),streamOffset=getattr(error,'stream_offset',getattr(error,'offset',None)),
                                errorType=type(error).__name__,provenance=provenance)
                    if source_evidence is None:
                        record['embeddedSources'].append(dict(path='/'.join(entry),bytes=item['bytes'],origin='original-binary',
                                     originalSha256=original_sha256,encoding='original-source',reason='Source stream could not be read; original DOC storage and diagnostic are retained.'))
                record['embeddedMath'].append(result)
            records.append(record)
        warnings = cfb_recovery_warnings(ole)
        try:
            from .word_binary import read_pieces
            from .word_binary_fields import read_equation_fields
            from .word_binary_styles import apply_field_visibility
            document = ole.openstream('WordDocument').read()
            flags = struct.unpack_from('<H', document, 10)[0] if len(document)>=12 else 0
            table_name = '1Table' if flags & 0x0200 else '0Table'
            table = ole.openstream(table_name).read() if ole.exists(table_name) else b''
            if flags & (0x0100 | 0x8000) or ole.exists('EncryptedPackage'):
                raise DocumentError('DOCUMENT_ENCRYPTED','Encrypted DOC fields cannot be interpreted as plaintext.')
            parsed = read_pieces(document, table, config)
            field_evidence = read_equation_fields(ole,document,table,parsed,config,decode_equations=False)
            field_evidence['issues'].extend(apply_field_visibility(document,table,parsed,field_evidence['entries'],config))
            by_storage = {record['locator']['storage']:record for record in records}
            for index,field in enumerate(field_evidence['entries']):
                field.update(sourceId=f'legacy-field-{field["beginCp"]}',route=f'legacy/fields/{index+1}',originalSha256=original_sha256)
                if isinstance(field.get('locator'),dict):
                    field['locator']['sourceSha256']=original_sha256
                if field.get('sourceKind')=='eq-instruction' and isinstance(field.get('equation'),dict):
                    field['equation'].setdefault('provenance',{}).update(originalSha256=original_sha256,
                        sourceField=field['locator'], currentViewAdmission=field['currentViewAdmission'],
                        liveUsage='source-field-occurrence', mapping='source-field-structural-binding', normalizedCorrespondence='unknown')
                if field.get('sourceKind')=='cached-picture' and isinstance(field.get('picture'),dict):
                    field['picture'].setdefault('provenance',{}).update(originalSha256=original_sha256,
                        sourceField=field['locator'], currentViewAdmission=field['currentViewAdmission'],
                        liveUsage='source-field-occurrence', normalizedCorrespondence='unknown')
                stored = by_storage.get(field.get('storagePath')) if field.get('mappingStatus')=='mapped' else None
                if stored:
                    field['storageRoute']=stored['route']
                    equation=next((entry for entry in stored['embeddedMath'] if entry.get('provenance',{}).get('stream','').casefold()=='equation native'),None)
                    if equation:
                        field['equation']={**equation,'scope':'original-field-evidence','provenance':{**equation.get('provenance',{}),'sourceField':field['locator'],
                            'sourceKind':'original-doc-field','currentViewAdmission':field['currentViewAdmission'],
                            'liveUsage':'source-field-occurrence','mapping':'source-field-structural-binding','normalizedCorrespondence':'unknown'}}
        except Exception as error:
            if handling_memory_exhaustion():
                raise
            field_evidence=dict(entries=[],issues=[dict(code=getattr(error,'code','DOC_FIELD_INVENTORY_UNAVAILABLE'),
                message=str(error)[:500])],currentViewVisibility='unknown',currentViewAdmission='not-established')
    protection=[item['path'] for item in stream_inventory if any(token in item['path'].lower() for token in ('drm','encryptioninfo','encryptedpackage','dataspaces','irm'))]
    return dict(scope='original binary', objects=records, streams=stream_inventory, protectionIndicators=protection, coverage='partial',
                warnings=warnings,fieldEvidence=field_evidence,
                liveObjectCount=None, mapping='unknown', originalSha256=original_sha256)


def _compobj_prog_id(data):
    if len(data)<32 or data[:4]!=b'\x01\x00\xfe\xff':
        return None
    cursor=28
    def string():
        nonlocal cursor
        if cursor+4>len(data):
            raise ValueError('CompObj string length is truncated.')
        length=struct.unpack_from('<I',data,cursor)[0]
        cursor+=4
        if length>4096 or cursor+length>len(data):
            raise ValueError('CompObj string exceeds its stream.')
        value=data[cursor:cursor+length]
        cursor+=length
        if length and (value[-1]!=0 or b'\0' in value[:-1]):
            raise ValueError('CompObj ANSI string terminator is invalid.')
        return value[:-1] if length else b''
    try:
        string()
        if cursor+4>len(data):
            return None
        clipboard=struct.unpack_from('<I',data,cursor)[0]
        if clipboard==0xFFFFFFFF:
            cursor+=8
        else:
            string()
        return string().decode('ascii')
    except (ValueError,UnicodeError,struct.error):
        return None


def publish(graph, output, config):
    from .word_artifacts import write_graph
    output.mkdir(parents=True, exist_ok=True)
    graph_info = write_graph(graph, output / 'word-graph.json', config)
    files = []
    total = 0
    for path in sorted(output.rglob('*')):
        if not path.is_file() or path.name == 'manifest.json':
            continue
        if path.is_symlink():
            raise DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Word artifacts must be regular files.')
        size = path.stat().st_size
        total += size
        if total > config.get('maxArtifactBytes', 256 * 1024**2):
            raise DocumentError('DOCUMENT_TOO_LARGE', 'Word artifacts exceed their total byte budget.')
        if path == output / 'word-graph.json':
            digest = graph_info['sha256']
        else:
            with path.open('rb') as stream:
                digest = hashlib.file_digest(stream, 'sha256').hexdigest()
        files.append(dict(path=path.relative_to(output).as_posix(), bytes=size, sha256=digest))
    (output / 'manifest.json').write_text(json.dumps(dict(schemaVersion='word-manifest-v1', files=files)), encoding='utf8')
    return dict(format=graph.get('source',{}).get('format','doc'), serializerVersion='word-projector-v1',
                artifacts=dict(manifest='manifest.json'), warnings=[], processing='complete', pageCount=None)
