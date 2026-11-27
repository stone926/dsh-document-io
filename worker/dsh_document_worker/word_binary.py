from collections import Counter
from hashlib import sha256
from pathlib import Path
import json
import struct

from .errors import DocumentError
from .exhaustion import handling_memory_exhaustion


class BinaryTextError(ValueError):
    def __init__(self, message, offset=0, stream='WordDocument'):
        super().__init__(message)
        self.offset, self.stream = offset, stream


def read_pieces(document, table, config):
    def require(data, offset, length):
        if offset < 0 or length < 0 or offset + length > len(data):
            location=offset if data is document or data is table else start+offset
            raise BinaryTextError('Word text structure is truncated or outside its stream.', location,
                                  'WordDocument' if data is document else 'Table')

    require(document, 0, 34)
    if struct.unpack_from('<H', document)[0] != 0xA5EC:
        raise BinaryTextError('Word FIB signature is invalid.')
    version = struct.unpack_from('<H', document, 2)[0]
    versions = {0xC1: (93, 0), 0xD9: (108, 2), 0x101: (136, 2), 0x10C: (164, 2), 0x112: (183, 5)}
    if version not in versions:
        raise BinaryTextError(f'Word FIB version {version:#x} has no verified text-piece decoder.', 2)
    words = struct.unpack_from('<H', document, 32)[0]
    if words != 14:
        raise BinaryTextError('Word FIB word-array length is invalid.', 32)
    offset = 34 + words * 2
    require(document, offset, 2)
    longs = struct.unpack_from('<H', document, offset)[0]
    if longs != 22:
        raise BinaryTextError('Word FIB long-array length is invalid.', offset)
    require(document, offset + 2, longs * 4 + 2)
    story_lengths = struct.unpack_from('<8I', document, offset + 2 + 3 * 4)
    main_chars = story_lengths[0]
    offset += 2 + longs * 4
    pairs = struct.unpack_from('<H', document, offset)[0]
    offset += 2
    require(document, offset, pairs * 8 + 2)
    extension = offset + pairs * 8
    new_words = struct.unpack_from('<H', document, extension)[0]
    require(document, extension + 2, new_words * 2)
    if new_words:
        version = struct.unpack_from('<H', document, extension + 2)[0]
    if version not in versions or (pairs, new_words) != versions[version]:
        raise BinaryTextError('Word FIB version and extension lengths do not agree.', extension)
    start, size = struct.unpack_from('<II', document, offset + 33 * 8)
    require(table, start, size)
    clx, cursor = table[start:start + size], 0
    while cursor < len(clx) and clx[cursor] == 1:
        require(clx, cursor, 3)
        length = struct.unpack_from('<H', clx, cursor + 1)[0]
        require(clx, cursor + 3, length)
        cursor += 3 + length
    require(clx, cursor, 5)
    if clx[cursor] != 2:
        raise BinaryTextError('Word CLX piece-table record is missing.', start + cursor, 'Table')
    length = struct.unpack_from('<I', clx, cursor + 1)[0]
    cursor += 5
    if length < 4 or (length - 4) % 12 or cursor + length != len(clx):
        raise BinaryTextError('Word text-piece table length is invalid.', start + cursor, 'Table')
    count = (length - 4) // 12
    if count > config.get('maxWordTextPieces', 1_000_000):
        raise DocumentError('DOCUMENT_TOO_LARGE', 'Word text-piece count exceeds its budget.')
    cps = struct.unpack_from(f'<{count + 1}I', clx, cursor)
    if cps[0] != 0 or any(a >= b for a, b in zip(cps, cps[1:])) or main_chars > cps[-1]:
        raise BinaryTextError('Word text-piece character positions or main-story length are invalid.', start + cursor, 'Table')
    if cps[-1] > config.get('maxWordTextCharacters', 32 * 1024**2):
        raise DocumentError('DOCUMENT_TOO_LARGE', 'Word text characters exceed their budget.')
    pieces, descriptors = [], cursor + (count + 1) * 4
    for index in range(count):
        fc = struct.unpack_from('<I', clx, descriptors + index * 8 + 2)[0]
        if fc & 0x80000000:
            raise BinaryTextError('Word text-piece offset has an unsupported reserved flag.', start + descriptors + index * 8 + 2, 'Table')
        compressed, location = bool(fc & 0x40000000), fc & 0x3FFFFFFF
        if compressed:
            if location % 2:
                raise BinaryTextError('Word compressed text-piece offset is invalid.', start + descriptors + index * 8 + 2, 'Table')
            location //= 2
        width = 1 if compressed else 2
        byte_length = (cps[index + 1] - cps[index]) * width
        require(document, location, byte_length)
        pieces.append(dict(index=index, cpStart=cps[index], cpEnd=cps[index + 1], offset=location,
                           byteLength=byte_length, compressed=compressed, width=width))
    return dict(version=version, pieces=pieces, mainChars=main_chars, totalChars=cps[-1],
                storyLengths=dict(zip(('body', 'footnotes', 'headers', 'reserved', 'annotations', 'endnotes', 'textboxes', 'headerTextboxes'), story_lengths)),
                clx=dict(offset=start, byteLength=size))


def scan_binary(source, output, config, failure=None, *, field_evidence=None):
    import olefile
    from .worker_input import cfb_recovery_warnings

    source = Path(source)
    if source.stat().st_size > config.get('maxInputBytes', 100 * 1024**2):
        raise DocumentError('DOCUMENT_TOO_LARGE', 'Original DOC exceeds its binary reading budget.')
    with source.open('rb') as stream:
        if stream.read(8) != bytes.fromhex('d0cf11e0a1b11ae1'):
            raise DocumentError('DOCUMENT_TYPE_MISMATCH', 'Binary Word reading requires a CFB source; verify the stored document format.')
    digest = sha256(source.read_bytes()).hexdigest()
    try:
        with olefile.OleFileIO(source, write_mode=False, raise_defects=olefile.DEFECT_FATAL) as ole:
            paths = ole.listdir(streams=True, storages=True)
            if len(paths) > config.get('maxArchiveEntries', 10000):
                raise DocumentError('DOCUMENT_TOO_LARGE', 'Original DOC directory exceeds its entry budget.')
            if not ole.exists('WordDocument'):
                raise DocumentError('DOCUMENT_TYPE_MISMATCH', 'CFB does not contain a Word document stream.')
            inventory, total = [], 0
            for path in paths:
                if ole.get_type(path) != 2:
                    continue
                size = ole.get_size(path)
                total += size
                if size > 64 * 1024**2 or total > config.get('maxUncompressedBytes', 256 * 1024**2):
                    raise DocumentError('DOCUMENT_TOO_LARGE', 'Original DOC streams exceed their byte budget.')
                inventory.append(dict(name='/'.join(path), bytes=size, parseStatus='inventoried', disposition='binary-evidence', referencedBy=[], storyIds=[]))
            document = ole.openstream('WordDocument').read()
            if len(document) < 12:
                raise DocumentError('DOCUMENT_CORRUPT', 'Original DOC FIB is truncated.')
            flags = struct.unpack_from('<H', document, 10)[0]
            if flags & (0x0100 | 0x8000) or ole.exists('EncryptedPackage'):
                raise DocumentError('DOCUMENT_ENCRYPTED', 'Encrypted binary Word text is unavailable.')
            table_name = '1Table' if flags & 0x0200 else '0Table'
            table = ole.openstream(table_name).read() if ole.exists(table_name) else b''
            recovery = cfb_recovery_warnings(ole)
    except DocumentError:
        raise
    except Exception as error:
        raise DocumentError('DOCUMENT_CORRUPT', 'Original DOC CFB cannot be read safely.', reason='binary-container-invalid') from error

    graph = dict(schemaVersion='word-graph-v1', source=dict(format='doc', originalFormat='doc', origin='original-binary',
                 sha256=digest, originalSha256=digest, mainPart='WordDocument'), stories=[], objects=[], representations=[], issues=[],
                 inventory=dict(parts=inventory, relationships=[], branches=[], complete=True), coverage={})
    story = dict(id='binary-body', kind='body', route='body', rootIds=[], attributes=dict(origin='original-binary'))
    graph['stories'].append(story)
    counters = Counter()

    def issue(code, message, obj=None, *, known_loss=True, **details):
        value = dict(id=f'binary-issue-{len(graph["issues"])+1}', code=code, severity='warning', message=message,
                     scope='object' if obj else 'package', knownLoss=known_loss, details=details)
        if obj:
            value.update(sourceId=obj['sourceId'], source=obj['locator'])
            obj['issueIds'].append(value['id'])
        graph['issues'].append(value)

    def obj(kind, text, ranges, cp_start, cp_end, parent=None, excluded=False, partial=False, generated=False):
        if len(graph['objects']) >= config.get('maxWordObjects', 200000):
            raise DocumentError('DOCUMENT_TOO_LARGE', 'Binary Word graph exceeds its object budget.')
        counters[kind] += 1
        plural = {'text': 'texts', 'object': 'objects', 'opaque': 'opaque'}.get(kind, kind+'s')
        route = f'binary/body/{plural}/{counters[kind]}'
        locator = dict(kind='doc-binary', origin='original-binary', stream='WordDocument',
                       cpStart=cp_start, cpEnd=cp_end, ranges=ranges, precision='stream-byte-range')
        if generated:
            locator=dict(kind='generated-diagnostic', origin='original-binary', sourceSha256=digest)
        ident = 'bin-src-'+sha256((digest+'\0'+route+'\0'+str(cp_start)+'\0'+str(cp_end)).encode()).hexdigest()[:24]
        item = dict(sourceId=ident, kind=kind, storyId=story['id'], parentId=parent['sourceId'] if parent else None,
                    route=route, locator=locator, childIds=[], representationIds=[], issueIds=[],
                    attributes=dict(disposition='excluded' if excluded else 'unresolved' if partial or generated else 'represented', binaryTextOnly=True))
        if generated:
            item['attributes']['generatedDiagnostic']=True
        if excluded:
            item['attributes'].update(excludedFromDefault=True, fieldInstruction=True)
        graph['objects'].append(item)
        (parent['childIds'] if parent else story['rootIds']).append(ident)
        if text is not None:
            item['attributes']['text'] = text
            rid = f'binary-rep-{len(graph["representations"])+1}'
            item['representationIds'].append(rid)
            graph['representations'].append(dict(id=rid, sourceId=ident, ownerId=ident, kind='text', role='reading', text=text,
                    status='ready', execution='ready', admission='accepted', correctness='not-independently-verified',
                    sourceCoverage='partial' if partial or generated else 'accounted', provenance=dict(backend='ms-doc-live-text-pieces', activation='none', fields='saved-results-only')))
        return item

    issue('DOC_BINARY_READING_LIMITATIONS', 'Binary fallback reads live main-story text and admitted source-bound fields. Unmapped inline objects, table structure, ordinary-text formatting and hidden/deleted revisions, other stories and pagination remain unresolved.')
    if failure:
        issue('DOC_NORMALIZATION_UNAVAILABLE', 'Office normalization failed; original binary text and source evidence are retained.', failure=failure)
        banner=obj('paragraph',None,[],0,0,generated=True)
        failure_text=f"{failure.get('code','unknown')}: {failure.get('message','No failure message was supplied.')}"
        failure_text=''.join(f'\\u{ord(c):04X}' if ord(c)<32 or 0x7F<=ord(c)<=0x9F else c for c in failure_text)
        obj('text','[DOC original binary text fallback; normalization failure '+failure_text+
            '; partial main-story reading. Unmapped objects, table structure, ordinary-text formatting and revisions, other stories and pagination remain unresolved.]',
            [],0,0,banner,generated=True)
    for warning in recovery:
        issue('DOC_CFB_RECOVERY', warning)
    try:
        parsed = read_pieces(document, table, config)
    except BinaryTextError as error:
        marker = obj('opaque', '[DOC binary text unavailable: '+str(error)+']', [], 0, 0,partial=True,generated=True)
        issue('DOC_BINARY_TEXT_UNAVAILABLE', str(error), marker, offset=error.offset,stream=table_name if error.stream=='Table' else error.stream)
        parsed = None
    if parsed:
        graph['source']['binaryText'] = {k:v for k,v in parsed.items() if k != 'pieces'}
        graph['inventory']['textPieces'] = parsed['pieces']
        if parsed['mainChars'] < parsed['totalChars']:
            issue('DOC_BINARY_OTHER_STORIES', 'Text outside the main-story CP range remains in the original streams.', mainChars=parsed['mainChars'], totalChars=parsed['totalChars'])
        paragraph = obj('paragraph', None, [], 0, 0)
        fields, buffered, ranges, group_start, group_end, group_excluded, group_partial = [], [], [], 0, 0, False, False
        mapped_results, mapped_eq = {}, {}
        for field in (field_evidence or {}).get('entries',[]):
            span=field.get('cachedResultCpRange',[])
            if (field.get('originalSha256')==digest and field.get('mappingStatus')=='mapped' and isinstance(span,list) and len(span)==2 and span[1]==span[0]+1
                    and field.get('currentViewAdmission') in ('accepted','excluded')
                    and field.get('separatorCp')==span[0]-1 and field.get('endCp')==span[1]):
                mapped_results[span[0]]=field if span[0] not in mapped_results else None
            if (field.get('originalSha256')==digest and field.get('mappingStatus')=='mapped'
                    and field.get('sourceKind')=='eq-instruction' and field.get('fieldType')==49
                    and field.get('depth')==0 and field.get('separatorCp') is None
                    and field.get('currentViewAdmission') in ('accepted','excluded')
                    and isinstance(field.get('beginCp'),int) and isinstance(field.get('endCp'),int)):
                start=field['beginCp']
                mapped_eq[start]=field if start not in mapped_eq else None

        def flush():
            nonlocal buffered, ranges
            if buffered:
                obj('text', ''.join(buffered), ranges, group_start, group_end, paragraph, group_excluded,partial=group_partial)
            buffered, ranges = [], []

        def add(value, cp, width, source_ranges, excluded, uncertain=False):
            nonlocal group_start, group_end, group_excluded, group_partial
            if buffered and (group_excluded != excluded or len(buffered) >= 2048):
                flush()
            if not buffered:
                group_start, group_excluded, group_partial = cp, excluded, False
            group_end = cp + width
            group_partial = group_partial or uncertain
            buffered.append(value)
            for span in source_ranges:
                if ranges and span['pieceIndex']==ranges[-1]['pieceIndex'] and span['offset']==ranges[-1]['offset']+ranges[-1]['byteLength']:
                    ranges[-1]['byteLength'] += span['byteLength']
                else:
                    ranges.append(dict(span))

        def units():
            for piece in parsed['pieces']:
                end = min(piece['cpEnd'], parsed['mainChars'])
                if piece['compressed'] and any(byte >= 128 for byte in document[piece['offset']:piece['offset']+max(0,end-piece['cpStart'])]):
                    issue('DOC_COMPRESSED_ENCODING_UNVERIFIED', 'Non-ASCII compressed text bytes retain visible byte markers; font/language encoding is not established.', pieceIndex=piece['index'], offset=piece['offset'])
                for cp in range(piece['cpStart'], end):
                    offset = piece['offset']+(cp-piece['cpStart'])*piece['width']
                    code = document[offset] if piece['compressed'] else struct.unpack_from('<H',document,offset)[0]
                    yield cp, code, piece['compressed'], dict(pieceIndex=piece['index'], offset=offset, byteLength=piece['width'])

        pending = None
        for cp, code, compressed, span in units():
            excluded = any(not result for result in fields)
            if pending:
                old_cp, high, old_span, old_excluded = pending
                pending = None
                if not compressed and 0xDC00 <= code <= 0xDFFF:
                    add(chr(0x10000+((high-0xD800)<<10)+(code-0xDC00)),old_cp,2,[old_span,span],old_excluded)
                    continue
                add(f'[DOC unpaired UTF-16 0x{high:04X}]',old_cp,1,[old_span],old_excluded,True)
                issue('DOC_UTF16_INVALID', 'Unpaired UTF-16 code unit remains visible.', offset=old_span['offset'])
            if not compressed and 0xD800 <= code <= 0xDBFF:
                pending = cp,code,span,excluded
                continue
            if code in (0x13,0x14,0x15):
                flush()
                if code==0x13:
                    original_field=mapped_eq.get(cp) if not fields else None
                    if original_field:
                        equation=original_field.get('equation') or {}
                        complete=(bool(equation.get('text')) and equation.get('status')=='ready'
                                  and equation.get('sourceCoverage')=='accounted' and not equation.get('diagnostics'))
                        hidden=original_field['currentViewAdmission']=='excluded'
                        marker=obj('field',None,[],cp,original_field['endCp']+1,paragraph,excluded=hidden,partial=not complete)
                        marker['locator']['originalField']=original_field.get('locator')
                        marker['attributes'].update(originalField=original_field,embeddedMath=[equation],fieldType='EQ',
                            fieldClass='math',instruction=original_field.get('instruction',''),resultStatus='missing')
                        if complete and not hidden:
                            rid=f'binary-rep-{len(graph["representations"])+1}'
                            marker['representationIds'].append(rid)
                            graph['representations'].append(dict(id=rid,sourceId=marker['sourceId'],ownerId=marker['sourceId'],kind='latex',role='reading',
                                text=equation['text'],status='ready',execution='ready',admission='accepted',correctness='not-independently-verified',
                                sourceCoverage='accounted',provenance=equation.get('provenance',{})))
                        elif not hidden:
                            issue('EQ_FIELD_PARTIAL','Original EQ instruction has no complete static interpretation; its source position and evidence are retained.',marker)
                    if len(fields)>=64:
                        raise DocumentError('DOCUMENT_TOO_LARGE','Binary Word field nesting exceeds its budget.')
                    fields.append(False)
                elif fields and (code==0x15 or not fields[-1]):
                    if code==0x14:
                        fields[-1]=True
                    else:
                        fields.pop()
                else:
                    marker=obj('opaque',f'[DOC orphan field control 0x{code:02X}]',[span],cp,cp+1,paragraph,partial=True)
                    issue('DOC_FIELD_CONTROL_INVALID','Malformed field control remains visible; no instruction was evaluated.',marker)
                obj('text',f'\\u{code:04X}',[span],cp,cp+1,paragraph,True)
            elif code==13 and not excluded:
                flush()
                paragraph['locator']['cpEnd']=cp+1
                paragraph=obj('paragraph',None,[],cp+1,cp+1)
            elif code in (1,8) and not excluded:
                flush()
                original_field=mapped_results.get(cp) if code==1 else None
                equation=original_field.get('equation') if original_field else None
                if original_field and original_field.get('currentViewAdmission')=='excluded':
                    marker=obj('object',None,[span],cp,cp+1,paragraph,excluded=True)
                    marker['attributes']['originalField']=original_field
                elif original_field and original_field.get('sourceKind')=='cached-picture':
                    marker=obj('picture',None,[span],cp,cp+1,paragraph)
                    marker['attributes']['originalField']=original_field
                    try:
                        from .word_field_pictures import publish_field_picture
                        publish_field_picture(graph, marker, original_field, output, config)
                        issue('DRAWING_LAYOUT_NOT_RECONSTRUCTED','Original cached pixels are retained; PICF crop, effects and page placement are not reconstructed.',marker,known_loss=False)
                    except (ValueError, OSError, DocumentError) as error:
                        if handling_memory_exhaustion():
                            raise
                        marker['attributes']['disposition']='unresolved'
                        issue('DOC_FIELD_PICTURE_UNAVAILABLE','Verified original cached picture could not be published as source pixels.',marker,
                              errorType=type(error).__name__,failureCode=getattr(error,'code',None))
                elif original_field and isinstance(equation,dict) and equation.get('text') and equation.get('status')!='unavailable':
                    partial=bool(equation.get('diagnostics') or equation.get('status')=='partial' or equation.get('sourceCoverage')=='partial')
                    marker=obj('object',None,[span],cp,cp+1,paragraph,partial=partial)
                    marker['attributes'].update(originalField=original_field,embeddedMath=[equation])
                    rid=f'binary-rep-{len(graph["representations"])+1}'
                    marker['representationIds'].append(rid)
                    graph['representations'].append(dict(id=rid,sourceId=marker['sourceId'],ownerId=marker['sourceId'],kind='latex',role='reading',
                        text=equation['text'],status='ready',execution='ready',admission='accepted',correctness='not-independently-verified',
                        sourceCoverage='partial' if partial else 'accounted',provenance=equation.get('provenance',{})))
                    if partial:
                        issue('DOC_FIELD_MATH_PARTIAL','The original field equation is only partially decoded; its source identity and diagnostics are retained.',marker)
                else:
                    marker=obj('object',None,[span],cp,cp+1,paragraph,partial=True)
                    issue('DOC_INLINE_OBJECT_UNMAPPED','Inline object occurrence is retained; its original CP and bytes are in the source locator. No equation was guessed for this position.',marker)
            elif code==7 and not excluded:
                add('[DOC table boundary]',cp,1,[span],False,True)
            elif not compressed and 0xDC00 <= code <= 0xDFFF:
                add(f'[DOC unpaired UTF-16 0x{code:04X}]',cp,1,[span],excluded,True)
                issue('DOC_UTF16_INVALID','Unpaired UTF-16 code unit remains visible.',offset=span['offset'])
            elif compressed and code>=128:
                add(f'[DOC byte 0x{code:02X}]',cp,1,[span],excluded,True)
            elif code in (9,10,11,12):
                add('\t' if code==9 else '\n' if code in (10,11) else '[DOC page break]',cp,1,[span],excluded,code==12)
            elif code < 32 or 0x7F<=code<=0x9F:
                add(f'[DOC control 0x{code:02X}]',cp,1,[span],excluded,True)
            else:
                add(chr(code),cp,1,[span],excluded)
        if pending:
            cp,code,span,excluded=pending
            add(f'[DOC unpaired UTF-16 0x{code:04X}]',cp,1,[span],excluded,True)
            issue('DOC_UTF16_INVALID','Unpaired UTF-16 code unit remains visible.',offset=span['offset'])
        flush()
        paragraph['locator']['cpEnd']=parsed['mainChars']
        if fields:
            marker=obj('opaque','[DOC unterminated field; instruction withheld]',[],parsed['mainChars'],parsed['mainChars'],paragraph,partial=True,generated=True)
            issue('DOC_FIELD_CONTROL_INVALID','Unterminated field instructions remain excluded; saved results are not evaluated.',marker)
    dispositions=Counter(o['attributes']['disposition'] for o in graph['objects'])
    graph['coverage']=dict(status='partial-binary-reading',sourceCoverage='partial',semanticFidelity='not-proven',
                          responsibilityCount=len(graph['objects']),dispositions=dict(dispositions),binaryTextOnly=True)
    if len(json.dumps(graph,ensure_ascii=False).encode('utf-8')) > config.get('maxArtifactBytes',256*1024**2):
        raise DocumentError('DOCUMENT_TOO_LARGE','Binary Word graph exceeds its artifact budget.')
    return graph
