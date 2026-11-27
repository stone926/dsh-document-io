from copy import deepcopy
from hashlib import sha256
import json
import re
import struct

from .word_binary_styles import (BinaryFieldVisibility, VisibilityUnknown, _VIEW,
                                  _EXCLUDE, _CHAR_INERT, _STYLE_CHAR_INERT, _PARA_INERT,
                                  parse_lspd_operand)
from .word_context import character_font_slot, resolve_character_font
from .word_eq import convert_eq, Parser, EqUnsupported
from .symbol_maps import decode_symbol

PROFILE = 'original-doc-eq-display-v1'
HASH_ALGORITHM = 'sha256:canonical-json-utf8:original-doc-eq-instruction-v1'
SPECIFICATIONS = {
    'fonts': 'https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/18b7d35b-ad29-4723-893b-82aa30c64ced',
    'FFN': 'https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/ff407d64-3478-4b56-9b98-6dbcfc66a4ae',
    'fontDefaults': 'https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/0e246123-e907-4ad1-9dfc-558512e2b052',
    'characters': 'https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/7022285b-9621-42e9-ad4d-4e02c115ef18',
    'paragraphs': 'https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/484822ee-a9d9-4af4-8423-29fda67a6a58',
}


def instruction_sha256(instruction, runs):
    payload = dict(version='original-doc-eq-instruction-v1', instruction=instruction, instructionRuns=runs)
    return sha256(json.dumps(payload, sort_keys=True, ensure_ascii=False, separators=(',', ':')).encode('utf-8')).hexdigest()


class EqSourceContext(BinaryFieldVisibility):
    def prls(self, raw, offset, kind):
        extra = {0x6A09, 0x4A30} if kind == 'char' else {0x6412, 0x4457, 0x845D, 0x845E, 0x8460} if kind == 'para' else set()
        allowed = ((_CHAR_INERT | _VIEW.keys()) if kind == 'char' else
                   (_STYLE_CHAR_INERT | {0x083C}) if kind == 'style-char' else _PARA_INERT) | extra
        result, cursor = [], 0
        while cursor < len(raw):
            self.tick()
            if len(result) >= self.config.get('maxWordFieldVisibilitySprms', 256) or cursor + 2 > len(raw):
                raise VisibilityUnknown('DOC_EQ_FORMAT_INVALID', 'EQ formatting is truncated or exceeds its budget.')
            opcode = int.from_bytes(raw[cursor:cursor + 2], 'little')
            size = {0: 1, 1: 1, 2: 2, 3: 4, 4: 2, 5: 2, 7: 3}.get(opcode >> 13)
            if size is None or opcode not in allowed:
                raise VisibilityUnknown('DOC_EQ_FORMAT_UNSUPPORTED', 'EQ formatting operation is outside the static profile.', opcode=f'0x{opcode:04X}', offset=offset + cursor)
            if cursor + 2 + size > len(raw):
                raise VisibilityUnknown('DOC_EQ_FORMAT_INVALID', 'EQ formatting operand is truncated.', offset=offset + cursor)
            operand = raw[cursor + 2:cursor + 2 + size]
            value = int.from_bytes(operand, 'little')
            if opcode in _VIEW and value not in (0, 1):
                raise VisibilityUnknown('DOC_EQ_VISIBILITY_TOGGLE_UNSUPPORTED', 'Style-relative EQ visibility is not admitted.', opcode=f'0x{opcode:04X}', value=value)
            if opcode == 0x2A48 and value not in (0, 1, 2):
                raise VisibilityUnknown('DOC_EQ_SCRIPT_INVALID', 'EQ script value is outside its enumeration.')
            if opcode in (0x083A, 0x083B) and value not in (0, 1):
                raise VisibilityUnknown('DOC_EQ_CASE_FORMAT_UNSUPPORTED', 'Style-relative capitalization is outside the EQ profile.')
            if opcode == 0x4845 and not -3168 <= int.from_bytes(operand, 'little', signed=True) <= 3168:
                raise VisibilityUnknown('DOC_EQ_FORMAT_INVALID', 'Character displacement exceeds its specified range.')
            if opcode == 0x4A61 and value > 3276:
                raise VisibilityUnknown('DOC_EQ_FORMAT_INVALID', 'Complex-script font size is outside its range.')
            if opcode == 0x6412:
                try:
                    line_spacing = parse_lspd_operand(operand)
                except ValueError as error:
                    raise VisibilityUnknown('DOC_EQ_FORMAT_INVALID', 'Line spacing is outside its specified range.', offset=offset + cursor) from error
                result.append(dict(opcode=f'0x{opcode:04X}', value=value, operandHex=operand.hex(), streamOffset=offset + cursor, lineSpacing=line_spacing))
                cursor += 2 + size
                continue
            result.append(dict(opcode=f'0x{opcode:04X}', value=value, operandHex=operand.hex(), streamOffset=offset + cursor))
            cursor += 2 + size
        return result

    def fonts(self):
        if hasattr(self, '_eq_fonts'):
            return self._eq_fonts
        raw, meta = self.pair(15)
        if len(raw) < 4 or len(raw) > self.config.get('maxWordEqFontTableBytes', 1024 * 1024):
            raise VisibilityUnknown('DOC_EQ_FONT_TABLE_INVALID', 'EQ font table is absent or outside its byte budget.')
        count, extra = struct.unpack_from('<HH', raw)
        if extra or not 0 < count <= min(0x7FF0, self.config.get('maxWordEqFonts', 4096)):
            raise VisibilityUnknown('DOC_EQ_FONT_TABLE_INVALID', 'EQ font table count or extra data is unsupported.')
        fonts, cursor = [], 4
        for index in range(count):
            self.tick()
            if cursor >= len(raw):
                raise VisibilityUnknown('DOC_EQ_FONT_TABLE_INVALID', 'Font table is truncated.')
            length = raw[cursor]
            value = raw[cursor + 1:cursor + 1 + length]
            if len(value) != length or length < 41 or (length - 39) % 2:
                raise VisibilityUnknown('DOC_EQ_FONT_TABLE_INVALID', 'FFN record has invalid bounds.')
            try:
                names = value[39:].decode('utf-16le')
            except UnicodeDecodeError as error:
                raise VisibilityUnknown('DOC_EQ_FONT_TABLE_INVALID', 'FFN name is not Unicode.') from error
            chunks = names.split('\0')
            alt = value[4]
            if not chunks[0] or chunks[-1] or len(chunks) != (3 if alt else 2) or alt and alt != len(chunks[0].encode('utf-16le')) // 2 + 1:
                raise VisibilityUnknown('DOC_EQ_FONT_TABLE_INVALID', 'FFN primary/alternative names do not match their declared boundaries.')
            fonts.append(dict(index=index, name=chunks[0], alternate=chunks[1] if alt else None, charset=value[3],
                              stream=meta['stream'], streamOffset=meta['offset'] + cursor + 1, byteLength=length, rawHex=value.hex()))
            cursor += 1 + length
        if cursor != len(raw):
            raise VisibilityUnknown('DOC_EQ_FONT_TABLE_INVALID', 'Font table contains unexplained trailing bytes.')
        defaults = dict(zip(('ascii', 'eastAsia', 'hAnsi'), struct.unpack_from('<hhh', self.style_raw, 14)))
        if any(not 0 <= value < count for value in defaults.values()):
            raise VisibilityUnknown('DOC_EQ_FONT_INDEX_INVALID', 'Default font index is outside FFN.')
        self._eq_fonts = fonts, defaults, meta
        return self._eq_fonts

    def effective(self, cp, paragraph):
        run = self.formatting(cp, 'chpx')
        direct = run['properties']
        selectors = [p for p in direct if p['opcode'] == '0x4A30']
        if len(selectors) > 1:
            raise VisibilityUnknown('DOC_EQ_CHARACTER_STYLE_UNSUPPORTED', 'Repeated character-style operations are not admitted.')
        if selectors and direct[0] is not selectors[0]:
            raise VisibilityUnknown('DOC_EQ_CHARACTER_STYLE_UNSUPPORTED', 'Character-style operation follows direct properties.')
        chain = self.style_chain(selectors[0]['value'] if selectors else 0xA, 2)
        fonts, defaults, _ = self.fonts()
        state = dict(vertAlign='baseline', position='0', fonts=dict(defaults), flags={key: False for key in _VIEW.values()}, fieldSpec=False,
                     caps=False, smallCaps=False,
                     languageIds={'ascii': 0, 'eastAsia': 0})
        layers = [p for style in reversed(paragraph['styleChain']) for p in style['characterProperties']]
        layers += [p for style in reversed(chain) for p in style['characterProperties']]
        layers += [p for p in direct if p['opcode'] != '0x4A30']
        symbol = None
        for prop in layers:
            op, value = int(prop['opcode'], 16), prop['value']
            if op in _VIEW:
                state['flags'][_VIEW[op]] = bool(value)
            elif op == 0x2A48:
                state['vertAlign'] = {0: 'baseline', 1: 'superscript', 2: 'subscript'}[value]
            elif op in (0x083A, 0x083B):
                state['smallCaps' if op == 0x083A else 'caps'] = bool(value)
            elif op == 0x4845:
                state['position'] = str(int.from_bytes(bytes.fromhex(prop['operandHex']), 'little', signed=True))
            elif op in (0x4A4F, 0x4A50, 0x4A51, 0x4A5E):
                state['fonts'][{0x4A4F: 'ascii', 0x4A50: 'eastAsia', 0x4A51: 'hAnsi', 0x4A5E: 'cs'}[op]] = value
            elif op == 0x286F:
                if value not in (0, 1, 2, 255):
                    raise VisibilityUnknown('DOC_EQ_FONT_HINT_INVALID', 'Font hint is outside its enumeration.')
                state['hint'] = {0: 'default', 1: 'eastAsia', 2: 'cs', 255: 'none'}[value]
                if value == 2:
                    raise VisibilityUnknown('DOC_EQ_FONT_HINT_UNSUPPORTED', 'Complex-script font selection is outside this profile.')
            elif op in (0x486D, 0x486E, 0x4873, 0x4874):
                state['languageIds']['eastAsia' if op in (0x486E, 0x4874) else 'ascii'] = value
            elif op in (0x085A, 0x085C) and value:
                raise VisibilityUnknown('DOC_EQ_FONT_DIRECTION_UNSUPPORTED', 'Complex-script/right-to-left EQ text needs additional font interpretation.')
            elif op == 0x6A09:
                symbol = bytes.fromhex(prop['operandHex'])
            elif op == 0x0855:
                if value not in (0, 1):
                    raise VisibilityUnknown('DOC_EQ_FIELD_SPEC_INVALID', 'Field-special flag has an unsupported toggle.')
                state['fieldSpec'] = bool(value)
            elif op in (0x0806, 0x080A, 0x0856) and value:
                raise VisibilityUnknown('DOC_EQ_OBJECT_CHARACTER_UNSUPPORTED', 'EQ display instruction contains binary/OLE object-character properties.', cp=cp, opcode=prop['opcode'])
        if any(not 0 <= value < len(fonts) for value in state['fonts'].values()):
            raise VisibilityUnknown('DOC_EQ_FONT_INDEX_INVALID', 'Effective EQ font index is outside FFN.')
        font_style = {key: fonts[index]['name'] for key, index in state['fonts'].items()}
        font_style['hint'] = state.get('hint', 'default')
        language_names = {0x0409: 'en-US', 0x0404: 'zh-TW', 0x0804: 'zh-CN', 0x0C04: 'zh-HK',
                          0x1004: 'zh-SG', 0x1404: 'zh-MO', 0x0411: 'ja-JP', 0x0412: 'ko-KR'}
        style = dict(vertAlign=state['vertAlign'], position=state['position'], fonts=font_style,
                     sourceLanguageIds=dict(state['languageIds']),
                     languages={('eastAsia' if slot == 'eastAsia' else 'val'): language_names[lid]
                                for slot, lid in state['languageIds'].items() if lid in language_names})
        state.update(style=style, directRun=run, characterStyleChain=chain, symbolOperand=symbol)
        return state

    def text_unit(self, cp, state):
        code = self.code(cp)
        _, piece = self.piece(cp)
        value = chr(code)
        symbol = state['symbolOperand']
        proof = None
        if state['caps'] or state['smallCaps']:
            raise VisibilityUnknown('DOC_EQ_CASE_FORMAT_UNSUPPORTED', 'Capitalization changes the displayed EQ characters; source case is not guessed.', cp=cp)
        if symbol is not None:
            if code != 0x28:
                raise VisibilityUnknown('DOC_EQ_SYMBOL_INVALID', 'Symbol property does not address its U+0028 placeholder.', cp=cp)
            fonts, _, _ = self.fonts()
            font, char = struct.unpack('<HH', symbol)
            if not 0 <= font < len(fonts):
                raise VisibilityUnknown('DOC_EQ_FONT_INDEX_INVALID', 'Symbol font index is outside FFN.')
            value, mapping = decode_symbol(fonts[font]['name'], f'{char:04X}')
            if value is None:
                raise VisibilityUnknown('DOC_EQ_SYMBOL_UNSUPPORTED', 'Source symbol has no verified Unicode mapping.', cp=cp, font=fonts[font]['name'], char=f'{char:04X}')
            proof = dict(font=fonts[font], charCode=f'{char:04X}', mapping=mapping)
        elif piece['compressed'] and code >= 128:
            raise VisibilityUnknown('DOC_EQ_COMPRESSED_ENCODING_UNSUPPORTED', 'Non-ASCII compressed instruction bytes need a verified code-page decoder.', cp=cp)
        elif 0xD800 <= code <= 0xDFFF or code < 32 and code not in (9, 10, 13):
            raise VisibilityUnknown('DOC_EQ_CHARACTER_UNSUPPORTED', 'Instruction has a control or unpaired UTF-16 unit.', cp=cp)
        elif state['fieldSpec']:
            raise VisibilityUnknown('DOC_EQ_SPECIAL_CHARACTER_UNSUPPORTED', 'Special instruction character has no verified display rule.', cp=cp)
        style = deepcopy(state['style'])
        if symbol is not None:
            style['effectiveFont'] = dict(status='resolved', slot='symbol', name=proof['font']['name'],
                                          fontIndex=proof['font']['index'], charset=proof['font']['charset'],
                                          basis='explicit-sprmCSymbol-FFN')
            return value, style, proof
        if (style['fonts'].get('hint') == 'eastAsia' and 0x80 <= ord(value) <= 0x2AF
                and state['languageIds']['eastAsia'] and 'eastAsia' not in style['languages']):
            raise VisibilityUnknown('DOC_EQ_FONT_LANGUAGE_UNSUPPORTED', 'Ambiguous font slot has an unverified source language.', cp=cp)
        font = resolve_character_font(style, value)
        if font.get('status') != 'resolved':
            raise VisibilityUnknown('DOC_EQ_FONT_UNRESOLVED', 'Effective instruction font is unknown.', cp=cp, reason=font.get('reason'))
        fonts, _, _ = self.fonts()
        selected_index = state['fonts'].get(font.get('slot'))
        if symbol is None and (font['name'].casefold() in ('symbol', 'wingdings', 'wingdings 2', 'wingdings 3', 'webdings')
                               or selected_index is None or fonts[selected_index]['charset'] == 2):
            raise VisibilityUnknown('DOC_EQ_FONT_ENCODING_UNSUPPORTED', 'A symbol font without explicit source symbol identity needs additional decoding.', cp=cp)
        style['effectiveFont'] = font
        return value, style, proof


def _eq_source_prefix(field, context, by_cp, symbol_cps):
    begin, end = field['beginCp'], field['endCp']
    direct = context._eq_children.get(begin, ())
    stop = min((child['beginCp'] for child in direct), default=end)
    prefix = ''.join(chr(context.code(cp)) for cp in range(begin + 1, stop))
    match = re.match(r'\s*EQ\b\s*', prefix, re.I)
    if not match:
        raise VisibilityUnknown('DOC_EQ_NESTED_FIELD_UNSUPPORTED', 'EQ keyword is not proved by this field\'s contiguous source instruction.', beginCp=begin)
    prefix_cps = list(range(begin + 1, begin + 1 + match.end()))
    if any(cp not in by_cp or cp in symbol_cps for cp in prefix_cps):
        raise VisibilityUnknown('DOC_EQ_NESTED_FIELD_UNSUPPORTED', 'EQ prefix contains a control or symbol rather than source keyword text.', beginCp=begin)
    return prefix_cps


def _eq_composition_proof(field, context, by_cp, symbol_cps, prefixes):
    begin, end = field['beginCp'], field['endCp']
    children = {child['beginCp']: child for child in context._eq_children.get(begin, ())}
    text, positions, placeholders, cursor = [], [], {}, begin + 1
    while cursor < end:
        context.tick()
        if cursor in children:
            child = children[cursor]
            placeholders[len(positions)] = child['beginCp']
            text.append('\uFFFC')
            positions.append(cursor)
            cursor = child['endCp'] + 1
            continue
        value = by_cp.get(cursor)
        if value is None:
            raise VisibilityUnknown('DOC_EQ_NESTING_INVALID', 'A field control is outside its direct-child structure.', cp=cursor)
        glyph = value[0]
        if cursor in symbol_cps and glyph in '\\(),;':
            glyph = '\\' + glyph
        text.append(glyph)
        positions.extend([cursor] * len(glyph))
        cursor += 1
    instruction = ''.join(text)
    proof = dict(beginCp=begin, endCp=end, prefixCpRange=[begin + 1, begin + 1 + len(prefixes[begin])],
                 skeletonInstruction=instruction, placeholders=[dict(position=p, childBeginCp=cp) for p, cp in placeholders.items()])
    parser = Parser(instruction, len(prefixes[begin]))
    try:
        nodes = parser.sequence()
        if not nodes:
            proof['unproved'] = 'empty-display-syntax'
        literal_positions, pending = set(), list(nodes)
        while pending:
            context.tick()
            node = pending.pop()
            if node['kind'] == 'literal':
                literal_positions.update(node['positions'])
            else:
                for argument in node['arguments']:
                    pending.extend(argument)
        if any(position not in literal_positions for position in placeholders):
            proof['unproved'] = 'child-is-not-in-a-literal-source-slot'
        unsafe = [position for node in nodes if node['kind'] == 'literal'
                  for glyph, position in zip(node['text'], node['positions'])
                  if glyph in '\\(),;' and position - 1 not in parser.literal_escape_positions]
        if unsafe:
            proof['rootLiteralDelimiterCps'] = [positions[position] for position in unsafe]
    except EqUnsupported as error:
        proof['unproved'] = error.code
    return proof


def populate_eq_instruction(entry, context, entries, config=None):
    config = config or {}
    entry.update(sourceKind='eq-instruction', fieldTypeName='EQ')
    begin, end = entry['beginCp'], entry['endCp']
    if end - begin > config.get('maxWordEqInstructionCharacters', 65536):
        raise VisibilityUnknown('DOC_EQ_BUDGET_EXCEEDED', 'Original EQ field exceeds its character budget.')
    if entry.get('separatorCp') is not None or entry['endFlags'] & ~0x1C != (0x40 if entry.get('depth') else 0):
        raise VisibilityUnknown('DOC_EQ_FIELD_FLAGS_UNSUPPORTED', 'Only nonprivate EQ display instructions without cached result are admitted.')
    paragraph = context.paragraph(begin, end)
    context.zero_prms(begin, end + 1)
    if not hasattr(context, '_eq_children'):
        context._eq_children = {}
        for field in entries:
            context.tick()
            context._eq_children.setdefault(field.get('parentBeginCp'), []).append(field)
    nested, pending = {}, list(context._eq_children.get(begin, ()))
    while pending:
        context.tick()
        field = pending.pop()
        if (field['beginCp'] in nested or not begin < field['beginCp'] < field['endCp'] < end):
            raise VisibilityUnknown('DOC_EQ_NESTING_INVALID', 'EQ subtree is outside its verified source field.')
        nested[field['beginCp']] = field
        pending.extend(context._eq_children.get(field['beginCp'], ()))
    evidence, characters, states, symbol_cps = [], [], [], set()
    for cp in range(begin, end + 1):
        context.tick()
        state = context.effective(cp, paragraph)
        code = context.code(cp)
        _, piece = context.piece(cp)
        location = piece['offset'] + (cp - piece['cpStart']) * piece['width']
        ev = dict(cp=cp, sourceCodeUnit=code, stream='WordDocument', offset=location, byteLength=piece['width'],
                  sourceHex=context.document[location:location + piece['width']].hex(),
                  flags=state['flags'], style=state['style'], fieldSpec=state['fieldSpec'], directRun=state['directRun'],
                  characterStyleChain=state['characterStyleChain'])
        if code in (0x13, 0x15):
            if not state['fieldSpec']:
                raise VisibilityUnknown('DOC_EQ_FIELD_SPEC_INVALID', 'EQ field boundary lacks effective sprmCFSpec=1.', cp=cp)
            if state['style']['vertAlign'] != 'baseline' or state['style']['position'] != '0':
                raise VisibilityUnknown('DOC_EQ_CONTROL_STYLE_UNSUPPORTED', 'EQ boundary scripts or displacement need additional display interpretation.', cp=cp)
            ev['fieldControl'] = True
        elif cp not in (begin, end):
            value, style, symbol = context.text_unit(cp, state)
            ev.update(text=value, style=style, symbol=symbol)
            if symbol is not None:
                symbol_cps.add(cp)
            characters.append((cp, value, style))
        evidence.append(ev)
        states.append(state['flags'])
    omitted = set()
    styled_nested_prefix = False
    by_cp = {cp: (text, style) for cp, text, style in characters}
    fields = [entry, *nested.values()]
    prefixes = {}
    for field in fields:
        if field is not entry and (field['fieldType'] != 49 or field.get('separatorCp') is not None or field['endFlags'] & ~0x1C != 0x40):
            raise VisibilityUnknown('DOC_EQ_NESTED_FIELD_UNSUPPORTED', 'Nested field is not a nonprivate EQ display instruction.')
        prefix_cps = _eq_source_prefix(field, context, by_cp, symbol_cps)
        prefixes[field['beginCp']] = prefix_cps
        if field is entry:
            continue
        if any(by_cp[cp][1].get('vertAlign', 'baseline') != 'baseline' or by_cp[cp][1].get('position', '0') != '0'
               for cp in prefix_cps):
            styled_nested_prefix = True
        omitted.update(prefix_cps)
    composition = [_eq_composition_proof(field, context, by_cp, symbol_cps, prefixes) for field in fields] if nested else []
    unsafe_composition = any(proof.get('unproved') or proof['beginCp'] != begin and proof.get('rootLiteralDelimiterCps') for proof in composition)
    kept = [(cp, text, style) for cp, text, style in characters if cp not in omitted]
    instruction, runs, cursor = '', [], 0
    for cp, text, style in kept:
        if cp in symbol_cps and text in '\\(),;':
            text = '\\' + text
        instruction += text
        width = len(text)
        runs.append(dict(start=cursor, end=cursor + width, sourceCpRange=[cp, cp + 1], style=style))
        cursor += width
    if not re.match(r'\s*EQ\b', instruction, re.I):
        raise VisibilityUnknown('DOC_EQ_TYPE_MISMATCH', 'Field type EQ does not agree with its instruction keyword.')
    excluded = {any(flags[name] for name in _EXCLUDE) for flags in states}
    if len(excluded) != 1 or any(len({flags[name] for flags in states}) > 1 for name in _EXCLUDE):
        raise VisibilityUnknown('DOC_EQ_VISIBILITY_MIXED', 'EQ instruction or its controls have mixed visibility/revision boundaries.')
    status = 'excluded' if next(iter(excluded)) else 'accepted'
    visibility = dict(policy=PROFILE, status=status, currentViewVisibility='excluded' if status == 'excluded' else 'visible',
                      excludedBy=sorted({name for flags in states for name in _EXCLUDE if flags[name]}),
                      basis='Complete original field instructions and controls; effective source styles, direct CHPX, font table and zero PCD.PRM.',
                      normalizedCorrespondence='unknown', specifications=SPECIFICATIONS)
    fonts, defaults, font_meta = context.fonts()
    entry.update(mappingStatus='mapped', instruction=instruction, instructionRuns=runs,
                 instructionSha256=instruction_sha256(instruction, runs), instructionHashAlgorithm=HASH_ALGORITHM,
                 instructionEvidence=dict(policy=PROFILE, sourceCpRange=[begin, end + 1],
                     instructionCpRange=[begin + 1, end], characters=evidence, paragraph=paragraph,
                     fontTable=dict(**font_meta, fonts=fonts, defaults=defaults), omittedNestedPrefixCps=sorted(omitted),
                     nestedComposition=composition),
                 eqVisibilityEvidence=visibility)
    syntax = convert_eq(instruction, runs)
    if styled_nested_prefix:
        syntax.update(status='partial', diagnostics=[*syntax['diagnostics'], dict(code='DOC_EQ_NESTED_PREFIX_STYLE_UNSUPPORTED',
                      message='Nested EQ prefix has source script/displacement not reproduced in the composed instruction.')])
        syntax.pop('text', None)
    if unsafe_composition:
        syntax.update(status='partial', diagnostics=[*syntax['diagnostics'], dict(code='DOC_EQ_NESTED_COMPOSITION_UNPROVED',
                      message='Nested field display syntax cannot be proved to preserve the enclosing source AST argument boundaries.')])
        syntax.pop('text', None)
    entry['equation'] = dict(status='ready' if syntax['status'] == 'converted' else 'partial',
                            sourceCoverage='accounted' if syntax['status'] == 'converted' else 'partial',
                            diagnostics=syntax['diagnostics'],
                            provenance=dict(**syntax['provenance'], sourceKind='eq-instruction',
                                instructionSha256=entry['instructionSha256'], instructionHashAlgorithm=HASH_ALGORITHM,
                                sourceCpRange=[begin, end + 1], styleProfile=PROFILE))
    if syntax.get('text'):
        entry['equation']['text'] = syntax['text']
    entry['provenance']['identity'] = 'source-eq-field-structural-binding'
