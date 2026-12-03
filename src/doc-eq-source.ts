import { eqError } from './doc-fields-structures.js';
import type { DocFieldConfig, DocFieldPair, DocFieldSource } from './doc-fields-types.js';
import { DocFieldStyles } from './doc-styles.js';
import type { DocParagraphFormat } from './doc-styles.js';
import { docDefaultViewFlags, docViewFlag } from './doc-styles-properties.js';
import { memoryFailure } from './errors.js';
import { canonicalSymbolFont, decodeSymbol } from './symbol-maps.js';
import { resolveCharacterFont } from './word-context.js';

const UTF16 = new TextDecoder('utf-16le', { fatal: true, ignoreBOM: true });
type FontSlot = 'ascii' | 'eastAsia' | 'hAnsi' | 'cs';
const FONT_SLOTS = new Map<number, FontSlot>([[0x4A4F, 'ascii'], [0x4A50, 'eastAsia'], [0x4A51, 'hAnsi'], [0x4A5E, 'cs']]);
const HINTS = new Map([[0, 'default'], [1, 'eastAsia'], [2, 'cs'], [255, 'none']]);
const LANGUAGES = new Map([[0x0409, 'en-US'], [0x0404, 'zh-TW'], [0x0804, 'zh-CN'], [0x0C04, 'zh-HK'],
  [0x1004, 'zh-SG'], [0x1404, 'zh-MO'], [0x0411, 'ja-JP'], [0x0412, 'ko-KR']]);
const SYMBOL_FONTS = new Set(['symbol', 'wingdings', 'wingdings 2', 'wingdings 3', 'mt extra', 'webdings']);
const SCRIPTS = ['baseline', 'superscript', 'subscript'];

interface Font {
  index: number;
  name: string;
  alternate: string | null;
  charset: number;
  stream: string;
  streamOffset: number;
  byteLength: number;
  rawHex: string;
}

interface FontInfo {
  fonts: Font[];
  defaults: Record<Exclude<FontSlot, 'cs'>, number>;
  meta: DocFieldPair;
}

export class DocEqSource extends DocFieldStyles {
  private fontInfo?: FontInfo;

  constructor(document: Buffer, table: Buffer, parsed: DocFieldSource, config: DocFieldConfig) {
    super(document, table, parsed, config, true);
  }

  private readFonts(): FontInfo {
    const [raw, meta] = this.structures.pair(15);
    if (raw.length < 4 || raw.length > (this.config.maxWordEqFontTableBytes ?? 1024 * 1024)) {
      throw eqError('FONT_TABLE_INVALID', 'EQ font table is absent or outside its byte budget.');
    }
    const count = raw.readUInt16LE(0), extra = raw.readUInt16LE(2);
    if (extra || !count || count > Math.min(0x7ff0, this.config.maxWordEqFonts ?? 4096)) {
      throw eqError('FONT_TABLE_INVALID', 'EQ font table count or extra data is unsupported.');
    }
    const fonts: Font[] = [];
    let cursor = 4;
    for (let index = 0; index < count; index++) {
      this.tick();
      if (cursor >= raw.length) throw eqError('FONT_TABLE_INVALID', 'Font table is truncated.');
      const length = raw[cursor]!, value = raw.subarray(cursor + 1, cursor + 1 + length);
      if (value.length !== length || length < 41 || (length - 39) % 2) {
        throw eqError('FONT_TABLE_INVALID', 'FFN record has invalid bounds.');
      }
      let names: string;
      try {
        names = UTF16.decode(value.subarray(39));
      } catch (error) {
        const memory = memoryFailure(error);
        if (memory) throw memory;
        if (!(error instanceof TypeError)) throw error;
        throw eqError('FONT_TABLE_INVALID', 'FFN name is not Unicode.');
      }
      const chunks = names.split('\0'), alt = value[4]!;
      if (!chunks[0] || chunks[chunks.length - 1] || chunks.length !== (alt ? 3 : 2) || (alt && alt !== chunks[0].length + 1)) {
        throw eqError('FONT_TABLE_INVALID', 'FFN primary/alternative names do not match their declared boundaries.');
      }
      fonts.push({ index, name: chunks[0], alternate: alt ? chunks[1]! : null, charset: value[3]!,
        stream: meta.stream, streamOffset: meta.offset + cursor + 1, byteLength: length, rawHex: value.toString('hex') });
      cursor += 1 + length;
    }
    if (cursor !== raw.length) throw eqError('FONT_TABLE_INVALID', 'Font table contains unexplained trailing bytes.');
    const style = this.stylesheet.raw, defaults = { ascii: style.readInt16LE(14), eastAsia: style.readInt16LE(16), hAnsi: style.readInt16LE(18) };
    if (Object.values(defaults).some(index => index < 0 || index >= count)) {
      throw eqError('FONT_INDEX_INVALID', 'Default font index is outside FFN.');
    }
    return { fonts, defaults, meta };
  }

  fonts(): FontInfo {
    return this.fontInfo ??= this.readFonts();
  }

  effective(cp: number, paragraph: DocParagraphFormat) {
    const directRun = this.formatting(cp, 'chpx'), direct = directRun.properties;
    const selectors = direct.filter(property => property.opcode === '0x4A30');
    if (selectors.length > 1) throw eqError('CHARACTER_STYLE_UNSUPPORTED', 'Repeated character-style operations are not admitted.');
    if (selectors.length && direct[0] !== selectors[0]) {
      throw eqError('CHARACTER_STYLE_UNSUPPORTED', 'Character-style operation follows direct properties.');
    }
    const characterStyleChain = this.stylesheet.chain(selectors[0]?.value ?? 0xA, 2);
    const { fonts, defaults } = this.fonts(), flags = docDefaultViewFlags();
    const fontIndices: Partial<Record<FontSlot, number>> = { ...defaults };
    const sourceLanguageIds = { ascii: 0, eastAsia: 0 };
    const layers = [...paragraph.styleChain].reverse().flatMap(style => style.characterProperties)
      .concat([...characterStyleChain].reverse().flatMap(style => style.characterProperties), direct.filter(property => property.opcode !== '0x4A30'));
    let vertAlign = 'baseline', position = '0', hint = 'default', caps = false, smallCaps = false;
    let fieldSpec = false, symbolOperand: Buffer | undefined;
    for (const property of layers) {
      const opcode = Number(property.opcode), { value } = property, flag = docViewFlag(opcode), fontSlot = FONT_SLOTS.get(opcode);
      if (flag) flags[flag] = Boolean(value);
      else if (fontSlot) fontIndices[fontSlot] = value;
      else switch (opcode) {
        case 0x2A48: vertAlign = SCRIPTS[value]!; break;
        case 0x083A: smallCaps = Boolean(value); break;
        case 0x083B: caps = Boolean(value); break;
        case 0x4845: position = String(Buffer.from(property.operandHex, 'hex').readInt16LE()); break;
        case 0x286F: {
          const name = HINTS.get(value);
          if (!name) throw eqError('FONT_HINT_INVALID', 'Font hint is outside its enumeration.');
          if (value === 2) throw eqError('FONT_HINT_UNSUPPORTED', 'Complex-script font selection is outside this profile.');
          hint = name;
          break;
        }
        case 0x486D:
        case 0x4873: sourceLanguageIds.ascii = value; break;
        case 0x486E:
        case 0x4874: sourceLanguageIds.eastAsia = value; break;
        case 0x085A:
        case 0x085C:
          if (value) throw eqError('FONT_DIRECTION_UNSUPPORTED', 'Complex-script/right-to-left EQ text needs additional font interpretation.');
          break;
        case 0x6A09: symbolOperand = Buffer.from(property.operandHex, 'hex'); break;
        case 0x0855:
          if (value !== 0 && value !== 1) throw eqError('FIELD_SPEC_INVALID', 'Field-special flag has an unsupported toggle.');
          fieldSpec = Boolean(value);
          break;
        case 0x0806:
        case 0x080A:
        case 0x0856:
          if (value) throw eqError('OBJECT_CHARACTER_UNSUPPORTED', 'EQ display instruction contains binary/OLE object-character properties.',
            { cp, opcode: property.opcode });
      }
    }
    const fontStyle: Record<string, string> = {};
    for (const [slot, index] of Object.entries(fontIndices)) {
      const font = fonts[index];
      if (!font) throw eqError('FONT_INDEX_INVALID', 'Effective EQ font index is outside FFN.');
      fontStyle[slot] = font.name;
    }
    fontStyle.hint = hint;
    const languages: Record<string, string> = {};
    for (const [slot, lid] of Object.entries(sourceLanguageIds)) {
      const name = LANGUAGES.get(lid);
      if (name) languages[slot === 'eastAsia' ? slot : 'val'] = name;
    }
    return { flags, fontIndices, fieldSpec, caps, smallCaps, style: { vertAlign, position, fonts: fontStyle, sourceLanguageIds, languages },
      directRun, characterStyleChain, symbolOperand };
  }

  textUnit(cp: number, state: ReturnType<DocEqSource['effective']>) {
    const code = this.code(cp), { piece } = this.piece(cp), { symbolOperand, caps, smallCaps } = state;
    if (caps || smallCaps) {
      throw eqError('CASE_FORMAT_UNSUPPORTED', 'Capitalization changes the displayed EQ characters; source case is not guessed.', { cp });
    }
    const { fonts } = this.fonts(), style = state.style;
    if (symbolOperand) {
      if (code !== 0x28) throw eqError('SYMBOL_INVALID', 'Symbol property does not address its U+0028 placeholder.', { cp });
      const font = fonts[symbolOperand.readUInt16LE(0)], charCode = symbolOperand.readUInt16LE(2).toString(16).toUpperCase().padStart(4, '0');
      if (!font) throw eqError('FONT_INDEX_INVALID', 'Symbol font index is outside FFN.');
      const [text, mapping] = decodeSymbol(font.name, charCode);
      if (text === undefined) throw eqError('SYMBOL_UNSUPPORTED', 'Source symbol has no verified Unicode mapping.', { cp, font: font.name, char: charCode });
      return { text, style: { ...style, effectiveFont: { status: 'resolved', slot: 'symbol', name: font.name,
        fontIndex: font.index, charset: font.charset, basis: 'explicit-sprmCSymbol-FFN' } }, symbol: { font, charCode, mapping } };
    }
    if (piece.width === 1 && code >= 128) {
      throw eqError('COMPRESSED_ENCODING_UNSUPPORTED', 'Non-ASCII compressed instruction bytes need a verified code-page decoder.', { cp });
    }
    if ((code >= 0xd800 && code <= 0xdfff) || (code < 32 && code !== 9 && code !== 10 && code !== 13)) {
      throw eqError('CHARACTER_UNSUPPORTED', 'Instruction has a control or unpaired UTF-16 unit.', { cp });
    }
    if (state.fieldSpec) throw eqError('SPECIAL_CHARACTER_UNSUPPORTED', 'Special instruction character has no verified display rule.', { cp });
    if (style.fonts.hint === 'eastAsia' && code >= 0x80 && code <= 0x2af && style.sourceLanguageIds.eastAsia && !style.languages.eastAsia) {
      throw eqError('FONT_LANGUAGE_UNSUPPORTED', 'Ambiguous font slot has an unverified source language.', { cp });
    }
    const effectiveFont = resolveCharacterFont(style, code);
    if (effectiveFont.status !== 'resolved') throw eqError('FONT_UNRESOLVED', 'Effective instruction font is unknown.', { cp, reason: effectiveFont.reason });
    const index = state.fontIndices[effectiveFont.slot as FontSlot];
    if (canonicalSymbolFont(effectiveFont.name) || SYMBOL_FONTS.has(String(effectiveFont.name).toLowerCase()) || index === undefined || fonts[index]!.charset === 2) {
      throw eqError('FONT_ENCODING_UNSUPPORTED', 'A symbol font without explicit source symbol identity needs additional decoding.', { cp });
    }
    return { text: String.fromCharCode(code), style: { ...style, effectiveFont }, symbol: null };
  }
}
