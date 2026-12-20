import { decodeGdiFaceName, decodeGdiText, GDI_CHARSET_DEFAULT, GDI_CHARSET_SYMBOL } from '../font/font-charset.js';
import { restoredWmfStateIndex } from './office-metafile-wmf-state.js';
import { canonicalSymbolFont, symbolEncodingByte, symbolFontTable } from '../font/symbol-maps.js';

export interface MetafileFontUsage {
  kind: 'wmf' | 'emf' | 'emf+';
  faceName: string;
  rawFaceBytes?: Buffer;
  charset: number;
  weight: number;
  italic: boolean;
  pitchAndFamily: number;
  canonicalSymbol?: string;
  usedByText: boolean;
  usedWithGlyphIndex: boolean;
  textRecordCount: number;
  sampleCodePoints: number[];
  symbolBytes: number[];
  fontRecordOffsets: number[];
}

export interface MetafileFontSummary {
  format: 'wmf' | 'emf';
  hasText: boolean;
  hasGlyphIndexText: boolean;
  hasEmfPlusText: boolean;
  fonts: MetafileFontUsage[];
  usedFonts: MetafileFontUsage[];
}

const ETO_GLYPH_INDEX = 0x0010;
const MAX_SAMPLE_POINTS = 256;
const WMF_OBJECT_CREATORS = new Set([0x00f7, 0x0142, 0x01f9, 0x02fa, 0x02fb, 0x02fc, 0x06ff, 0x0940]);

function pushUnique(target: number[], value: number): void {
  if (target.length < MAX_SAMPLE_POINTS && !target.includes(value)) target.push(value);
}

function collectSymbolBytes(usage: MetafileFontUsage, bytes: Buffer): void {
  for (let i = 0; i < bytes.length; i++) {
    const b = bytes[i]!;
    if (b >= 0x20) pushUnique(usage.symbolBytes, b);
  }
}

function collectSymbolUtf16(usage: MetafileFontUsage, text: string): void {
  const table = symbolFontTable(usage.canonicalSymbol);
  for (const scalar of text) {
    const code = scalar.codePointAt(0)!;
    const byte = table && symbolEncodingByte(table, code);
    if (byte !== undefined && byte >= 0x20) pushUnique(usage.symbolBytes, byte);
    else if (code > 0x20) pushUnique(usage.sampleCodePoints, code);
  }
}

function collectUnicodePoints(usage: MetafileFontUsage, text: string): void {
  for (const scalar of text) {
    const code = scalar.codePointAt(0)!;
    if (code > 0x20) pushUnique(usage.sampleCodePoints, code);
  }
}

function fontKey(kind: 'wmf' | 'emf' | 'emf+', faceName: string, charset: number, weight: number, italic: boolean): string {
  return `${kind}\0${faceName.toLowerCase()}\0${charset}\0${weight}\0${italic ? 1 : 0}`;
}

export interface WmfTextRecord {
  pos: number;
  fontOffset: number;
  font: MetafileFontUsage;
  bytes: Buffer;
}

export function inspectWmf(data: Buffer, onText?: (record: WmfTextRecord) => void): MetafileFontSummary {
  let start = 0;
  if (data.length >= 22 && data.readUInt32LE(0) === 0x9ac6cdd7) start = 22;
  if (data.length < start + 18) {
    return { format: 'wmf', hasText: false, hasGlyphIndexText: false, hasEmfPlusText: false, fonts: [], usedFonts: [] };
  }
  const words = data.readUInt32LE(start + 6);
  const end = Math.min(data.length, start + words * 2);
  const registry = new Map<string, MetafileFontUsage>();
  type FontSlot = { kind: 'font'; usage: MetafileFontUsage; offset: number };
  const slots: (FontSlot | { kind: 'other' } | null)[] = [];
  const stack: (FontSlot | undefined)[] = [];
  let selected: FontSlot | undefined;
  let hasText = false;
  let hasGlyphIndexText = false;

  const allocSlot = (item: FontSlot | { kind: 'other' }) => {
    const free = slots.indexOf(null);
    if (free >= 0) slots[free] = item;
    else slots.push(item);
  };

  let pos = start + 18;
  while (pos + 6 <= end) {
    const size = data.readUInt32LE(pos);
    const type = data.readUInt16LE(pos + 4);
    const byteLen = size * 2;
    if (size < 3 || pos + byteLen > end) break;
    const opcode = type & 0xff;
    if (type === 0x02fb && pos + 24 <= pos + byteLen) {
      const weight = data.readInt16LE(pos + 14);
      const italic = data[pos + 16]! !== 0;
      const charset = data[pos + 19]!;
      const pitchAndFamily = data[pos + 23]!;
      const rawSlice = data.subarray(pos + 24, Math.min(pos + byteLen, pos + 24 + 32));
      const nul = rawSlice.indexOf(0);
      const rawFaceBytes = Buffer.from(nul >= 0 ? rawSlice.subarray(0, nul) : rawSlice);
      const faceName = decodeGdiFaceName(rawFaceBytes, charset);
      const key = fontKey('wmf', faceName, charset, weight, italic);
      let usage = registry.get(key);
      if (!usage) {
        usage = {
          kind: 'wmf',
          faceName,
          rawFaceBytes,
          charset,
          weight,
          italic,
          pitchAndFamily,
          canonicalSymbol: canonicalSymbolFont(faceName),
          usedByText: false,
          usedWithGlyphIndex: false,
          textRecordCount: 0,
          sampleCodePoints: [],
          symbolBytes: [],
          fontRecordOffsets: [],
        };
        registry.set(key, usage);
      }
      usage.fontRecordOffsets.push(pos);
      allocSlot({ kind: 'font', usage, offset: pos });
    } else if (WMF_OBJECT_CREATORS.has(type)) {
      allocSlot({ kind: 'other' });
    } else if (type === 0x01f0 && pos + 8 <= pos + byteLen) {
      const idx = data.readUInt16LE(pos + 6);
      if (idx < slots.length) slots[idx] = null;
    } else if (type === 0x012d && pos + 8 <= pos + byteLen) {
      const idx = data.readUInt16LE(pos + 6);
      const slot = idx < slots.length ? slots[idx] : undefined;
      if (slot?.kind === 'font') selected = slot;
      else if (!slot) selected = undefined;
    } else if (type === 0x001e && size === 3) {
      stack.push(selected);
    } else if (type === 0x0127 && size === 4) {
      const index = restoredWmfStateIndex(data.readInt16LE(pos + 6), stack.length);
      if (index >= 0) {
        selected = stack[index];
        stack.length = index;
      }
    } else if (opcode === 0x32 && pos + 14 <= pos + byteLen) {
      const count = data.readUInt16LE(pos + 10);
      const options = data.readUInt16LE(pos + 12);
      const hasRect = Boolean(options & 0x06);
      const strOff = pos + 14 + (hasRect ? 8 : 0);
      if (count > 0 && strOff + count <= pos + byteLen) {
        hasText = true;
        const glyphIdx = Boolean(options & ETO_GLYPH_INDEX);
        if (glyphIdx) hasGlyphIndexText = true;
        if (selected) {
          const activeFont = selected.usage;
          activeFont.usedByText = true;
          activeFont.textRecordCount++;
          if (glyphIdx) activeFont.usedWithGlyphIndex = true;
          else {
            const raw = data.subarray(strOff, strOff + count);
            onText?.({ pos, fontOffset: selected.offset, font: activeFont, bytes: raw });
            if (activeFont.canonicalSymbol || activeFont.charset === GDI_CHARSET_SYMBOL) collectSymbolBytes(activeFont, raw);
            else collectUnicodePoints(activeFont, decodeGdiText(raw, activeFont.charset, activeFont.faceName));
          }
        }
      }
    } else if (opcode === 0x21 && pos + 8 <= pos + byteLen) {
      const count = data.readUInt16LE(pos + 6);
      if (count > 0 && pos + 8 + count <= pos + byteLen) {
        hasText = true;
        if (selected) {
          const activeFont = selected.usage;
          activeFont.usedByText = true;
          activeFont.textRecordCount++;
          const raw = data.subarray(pos + 8, pos + 8 + count);
          onText?.({ pos, fontOffset: selected.offset, font: activeFont, bytes: raw });
          if (activeFont.canonicalSymbol || activeFont.charset === GDI_CHARSET_SYMBOL) collectSymbolBytes(activeFont, raw);
          else collectUnicodePoints(activeFont, decodeGdiText(raw, activeFont.charset, activeFont.faceName));
        }
      }
    }
    if (opcode === 0) break;
    pos += byteLen;
  }
  const fonts = [...registry.values()];
  return { format: 'wmf', hasText, hasGlyphIndexText, hasEmfPlusText: false, fonts, usedFonts: fonts.filter(f => f.usedByText) };
}

interface EmfFont { font: MetafileFontUsage; offset: number }
type EmfVisitor = (pos: number, type: number, bytes: number, selected?: EmfFont) => void;

export function inspectEmf(data: Buffer, visit?: EmfVisitor): MetafileFontSummary {
  if (data.length < 108 || data.readUInt32LE(0) !== 1 || data.toString('latin1', 40, 44) !== ' EMF') {
    return { format: 'emf', hasText: false, hasGlyphIndexText: false, hasEmfPlusText: false, fonts: [], usedFonts: [] };
  }
  const header = data.readUInt32LE(4);
  const end = Math.min(data.length, data.readUInt32LE(48));
  const registry = new Map<string, MetafileFontUsage>();
  const gdiFonts = new Map<number, EmfFont>();
  const emfPlusFonts = new Map<number, MetafileFontUsage>();
  const stack: (EmfFont | undefined)[] = [];
  let selected: EmfFont | undefined;
  let hasText = false;
  let hasGlyphIndexText = false;
  let hasEmfPlusText = false;

  let pos = header;
  while (pos + 8 <= end) {
    const type = data.readUInt32LE(pos);
    const size = data.readUInt32LE(pos + 4);
    if (size < 8 || pos + size > end) break;
    visit?.(pos, type, size, selected);
    if (type === 82 && pos + 104 <= pos + size) {
      const ihFont = data.readUInt32LE(pos + 8);
      const weight = data.readInt32LE(pos + 28);
      const italic = data[pos + 32]! !== 0;
      const charset = data[pos + 35]!;
      const pitchAndFamily = data[pos + 39]!;
      const faceName = data.subarray(pos + 40, pos + 104).toString('utf16le').replace(/\0.*$/, '').trim();
      const key = fontKey('emf', faceName, charset, weight, italic);
      let usage = registry.get(key);
      if (!usage) {
        usage = {
          kind: 'emf',
          faceName,
          charset,
          weight,
          italic,
          pitchAndFamily,
          canonicalSymbol: canonicalSymbolFont(faceName),
          usedByText: false,
          usedWithGlyphIndex: false,
          textRecordCount: 0,
          sampleCodePoints: [],
          symbolBytes: [],
          fontRecordOffsets: [],
        };
        registry.set(key, usage);
      }
      usage.fontRecordOffsets.push(pos);
      gdiFonts.set(ihFont, { font: usage, offset: pos });
    } else if (type === 37 && pos + 12 <= pos + size) {
      const ihObject = data.readUInt32LE(pos + 8);
      if (ihObject >= 0x80000000) {
        if (ihObject >= 0x8000000a && ihObject <= 0x80000011) selected = undefined;
      } else if (gdiFonts.has(ihObject)) {
        selected = gdiFonts.get(ihObject);
      }
    } else if (type === 40 && pos + 12 <= pos + size) {
      gdiFonts.delete(data.readUInt32LE(pos + 8));
    } else if (type === 33) {
      stack.push(selected);
    } else if (type === 34 && pos + 12 <= pos + size) {
      const saved = data.readInt32LE(pos + 8);
      if (saved < 0) {
        for (let i = 0; i < -saved && stack.length; i++) selected = stack.pop();
      } else if (saved > 0 && saved <= stack.length) {
        selected = stack[saved - 1];
        stack.length = saved - 1;
      }
    } else if ((type === 83 || type === 84) && pos + 76 <= pos + size) {
      const activeFont = selected?.font;
      const chars = data.readUInt32LE(pos + 44);
      const offString = data.readUInt32LE(pos + 48);
      const options = data.readUInt32LE(pos + 52);
      const stride = type === 84 ? 2 : 1;
      if (chars > 0 && offString >= 76 && offString + chars * stride <= size) {
        hasText = true;
        const glyphIdx = Boolean(options & ETO_GLYPH_INDEX);
        if (glyphIdx) hasGlyphIndexText = true;
        if (activeFont) {
          activeFont.usedByText = true;
          activeFont.textRecordCount++;
          if (glyphIdx) activeFont.usedWithGlyphIndex = true;
          else if (type === 84) {
            const text = data.subarray(pos + offString, pos + offString + chars * 2).toString('utf16le');
            if (activeFont.canonicalSymbol) collectSymbolUtf16(activeFont, text);
            else collectUnicodePoints(activeFont, text);
          } else {
            const raw = data.subarray(pos + offString, pos + offString + chars);
            if (activeFont.canonicalSymbol || activeFont.charset === GDI_CHARSET_SYMBOL) collectSymbolBytes(activeFont, raw);
            else collectUnicodePoints(activeFont, decodeGdiText(raw, activeFont.charset, activeFont.faceName));
          }
        }
      }
    } else if (type === 70 && size >= 16 && data.readUInt32LE(pos + 12) === 0x2b464d45) {
      const cBytes = data.readUInt32LE(pos + 8);
      const cEnd = Math.min(pos + size, pos + 12 + cBytes);
      let p = pos + 16;
      while (p + 12 <= cEnd) {
        const rType = data.readUInt16LE(p);
        const rFlags = data.readUInt16LE(p + 2);
        const rLen = data.readUInt32LE(p + 4);
        if (rLen < 12 || p + rLen > cEnd) break;
        if (rType === 0x4008 && ((rFlags >> 8) & 0x7f) === 6 && p + 36 <= p + rLen) {
          const objectId = rFlags & 0xff;
          const styleFlags = data.readInt32LE(p + 24);
          const nameLen = data.readUInt32LE(p + 32);
          if (nameLen > 0 && nameLen <= 128 && p + 36 + nameLen * 2 <= p + rLen) {
            const faceName = data.subarray(p + 36, p + 36 + nameLen * 2).toString('utf16le').replace(/\0.*$/, '').trim();
            const weight = (styleFlags & 1) ? 700 : 400;
            const italic = Boolean(styleFlags & 2);
            const key = fontKey('emf+', faceName, GDI_CHARSET_DEFAULT, weight, italic);
            let usage = registry.get(key);
            if (!usage) {
              usage = {
                kind: 'emf+',
                faceName,
                charset: GDI_CHARSET_DEFAULT,
                weight,
                italic,
                pitchAndFamily: 0,
                canonicalSymbol: canonicalSymbolFont(faceName),
                usedByText: false,
                usedWithGlyphIndex: false,
                textRecordCount: 0,
                sampleCodePoints: [],
                symbolBytes: [],
                fontRecordOffsets: [],
              };
              registry.set(key, usage);
            }
            usage.fontRecordOffsets.push(p);
            emfPlusFonts.set(objectId, usage);
          }
        } else if (rType === 0x401c && p + 40 <= p + rLen) {
          const fontId = rFlags & 0xff;
          const count = data.readUInt32LE(p + 20);
          if (count > 0 && p + 40 + count * 2 <= p + rLen) {
            hasText = true;
            hasEmfPlusText = true;
            const usage = emfPlusFonts.get(fontId);
            if (usage) {
              usage.usedByText = true;
              usage.textRecordCount++;
              const text = data.subarray(p + 40, p + 40 + count * 2).toString('utf16le');
              if (usage.canonicalSymbol) collectSymbolUtf16(usage, text);
              else collectUnicodePoints(usage, text);
            }
          }
        } else if (rType === 0x4036 && p + 28 <= p + rLen) {
          const fontId = rFlags & 0xff;
          const optionsFlags = data.readUInt32LE(p + 16);
          const count = data.readUInt32LE(p + 24);
          if (count > 0) {
            hasText = true;
            hasEmfPlusText = true;
            const cmapLookup = Boolean(optionsFlags & 0x01);
            if (!cmapLookup) hasGlyphIndexText = true;
            const usage = emfPlusFonts.get(fontId);
            if (usage) {
              usage.usedByText = true;
              usage.textRecordCount++;
              if (!cmapLookup) usage.usedWithGlyphIndex = true;
              else if (p + 28 + count * 2 <= p + rLen) {
                const text = data.subarray(p + 28, p + 28 + count * 2).toString('utf16le');
                if (usage.canonicalSymbol) collectSymbolUtf16(usage, text);
                else collectUnicodePoints(usage, text);
              }
            }
          }
        }
        p += rLen;
      }
    }
    if (type === 14) break;
    pos += size;
  }
  const fonts = [...registry.values()];
  return { format: 'emf', hasText, hasGlyphIndexText, hasEmfPlusText, fonts, usedFonts: fonts.filter(f => f.usedByText) };
}

export function inspectMetafileFonts(data: Buffer): MetafileFontSummary {
  if (data.length >= 44 && data.readUInt32LE(0) === 1 && data.toString('latin1', 40, 44) === ' EMF') {
    return inspectEmf(data);
  }
  return inspectWmf(data);
}
