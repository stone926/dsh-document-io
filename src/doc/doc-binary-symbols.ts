import type { DocTextPieces } from './doc-binary-pieces.js';
import type { DocBinaryConfig } from './doc-binary-source.js';
import {
  DocFieldStructures,
  docFibFlags,
  docSprmSize,
  docUpperBound,
  readDocPlc,
  visibilityError,
} from './doc-fields-structures.js';
import { DocFkp } from './doc-styles-fkp.js';
import { canonicalSymbolFont, decodeSymbol, isPuaCode, type SymbolEvidence } from '../font/symbol-maps.js';

const UTF16 = new TextDecoder('utf-16le', { fatal: true, ignoreBOM: true });
const MAX_FONT_TABLE_BYTES = 1024 * 1024;
const MAX_FONTS = 4096;
const MAX_BTE_RECORDS = 200_000;
const MAX_SPRMS_PER_RUN = 512;

interface DocBinaryFont {
  index: number;
  name: string;
  charset: number;
}

interface ParsedChpxRun {
  symbol?: { ftc: number; charCode: number };
  ftcOther?: number;
  ftcFe?: number;
  ftcBi?: number;
  fontHint?: number;
  bidi?: number;
  complex?: number;
}

export type DocBinarySymbolResult =
  | { kind: 'decoded'; text: string; font: string; charCode: string; evidence?: SymbolEvidence }
  | { kind: 'unmapped'; marker: string; font: string; charCode: string };

export function readBinaryFonts(structures: DocFieldStructures): DocBinaryFont[] | undefined {
  let raw: Buffer;
  try {
    [raw] = structures.pair(15);
  } catch {
    return undefined;
  }
  if (raw.length < 4 || raw.length > MAX_FONT_TABLE_BYTES) return undefined;
  const count = raw.readUInt16LE(0), extra = raw.readUInt16LE(2);
  if (extra || !count || count > MAX_FONTS) return undefined;
  const fonts: DocBinaryFont[] = [];
  let cursor = 4;
  for (let index = 0; index < count; index++) {
    if (cursor >= raw.length) return undefined;
    const length = raw[cursor]!, value = raw.subarray(cursor + 1, cursor + 1 + length);
    if (value.length !== length || length < 41 || (length - 39) % 2) return undefined;
    let names: string;
    try {
      names = UTF16.decode(value.subarray(39));
    } catch {
      return undefined;
    }
    const primary = names.split('\0')[0] ?? '';
    if (!primary) return undefined;
    fonts.push({ index, name: primary, charset: value[3]! });
    cursor += 1 + length;
  }
  return fonts;
}

function parseChpxRun(raw: Buffer): ParsedChpxRun {
  const result: ParsedChpxRun = {};
  let count = 0;
  for (let cursor = 0; cursor + 2 <= raw.length && count < MAX_SPRMS_PER_RUN; count++) {
    const opcode = raw.readUInt16LE(cursor);
    const spra = opcode >>> 13;
    let size = docSprmSize[spra];
    let operandOffset = cursor + 2;
    if (size === undefined) {
      if (spra !== 6 || operandOffset >= raw.length) break;
      const cb = raw[operandOffset]!;
      operandOffset += 1;
      size = cb;
    }
    if (operandOffset + size > raw.length) break;
    if (opcode === 0x6a09 && size === 4) {
      result.symbol = { ftc: raw.readUInt16LE(operandOffset), charCode: raw.readUInt16LE(operandOffset + 2) };
    } else if (opcode === 0x4a50 && size === 2) {
      result.ftcFe = raw.readUInt16LE(operandOffset);
    } else if (opcode === 0x4a51 && size === 2) {
      result.ftcOther = raw.readUInt16LE(operandOffset);
    } else if (opcode === 0x4a5e && size === 2) {
      result.ftcBi = raw.readUInt16LE(operandOffset);
    } else if (opcode === 0x286f && size === 1) {
      result.fontHint = raw[operandOffset];
    } else if (opcode === 0x085a && size === 1) {
      result.bidi = raw[operandOffset];
    } else if (opcode === 0x0882 && size === 1) {
      result.complex = raw[operandOffset];
    }
    cursor = operandOffset + size;
  }
  return result;
}

export class DocBinarySymbolResolver {
  private readonly runCache = new Map<string, ParsedChpxRun>();

  constructor(
    private readonly fonts: readonly DocBinaryFont[],
    private readonly bteChpx: [number[], Buffer[]],
    private readonly fkp: DocFkp,
  ) {}

  private chpxAt(cp: number, fc: number, width: number): ParsedChpxRun | undefined {
    const [fcs, pns] = this.bteChpx;
    const index = docUpperBound(fcs, fc) - 1;
    if (index < 0 || index >= pns.length || fc + width > fcs[index + 1]!) return undefined;
    const pageNumber = pns[index]!.readUInt32LE(0) & 0x3fffff;
    let run;
    try {
      run = this.fkp.format('chpx', pageNumber, cp, fc, width);
    } catch {
      return undefined;
    }
    const key = `${pageNumber}:${run.runIndex}`;
    let parsed = this.runCache.get(key);
    if (!parsed) {
      parsed = parseChpxRun(run.data);
      this.runCache.set(key, parsed);
    }
    return parsed;
  }

  resolvePlaceholder(cp: number, fc: number, width: number): DocBinarySymbolResult | undefined {
    const run = this.chpxAt(cp, fc, width);
    if (!run?.symbol) return undefined;
    const { ftc, charCode } = run.symbol;
    const font = this.fonts[ftc];
    const hex = charCode.toString(16).toUpperCase().padStart(4, '0');
    if (font && canonicalSymbolFont(font.name)) {
      const [text, evidence] = decodeSymbol(font.name, hex);
      if (text !== undefined) return { kind: 'decoded', text, font: font.name, charCode: hex,
        evidence: { ...evidence, fontResolution: { status: 'resolved', slot: 'symbol', fontIndex: font.index, name: font.name } } };
      return { kind: 'unmapped', marker: `[DOC symbol ${font.name} U+${hex}]`, font: font.name, charCode: hex };
    }
    if (font && font.charset !== 2 && charCode >= 0x20 && !(charCode >= 0xd800 && charCode <= 0xdfff) && !isPuaCode(charCode)) {
      return { kind: 'decoded', text: String.fromCharCode(charCode), font: font.name, charCode: hex };
    }
    const fontLabel = font?.name ?? `ftc:${ftc}`;
    return { kind: 'unmapped', marker: `[DOC symbol ${fontLabel} U+${hex}]`, font: fontLabel, charCode: hex };
  }

  resolvePua(cp: number, fc: number, width: number, code: number): DocBinarySymbolResult | undefined {
    const run = this.chpxAt(cp, fc, width);
    if (!run || (run.bidi ?? 0) > 1 || (run.complex ?? 0) > 1) return undefined;
    const hint = run.bidi || run.complex ? 2 : run.fontHint ?? 0;
    const slot = hint === 0 ? 'hAnsi' : hint === 1 ? 'eastAsia' : hint === 2 ? 'cs' : undefined;
    const ftc = slot === 'hAnsi' ? run.ftcOther : slot === 'eastAsia' ? run.ftcFe : slot === 'cs' ? run.ftcBi : undefined;
    const font = ftc !== undefined ? this.fonts[ftc] : undefined;
    const hex = code.toString(16).toUpperCase().padStart(4, '0');
    if (font && canonicalSymbolFont(font.name)) {
      const [text, evidence] = decodeSymbol(font.name, hex);
      if (text !== undefined) return { kind: 'decoded', text, font: font.name, charCode: hex,
        evidence: { ...evidence, fontResolution: { status: 'resolved', slot, fontIndex: font.index, name: font.name } } };
      return { kind: 'unmapped', marker: `[U+${hex}]`, font: font.name, charCode: hex };
    }
    return undefined;
  }
}

export function createDocBinarySymbolResolver(
  document: Buffer,
  table: Buffer,
  parsed: DocTextPieces,
  config: DocBinaryConfig,
): DocBinarySymbolResolver | undefined {
  try {
    const flags = docFibFlags(document, visibilityError);
    if (flags & (0x0100 | 0x8000)) return undefined;
    const structures = new DocFieldStructures(document, table, parsed, visibilityError, flags);
    const fonts = readBinaryFonts(structures);
    if (!fonts?.length) return undefined;
    const [rawBte] = structures.pair(12);
    if (rawBte.length < 4) return undefined;
    const bteChpx = readDocPlc(rawBte, 4, MAX_BTE_RECORDS, visibilityError);
    const fkp = new DocFkp(document, config, 'visibility');
    return new DocBinarySymbolResolver(fonts, bteChpx, fkp);
  } catch {
    return undefined;
  }
}
