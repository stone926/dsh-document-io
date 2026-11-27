import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { packagePath } from './package-root.js';

export type SymbolEvidence = Record<string, unknown>;

export interface SymbolFontTable {
  name: string;
  bytes: ReadonlyMap<number, string>;
  evidence: Readonly<Record<string, string>>;
  technicalGlyphNames: ReadonlyMap<number, string>;
}

interface StoredTable {
  name: string; mapVersion: string; mapSha256: string; source: string; verificationScope: string;
  bytes: Record<string, string>; technicalGlyphNames?: Record<string, string>;
}

export const SYMBOL_MAPS_FILE = packagePath('worker', 'dsh_document_worker', 'symbol_maps.json');

let loaded: { tables: Map<string, SymbolFontTable>; aliases: Map<string, string> } | undefined;

function tableDigest(bytes: Record<string, string>): string {
  const entries = Object.keys(bytes).map(Number).sort((left, right) => left - right)
    .map(byte => `"${byte}": ${JSON.stringify(bytes[String(byte)])}`);
  return createHash('sha256').update(`{${entries.join(', ')}}`).digest('hex');
}

function load() {
  if (loaded) return loaded;
  const data = JSON.parse(readFileSync(SYMBOL_MAPS_FILE, 'utf8')) as { fonts: Record<string, StoredTable>; aliases: Record<string, string> };
  const tables = new Map<string, SymbolFontTable>();
  for (const [key, table] of Object.entries(data.fonts)) {
    if (tableDigest(table.bytes) !== table.mapSha256) throw new Error(`Symbol table ${key} does not match its locked digest.`);
    tables.set(key, {
      name: table.name,
      bytes: new Map(Object.entries(table.bytes).map(([byte, value]) => [Number(byte), value])),
      evidence: { mapVersion: table.mapVersion, mapSha256: table.mapSha256, source: table.source, verificationScope: table.verificationScope },
      technicalGlyphNames: new Map(Object.entries(table.technicalGlyphNames ?? {}).map(([byte, name]) => [Number(byte), name])),
    });
  }
  return loaded = { tables, aliases: new Map(Object.entries(data.aliases)) };
}

export function isPuaCode(value: number): boolean {
  return value >= 0xe000 && value <= 0xf8ff || value >= 0xf0000 && value <= 0xffffd || value >= 0x100000 && value <= 0x10fffd;
}

export function isPua(text: string): boolean {
  return isPuaCode(text.codePointAt(0)!);
}

export function hasPua(text: string): boolean {
  return /[-\u{f0000}-\u{ffffd}\u{100000}-\u{10fffd}]/u.test(text);
}

export function canonicalSymbolFont(font: unknown): string | undefined {
  return typeof font === 'string' ? load().aliases.get(font.toLowerCase()) : undefined;
}

export function symbolFontTable(font: unknown): SymbolFontTable | undefined {
  const key = canonicalSymbolFont(font);
  return key === undefined ? undefined : load().tables.get(key);
}

export function symbolFontMapIdentities(): Record<string, { version: string; sha256: string }> {
  return Object.fromEntries(Array.from(load().tables, ([key, { evidence }]) => [key, {
    version: evidence.mapVersion!, sha256: evidence.mapSha256!,
  }]));
}

export function symbolMarker(code: number): string {
  return `[U+${code.toString(16).toUpperCase().padStart(4, '0')}]`;
}

export function symbolCode(code: unknown): number | undefined {
  if (typeof code !== 'string') return undefined;
  const text = code.trim().replace(/^([+-]?)0x/i, '$1');
  if (!/^[+-]?[0-9a-f]+(?:_[0-9a-f]+)*$/i.test(text)) return undefined;
  const value = Number.parseInt(text.replace(/_/g, ''), 16);
  return Number.isSafeInteger(value) ? value : undefined;
}

export function decodeSymbol(font: unknown, code: unknown): [string | undefined, SymbolEvidence] {
  const evidence: SymbolEvidence = { font: font ?? null, sourceCode: code ?? null, encodingReduction: 'none' };
  const value = symbolCode(code);
  if (value === undefined) return [undefined, evidence];
  evidence.codePoint = value < 0 ? `U+-${(-value).toString(16).toUpperCase().padStart(3, '0')}` : symbolMarker(value).slice(1, -1);
  if (value >= 0x100 && value <= 0x10ffff && !(value >= 0xd800 && value <= 0xdfff) && !isPuaCode(value)) {
    evidence.basis = 'source-unicode-codepoint';
    return [String.fromCodePoint(value), evidence];
  }
  const key = canonicalSymbolFont(font);
  const table = key === undefined ? undefined : load().tables.get(key);
  if (!table) return [undefined, evidence];
  let byte: number;
  if (value >= 0xf000 && value <= 0xf0ff) {
    byte = value - 0xf000;
    evidence.encodingReduction = `${table.name} F000 byte-offset`;
  } else if (value >= 0 && value <= 0xff) {
    byte = value;
    evidence.encodingReduction = `${table.name} direct-byte`;
  } else return [undefined, evidence];
  const mapped = table.bytes.get(byte);
  if (mapped === undefined) return [undefined, evidence];
  Object.assign(evidence, table.evidence);
  evidence.mappedByte = byte;
  const glyphName = table.technicalGlyphNames.get(byte);
  if (glyphName !== undefined) Object.assign(evidence, { glyphName, component: true });
  return [mapped, evidence];
}
