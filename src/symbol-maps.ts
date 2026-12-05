import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import type { FontPuaResolver } from './font-pua.js';
import { packagePath } from './package-root.js';

export type SymbolEvidence = Record<string, unknown>;
export interface EmbeddedSymbolSource extends SymbolEvidence { resolver: FontPuaResolver }

export interface SymbolFontTable {
  name: string;
  bytes: ReadonlyMap<number, string>;
  legacyPuaBytes: ReadonlyMap<number, number>;
  evidence: Readonly<Record<string, string>>;
  technicalGlyphNames: ReadonlyMap<number, string>;
}

interface StoredTable {
  name: string; mapVersion: string; mapSha256: string; source: string; verificationScope: string;
  bytes: Record<string, string>; legacyPuaBytes?: Record<string, number>; technicalGlyphNames?: Record<string, string>;
}

export const SYMBOL_MAPS_FILE = packagePath('dist', 'assets', 'symbol-maps.json');

let loaded: { tables: Map<string, SymbolFontTable>; aliases: Map<string, string> } | undefined;

function orderedEntries(values: Record<string, string | number>): string {
  return '{' + Object.keys(values).map(Number).sort((left, right) => left - right)
    .map(code => `"${code}": ${JSON.stringify(values[String(code)])}`).join(', ') + '}';
}

function load() {
  if (loaded) return loaded;
  const data = JSON.parse(readFileSync(SYMBOL_MAPS_FILE, 'utf8')) as { fonts: Record<string, StoredTable>; aliases: Record<string, string> };
  const tables = new Map<string, SymbolFontTable>();
  for (const [key, table] of Object.entries(data.fonts)) {
    const hash = createHash('sha256').update(orderedEntries(table.bytes));
    if (table.legacyPuaBytes) hash.update('\n').update(orderedEntries(table.legacyPuaBytes));
    if (hash.digest('hex') !== table.mapSha256) throw new Error(`Symbol table ${key} does not match its locked digest.`);
    tables.set(key, {
      name: table.name,
      bytes: new Map(Object.entries(table.bytes).map(([byte, value]) => [Number(byte), value])),
      legacyPuaBytes: new Map(Object.entries(table.legacyPuaBytes ?? {}).map(([code, byte]) => [Number(code), byte])),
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

export function decodeSymbol(font: unknown, code: unknown, embedded?: EmbeddedSymbolSource): [string | undefined, SymbolEvidence] {
  const evidence: SymbolEvidence = { font: font ?? null, sourceCode: code ?? null, encodingReduction: 'none' };
  const value = symbolCode(code);
  if (value === undefined) return [undefined, evidence];
  evidence.codePoint = value < 0 ? `U+-${(-value).toString(16).toUpperCase().padStart(3, '0')}` : symbolMarker(value).slice(1, -1);
  if (value >= 0x100 && value <= 0x10ffff && !(value >= 0xd800 && value <= 0xdfff) && !isPuaCode(value)) {
    evidence.basis = 'source-unicode-codepoint';
    return [String.fromCodePoint(value), evidence];
  }
  const table = symbolFontTable(font);
  const mapped = table && decodeTableValue(table, value, evidence);
  if (embedded && isPuaCode(value)) {
    const { resolver, ...source } = embedded;
    const glyph = resolver(value);
    if (resolver.hasConflict(value) || glyph && mapped !== undefined && mapped !== glyph.text) {
      return [undefined, { ...evidence, ...source, basis: 'conflicting-font-evidence' }];
    }
    if (glyph) {
      const { text, ...proof } = glyph;
      return [text, { ...evidence, ...source, ...proof }];
    }
  }
  return [mapped, evidence];
}

export function symbolEncodingByte(table: SymbolFontTable, value: number): number | undefined {
  if (value >= 0 && value <= 0xff) return value;
  if (value >= 0xf000 && value <= 0xf0ff) return value - 0xf000;
  return table.legacyPuaBytes.get(value);
}

function decodeTableValue(table: SymbolFontTable, value: number, evidence: SymbolEvidence): string | undefined {
  const byte = symbolEncodingByte(table, value);
  if (byte === undefined) return;
  const reduction = value === byte ? 'direct-byte' : value === 0xf000 + byte ? 'F000 byte-offset' : 'archived private-use code to byte';
  evidence.encodingReduction = `${table.name} ${reduction}`;
  const mapped = table.bytes.get(byte);
  if (mapped === undefined) return;
  Object.assign(evidence, table.evidence);
  evidence.mappedByte = byte;
  const glyphName = table.technicalGlyphNames.get(byte);
  if (glyphName !== undefined) Object.assign(evidence, { glyphName, component: true });
  return mapped;
}
