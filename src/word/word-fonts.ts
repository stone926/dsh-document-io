import { hash } from 'node:crypto';
import { DocumentError, isSourceFailure } from '../errors.js';
import { createFontPuaResolver, FONT_PUA_ALGORITHM, FONT_PUA_MAX_BYTES } from '../font/font-pua.js';
import { recoveryAssessment } from '../recovery-policy.js';
import { decodeSymbol, isPuaCode, symbolCode } from '../font/symbol-maps.js';
import type { EmbeddedSymbolSource } from '../font/symbol-maps.js';
import type { WordStyle } from './word-context.js';
import { isWord, OFFICE_RELATIONSHIP_NAMESPACES, WORD_NAMESPACES } from './word-package.js';
import type { WordPackage } from './word-package.js';
import { qualifiedAttr } from './word-xml.js';
import type { XmlNode } from './word-xml.js';

const OBFS = 'application/vnd.openxmlformats-officedocument.obfuscatedfont';
const SFNT = 'application/x-font-ttf';
const FACE_NAMES = ['embedRegular', 'embedBold', 'embedItalic', 'embedBoldItalic'] as const;
const MAX_FONT_TABLE_BYTES = 16 * 1024 * 1024;
const TOTAL_FONT_BYTES = 256 * 1024 * 1024;
const MAX_FONT_READS = 256;

type FaceName = (typeof FACE_NAMES)[number];
type Face = { part: string; relationshipId: string; key?: string };
type Unavailable = { embeddedFontStatus: string; fontTablePart?: string; fontPart?: string; fontFace?: FaceName };

function guidBytes(key: string | undefined): string | undefined {
  const text = key?.startsWith('{') && key.endsWith('}') ? key.slice(1, -1) : key;
  return text && /^[\da-f]{8}(?:-[\da-f]{4}){3}-[\da-f]{12}$/i.test(text) ? text.replace(/-/g, '').toLowerCase() : undefined;
}

export function wordFontFace(style: WordStyle, slot: unknown): FaceName {
  const complex = slot === 'cs' || slot === undefined && Boolean(style.cs || style.rtl);
  const bold = style[complex ? 'bCs' : 'b'] === true, italic = style[complex ? 'iCs' : 'i'] === true;
  return FACE_NAMES[Number(bold) + 2 * Number(italic)]!;
}

export class WordEmbeddedFonts {
  private readonly families = new Map<string, Map<string, Face | null> | null>();
  private readonly loaded = new Map<string, EmbeddedSymbolSource | null>();
  private fontBytes = 0;

  private constructor(private readonly pkg: WordPackage, private readonly table?: string, private readonly tableStatus?: string) {}

  static unavailable(pkg: WordPackage, status: string, table?: string): WordEmbeddedFonts {
    return new WordEmbeddedFonts(pkg, table, status);
  }

  static async read(pkg: WordPackage, table: string, usedParts: Set<string>): Promise<WordEmbeddedFonts | undefined> {
    if (pkg.partMap.get(table)!.bytes > MAX_FONT_TABLE_BYTES) return this.unavailable(pkg, 'font-table-budget', table);
    const fonts = new WordEmbeddedFonts(pkg, table);
    const relationships = new Map(pkg.related(table, 'font').map(relation => [relation.id, relation]));
    const seen = new Set<string>();
    const declaration = (font: XmlNode) => {
      const name = qualifiedAttr(font, 'name', WORD_NAMESPACES)?.toLowerCase();
      if (!name) return;
      const faces = new Map<string, Face | null>();
      for (const embed of font.children) {
        if (!isWord(embed) || !FACE_NAMES.some(face => face === embed.local)) continue;
        const id = qualifiedAttr(embed, 'id', OFFICE_RELATIONSHIP_NAMESPACES), relation = id === undefined ? undefined : relationships.get(id);
        const part = relation && !relation.external && !relation.target.includes('#') ? relation.part : undefined;
        const type = part && pkg.partMap.get(part)?.contentType?.toLowerCase();
        if (part && (type === OBFS || type === SFNT)) usedParts.add(part);
        if (faces.has(embed.local) || !part || !id || (type !== OBFS && type !== SFNT)) {
          faces.set(embed.local, null);
          continue;
        }
        const writtenKey = qualifiedAttr(embed, 'fontKey', WORD_NAMESPACES), key = guidBytes(writtenKey);
        const valid = type === OBFS ? key !== undefined : writtenKey === undefined || key === '0'.repeat(32);
        faces.set(embed.local, valid ? { part, relationshipId: id, ...(type === OBFS && { key }) } : null);
      }
      if (faces.size || fonts.families.has(name)) fonts.families.set(name, seen.has(name) ? null : faces);
      seen.add(name);
    };
    let validRoot = false;
    try {
      await pkg.stream(table, {
        open(node) {
          if (node.parent) return isWord(node, 'font') ? 'keep' : 'skip';
          validRoot = isWord(node, 'fonts');
          return validRoot ? 'stream' : 'skip';
        },
        element: declaration,
      });
    } catch (error) {
      if (!(error instanceof DocumentError) || !isSourceFailure(error.code, error.reason)) throw error;
      return this.unavailable(pkg, 'font-table-unreadable', table);
    }
    if (!validRoot) return this.unavailable(pkg, 'font-table-invalid', table);
    return fonts.families.size ? fonts : undefined;
  }

  has(font: unknown): boolean {
    return typeof font === 'string' && (this.tableStatus !== undefined || this.families.has(font.toLowerCase()));
  }

  lookup(font: unknown, style: WordStyle, slot: unknown): EmbeddedSymbolSource | Unavailable | undefined {
    if (typeof font !== 'string') return undefined;
    if (this.tableStatus) return { embeddedFontStatus: this.tableStatus, ...(this.table && { fontTablePart: this.table }) };
    const family = this.families.get(font.toLowerCase());
    if (family === undefined) return undefined;
    const fontTablePart = this.table!;
    if (family === null || style.conditionalTableStyle) return { embeddedFontStatus: 'ambiguous-face', fontTablePart };
    const fontFace = wordFontFace(style, slot), face = family.get(fontFace);
    if (face === undefined) return { embeddedFontStatus: 'face-undeclared', fontTablePart, fontFace };
    if (face === null) return { embeddedFontStatus: 'face-unresolved', fontTablePart, fontFace };
    const source = this.load(face);
    return source ? { ...source, fontFace, fontRelationshipId: face.relationshipId }
      : { embeddedFontStatus: 'font-unavailable', fontTablePart, fontFace, fontPart: face.part };
  }

  private load(face: Face): EmbeddedSymbolSource | undefined {
    const identity = `${face.part}\u0000${face.key ?? ''}`, bytes = this.pkg.partMap.get(face.part)!.bytes;
    const prior = this.loaded.get(identity);
    if (prior !== undefined) return prior ?? undefined;
    if (this.loaded.size >= MAX_FONT_READS || bytes < 32 || bytes > FONT_PUA_MAX_BYTES || this.fontBytes + bytes > TOTAL_FONT_BYTES) return undefined;
    this.fontBytes += bytes;
    this.loaded.set(identity, null);
    try {
      const original = this.pkg.bytesSync(face.part), embeddedFontSha256 = hash('sha256', original);
      const data = face.key === undefined ? original : Buffer.from(original);
      if (face.key !== undefined) {
        const key = Buffer.from(face.key, 'hex').reverse();
        for (let index = 0; index < 32; index++) data[index] = data[index]! ^ key[index % key.length]!;
      }
      const resolver = createFontPuaResolver(data);
      if (resolver) {
        const source = { resolver, fontTablePart: this.table, fontPart: face.part, embeddedFontSha256, embeddedFontAlgorithm: FONT_PUA_ALGORITHM };
        this.loaded.set(identity, source);
        return source;
      }
    } catch (error) {
      if (!(error instanceof DocumentError) || !isSourceFailure(error.code, error.reason)) throw error;
    }
    return undefined;
  }
}

export function decodeWordFontSymbol(font: unknown, code: unknown, style: WordStyle, embedded?: WordEmbeddedFonts,
  slot?: unknown): ReturnType<typeof decodeSymbol> {
  const value = symbolCode(code);
  const source = value !== undefined && (value >= 0 && value <= 0xff || isPuaCode(value))
    ? embedded?.lookup(font, style, slot) : undefined;
  if (source && 'resolver' in source) return decodeSymbol(font, code, source);
  const result = decodeSymbol(font, code);
  if (!source) return result;
  const { rule: _rule, recovery: _recovery, ...evidence } = result[1];
  return [undefined, { ...evidence, ...source, recovery: recoveryAssessment({ sourceLayer: 'original', derivation: 'unresolved',
    evidenceStatus: 'unresolved', decision: 'retain-unresolved' }) }];
}

export function explicitWordSymbolCode(code: unknown): string | undefined {
  return typeof code === 'string' && /^[\da-f]{4}$/i.test(code.trim()) ? code.trim() : undefined;
}
