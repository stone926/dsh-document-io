import { hash } from 'node:crypto';
import { DocumentError, isSourceFailure } from '../errors.js';
import { createFontPuaResolver, FONT_PUA_ALGORITHM, FONT_PUA_MAX_BYTES } from '../font/font-pua.js';
import { pptxRelationshipKind, type PptxPackage } from './pptx-package.js';
import { P, R, children, get, qattr } from './pptx-xml.js';
import { recoveryAssessment } from '../recovery-policy.js';
import { decodeSymbol, type EmbeddedSymbolSource, type SymbolEvidence } from '../font/symbol-maps.js';
import type { XmlNode } from '../word/word-xml.js';

export const DRAWING_FONT_FACES = ['regular', 'bold', 'italic', 'boldItalic'] as const;
export type DrawingFontFace = (typeof DRAWING_FONT_FACES)[number];
type Face = { part: string; id: string; contentType: string };
const EOT = 'application/x-fontdata';
const SFNT = 'application/x-font-ttf';
const EOT_VERSIONS = new Set([0x00010000, 0x00020001, 0x00020002]);
const MAX_FONT_READS = 256;
const TOTAL_FONT_BYTES = 256 * 1024 * 1024;

export function pptEmbeddedOpenType(bytes: Buffer): Buffer | undefined {
  if (bytes.length < 96 || bytes.readUInt32LE(0) !== bytes.length || bytes.readUInt16LE(34) !== 0x504c) return;
  const version = bytes.readUInt32LE(8), flags = bytes.readUInt32LE(12), size = bytes.readUInt32LE(4);
  if (!EOT_VERSIONS.has(version)) return;
  if (flags & (0x4 | 0x20) || size < 32 || size > bytes.length - 96) return;
  const dataOffset = bytes.length - size;
  let cursor = 80;
  for (let field = 0, count = version === 0x00010000 ? 4 : 5; field < count; field++) {
    if (cursor + 4 > dataOffset || bytes.readUInt16LE(cursor) !== 0) return;
    const stringBytes = bytes.readUInt16LE(cursor + 2);
    if (stringBytes % 2) return;
    cursor += 4 + stringBytes;
  }
  if (version === 0x00020002) {
    if (cursor + 20 !== dataOffset || bytes.readUInt32LE(cursor + 8) !== 0 || bytes.readUInt32LE(cursor + 16) !== 0) return;
    cursor += 20;
  }
  if (cursor !== dataOffset) return;
  const font = bytes.subarray(dataOffset);
  if (!(flags & 0x10000000)) return font;
  const decoded = Buffer.allocUnsafe(font.length);
  for (let index = 0; index < font.length; index++) decoded[index] = font[index]! ^ 0x50;
  return decoded;
}

export class PptxEmbeddedFonts {
  private readonly families = new Map<string, Map<DrawingFontFace, Face | null> | null>();
  private readonly loaded = new Map<string, EmbeddedSymbolSource | null>();
  private fontBytes = 0;

  constructor(private readonly pkg: PptxPackage, private readonly part: string, private readonly list: XmlNode | null | undefined) {
    for (const entry of children(list ?? undefined, P, 'embeddedFont')) {
      const [declaration, extra] = children(entry, P, 'font');
      const name = get(declaration, 'typeface')?.toLowerCase();
      if (!name) continue;
      if (extra || this.families.has(name)) {
        this.families.set(name, null);
        continue;
      }
      const faces = new Map<DrawingFontFace, Face | null>();
      for (const face of DRAWING_FONT_FACES) {
        const [node, duplicate] = children(entry, P, face);
        if (!node) continue;
        const id = qattr(node, R, 'id'), relation = id ? pkg.directory.relations.get(id) : undefined;
        const target = relation && pptxRelationshipKind(relation) === 'font' && !relation.target.includes('#') ? pkg.target(relation) : undefined;
        const contentType = target && pkg.contentType(target);
        faces.set(face, !duplicate && id && target && (contentType === EOT || contentType === SFNT)
          ? { part: target, id, contentType } : null);
      }
      this.families.set(name, faces);
    }
  }

  has(font: string | undefined): boolean {
    return Boolean(font && (this.list === null || this.families.has(font.toLowerCase())));
  }

  decode(font: string | undefined, face: DrawingFontFace | undefined, code: string): [string | undefined, SymbolEvidence] {
    if (!this.has(font)) return decodeSymbol(font, code);
    const family = this.families.get(font!.toLowerCase());
    const bound = face && family?.get(face);
    const source = bound && this.load(bound);
    if (source) return decodeSymbol(font, code, { ...source, fontFace: face, fontRelationshipId: bound.id });
    const { rule: _rule, recovery: _recovery, ...evidence } = decodeSymbol(font, code)[1];
    return [undefined, { ...evidence, fontTablePart: this.part, fontFace: face,
      embeddedFontStatus: this.list === null ? 'ambiguous-font-table' : !family || !face ? 'ambiguous-face'
        : bound === undefined ? 'face-undeclared' : bound === null ? 'face-unresolved' : 'font-unavailable',
      recovery: recoveryAssessment({ sourceLayer: 'original', derivation: 'unresolved',
        evidenceStatus: 'unresolved', decision: 'retain-unresolved' }),
      ...(bound && { fontPart: bound.part }) }];
  }

  private load(face: Face): EmbeddedSymbolSource | undefined {
    const cached = this.loaded.get(face.part);
    if (cached !== undefined) return cached ?? undefined;
    const size = this.pkg.archive.size(face.part) ?? 0;
    if (this.loaded.size >= MAX_FONT_READS || size < 32 || size > FONT_PUA_MAX_BYTES || this.fontBytes + size > TOTAL_FONT_BYTES) return;
    this.fontBytes += size;
    this.loaded.set(face.part, null);
    try {
      const bytes = this.pkg.archive.readSync(face.part, size);
      const program = face.contentType === EOT ? pptEmbeddedOpenType(bytes) : bytes;
      const resolver = program && createFontPuaResolver(program);
      if (!resolver) return;
      const source = { resolver, fontTablePart: this.part, fontPart: face.part, embeddedFontSha256: hash('sha256', bytes),
        embeddedFontAlgorithm: FONT_PUA_ALGORITHM };
      this.loaded.set(face.part, source);
      return source;
    } catch (error) {
      if (!(error instanceof DocumentError) || !isSourceFailure(error.code, error.reason)) throw error;
    }
  }
}
