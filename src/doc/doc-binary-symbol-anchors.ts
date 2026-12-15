import { hash } from 'node:crypto';
import { decodeDocCompressedByte, type DocTextPieces } from './doc-binary-pieces.js';
import { createDocBinarySymbolResolver } from './doc-binary-symbols.js';
import type { DocBinaryConfig, OriginalDocSource } from './doc-binary-source.js';
import { hasPua, isPuaCode, type SymbolEvidence } from '../font/symbol-maps.js';

const MAX_SCAN_UNITS = 2_000_000;
const MAX_PARAGRAPH_UNITS = 4096;
const MAX_OCCURRENCES = 2048;

export interface DocAnchoredSymbol {
  offset: number;
  code: number;
  text: string;
  cp: number;
  fc: number;
  mapping: SymbolEvidence;
}

export interface DocSymbolParagraph {
  paragraphHash: string;
  symbols: DocAnchoredSymbol[];
}

export function originalDocParagraphKey(text: string): { paragraphHash: string; leading: number } | undefined {
  if (text.length > MAX_PARAGRAPH_UNITS || !hasPua(text)) return;
  const trimmed = text.trim(), visible = trimmed.replace(/[^\p{L}\p{N}]/gu, '');
  if (visible.length < 12) return;
  return { paragraphHash: hash('sha256', trimmed), leading: text.length - text.trimStart().length };
}

export function anchorOriginalDocSymbols(source: OriginalDocSource, pieces: DocTextPieces, config: DocBinaryConfig): DocSymbolParagraph[] {
  if (source.encrypted || pieces.mainChars > MAX_SCAN_UNITS) return [];
  const { document, table } = source;
  const seen = new Map<string, DocSymbolParagraph | null>();
  let units: number[] = [], positions: { cp: number; fc: number; offset: number; code: number }[] = [];
  let skipped = false, count = 0;
  let resolver: ReturnType<typeof createDocBinarySymbolResolver> | null = null;
  function finish(): void {
    if (!skipped && positions.length) {
      const anchor = originalDocParagraphKey(String.fromCharCode(...units));
      if (anchor && seen.has(anchor.paragraphHash)) seen.set(anchor.paragraphHash, null);
      else if (anchor) {
        if (resolver === null) resolver = createDocBinarySymbolResolver(document, table, pieces, config);
        const symbols = positions.flatMap(({ cp, fc, offset, code }) => {
          const read = resolver?.resolvePua(cp, fc, 2, code);
          return read?.kind === 'decoded' && read.evidence
            ? [{ offset: offset - anchor.leading, code, text: read.text, cp, fc, mapping: read.evidence }] : [];
        });
        seen.set(anchor.paragraphHash, { paragraphHash: anchor.paragraphHash, symbols });
        count += positions.length;
      }
    }
    units = [];
    positions = [];
    skipped = false;
  }
  for (const piece of pieces.pieces) {
    const end = Math.min(piece.cpEnd, pieces.mainChars);
    if (piece.cpStart >= end) break;
    for (let cp = piece.cpStart, fc = piece.offset; cp < end; cp++, fc += piece.width) {
      const code = piece.compressed ? decodeDocCompressedByte(document[fc]!) : document.readUInt16LE(fc);
      if (code === 0x0d || code === 7) {
        finish();
        if (count > MAX_OCCURRENCES) return [];
      } else if (!skipped) {
        if (code === undefined || code < 32 && code !== 9 || units.length >= MAX_PARAGRAPH_UNITS) skipped = true;
        else {
          if (!piece.compressed && isPuaCode(code)) positions.push({ cp, fc, offset: units.length, code });
          units.push(code);
        }
      }
    }
  }
  finish();
  return count <= MAX_OCCURRENCES ? [...seen.values()].flatMap(paragraph => paragraph?.symbols.length ? [paragraph] : []) : [];
}
