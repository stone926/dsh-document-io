import { createHash } from 'node:crypto';
import { cmapLookup, parseCmapSubtables } from '../font/font-cmap.js';
import { glyphNameToUnicode } from '../font/font-glyph-names.js';
import { parsePostGlyphNames } from '../font/font-post.js';
import { sfntTableBuffers } from '../font/font-sfnt.js';
import { PDFArray, PDFDict, PDFNumber, PDFRawStream, PDFRef } from './pdf-native-declaration-library.js';
import { pdfInteger, pdfName, readObject, resolveObject } from './pdf-native-declaration-objects.js';
import { sfntGlyphCount } from './pdf-native-embedded-font.js';
import { PDF_BASE_ENCODING_NAMES } from './pdf-native-encoding-tables.js';
import { misplacedByteTargets } from './pdf-native-tounicode.js';
import type { PdfCMapDeclaration } from './pdf-native-cmap.js';
import { currentRecoveryMode } from '../recovery-policy.js';

const winAnsi = PDF_BASE_ENCODING_NAMES.get('WinAnsiEncoding')!;

// Undefined WinAnsi slots have bullet-shaped fallbacks. Their shape does
// not establish U+2022. The named bullet, at 0x95, is a regular character.
export function winAnsiCharacter(byte: number): string | undefined {
  const name = winAnsi[byte];
  if (!name || name === '-' || name === 'bullet' && byte !== 0x95) return;
  return glyphNameToUnicode(name);
}

export function trueTypeTables(bytes: Uint8Array) {
  const data = Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const count = sfntGlyphCount(data);
  if (!count || ![0x00010000, 0x74727565].includes(data.readUInt32BE(0))) return;
  const tables = sfntTableBuffers(data, 0);
  const cmap = tables.get(0x636d6170), head = tables.get(0x68656164);
  const hhea = tables.get(0x68686561), widths = tables.get(0x686d7478);
  const loca = tables.get(0x6c6f6361), glyf = tables.get(0x676c7966);
  if (!cmap || cmap.length < 4 || !head || head.length < 54 || !hhea || hhea.length < 36 || !widths || !loca || !glyf) return;
  const format = head.readInt16BE(50), units = head.readUInt16BE(18), metrics = hhea.readUInt16BE(34);
  if ((format !== 0 && format !== 1) || units < 16 || units > 16384 || !metrics || metrics > count
    || widths.length < metrics * 4 + (count - metrics) * 2 || loca.length < (count + 1) * (format ? 4 : 2)) return;
  const pos = (id: number) => format ? loca.readUInt32BE(4 * id) : loca.readUInt16BE(2 * id) * 2;
  const advance = (id: number) => widths.readUInt16BE(Math.min(metrics - 1, id) * 4);
  return { tables, count, cmap, glyf, pos, units, advance };
}

function inspectProgram(bytes: Uint8Array) {
  const program = trueTypeTables(bytes);
  if (!program) return;
  const { tables, count, cmap, glyf, pos, units, advance } = program;
  const maps = parseCmapSubtables(cmap, true);
  if (!maps?.length || maps.some(map => map.symbol)) return;
  const post = tables.get(0x706f7374);
  const names = parsePostGlyphNames(post, count);
  if (post && !names && (post.length < 32 || post.readUInt32BE(0) !== 0x00030000)) return;
  // An aliased glyph cannot independently distinguish two public readings,
  // even when the two codes happen to have the same advance.
  const assigned = new Map<number, string>();
  for (let byte = 0; byte < winAnsi.length; byte++) {
    const text = winAnsiCharacter(byte);
    if (!text) continue;
    for (const map of maps) {
      const gid = cmapLookup(map, text.charCodeAt(0));
      if (gid) assigned.set(gid, (assigned.get(gid) ?? text) === text ? text : '');
    }
  }
  const digest = createHash('sha256').update(bytes).digest('hex');
  return {
    digest,
    glyph(text: string, width: number) {
      const point = text.charCodeAt(0);
      const id = cmapLookup(maps[0]!, point);
      if (!id || id >= count || assigned.get(id) !== text || maps.some(map => cmapLookup(map, point) !== id)) return;
      const glyphName = names?.(id)?.name;
      if (glyphName === '.notdef' || glyphName === '.null') return;
      const named = glyphNameToUnicode(glyphName);
      if (named && named !== text) return;
      const start = pos(id), end = pos(id + 1);
      if (start > end || end > glyf.length) return;
      if (text === ' ') {
        if (start !== end) {
          if (end - start < 10) return;
          const contours = glyf.readInt16BE(start);
          const emptyBox = glyf.readInt16BE(start + 6) <= glyf.readInt16BE(start + 2)
            || glyf.readInt16BE(start + 8) <= glyf.readInt16BE(start + 4);
          if (contours !== 0 && !emptyBox) return;
        }
      } else {
        if (end - start < 10) return;
        const contours = glyf.readInt16BE(start);
        if (!contours || contours < -1 || end - start < (contours > 0 ? 12 + 2 * contours : 16)
          || glyf.readInt16BE(start + 6) <= glyf.readInt16BE(start + 2)
          || glyf.readInt16BE(start + 8) <= glyf.readInt16BE(start + 4)) return;
      }
      if (Math.abs(advance(id) * 1000 / units - width) <= 1) return id;
    },
  };
}

const programs = new WeakMap<Uint8Array, NonNullable<ReturnType<typeof inspectProgram>> | null>();

export type TrueTypeEvidence = { embedded: true; fontProgramId: string; embeddedFontSha256: string; glyphIds: number[] }
  | { embedded: false };
export type TrueTypeRepair = (byte: number, text: string, embedded: boolean, digest?: string) => TrueTypeEvidence | undefined;

export function trueTypeRepair(font: PDFDict, descriptor: PDFDict, toUnicode: PdfCMapDeclaration,
  load: (stream: PDFRawStream) => Uint8Array | undefined): TrueTypeRepair | undefined {
  const flags = pdfInteger(resolveObject(descriptor, 'Flags'));
  const base = pdfName(resolveObject(font, 'BaseFont'));
  if (!base || base !== pdfName(resolveObject(descriptor, 'FontName')) || flags === undefined || (flags & 36) !== 32
    || pdfName(resolveObject(font, 'Encoding')) !== 'WinAnsiEncoding'
    || readObject(descriptor, 'FontFile') || readObject(descriptor, 'FontFile3')) return;
  const target = misplacedByteTargets(toUnicode);
  if (!target) return;
  const first = pdfInteger(resolveObject(font, 'FirstChar')), last = pdfInteger(resolveObject(font, 'LastChar'));
  const widths = resolveObject(font, 'Widths');
  if (first === undefined || last === undefined || first < 0 || last > 255 || first > last
    || !(widths instanceof PDFArray) || widths.size() !== last - first + 1) return;
  const ref = readObject(descriptor, 'FontFile2');
  const stream = ref && descriptor.context.lookup(ref);
  if (ref && (!(ref instanceof PDFRef) || !(stream instanceof PDFRawStream))) return;
  const cache = new Map<number, number | null>();
  return (byte, text, embedded, digest) => {
    if (byte < first || byte > last || text.length !== 1 || winAnsiCharacter(byte) !== text || target(byte) !== text) return;
    const metric = widths.lookup(byte - first);
    if (!(metric instanceof PDFNumber) || !(metric.asNumber() > 0)) return;
    if (!ref) return !embedded && currentRecoveryMode() === 'heuristic' ? { embedded: false } : undefined;
    if (!embedded || !digest || !(stream instanceof PDFRawStream)) return;
    const bytes = load(stream);
    if (!bytes) return;
    if (!programs.has(bytes)) programs.set(bytes, inspectProgram(bytes) ?? null);
    const program = programs.get(bytes);
    if (!program || program.digest !== digest) return;
    if (!cache.has(byte)) cache.set(byte, program.glyph(text, metric.asNumber()) ?? null);
    const id = cache.get(byte);
    if (id) return { embedded: true, fontProgramId: ref.toString(), embeddedFontSha256: digest, glyphIds: [id] };
  };
}
