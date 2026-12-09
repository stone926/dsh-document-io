import { createHash } from 'node:crypto';
import { createFontPuaResolver, FONT_PUA_MAX_BYTES } from './font-pua.js';
import { parseSfntTableDirectory } from './font-sfnt.js';
import { PDFArray, PDFDict, PDFRawStream, PDFRef } from './pdf-native-declaration-library.js';
import { pdfName, readObject, resolveObject } from './pdf-native-declaration-objects.js';
import type { PdfCMapDeclaration } from './pdf-native-cmap.js';

export interface PdfEmbeddedProgram {
  sha256: string;
  resolve?: NonNullable<ReturnType<typeof createFontPuaResolver>>;
  glyphCount?: number;
}

export interface PdfCidGlyphSource {
  encoding: 'Identity-H' | 'Identity-V';
  cid: number;
  cidToGidMap: string;
  glyphId: number;
}

export interface PdfCidFont {
  programId: string;
  program(): PdfEmbeddedProgram | undefined;
  glyphSource(sourceCode: string): PdfCidGlyphSource | undefined;
}

const MAX_CID_MAP_BYTES = 2 * 65536;
const programs = new WeakMap<Uint8Array, PdfEmbeddedProgram>();

function sfntGlyphCount(bytes: Buffer): number | undefined {
  if (bytes.length > FONT_PUA_MAX_BYTES) return;
  const tables = parseSfntTableDirectory(bytes, 0);
  if (!tables) return;
  const entries = [...tables.values()].filter(entry => entry.length > 0).sort((a, b) => a.offset - b.offset);
  let end = 12 + 16 * tables.size;
  for (const entry of entries) {
    if (entry.offset < end) return;
    end = entry.offset + entry.length;
  }
  const headEntry = tables.get(0x68656164);
  if (headEntry) {
    const head = bytes.subarray(headEntry.offset, headEntry.offset + headEntry.length);
    if (head.length < 54 || (head.readUInt16BE(16) & 0x4000) !== 0) return;
  }
  const maxpEntry = tables.get(0x6d617870);
  if (!maxpEntry || maxpEntry.length < 6) return;
  const maxp = bytes.subarray(maxpEntry.offset, maxpEntry.offset + maxpEntry.length);
  const version = maxp.readUInt32BE(0);
  if (version !== 0x00010000 && version !== 0x00005000) return;
  const count = maxp.readUInt16BE(4);
  return count > 0 ? count : undefined;
}

function embeddedProgram(bytes: Uint8Array | undefined): PdfEmbeddedProgram | undefined {
  if (!bytes) return;
  let program = programs.get(bytes);
  if (!program) {
    const buffer = Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const resolve = createFontPuaResolver(buffer);
    program = {
      resolve,
      ...(!resolve && { glyphCount: sfntGlyphCount(buffer) }),
      sha256: createHash('sha256').update(bytes).digest('hex'),
    };
    programs.set(bytes, program);
  }
  return program;
}

export function readPdfCidFont(font: PDFDict, id: string, encoding: PdfCMapDeclaration | undefined,
  loadBytes: (stream: PDFRawStream, limit?: number) => Uint8Array | undefined): PdfCidFont | undefined {
  if (!encoding || !('name' in encoding) || encoding.name !== 'Identity-H' && encoding.name !== 'Identity-V') return;
  const encodingName = encoding.name;
  const descendants = resolveObject(font, 'DescendantFonts');
  if (!(descendants instanceof PDFArray) || descendants.size() !== 1) return;
  const descendant = descendants.lookup(0);
  if (!(descendant instanceof PDFDict) || pdfName(resolveObject(descendant, 'Subtype')) !== 'CIDFontType2') return;
  const descriptor = resolveObject(descendant, 'FontDescriptor');
  if (!(descriptor instanceof PDFDict) || readObject(descriptor, 'FontFile') || readObject(descriptor, 'FontFile3')) return;
  const file = readObject(descriptor, 'FontFile2'), stream = descriptor.context.lookup(file);
  if (!(file instanceof PDFRef) || !(stream instanceof PDFRawStream)) return;
  const map = readObject(descendant, 'CIDToGIDMap'), mapping = descendant.context.lookup(map);
  if (map !== undefined && pdfName(mapping) !== 'Identity' && !(mapping instanceof PDFRawStream)) return;
  const mapId = mapping instanceof PDFRawStream ? map instanceof PDFRef ? map.toString() : `${id}/DescendantFonts/0/CIDToGIDMap` : 'Identity';
  let gids: Uint8Array | null | undefined;
  return { programId: file.toString(), program: () => embeddedProgram(loadBytes(stream)), glyphSource: sourceCode => {
    if (!/^[0-9A-F]{4}$/.test(sourceCode)) return;
    const cid = Number.parseInt(sourceCode, 16);
    let glyphId = cid;
    if (mapping instanceof PDFRawStream) {
      if (gids === undefined) {
        const bytes = loadBytes(mapping, MAX_CID_MAP_BYTES);
        gids = bytes && bytes.length % 2 === 0 ? bytes : null;
      }
      if (!gids || cid * 2 + 1 >= gids.length) return;
      glyphId = gids[cid * 2]! * 256 + gids[cid * 2 + 1]!;
    }
    return { encoding: encodingName, cid, cidToGidMap: mapId, glyphId };
  } };
}
