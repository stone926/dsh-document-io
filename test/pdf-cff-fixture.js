import { loadPdfDeclarationLibrary } from '../dist/pdf/pdf-native-declaration-package.js';
import { PdfDeclarationFonts } from '../dist/pdf/pdf-native-declaration-objects.js';

const { PDFDocument, PDFString } = loadPdfDeclarationLibrary();
const header = [1, 0, 4, 4];
const uint16 = n => [n >> 8, n & 255];
function index(parts) {
  if (!parts.length) return Buffer.from([0, 0]);
  const offsets = [1];
  for (const part of parts) offsets.push(offsets.at(-1) + part.length);
  return Buffer.concat([Buffer.from([...uint16(parts.length), 2, ...offsets.flatMap(uint16)]), ...parts.map(part => Buffer.from(part))]);
}
export function cff({ fontName = 'TestCff', charset = [0, 1, 135, 0, 34], charsetId,
  strings = ['alpha'], encoding = [0, 2, 2, 65], encodingId, glyphCount = 3, cid = false, outlines } = {}) {
  const name = index([fontName]);
  const customNames = index(strings);
  const topDict = (charsetOffset, encodingOffset, charStringsOffset) => index([[
    28, ...uint16(charsetId ?? charsetOffset), 15,
    28, ...uint16(encodingId ?? encodingOffset), 16,
    28, ...uint16(charStringsOffset), 17, ...(cid ? [139, 139, 139, 12, 30] : []),
  ]]);
  const data = header.length + name.length + topDict(0, 0, 0).length + customNames.length + 2;
  const charsetBytes = Buffer.from(charsetId === undefined ? charset : []);
  const encodingBytes = Buffer.from(encodingId === undefined ? encoding : []);
  const dict = topDict(data, data + charsetBytes.length, data + charsetBytes.length + encodingBytes.length);
  const glyph = [139, 139, 21, 247, 50, 139, 5, 139, 247, 50, 5, 251, 50, 139, 5, 14];
  return Buffer.concat([Buffer.from(header), name, dict, customNames, index([]), charsetBytes, encodingBytes,
    index(outlines ?? Array.from({ length: glyphCount }, () => glyph))]);
}

export function openTypeCff(program) {
  const bytes = Buffer.alloc(28 + program.length);
  bytes.write('OTTO', 0);
  bytes.writeUInt16BE(1, 4);
  bytes.write('CFF ', 12);
  bytes.writeUInt32BE(28, 20);
  bytes.writeUInt32BE(program.length, 24);
  program.copy(bytes, 28);
  return bytes;
}

export async function declare({ program = cff(), pdfEncoding, format = 'Type1C', charSet, flags = 4, mappings, ordering = 'T1UV', codespace = '<00><FF>' } = {}) {
  const { context } = await PDFDocument.create();
  const dict = { Type: 'FontDescriptor', FontName: 'TestCff', Flags: flags };
  if (program) dict.FontFile3 = context.register(context.flateStream(program, { Subtype: format }));
  if (charSet) dict.CharSet = PDFString.of(charSet);
  const font = { Type: 'Font', Subtype: 'Type1', BaseFont: 'TestCff', FontDescriptor: context.register(context.obj(dict)) };
  if (pdfEncoding) font.Encoding = pdfEncoding;
  if (mappings) font.ToUnicode = context.register(context.flateStream(`begincmap
/CIDSystemInfo << /Registry (Adobe) /Ordering (${ordering}) /Supplement 0 >> def
1 begincodespacerange ${codespace} endcodespacerange
${mappings.length} beginbfchar ${mappings.join(' ')} endbfchar endcmap`));
  return new PdfDeclarationFonts().read(context, context.register(context.obj(font)), 'F1');
}
