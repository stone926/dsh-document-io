import { createHash } from 'node:crypto';
import { readFile, writeFile } from 'node:fs/promises';
import { join } from 'node:path';

const hash = bytes => createHash('sha256').update(bytes).digest('hex');
export function nativePdfHealth(config = {}, fingerprint = 'native-test-1') {
  const version = 'pdf-native-projection-v3';
  return { pdfTextFingerprint: fingerprint, parseFingerprint: fingerprint, serializerVersion: version,
    textPolicy: { extractor: 'pdfium', method: 'FPDFText_GetText', sort: false }, projectionPolicy: { version,
      lineWidth: config.lineWidth ?? config.readMaxLineLength ?? config.maxLineChars ?? 2000,
      maxLineChars: config.readMaxLineLength ?? config.maxLineChars ?? 2000,
      counting: 'utf16-code-units', continuationPrefix: '[continued] ' } };
}

export function pdfNativeFixture({ texts = ['one\n', 'two\n', 'three\n'], page, sourceSha256 = hash('%PDF-fixture'), config = {}, fingerprint = 'native-test-1' } = {}) {
  const health = nativePdfHealth(config, fingerprint), pageCount = texts.length;
  const selected = page === undefined ? texts.map((_, index) => index + 1) : [page];
  const selection = page === undefined ? { kind: 'all' } : { kind: 'pages', pages: [page] };
  const pages = [], rawPages = [], mappings = [], diagnosticsPages = [], lines = [];
  for (const number of selected) {
    const text = texts[number - 1], markerLine = lines.length + 1;
    lines.push(`[page ${number}]`);
    mappings.push({ line: lines.length, page: number, origin: 'generated', reason: 'page-marker' });
    if (!text.trim()) {
      lines.push('[visual-only page; image read required]');
      mappings.push({ line: lines.length, page: number, origin: 'generated', reason: 'visual-only-page', contentLayer: 'visual-only' });
    }
    const sourceLines = text ? text.replace(/\r\n?/g, '\n').replace(/\n$/, '').split('\n') : [];
    for (let line of sourceLines) {
      const rules = [];
      if (/^\s*\[page [1-9]\d*\]\s*$/.test(line)) { line = line.replace('[', '\\['); rules.push('reserved-page-marker'); }
      lines.push(line);
      mappings.push({ line: lines.length, page: number, origin: 'source', mapping: 'physical-page-only', bbox: null, rules });
    }
    const pageDiagnostics = { page: number, semanticQuality: text.trim() ? 'not-verified' : 'known-loss', counts: {}, alerts: text.trim() ? [] : [{ code: 'PDF_NO_NATIVE_TEXT', message: 'No native text; this does not establish a blank page.' }] };
    diagnosticsPages.push(pageDiagnostics);
    rawPages.push({ page: number, text, diagnostics: pageDiagnostics });
    pages.push({ page: number, markerLine, startLine: markerLine, endLine: lines.length, readingRange: { startLine: markerLine, endLine: lines.length },
      sourceTextArtifact: 'raw.json', sourceTextPointer: `/pages/${rawPages.length - 1}/text`, mapping: 'physical-page-only' });
  }
  const semanticQuality = diagnosticsPages.some(item => item.semanticQuality === 'known-loss') ? 'known-loss' : 'not-verified';
  const coverage = { processedUnits: selected.length, totalUnits: selected.length, processing: 'complete', semanticQuality };
  const metadata = { format: 'pdf', representation: 'pdf-document-text-v1', sealed: true, processing: 'complete', sourceSha256,
    parserFingerprint: fingerprint, serializerVersion: health.serializerVersion, pageCount, page: page ?? null, selection,
    totalLines: lines.length, coverage, projectionPolicy: health.projectionPolicy, warnings: [], locationKind: 'physical-page' };
  const json = value => Buffer.from(JSON.stringify(value));
  const artifacts = { 'reading.txt': Buffer.from(`${lines.join('\n')}\n`),
    'raw.json': json({ schema: 'pdf-native-text-v1', pageCount, selection, pages: rawPages }),
    'page-index.json': json({ schema: 'pdf-page-index-v1', pageCount, totalLines: lines.length, pages }),
    'source-map.json': json({ schema: 'pdf-source-map-v1', totalLines: lines.length, lines: mappings }),
    'diagnostics.json': json({ schema: 'pdf-text-diagnostics-v1', semanticQuality, counts: {}, alerts: diagnosticsPages.flatMap(item => item.alerts.map(alert => ({ ...alert, page: item.page }))), pages: diagnosticsPages }) };
  const names = { view: 'reading.txt', raw: 'raw.json', pageIndex: 'page-index.json', sourceMap: 'source-map.json', diagnostics: 'diagnostics.json' };
  artifacts['manifest.json'] = json({ schema: 'pdf-native-manifest-v1', ...metadata,
    artifacts: Object.fromEntries(Object.entries(names).map(([key, path]) => [key, { path, bytes: artifacts[path].length, sha256: hash(artifacts[path]) }])) });
  return { metadata, artifacts };
}

export async function writePdfNativeFixture(data, options = {}) {
  const sourceSha256 = hash(await readFile(data.source));
  const fixture = pdfNativeFixture({ ...options, page: data.page, config: data.config, sourceSha256 });
  for (const [name, bytes] of Object.entries(fixture.artifacts)) await writeFile(join(data.outputDir, name), bytes);
  return { ...fixture.metadata, artifacts: { view: 'reading.txt', raw: 'raw.json', pageIndex: 'page-index.json', sourceMap: 'source-map.json', diagnostics: 'diagnostics.json', manifest: 'manifest.json' } };
}

export function pdfDocumentBytes(pages, { unicode = {}, font = 'Helvetica', fallbackFont, embeddedFont, type3 = false,
  fontEncoding, markedContentProperties = {}, mediaBox = [0, 0, 612, 792], cropBox, rotation = 0, form } = {}) {
  const objects = ['', ''];
  const append = value => objects.push(value);
  const stream = (data, attributes = '') => `<< /Length ${Buffer.byteLength(data, 'latin1')}${attributes} >>\nstream\n${data}\nendstream`;
  const entries = Object.entries(unicode).map(([byte, text]) => {
    const utf16 = Buffer.from(text, 'utf16le').swap16().toString('hex');
    return `<${byte}> <${utf16}>`;
  });
  const cmap = entries.length ? append(stream([
    '/CIDInit /ProcSet findresource begin', '12 dict begin', 'begincmap',
    '/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def',
    '/CMapName /FixtureToUnicode def', '/CMapType 2 def',
    '1 begincodespacerange', '<00> <FF>', 'endcodespacerange',
    `${entries.length} beginbfchar`, ...entries, 'endbfchar',
    'endcmap', 'CMapName currentdict /CMap defineresource pop', 'end', 'end',
  ].join('\n'))) : undefined;
  const unicodeMap = cmap ? ` /ToUnicode ${cmap} 0 R` : '';
  const appendFont = (name, descriptor = '') => append(`<< /Type /Font /Subtype /Type1 /BaseFont /${name}${unicodeMap}${descriptor} >>`);
  let primary;
  if (type3) {
    const glyph = append(stream('600 0 0 0 600 900 d1\n0 0 600 900 re f'));
    primary = append(`<< /Type /Font /Subtype /Type3 /Name /${font} /BaseFont /${font}${unicodeMap}
      /FontBBox [0 0 600 900] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /custom ${glyph} 0 R >>
      /Encoding << /Type /Encoding /Differences [97 /custom] >> /FirstChar 97 /LastChar 97 /Widths [600] /Resources << >> >>`);
  } else {
    let descriptor = fontEncoding ? ` /Encoding ${fontEncoding}` : '';
    if (embeddedFont) {
      const { data, format, lengths } = embeddedFont;
      const streamAttributes = format === 'cff' ? ' /Subtype /Type1C' : ` /Length1 ${lengths[0]} /Length2 ${lengths[1]} /Length3 ${lengths[2]}`;
      const program = append(stream(data.toString('latin1'), streamAttributes));
      const fileKey = format === 'cff' ? 'FontFile3' : 'FontFile';
      const descriptorId = append(`<< /Type /FontDescriptor /FontName /${font} /FontFamily (Symbol) /Flags 4
        /FontBBox [0 -200 600 800] /ItalicAngle 0 /Ascent 800 /Descent -200 /CapHeight 750 /StemV 80 /${fileKey} ${program} 0 R >>`);
      descriptor = ` /Encoding << /Type /Encoding /Differences [97 /alpha] >>
        /FirstChar 97 /LastChar 97 /Widths [600] /FontDescriptor ${descriptorId} 0 R`;
    }
    primary = appendFont(font, descriptor);
  }
  const fallback = fallbackFont ? ` /F2 ${appendFont(fallbackFont)} 0 R` : '';
  const fonts = `/Font << /F1 ${primary} 0 R${fallback} >>`;
  const properties = Object.entries(markedContentProperties).map(([name, value]) => `/${name} ${append(value)} 0 R`);
  const resources = `${fonts}${properties.length ? ` /Properties << ${properties.join(' ')} >>` : ''}`;
  const xobject = form ? append(stream(form.commands, ` /Type /XObject /Subtype /Form /BBox [${form.box.join(' ')}] /Matrix [${form.matrix.join(' ')}] /Resources << ${fonts} >>`)) : undefined;
  const kids = pages.map(lines => {
    const commands = lines.map((line, index) => {
      if (typeof line !== 'string') return line.commands;
      const text = Buffer.from(line, 'latin1').toString('hex');
      return `BT /F1 16 Tf 50 ${740 - index * 30} Td <${text}> Tj ET`;
    });
    const content = append(stream(commands.join('\n')));
    const boxes = `/MediaBox [${mediaBox.join(' ')}]${cropBox ? ` /CropBox [${cropBox.join(' ')}]` : ''}`;
    return append(`<< /Type /Page /Parent 2 0 R ${boxes} /Rotate ${rotation} /Resources << ${resources}${xobject ? ` /XObject << /Fm ${xobject} 0 R >>` : ''} >> /Contents ${content} 0 R >>`);
  });
  objects[0] = '<< /Type /Catalog /Pages 2 0 R >>';
  objects[1] = `<< /Type /Pages /Count ${pages.length} /Kids [${kids.map(id => `${id} 0 R`).join(' ')}] >>`;
  return serializePdfObjects(objects);
}

function serializePdfObjects(objects) {
  let pdf = '%PDF-1.4\n';
  const offsets = objects.map((value, index) => {
    const offset = Buffer.byteLength(pdf, 'latin1');
    pdf += `${index + 1} 0 obj\n${value}\nendobj\n`;
    return `${String(offset).padStart(10, '0')} 00000 n \n`;
  });
  const xref = Buffer.byteLength(pdf, 'latin1');
  pdf += `xref\n0 ${objects.length + 1}\n0000000000 65535 f \n${offsets.join('')}`;
  pdf += `trailer\n<< /Size ${objects.length + 1} /Root 1 0 R >>\nstartxref\n${xref}\n%%EOF\n`;
  return Buffer.from(pdf, 'latin1');
}

const puaFont = Buffer.from('AAEAAAAKAIAAAwAgT1MvMkWiM/sAAAEoAAAAYGNtYXDnC91gAAABkAAAAExnbHlmYPVTSgAAAeQAAABOaGVhZCGmW6YAAACsAAAANmhoZWEFUgG6AAAA5AAAACRobXR4AlgAAAAAAYgAAAAIbG9jYQATACcAAAHcAAAACG1heHAABgAKAAABCAAAACBuYW1lFqPtcwAAAjQAAAD8cG9zdAADAAAAAAMwAAAAIAABAAAAAQAACjE7PV8PPPUAAQPoAAAAAOAdDAAAAAAA4B0MAAAUAAACRALGAAAAAwACAAAAAAAAAAEAAAMg/zgAAAJYAAAAKAIwAAEAAAAAAAAAAAAAAAAAAAABAAEAAAADAAgAAgAAAAAAAgAAAAAAAAAAAAAAAAAAAAAAAwJYAZAABQAEAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAACBEAAAAAAAAAAAAAAAPz8/PwAAAEHgBwMg/zgAAAMgAMgAAAAAAAAAAAAAAAAAAAAgAAACWAAAAAAAAAAAAAIAAAADAAAAFAADAAEAAAAUAAQAOAAAAAoACAACAAIAQQOU4APgB///AAAAQQOU4APgB////8H8bR/+H/sAAQAAAAAAAAAAAAAAAAAAABMAJwACABQAAAJEAsYAAgAFAAAzIQEDExMUAjD+6JubmwLG/ZQBhv56AAIAHgAAAjoCbAADAAcAADMhESETESERHgIc/eR9ASICbP4RAXL+jgAAAAAACABmAAEAAAAAAAEADAAAAAEAAAAAAAIABwAMAAEAAAAAAAQAFAATAAEAAAAAAAYACwAnAAMAAQQJAAEAGAAyAAMAAQQJAAIADgBKAAMAAQQJAAQAKABYAAMAAQQJAAYAFgCAUHJvb2YgR2x5cGhzUmVndWxhclByb29mIEdseXBocyBSZWd1bGFyUHJvb2ZHbHlwaHMAUAByAG8AbwBmACAARwBsAHkAcABoAHMAUgBlAGcAdQBsAGEAcgBQAHIAbwBvAGYAIABHAGwAeQBwAGgAcwAgAFIAZQBnAHUAbABhAHIAUAByAG8AbwBmAEcAbAB5AHAAaABzAAMAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA=', 'base64');

const cidSymbolFont = Buffer.from('AAEAAAAKAIAAAwAgT1MvMkWiM/sAAAEoAAAAYGNtYXDxuu+eAAABkAAAADRnbHlmsX4KGQAAAcwAAABmaGVhZCGmW5wAAACsAAAANmhoZWEFPgHOAAAA5AAAACRobXR4AlgAAAAAAYgAAAAIbG9jYQAfADMAAAHEAAAACG1heHAACAASAAABCAAAACBuYW1l+FtygQAAAjQAAAC3cG9zdAADAAAAAALsAAAAIAABAAAAAQAAkF6fhF8PPPUAAQPoAAAAAOAdDAAAAAAA4B0MAAAeAAACOgK8AAAAAwACAAAAAAAAAAEAAAMg/zgAAAJYAAAAPAIcAAEAAAAAAAAAAAAAAAAAAAABAAEAAAADABAABAAAAAAAAgAAAAAAAAAAAAAAAAAAAAAAAwJYAZAABQAEAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAACBEAAAAAAAAAAAAAAAPz8/PwAAAEHgBwMg/zgAAAMgAMgAAAAAAAAAAAAAAAAAAAAgAAACWAAAAAAAAAAAAAEAAwAAAAAADAAEACgAAAAGAAQAAQAC8CTw5v//AADwJPDm//8P3Q8cAAEAAAAAAAAAAAAAAB8AMwAEAB4AAAIXArwAAwAHAAsADwAAMyE1ITUhNSE1ITUhATMRIx4B9P4MAan+VwH0/gwBn1paWtda11r9ngIIAAIAHgAAAjoCbAADAAcAADMhESETESERHgIc/eR9ASICbP4RAXL+jgAAAAAACABmAAEAAAAAAAEABgAAAAEAAAAAAAIABwAGAAEAAAAAAAQADgANAAEAAAAAAAYABgAAAAMAAQQJAAEADAAbAAMAAQQJAAIADgAnAAMAAQQJAAQAHAA1AAMAAQQJAAYADAAbU3ltYm9sUmVndWxhclN5bWJvbCBSZWd1bGFyAFMAeQBtAGIAbwBsAFIAZQBnAHUAbABhAHIAUwB5AG0AYgBvAGwAIABSAGUAZwB1AGwAYQByAAADAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA', 'base64');

export function cidSymbolFontWithUnicodeGlyph() {
  const directoryEntry = tag => {
    for (let i = 0; i < cidSymbolFont.readUInt16BE(4); i++) {
      const offset = 12 + i * 16;
      if (cidSymbolFont.toString('ascii', offset, offset + 4) === tag) return offset;
    }
  };
  const cmapEntry = directoryEntry('cmap'), cmapOffset = cidSymbolFont.readUInt32BE(cmapEntry + 8);
  const old = cidSymbolFont.subarray(cmapOffset, cmapOffset + cidSymbolFont.readUInt32BE(cmapEntry + 12));
  const recordOffset = old.length + 8;
  const cmap = Buffer.alloc(recordOffset + 32);
  old.copy(cmap, 0, 0, 12);
  cmap.writeUInt16BE(2, 2);
  cmap.writeUInt32BE(20, 8);
  cmap.writeUInt16BE(3, 12);
  cmap.writeUInt16BE(1, 14);
  cmap.writeUInt32BE(recordOffset, 16);
  old.copy(cmap, 20, 12);
  const unicode = cmap.subarray(recordOffset);
  [4, 32, 0, 4, 4, 1, 0, 0x0394, 0xffff, 0, 0x0394, 0xffff, 0x10001 - 0x0394, 1, 0, 0]
    .forEach((value, index) => unicode.writeUInt16BE(value, 2 * index));
  const checksum = data => {
    let sum = 0;
    for (let i = 0; i < data.length; i += 4) sum = (sum + data.readUInt32BE(i)) >>> 0;
    return sum;
  };
  const font = Buffer.concat([cidSymbolFont, cmap]);
  font.writeUInt32BE(checksum(cmap), cmapEntry + 4);
  font.writeUInt32BE(cidSymbolFont.length, cmapEntry + 8);
  font.writeUInt32BE(cmap.length, cmapEntry + 12);
  const adjustment = font.readUInt32BE(directoryEntry('head') + 8) + 8;
  font.writeUInt32BE(0, adjustment);
  font.writeUInt32BE((0xb1b0afba - checksum(font)) >>> 0, adjustment);
  return font;
}

export function pdfCidPuaBytes({ unicode = 'E007', glyphId = 1, cid = 42, identity = false, malformedMap = false, actualText,
  symbol = false, type0BaseFont, fontFile = symbol ? cidSymbolFont : puaFont } = {}) {
  const objects = ['', '', ''];
  const add = value => objects.push(value);
  const stream = (bytes, attributes = '') => {
    const data = Buffer.from(bytes);
    return `<< /Length ${data.length}${attributes} >>\nstream\n${data.toString('latin1')}\nendstream`;
  };
  const map = Buffer.alloc((cid + 1) * 2 + Number(malformedMap));
  map.writeUInt16BE(glyphId, cid * 2);
  const cidMap = identity ? '/Identity' : `${add(stream(map))} 0 R`;
  const fontName = symbol ? 'Symbol' : 'ProofGlyphs';
  const program = add(stream(fontFile, ` /Length1 ${fontFile.length}`));
  const descriptor = add(`<< /Type /FontDescriptor /FontName /${fontName} /Flags 4 /FontBBox [0 -200 600 800]
    /ItalicAngle 0 /Ascent 800 /Descent -200 /CapHeight 750 /StemV 80 /FontFile2 ${program} 0 R >>`);
  const descendant = add(`<< /Type /Font /Subtype /CIDFontType2 /BaseFont /${fontName} /FontDescriptor ${descriptor} 0 R
    /CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> /CIDToGIDMap ${cidMap} /DW 600 >>`);
  const code = cid.toString(16).toUpperCase().padStart(4, '0');
  const cmap = add(stream(`/CIDInit /ProcSet findresource begin 12 dict begin begincmap
    /CMapName /FixtureToUnicode def /CMapType 2 def
    1 begincodespacerange <0000> <FFFF> endcodespacerange
    1 beginbfchar <${code}> <${unicode}> endbfchar
    endcmap CMapName currentdict /CMap defineresource pop end end`));
  const font = add(`<< /Type /Font /Subtype /Type0 /BaseFont /${type0BaseFont ?? fontName} /Encoding /Identity-H
    /DescendantFonts [${descendant} 0 R] /ToUnicode ${cmap} 0 R >>`);
  const show = `BT /F1 50 Tf 50 600 Td <${code}> Tj ET`;
  const content = add(stream(actualText ? `/Span << /ActualText <FEFF${actualText}> >> BDC ${show} EMC` : show));
  objects[0] = '<< /Type /Catalog /Pages 2 0 R >>';
  objects[1] = '<< /Type /Pages /Count 1 /Kids [3 0 R] >>';
  objects[2] = `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 ${font} 0 R >> >>
    /Contents ${content} 0 R >>`;
  return serializePdfObjects(objects);
}

export function pdfRenderCalibration() {
  const objects = ['', '', ''];
  const add = value => objects.push(value);
  const stream = (commands, attributes = '') => `<< /Length ${commands.length}${attributes} >>\nstream\n${commands}\nendstream`;
  const rect = ([x, y, width, height], rgb) => `${rgb.map(value => (value / 255).toFixed(6)).join(' ')} rg ${x} ${y} ${width} ${height} re f`;
  const paper = [245, 245, 245];
  const samples = [];
  function sample(name, [x, y, width, height], rgb) {
    samples.push({ name, pixel: [2 * (y + height / 2 - 20), 2 * (x + width / 2 - 30)], rgb });
  }
  const layer = add('<< /Type /OCG /Name (Hidden layer) >>');
  const commands = [rect([0, 0, 320, 240], paper), rect([0, 0, 14, 240], [255, 0, 255])];
  for (const [name, box, rgb] of [
    ['page-blue', [45, 144, 40, 30], [0, 76, 153]],
    ['page-brown', [180, 34, 54, 34], [139, 65, 20]],
  ]) {
    commands.push(rect(box, rgb));
    sample(name, box, rgb);
  }
  const hiddenLayer = [45, 85, 38, 24];
  commands.push('/OC /Hidden BDC', rect(hiddenLayer, [255, 0, 0]), 'EMC');
  sample('hidden-layer', hiddenLayer, paper);
  const contents = add(stream(commands.join('\n')));
  const annotations = [];
  function annotation(name, box, rgb, { flags = 0, widget = false, visible = true } = {}) {
    const [x, y, width, height] = box;
    const appearance = add(stream(rect([0, 0, width, height], rgb),
      ` /Type /XObject /Subtype /Form /BBox [0 0 ${width} ${height}] /Resources << >>`));
    const subtype = widget ? '/Widget /FT /Btn /Ff 65536 /T (ButtonPreview) /P 3 0 R' : '/Stamp /Name /Approved';
    const object = add(`<< /Type /Annot /Subtype ${subtype} /Rect [${x} ${y} ${x + width} ${y + height}] /F ${flags} /AP << /N ${appearance} 0 R >> >>`);
    annotations.push(`${object} 0 R`);
    sample(name, box, visible ? rgb : paper);
    return object;
  }
  annotation('ordinary-stamp', [116, 138, 40, 30], [125, 44, 160], { flags: 4 });
  annotation('screen-only-stamp', [185, 138, 40, 30], [238, 115, 31]);
  annotation('hidden-stamp', [114, 84, 40, 30], [255, 0, 0], { flags: 2, visible: false });
  const button = annotation('static-widget', [45, 35, 40, 30], [0, 152, 78], { flags: 4, widget: true });
  objects[0] = `<< /Type /Catalog /Pages 2 0 R /OCProperties << /OCGs [${layer} 0 R] /D << /BaseState /ON /OFF [${layer} 0 R] /Order [${layer} 0 R] >> >> /AcroForm << /Fields [${button} 0 R] >> >>`;
  objects[1] = '<< /Type /Pages /Count 1 /Kids [3 0 R] >>';
  objects[2] = `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 320 240] /CropBox [30 20 270 190] /Rotate 90 /Resources << /Properties << /Hidden ${layer} 0 R >> >> /Contents ${contents} 0 R /Annots [${annotations.join(' ')}] >>`;
  return { bytes: serializePdfObjects(objects), size: [340, 480], samples };
}
