import { createHash } from 'node:crypto';
import { readFile, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { pdfProjectionPolicy } from '../dist/pdf-native-policy.js';

const hash = bytes => createHash('sha256').update(bytes).digest('hex');
export function nativePdfHealth(config = {}, fingerprint = 'native-test-1') {
  const projectionPolicy = pdfProjectionPolicy(config);
  return { pdfTextFingerprint: fingerprint, parseFingerprint: fingerprint, serializerVersion: projectionPolicy.version,
    textPolicy: { extractor: 'pdfium', method: 'FPDFText_GetText', sort: false }, projectionPolicy };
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
