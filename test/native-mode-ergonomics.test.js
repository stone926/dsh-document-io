import assert from 'node:assert/strict';
import { mkdir, symlink, utimes, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import test, { suite } from 'node:test';
import { strToU8, zipSync } from 'fflate';
import { DEFAULT_CONFIG, effectiveDocumentReadBytes, effectiveMaxOverviewPanels, resolveConfig } from '../dist/config.js';
import { assertDocioRead } from '../dist/contracts.js';
import { projectWorkbook } from '../dist/grid.js';
import { pdfRasterRegionNote } from '../dist/pdf/pdf-native-raster-regions.js';
import { slideView } from '../dist/pptx/pptx-serializer.js';
import { isInlineTimingSignificant } from '../dist/pptx/pptx-timing-reading.js';
import { docioImageContent } from '../dist/presentation/image.js';
import { renderExportText } from '../dist/presentation/export.js';
import { planWindow } from '../dist/presentation/window.js';
import { SessionDisclosureTracker } from '../dist/host/session-disclosure.js';
import { hostHarness, makePdf, makeXlsx, sessionHostHarness } from './host-document-fixture.js';
import { pdfDocumentBytes } from './pdf-native-fixture.js';
import { suiteConcurrency } from './helpers/worker-pool.js';

function makeWideSearchXlsx() {
  const cols = [];
  for (let c = 1; c <= 23; c++) {
    const col = String.fromCharCode(64 + c);
    const val = c === 3 ? 'Everton' : c === 4 ? 'Arsenal' : c === 22 ? 'RED_CARD_V6' : c === 23 ? 'RED_CARD_W6' : `val_${col}_12345`;
    cols.push(`<c r="${col}1" t="inlineStr"><is><t>${val}</t></is></c>`);
  }
  return Buffer.from(zipSync({
    '[Content_Types].xml': strToU8(
      '<?xml version="1.0" encoding="UTF-8"?>'
      + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Default Extension="xml" ContentType="application/xml"/>'
      + '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
      + '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
      + '</Types>',
    ),
    '_rels/.rels': strToU8(
      '<?xml version="1.0" encoding="UTF-8"?>'
      + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
      + '</Relationships>',
    ),
    'xl/workbook.xml': strToU8(
      '<?xml version="1.0" encoding="UTF-8"?>'
      + '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
      + '<sheets><sheet name="EPL" sheetId="1" r:id="rId1"/></sheets></workbook>',
    ),
    'xl/_rels/workbook.xml.rels': strToU8(
      '<?xml version="1.0" encoding="UTF-8"?>'
      + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
      + '</Relationships>',
    ),
    'xl/worksheets/sheet1.xml': strToU8(
      '<?xml version="1.0" encoding="UTF-8"?>'
      + `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1">${cols.join('')}</row></sheetData></worksheet>`,
    ),
  }));
}

suite('Native mode ergonomics, host contracts, and disclosure governance', { concurrency: suiteConcurrency(3) }, () => {

test('S-01: document read, read_image, and export follow WorkingDirectoryService and emit absent fs/observed', async t => {
  const h = await hostHarness(t);
  const sub = join(h.directory, 'subproject');
  await mkdir(sub, { recursive: true });
  await writeFile(join(sub, 'sub.pdf'), await makePdf(['Subproject PDF page']));
  await writeFile(join(sub, 'notes.txt'), 'Hello from subproject!\n');

  // Switch active working directory dynamically via workingDirectory service, leaving header.cwd untouched (and even undefined)
  let activeCwd = sub;
  const wd = h.ctx.get('workingDirectory');
  wd.ensure = async () => activeCwd;
  wd.get = () => activeCwd;

  const observed = [];
  h.ctx.on('fs/observed', (target, state) => {
    observed.push({ path: target.displayPath, kind: state.kind });
  });

  // Session with header.cwd undefined must still work via workingDirectory.ensure
  const originalCwd = h.agent.session.header.cwd;
  h.agent.session.header.cwd = undefined;
  try {
    const plain = await h.call('read', { file_path: 'notes.txt' });
    assert.equal(plain.isError, false, JSON.stringify(plain.error));
    assert.match(plain.content[0].text, /Hello from subproject!/);

    const doc = await h.call('read', { file_path: 'sub.pdf' });
    assert.equal(doc.isError, false, JSON.stringify(doc.error));
    assert.match(doc.content[0].text, /Subproject PDF page/);

    const img = await h.call('read_image', { file_path: 'sub.pdf', pages: '1' });
    assert.equal(img.isError, false, JSON.stringify(img.error));

    const exp = await h.call('export', { file_path: 'sub.pdf', format: 'text' });
    assert.equal(exp.isError, false, JSON.stringify(exp.error));
    assert.ok(exp.value.file.path.startsWith(sub), `export should write into active workingDirectory: ${exp.value.file.path}`);
    assert.match(exp.content[0].text, /\.agents\/docio\/export\/sub-[0-9a-f]{12}\.txt/u);

    const missing = await h.call('read', { file_path: 'does-not-exist.pdf' });
    assert.equal(missing.isError, true);
    assert.ok(observed.some(entry => entry.kind === 'absent' && entry.path.includes('does-not-exist.pdf')));
  } finally {
    h.agent.session.header.cwd = originalCwd;
  }

  // Tool definitions declare host: 'bound' for remote execHost compatibility
  assert.equal(h.ctx.tools.get('read', h.agent).host, 'bound');
  assert.equal(h.ctx.tools.get('read_image', h.agent).host, 'bound');
});

test('S-02: 43 KB source code file reads in 1 round without XML path envelope, with plain lines continuation and offset hint', async t => {
  const h = await hostHarness(t);
  const codeLines = Array.from({ length: 900 }, (_, i) => `export const value_${i + 1} = "line_payload_${String(i + 1).padStart(4, '0')}";`);
  const content = codeLines.join('\n') + '\n';
  assert.ok(Buffer.byteLength(content) > 40_000 && Buffer.byteLength(content) < 46_000);
  await writeFile(join(h.directory, 'bundle.ts'), content);

  const whole = await h.call('read', { file_path: 'bundle.ts' });
  assert.equal(whole.isError, false, JSON.stringify(whole.error));
  assert.equal(whole.value.window.next, null, '43 KB source file must finish in 1 round under DSH 50 KiB readMaxBytes');
  assert.equal(whole.value.lines.length, 900);
  assert.doesNotMatch(whole.content[0].text, /<path>|<type>|<content>/u, 'Must not re-add DSH XML wrappers');

  // Simple pagination uses plain relative file_path and lines="N-" without opaque resume token
  const paged = await h.call('read', { file_path: 'bundle.ts', limit: 20 });
  assert.equal(paged.isError, false);
  assert.deepEqual(paged.value.window.next, { file_path: 'bundle.ts', lines: '21-', limit: 20 });
  assert.equal(paged.value.window.next.resume, undefined);

  // offset / start_line / end_line provide actionable lines= migration hints
  const badOffset = await h.call('read', { file_path: 'bundle.ts', offset: 100, limit: 50 });
  assert.equal(badOffset.isError, true);
  assert.match(badOffset.error.message, /Use lines="100-149" or lines="100-" with limit=50/);

  // Symlinked / aliased working directories (e.g. macOS /var -> /private/var or Windows 8.3 paths) keep relative replay paths
  const realDir = join(h.directory, 'real-sub');
  const aliasDir = join(h.directory, 'alias-sub');
  await mkdir(realDir, { recursive: true });
  await writeFile(join(realDir, 'bundle.ts'), content);
  await symlink(realDir, aliasDir, process.platform === 'win32' ? 'junction' : 'dir');
  const previousCwd = h.agent.session.header.cwd;
  h.agent.session.header.cwd = aliasDir;
  try {
    const aliased = await h.call('read', { file_path: 'bundle.ts', limit: 20 });
    assert.equal(aliased.isError, false, JSON.stringify(aliased.error));
    assert.deepEqual(aliased.value.window.next, { file_path: 'bundle.ts', lines: '21-', limit: 20 });
  } finally {
    h.agent.session.header.cwd = previousCwd;
  }
});

test('S-03: docio-view and docio-text share disclosure state across continuations and view switches', async t => {
  const s = await sessionHostHarness(t, { logged: true });
  const rows = Array.from({ length: 30 }, (_, i) => `<row r="${i + 1}"><c r="A${i + 1}"><v>${i + 1}</v></c><c r="B${i + 1}"><f>A${i + 1}*2</f><v>${(i + 1) * 2}</v></c></row>`).join('');
  const xlsx = Buffer.from(zipSync({
    '[Content_Types].xml': strToU8(
      '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Default Extension="xml" ContentType="application/xml"/>'
      + '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
      + '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
      + '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
      + '</Types>',
    ),
    '_rels/.rels': strToU8(
      '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
      + '</Relationships>',
    ),
    'xl/workbook.xml': strToU8(
      '<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
      + '<sheets><sheet name="Q1" sheetId="1" r:id="rId1"/><sheet name="Hidden" sheetId="2" state="hidden" r:id="rId2"/></sheets></workbook>',
    ),
    'xl/_rels/workbook.xml.rels': strToU8(
      '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
      + '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>'
      + '</Relationships>',
    ),
    'xl/worksheets/sheet1.xml': strToU8(`<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${rows}</sheetData></worksheet>`),
    'xl/worksheets/sheet2.xml': strToU8('<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>99</v></c></row></sheetData></worksheet>'),
  }));
  await writeFile(join(s.workspace, 'finance.xlsx'), xlsx);
  const agent = s.makeAgent('view-disclosure');

  const t1 = await s.execute(agent, 'read', { file_path: 'finance.xlsx', lines: '1-24', limit: 8 });
  assert.equal(t1.res.isError, false, JSON.stringify(t1.res.error));
  assert.equal(t1.res.value.kind, 'docio-view');
  assert.match(t1.text, /\(Base docio:\/\/finance\.xlsx\/versions\/1 · 2 sheets\)/u);
  assert.match(t1.text, /\(Hidden:/u);

  const t2 = await s.execute(agent, 'read', t1.res.value.window.next);
  assert.equal(t2.res.isError, false, JSON.stringify(t2.res.error));
  assert.equal(t2.res.value.documentDisclosure, 'compact');
  assert.doesNotMatch(t2.text, /\(Base /u, 'docio-view continuation must omit repeated Base header');
  assert.doesNotMatch(t2.text, /\(Hidden:/u, 'docio-view continuation must not repeat Hidden notice');

  // Switching to docio-text (lines: "25-") must recognize prior docio-view disclosure
  const t3 = await s.execute(agent, 'read', { file_path: 'finance.xlsx', lines: '25-' });
  assert.equal(t3.res.isError, false, JSON.stringify(t3.res.error));
  assert.equal(t3.res.value.kind, 'docio-text');
  assert.equal(t3.res.value.documentDisclosure, 'compact');
  assert.doesNotMatch(t3.text, /\(Hidden:/u, 'docio-text after docio-view must not re-emit Hidden notice');
  assert.doesNotMatch(t3.text, /2 sheets/u, 'docio-text after docio-view must not re-emit unit total');
});

test('S-04: in-flight parallel batch suppresses duplicate change banners and incremental event scan is O(E)', async t => {
  const s = await sessionHostHarness(t, { logged: true });
  const file = join(s.workspace, 'parallel.xlsx');
  await writeFile(file, makeXlsx({ cachedB1: '10' }));
  const agent = s.makeAgent('parallel-batch');
  await s.callTool(agent, 'read', { file_path: 'parallel.xlsx' });

  // Update file on disk to trigger version change
  await writeFile(file, makeXlsx({ cachedB1: '20' }));
  const later = new Date(Date.now() + 5000);
  await utimes(file, later, later);

  // Run two concurrent reads in one executeToolBatch
  const batch = await s.ctx.tools.execute({
    agent,
    signal: new AbortController().signal,
    log: { turn: 2, step: 1 },
    calls: [
      { id: 'c1', name: 'read', arguments: JSON.stringify({ file_path: 'parallel.xlsx', range: 'Sheet1!A1:B1' }) },
      { id: 'c2', name: 'read', arguments: JSON.stringify({ file_path: 'parallel.xlsx', range: 'Sheet2!A1' }) },
    ],
  });
  assert.equal(batch.results.length, 2);
  const texts = batch.results.map(r => r.result.content[0].text);
  const bannerCount = texts.filter(text => text.includes('(Note: The document content has changed)')).length;
  assert.equal(bannerCount, 1, `Expected change banner once per parallel batch, got ${bannerCount}`);

  // Incremental event scan verification on SessionDisclosureTracker
  const tracker = new SessionDisclosureTracker();
  let scannedEventsTotal = 0;
  const events = [];
  const messages = [];
  const fakeSession = {
    header: { id: 'inc-test' },
    get seq() { return events.length; },
    surface: { contentGeneration: 1 },
    deriveMessages: () => messages,
    snapshotEvents: (from = 0) => {
      const slice = events.slice(from);
      scannedEventsTotal += slice.length;
      return slice;
    },
  };
  const fakeAgent = { session: fakeSession };
  for (let i = 0; i < 25; i++) {
    events.push({ type: 'tool/result', data: { message: { toolCallId: `id-${i}` } } });
    messages.push({ role: 'tool', toolCallId: `id-${i}`, content: [{ type: 'text', text: 'ok' }] });
    tracker.planDisclosure(fakeAgent, 'doc.pdf', 1, 'reading.txt', { isDocumentReading: true });
  }
  assert.equal(scannedEventsTotal, 25, `Incremental event scan must be O(E)=25, got ${scannedEventsTotal}`);
});

test('S-05 & S-06 & S-07: Native schema omits cells, search delivers full wide rows, and overview works in Native mode', async t => {
  const h = await hostHarness(t, { attachmentConfig: { maxImagesPerMessage: 2 } });
  const readDef = h.ctx.tools.get('read', h.agent);
  assert.equal(readDef.parameters.properties.cells, undefined, 'Native read schema must not expose cells');
  assert.doesNotMatch(readDef.description, /groups\[line\.group\]/u);
  assert.doesNotMatch(readDef.parameters.properties.resume.description, /window\.next/u);

  const imgDef = h.ctx.tools.get('read_image', h.agent);
  assert.equal(imgDef.parameters.properties.overview.type, 'boolean');
  assert.doesNotMatch(imgDef.description, /Programs receive.*36 panels/u);

  // Native direct call passing cells: true is rejected
  await writeFile(join(h.directory, 'epl.xlsx'), makeWideSearchXlsx());
  const nativeCells = await h.call('read', { file_path: 'epl.xlsx', cells: true });
  assert.equal(nativeCells.isError, true);
  assert.equal(nativeCells.error.info.code, 'INVALID_ARGS');

  // S-06: 23-column wide row literal search returns complete row without 160-char truncation
  const searchRes = await h.call('read', { file_path: 'epl.xlsx', find: 'Arsenal' });
  assert.equal(searchRes.isError, false, JSON.stringify(searchRes.error));
  assert.match(searchRes.content[0].text, /V1="RED_CARD_V6"/u);
  assert.match(searchRes.content[0].text, /W1="RED_CARD_W6"/u);
  assert.doesNotMatch(searchRes.content[0].text, /\(excerpt: chars/u);

  // S-07: Default host recommends overview=true for >4 scanned pages; overview=true also succeeds beyond maxImagesPerMessage=2
  const defaultHost = await hostHarness(t);
  await writeFile(join(defaultHost.directory, 'scan.pdf'), pdfDocumentBytes([[], [], [], [], [], []]));
  const scanRead = await defaultHost.call('read', { file_path: 'scan.pdf' });
  assert.match(scanRead.content[0].text, /read_image\(pages="1-6", overview=true\)/u);

  await writeFile(join(h.directory, 'scan.pdf'), pdfDocumentBytes([[], [], [], [], [], []]));
  const overviewRes = await h.call('read_image', { file_path: 'scan.pdf', pages: '1-6', overview: true });
  assert.equal(overviewRes.isError, false, JSON.stringify(overviewRes.error));
  assert.equal(overviewRes.content.filter(b => b.type === 'image').length, 1);
  assert.equal(overviewRes.value.panels.length, 6);
});

test('S-08 & S-09 & S-10 & S-11: tail-snap, effective DPI disclosure, whole-day date stripping, animation/notes noise reduction', () => {
  // Config defaults follow DSH native caps
  assert.equal(DEFAULT_CONFIG.documentReadBytes, 0);
  assert.equal(DEFAULT_CONFIG.maxOverviewPanels, 0);
  assert.equal(effectiveDocumentReadBytes(resolveConfig()), 51200);
  assert.equal(effectiveMaxOverviewPanels(resolveConfig()), 2000);
  assert.equal(effectiveDocumentReadBytes(resolveConfig({ documentReadBytes: 16384 })), 16384);
  assert.equal(effectiveMaxOverviewPanels(resolveConfig({ maxOverviewPanels: 24 })), 24);

  // S-08: Tail-snap absorbs small orphan tail when explicit targetBytes < maxBytes
  const lines = Array.from({ length: 20 }, (_, i) => ({ number: i + 1, text: `row-${i + 1} ` + 'x'.repeat(80) }));
  const root = 'docio://deck.pptx/versions/1';
  const planned = planWindow({
    resourceUri: `${root}/reading.txt`,
    root,
    route: 'reading.txt',
    source: { displayPath: 'deck.pptx', format: 'pptx', mount: 'deck.pptx', locationKind: 'slide', version: 1, versionRoot: root },
    facts: { quality: 'not-verified' },
    offset: 1,
    lines,
    totalLines: lines.length,
    references: [],
    alerts: [],
    diagnosticsRoute: 'issues.txt',
  }, { targetBytes: 1500, maxBytes: 51200 });
  assert.equal(planned.window.stop, 'end');
  assert.equal(planned.lines.length, 20);

  // S-09: Downscaled image reports effective DPI and original dimensions; masked graphics avoids self-reference
  const imgBlocks = docioImageContent({
    kind: 'docio-image',
    root: 'docio://poster.pdf/versions/1',
    source: { displayPath: 'poster.pdf', format: 'pdf', mount: 'poster.pdf', locationKind: 'page', version: 1, versionRoot: 'docio://poster.pdf/versions/1' },
    dpi: 300,
    images: [{
      resourceUri: 'docio://poster.pdf/versions/1/pages/1/image.png',
      label: { format: 'pdf', unitKind: 'page', index: 1, total: 1, evidence: 'rendered page' },
      image: {
        attachmentRef: 'att_1',
        mimeType: 'image/png',
        width: 2423,
        height: 1731,
        bytes: 12345,
        originalDimensions: { width: 5834, height: 4167 },
        observation: 'attachment-normalized',
      },
    }],
    notes: [],
  });
  assert.match(imgBlocks[0].text, /2423x1731 px \(~124 effective DPI, downscaled from 5834x4167 px at 300 DPI\)/u);
  assert.equal(pdfRasterRegionNote(1, 0, 1), '[Masked graphics 1 beside text. read_image(pages="1")]');

  // S-10: Whole-day date column strips T00:00:00 even with time format; mixed timestamp column keeps it
  const wb = projectWorkbook({
    sheets: [{
      name: 'Dates',
      cells: [
        { address: 'A1', kind: 'date', value: 40040, normalizedValue: '2009-08-15T00:00:00', numberFormat: 'yyyy-mm-dd hh:mm:ss' },
        { address: 'A2', kind: 'date', value: 40041, normalizedValue: '2009-08-16T00:00:00', numberFormat: 'yyyy-mm-dd hh:mm:ss' },
        { address: 'B1', kind: 'date', value: 40040, normalizedValue: '2009-08-15T00:00:00', numberFormat: 'yyyy-mm-dd hh:mm:ss' },
        { address: 'B2', kind: 'date', value: 40040.5, normalizedValue: '2009-08-15T12:00:00', numberFormat: 'yyyy-mm-dd hh:mm:ss' },
      ],
      merges: [],
    }],
  }, {});
  const text = wb.lines.join('\n');
  assert.match(text, /A1=2009-08-15 B1=2009-08-15T00:00:00/u);
  assert.match(text, /A2=2009-08-16 B2=2009-08-15T12:00:00/u);

  // S-10: Routine entrance animations are not inline-significant, while exit/emphasis/motion are
  assert.equal(isInlineTimingSignificant({
    effects: 1,
    nodes: [
      { ordinal: 1, kind: 'par', presetClass: 'entr', role: 'clickEffect' },
      { ordinal: 2, parent: 1, kind: 'animEffect', effect: 'wipe(up)', transition: 'in', target: '2' },
    ],
  }), false);
  assert.equal(isInlineTimingSignificant({
    effects: 1,
    nodes: [
      { ordinal: 1, kind: 'par', presetClass: 'exit', role: 'clickEffect' },
      { ordinal: 2, parent: 1, kind: 'animEffect', effect: 'fade', transition: 'out', target: '2' },
    ],
  }), true);

  // S-10: Identical speaker notes collapse to [notes: identical to slide text]
  const repeated = 'Definition of normal distribution and its standard probability density function.';
  const entries = [...slideView(
    { page_no: 1, sourcePart: 'slide1' },
    [
      { self_ref: '#/texts/0', label: 'paragraph', text: repeated, content_layer: 'body', prov: [{ page_no: 1 }] },
      { self_ref: '#/texts/1', label: 'paragraph', text: repeated, content_layer: 'notes', prov: [{ page_no: 1 }] },
    ],
    new Set(),
  )];
  assert.ok(entries.some(e => e.text === '[notes: identical to slide text]'));

  // S-11: renderExportText prefers workspace-relative paths
  const renderedExport = renderExportText({
    kind: 'docio-export',
    delivery: 'file',
    root: 'docio://report.pdf/versions/1',
    source: { displayPath: '/ws/report.pdf', format: 'pdf', mount: 'report.pdf', locationKind: 'page', version: 1 },
    format: 'markdown',
    category: 'extract',
    representation: 'markdown',
    selection: { kind: 'all' },
    file: { path: '/ws/.agents/docio/export/report-a1b2c3d4e5f6.md', bytes: 100, sha256: '0'.repeat(64) },
    notes: [],
  }, 'managed', '/ws');
  assert.match(renderedExport, /to \.agents\/docio\/export\/report-a1b2c3d4e5f6\.md$/u);
});

});
