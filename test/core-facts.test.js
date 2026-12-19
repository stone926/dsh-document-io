import { buildIssuesLedger } from '../dist/resource-issues.js';
import assert from 'node:assert/strict';
import test from 'node:test';
import { mkdir, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { strToU8, zipSync } from 'fflate';
import sharp from 'sharp';
import { memorySource, serviceFor, structuredWorker, withoutSourceHash, wordGraph, wordWorker } from './core-facts-fixtures.js';
import {
  clipUnits,
  distinctLeafAlerts,
  foldUnitSpans,
  mergeRanges,
  pdfUnits,
  publicAlert,
  publicReference,
  rebaseRanges,
  referenceInWindow,
  shiftRanges,
  singleUnit,
} from '../dist/reading-facts.js';
import {
  extractionAccounting,
  extractionAlert,
  gridCoverageAlert,
  readingAlertPriority,
  warningFamilyCodes,
} from '../dist/reading-semantics.js';
import { hash, parseResourceUri, ResourceRegistry } from '../dist/resource-registry.js';
import { projectWord, projectWordResource } from '../dist/word/word-projector.js';
import { nativePdfHealth, writePdfNativeFixture } from './pdf-native-worker-fixture.js';

const PUBLIC_REFERENCE_KEYS = ['kind', 'label', 'reason', 'status', 'uri'];





function boundText(leaf, reference) {
  return (reference.lines ?? []).flatMap(range => leaf.lines.slice(range.start - 1, range.end));
}

function forbidRegistryWrites(registry) {
  const { locked, aliasLocked } = registry;
  registry.locked = async () => {
    throw new Error('a repeated read took the mount lock');
  };
  registry.aliasLocked = async () => {
    throw new Error('a repeated read took the workspace alias lock');
  };
  return () => Object.assign(registry, { locked, aliasLocked });
}

async function registrationBytes(registry, state) {
  const directory = await registry.directory(state.mount);
  return {
    registry: await readFile(join(directory, 'registry.json')),
    alias: await readFile(join(registry.root, `alias-${hash(state.alias)}.json`)),
  };
}

async function assertRepeatedPathReadIsReadOnly(service, registry, args) {
  const first = await service.readResource(args);
  const state = await registry.load(first.source.mount);
  const before = await registrationBytes(registry, state);
  const restore = forbidRegistryWrites(registry);
  try {
    const again = await service.readResource(args);
    assert.deepEqual(again, first);
  } finally {
    restore();
  }
  assert.deepEqual(await registrationBytes(registry, state), before);
  return first;
}

test('line ranges, window membership and units follow their leaf lines', () => {
  const bound = { label: 'a', kind: 'data', status: 'available', uri: 'docio://d/meta/ir.json', reason: null };
  assert.equal(referenceInWindow({ ...bound, inline: true, lines: [{ start: 5, end: 7 }] }, 7, 9), true);
  assert.equal(referenceInWindow({ ...bound, inline: true, lines: [{ start: 5, end: 7 }] }, 8, 9), false);
  assert.equal(referenceInWindow({ ...bound, inline: false, scope: 'document' }, 800, 900), true);
  assert.equal(referenceInWindow({ ...bound, inline: false }, 1, 900), false);

  assert.deepEqual(shiftRanges([{ start: 2, end: 3 }], 4), [{ start: 6, end: 7 }]);
  assert.deepEqual(rebaseRanges([{ start: 8, end: 12 }, { start: 30, end: 31 }], 10, 20, 1), [{ start: 1, end: 3 }]);
  assert.deepEqual(
    mergeRanges([{ start: 9, end: 9 }, { start: 1, end: 2 }, { start: 3, end: 4 }, { start: 4, end: 6 }]),
    [{ start: 1, end: 6 }, { start: 9, end: 9 }],
  );

  const spans = foldUnitSpans([
    { unit: 1, startLine: 1, endLine: 1 },
    { unit: 1, startLine: 2, endLine: 4 },
    { unit: undefined, startLine: 5, endLine: 5 },
    { unit: 1, startLine: 6, endLine: 6 },
    { unit: 2, startLine: 7, endLine: 9 },
    { unit: undefined, startLine: 10, endLine: 12 },
  ]);
  assert.deepEqual(spans, [{ unit: 1, startLine: 1, endLine: 6 }, { unit: 2, startLine: 7, endLine: 9 }]);
  assert.deepEqual(clipUnits({ kind: 'slide', total: 5, spans }, 5, 7), {
    kind: 'slide',
    total: 5,
    spans: [{ unit: 1, startLine: 5, endLine: 6 }, { unit: 2, startLine: 7, endLine: 7 }],
  });
  assert.deepEqual(clipUnits({ kind: 'slide', total: 5, spans }, 10, 12).spans, []);
  assert.deepEqual(singleUnit('section', 3, 9, 4, 'Title'), {
    kind: 'section',
    total: 9,
    spans: [{ unit: 3, startLine: 1, endLine: 4, label: 'Title' }],
  });
  assert.deepEqual(singleUnit('slide', 3, 9, 0).spans, []);
  assert.deepEqual(pdfUnits([{ page: 4, startLine: 1, endLine: 3 }], 12), {
    kind: 'page',
    total: 12,
    spans: [{ unit: 4, startLine: 1, endLine: 3 }],
  });
});

test('leaf alerts collapse repetition and keep one alert per unit', () => {
  const alert = (unit, extra = {}) => ({
    code: 'EBOOK_EMPTY_SECTION',
    message: 'same sentence',
    severity: 'warning',
    ...(unit ? { unit: { kind: 'section', index: unit } } : {}),
    ...extra,
  });
  const other = { code: 'OTHER', message: 'other sentence', severity: 'info' };
  const distinct = distinctLeafAlerts([alert(), alert(2), other, alert(5), alert(2, { count: 3 }), other]);
  assert.deepEqual(distinct, [alert(2, { count: 3 }), alert(5), other]);
  assert.deepEqual(distinctLeafAlerts([alert(), alert()]), [alert()]);
});

test('the canonical forms of references and alerts drop the stored facts', () => {
  const stored = {
    label: 'Table 1 full grid',
    kind: 'grid',
    status: 'available',
    uri: 'docio://deck.pptx/slides/2/tables/1/reading.txt',
    reason: null,
    inline: true,
    lines: [{ start: 4, end: 4 }],
  };
  assert.deepEqual(Object.keys(publicReference(stored)).sort(), PUBLIC_REFERENCE_KEYS);
  const unavailable = { label: 'Figure 1', kind: 'image', status: 'unavailable', uri: null, reason: 'none' };
  assert.deepEqual(publicReference({ ...unavailable, inline: true }), unavailable);
  const alert = {
    code: 'TABLE_IMAGE_CELLS',
    message: 'm',
    severity: 'warning',
    unit: { kind: 'slide', index: 2 },
    impact: 'deferred-visual',
    count: 2,
    lines: [{ start: 1, end: 1 }],
    params: { rows: 2 },
  };
  assert.deepEqual(publicAlert(alert), { code: 'TABLE_IMAGE_CELLS', message: 'm', severity: 'warning' });
});

test('boilerplate extraction warnings receive stable codes, counts and units', () => {
  const compat = 'PPTX reading normalized 3 AlternateContent branch(es) and 12 Office Math object(s) '
    + '(2 partial math conversion(s)), and detected 1 grouped text table(s).';
  const cases = [
    ['Coverage includes extracted parser content layers; source completeness is not guaranteed.', 'COVERAGE_LAYERS'],
    ['Implicit Office subprocess conversion is disabled; page rendering is required.', 'OFFICE_SUBPROCESS_DISABLED'],
    [compat, 'PPTX_COMPAT_NORMALIZED', { alternateContent: 3, officeMath: 12, partialMath: 2, groupedTables: 1 }],
    ['PPTX AlternateContent normalization failed; the original package was used.', 'PPTX_COMPAT_FAILED'],
    ['Formula caches are saved results with unverified freshness; no recalculation.', 'WORKBOOK_CACHE_UNVERIFIED'],
    ['Normalized artifact caches have unverified freshness; no explicit recalculation.', 'WORKBOOK_CACHE_UNVERIFIED'],
    ['Charts, images, pivots and exact display formatting are not interpreted.', 'WORKBOOK_OBJECTS_UNINTERPRETED'],
    ['OCR is disabled; scanned image text is not covered.', 'OCR_DISABLED'],
    ['No structural text was extracted; quality is unknown.', 'NO_STRUCTURAL_TEXT'],
    ['Embedded objects are not interpreted by structural extraction.', 'EMBEDDED_OBJECTS_UNINTERPRETED'],
    ['Merged table cells use explicit row/column/span representation.', 'TABLE_MERGED_CELLS_EXPLICIT'],
    ['DOCX inline objects have a source coverage audit; markers follow.', 'DOCX_INLINE_AUDIT'],
    ['PDF serial table(s) were rebuilt from PDFium character rows because rows were malformed: table 1 (2x2).',
      'PDF_TABLE_REBUILT'],
    ['PDF formula-like text is emitted as character-layer text, not LaTeX.', 'PDF_FORMULA_TEXT_ONLY'],
    ['Presentation lists 90 source slides; the first 80 are recorded in source order and 10 are omitted by the budget.',
      'PRESENTATION_SLIDES_TRUNCATED', { sourceSlides: 90, recordedSlides: 80, omittedSlides: 10 }],
    ['Presentation source slide metadata could not be read; mapping is unavailable.',
      'PRESENTATION_SLIDE_MAP_UNAVAILABLE'],
    ['CFB parser recovered from a metadata defect: synthetic.', 'CFB_METADATA_RECOVERED'],
    ['The conversion copy adds 512 proven-unused CFB tail padding byte(s); streams remain unchanged.',
      'CFB_TAIL_PADDED', { paddingBytes: 512 }],
    ['Discarded 2 of 5 prepared picture artifact(s); first reason code x.', 'PICTURES_DISCARDED', { discarded: 2 }],
    ['Discarded 4 picture preparation(s); first reason code x.', 'PICTURES_DISCARDED', { discarded: 4 }],
    ['A sentence that no family knows.', 'EXTRACTION_COVERAGE'],
  ];
  for (const [message, code, params] of cases) {
    const alert = extractionAlert(message);
    assert.equal(alert.code, code, message);
    assert.equal(alert.message, message);
    assert.equal(alert.severity, 'warning');
    assert.deepEqual(alert.params, params, message);
    assert.ok(warningFamilyCodes().includes(code), code);
  }
  assert.equal(gridCoverageAlert('Normalization stored style-only blank cell records outside the extent.').code,
    'NORMALIZED_STYLE_BLANKS');
  const follower = gridCoverageAlert('Stored merged follower content remains in cell audit; 4 stored values are omitted from the reading.');
  assert.equal(follower.code, 'GRID_MERGED_FOLLOWERS');
  assert.deepEqual(follower.params, { followers: 4 });
  assert.equal(gridCoverageAlert('Another grid sentence.').code, 'GRID_COVERAGE');
  assert.ok(warningFamilyCodes().includes('GRID_COVERAGE'));
});

test('coded extraction warnings carry their slide or page as a unit and keep their message', () => {
  const symbol = extractionAlert('SYMBOL_PUA_UNMAPPED: ' + JSON.stringify({
    slide: 4,
    message: 'Unmapped font symbol',
    characterCount: 3,
    codePoints: ['U+F077'],
  }));
  assert.equal(
    symbol.message,
    'Slide 4: Unmapped font symbol (3 characters); U+F077',
  );
  assert.deepEqual(symbol.unit, { kind: 'slide', index: 4 });
  assert.equal(symbol.count, 3);
  assert.equal(symbol.impact, 'degraded');

  const geometry = extractionAlert('TABLE_GEOMETRY_UNVERIFIED: slide 20 shape 7 matches multiple parser tables.');
  assert.equal(geometry.code, 'TABLE_GEOMETRY_UNVERIFIED');
  assert.equal(geometry.message, 'Slide 20: shape 7 matches multiple parser tables.');
  assert.deepEqual(geometry.unit, { kind: 'slide', index: 20 });

  const part = extractionAlert('TABLE_GEOMETRY_UNVERIFIED: ppt/slides/slide3.xml#shape-2/table has no unique table.');
  assert.equal(part.unit, undefined);

  assert.deepEqual(extractionAlert('Slide 6: a plain sentence about one slide.').unit, { kind: 'slide', index: 6 });
  assert.deepEqual(extractionAlert('Physical page 9: a plain sentence.').unit, { kind: 'page', index: 9 });
  assert.equal(extractionAlert('Slide 0: not a slide number.').unit, undefined);

  const ebook = extractionAlert('EBOOK_IMAGE_UNAVAILABLE: 3 image occurrence(s) have no image resource.');
  assert.equal(ebook.code, 'EBOOK_IMAGE_UNAVAILABLE');
  assert.equal(ebook.count, 3);
  assert.equal(extractionAlert('EBOOK_FORMULA_UNVERIFIED: Formula text is retained.').impact, 'degraded');
  assert.equal(extractionAlert('EBOOK_IMAGE_PIXELS_DEFERRED: Pixels are linked.').severity, 'info');
});

test('an undecoded equation object is a degraded slide alert', () => {
  const warning = 'MATH_OBJECT_NOT_DECODED: ' + JSON.stringify({
    code: 'MATH_OBJECT_NOT_DECODED',
    severity: 'warning',
    slide: 11,
    sourceIds: ['ppt/slides/slide11.xml:oleObject:0', 'ppt/slides/slide11.xml:oleObject:1'],
    objectCount: 2,
    message: 'Embedded equation objects have no decoded text and no usable preview picture.',
  });
  const alert = extractionAlert(warning);
  assert.equal(alert.code, 'MATH_OBJECT_NOT_DECODED');
  assert.equal(alert.impact, 'degraded');
  assert.deepEqual(alert.unit, { kind: 'slide', index: 11 });
  assert.equal(alert.count, 2);
  const boilerplate = extractionAlert('Coverage includes extracted parser content layers; nothing is guaranteed.');
  assert.ok(readingAlertPriority(alert) < readingAlertPriority(boilerplate));
  const accounting = extractionAccounting([boilerplate, alert], 0, 'source slide 11', 'docio://d/a', 'docio://d/b');
  assert.ok(accounting.readingImpact.degraded >= 1);
  assert.equal(accounting.semanticQuality, 'known-loss');
});

test('a docio URI percent-encodes sub-delimiters and both spellings resolve to one mount', async t => {
  const workspace = await mkdtemp(join(tmpdir(), 'docio-core-facts-uri-'));
  t.after(() => rm(workspace, { recursive: true, force: true }));
  const registry = new ResourceRegistry(workspace);
  const mount = 'r_0123456789abcdef01234567';
  const alias = "plan (v2)! it's *final*.xlsx";
  registry.aliases.set(mount, alias);
  const uri = registry.uri(mount, 'sheets/1/reading.txt');
  assert.doesNotMatch(uri, /[!'()*\s]/);
  assert.match(uri, /%28v2%29%21%20it%27s%20%2Afinal%2A\.xlsx\//);
  const parsedUri = parseResourceUri(uri);
  assert.deepEqual({ mount: parsedUri.mount, route: parsedUri.route }, { mount: alias, route: 'sheets/1/reading.txt' });
  const unencoded = uri.replaceAll('%28', '(').replaceAll('%29', ')').replaceAll('%21', '!')
    .replaceAll('%27', "'").replaceAll('%2A', '*');
  assert.notEqual(unencoded, uri);
  assert.deepEqual(parseResourceUri(unencoded), parsedUri);
  registry.aliases.set(mount, '文档 一.pdf');
  assert.equal(registry.uri(mount, 'reading.txt'), 'docio://文档%20一.pdf/reading.txt');
});

function cell(row, column, text) {
  return { start_row_offset_idx: row, start_col_offset_idx: column, row_span: 1, col_span: 1, text };
}


function presentationFixture() {
  const wide = label => `${label} ${'wide cell words '.repeat(9)}end`;
  const cells = [cell(0, 0, wide('A')), cell(0, 1, wide('B')), cell(1, 0, wide('C')), cell(1, 1, wide('D'))];
  const data = { num_rows: 2, num_cols: 2, table_cells: cells };
  const table = { self_ref: '#/tables/0', prov: [{ page_no: 2 }], data };
  const raw = {
    schema: 'presentation-structure',
    pages: { 1: {}, 2: {}, 3: {}, 4: {} },
    tables: [table],
    texts: [{ self_ref: '#/texts/0', text: 'Opening text', prov: [{ page_no: 1 }] }],
    pictures: [{ self_ref: '#/pictures/0', prov: [{ page_no: 3 }] }],
  };
  const lines = [
    '[Slide 1]',
    'Opening text',
    '[Slide 2]',
    '[Table #/tables/0]',
    'worker table row',
    '[Slide 3]',
    '[Figure #/pictures/0]',
    '[Slide 4]',
    '[no extracted text; view="image" page=4]',
  ];
  const block = (startLine, endLine, blockId, page, extra = {}) =>
    ({ startLine, endLine, blockId, locations: [{ page }], ...extra });
  const marker = { label: 'slide_marker', generated: true };
  const blocks = [
    block(1, 1, 'slide:1:marker', 1, marker),
    block(2, 2, '#/texts/0', 1),
    block(3, 3, 'slide:2:marker', 2, marker),
    block(4, 5, '#/tables/0', 2, { label: 'table' }),
    block(6, 6, 'slide:3:marker', 3, marker),
    block(7, 7, '#/pictures/0', 3, { label: 'picture' }),
    block(8, 8, 'slide:4:marker', 4, marker),
    block(9, 9, 'slide:4:no-extracted-text', 4, { label: 'slide_notice', generated: true }),
  ];
  const equations = { slide: 3, objectCount: 2, message: 'Equation objects are not decoded.' };
  const warnings = [
    'Coverage includes extracted parser content layers; source completeness is not guaranteed.',
    'TABLE_GEOMETRY_UNVERIFIED: slide 2 shape 4 matches multiple parser tables; association was deferred.',
    `MATH_OBJECT_NOT_DECODED: ${JSON.stringify(equations)}`,
  ];
  const pictureManifest = [{ pictureIndex: 0, evidenceKind: 'embedded-asset', artifact: 'picture-00000.png', mimeType: 'image/png', width: 1, height: 1 }];
  return { raw, lines, blocks, warnings, pictureManifest };
}

test('a presentation reading stores slide units, line-bound references and unit alerts', async t => {
  const fixture = presentationFixture();
  const worker = structuredWorker({ ...fixture, format: 'pptx', pageCount: 4 });
  const { service, registry } = await serviceFor(t, worker, { readMaxLineLength: 100 });
  const source = memorySource('deck.pptx', 'synthetic presentation bytes');
  const args = { source, format: 'pptx' };
  const whole = await service.readResource({ ...args, limit: 200 });
  assert.equal(whole.source.version, 1);

  const state = await registry.load(whole.source.mount);
  const leaf = state.resources['reading.txt'];
  assert.equal(state.journal.sealed, true);
  assert.deepEqual(state.journal.lines, []);
  const parsedWhole = parseResourceUri(whole.resourceUri);
  assert.deepEqual({ mount: parsedWhole.mount, route: parsedWhole.route, version: parsedWhole.version }, { mount: state.alias, route: 'reading.txt', version: 1 });
  const lineOf = text => leaf.lines.findIndex(line => line.startsWith(text)) + 1;
  const slide = number => lineOf(`[Slide ${number}]`);
  const wrapped = leaf.lines.findIndex(line => /^r1c\d+=/.test(line)) + 1;
  assert.ok(wrapped > slide(2) && wrapped < slide(3));
  assert.equal(slide(2), 3);
  assert.deepEqual(leaf.units, {
    kind: 'slide',
    total: 4,
    spans: [
      { unit: 1, startLine: 1, endLine: slide(2) - 1 },
      { unit: 2, startLine: slide(2), endLine: slide(3) - 1 },
      { unit: 3, startLine: slide(3), endLine: slide(4) - 1 },
      { unit: 4, startLine: slide(4), endLine: slide(4) + 1 },
    ],
  });
  assert.equal(leaf.lines.length, slide(4) + 1);

  const references = Object.fromEntries(leaf.references.map(reference => [reference.label, reference]));
  const tableLine = lineOf('[table ');
  const figureLine = lineOf('[figure: ');
  assert.deepEqual(references['Table 1 full grid'].lines, [{ start: tableLine, end: tableLine }]);
  assert.deepEqual(references['Figure 1'].lines, [{ start: figureLine, end: figureLine }]);
  assert.equal(references['Figure 1'].status, 'unavailable');
  assert.equal(references['Figure 1'].reason, 'picture-artifact-unavailable');
  assert.ok(state.resources['meta/slides/3/figures/1/record.json']);
  assert.ok(!references['Figure 1 provenance']);
  for (const reference of leaf.references) {
    assert.equal(reference.lines.length, 1, reference.label);
    assert.equal(reference.scope, undefined);
    if (reference.inline && reference.uri) {
      assert.ok(boundText(leaf, reference).join('\n').includes(parseResourceUri(reference.uri).route.replace(/\/reading\.txt$/u, '')), reference.label);
    } else if (!reference.inline) {
      assert.ok(reference.role === 'evidence' || reference.role === undefined, reference.label);
    }
  }

  const alerts = Object.fromEntries(leaf.alerts.map(alert => [alert.code, alert]));
  assert.deepEqual(alerts.TABLE_GEOMETRY_UNVERIFIED.unit, { kind: 'slide', index: 2 });
  assert.deepEqual(alerts.MATH_OBJECT_NOT_DECODED.unit, { kind: 'slide', index: 3 });
  assert.equal(alerts.MATH_OBJECT_NOT_DECODED.count, 2);
  assert.deepEqual(alerts.PICTURES_DISCARDED.params, { discarded: 1 });
  assert.equal(alerts.COVERAGE_LAYERS.unit, undefined);
  assert.ok(leaf.sourceAccounting.readingImpact.degraded >= 1);
  assert.equal(whole.facts.quality, 'known-loss');
  assert.deepEqual(whole.alerts.map(alert => alert.code).sort(),
    [...leaf.alerts.map(alert => alert.code), 'TABLE_COORDINATE_LEGEND'].sort());
  const notation = whole.alerts.find(alert => alert.code === 'TABLE_COORDINATE_LEGEND');
  assert.equal(notation.lines[0].start, wrapped);
  assert.deepEqual(whole.units, { ...leaf.units, exact: false });

  const figureWindow = await service.readResource({ ...args, offset: slide(3), limit: 2 });
  const figureLabels = ['Figure 1'];
  assert.deepEqual(figureWindow.references.map(reference => reference.label), figureLabels);
  assert.deepEqual(figureWindow.units.spans, [{ unit: 3, startLine: slide(3), endLine: slide(4) - 1 }]);
  const openingWindow = await service.readResource({ ...args, offset: 1, limit: 2 });
  assert.deepEqual(openingWindow.references, []);
  assert.equal(openingWindow.resourceUri, whole.resourceUri);

  const second = await service.readResource({ ...args, page: 2 });
  const slides = (await registry.load(whole.source.mount)).resources;
  const secondLeaf = slides['slides/2/reading.txt'];
  assert.deepEqual(secondLeaf.references.map(reference => [reference.label, reference.lines]), [
    ['Table 1 full grid', [{ start: 2, end: 2 }]],
  ]);
  assert.equal(secondLeaf.lines[1], leaf.lines[tableLine - 1]);
  assert.deepEqual(secondLeaf.units, {
    kind: 'slide',
    total: 4,
    spans: [{ unit: 2, startLine: 1, endLine: secondLeaf.lines.length }],
  });
  assert.ok(secondLeaf.alerts.some(alert => alert.code === 'TABLE_GEOMETRY_UNVERIFIED'));
  assert.ok(!secondLeaf.alerts.some(alert => alert.code === 'MATH_OBJECT_NOT_DECODED'));
  const parsedSecond = parseResourceUri(second.resourceUri);
  assert.deepEqual({ mount: parsedSecond.mount, route: parsedSecond.route, version: parsedSecond.version }, { mount: state.alias, route: 'slides/2/reading.txt', version: 1 });

  const third = await service.readResource({ ...args, page: 3 });
  const thirdLeaf = (await registry.load(whole.source.mount)).resources['slides/3/reading.txt'];
  assert.deepEqual(third.references.map(reference => reference.label), figureLabels);
  assert.deepEqual(thirdLeaf.references.map(reference => reference.lines), [[{ start: 2, end: 2 }]]);
  assert.ok(thirdLeaf.alerts.some(alert => alert.code === 'MATH_OBJECT_NOT_DECODED'));
  assert.ok(!thirdLeaf.alerts.some(alert => alert.code === 'TABLE_GEOMETRY_UNVERIFIED'));
  assert.ok(thirdLeaf.sourceAccounting.readingImpact.degraded >= 1);

  const first = await service.readResource({ ...args, page: 1 });
  assert.deepEqual(first.references, []);
  assert.deepEqual(first.units.spans.map(span => span.unit), [1]);

  const tableLeaf = slides['slides/2/tables/1/reading.txt'];
  const sourceTable = slides['meta/slides/2/tables/1/record.json'].raw;
  assert.equal(tableLeaf.lines.length, 4);
  for (const line of tableLeaf.lines) assert.match(line, /r[12]c[12]=.*meta\/slides\/2\/tables\/1\/record\.json\]/);
  assert.deepEqual(sourceTable.data.table_cells.map(cell => cell.text),
    fixture.raw.tables[0].data.table_cells.map(cell => cell.text));
});

test('a numbered presentation reading continues across source changes', async t => {
  const fixture = presentationFixture();
  const worker = structuredWorker({ ...fixture, format: 'pptx', pageCount: 4 });
  const { service } = await serviceFor(t, worker, { readMaxLineLength: 100 });
  const source = memorySource('deck.pptx', 'synthetic presentation bytes');
  const args = { source, format: 'pptx' };
  const first = await service.readResource({ ...args, limit: 2 });
  assert.deepEqual(first.lines.map(line => line.number), [1, 2]);
  assert.equal(first.source.version, 1);

  const continuation = { offset: 3, limit: 2 };
  const byPath = await service.readResource({ ...args, ...continuation });
  const byUri = await service.readResource({ ...args, resourceUri: first.resourceUri, ...continuation });
  assert.deepEqual(byPath, byUri);
  assert.equal(byPath.resourceUri, first.resourceUri);

  source.replace('changed presentation bytes');
  const fresh = await service.readResource({ ...args, limit: 2 });
  assert.equal(fresh.source.version, 2);
  assert.notEqual(fresh.resourceUri, first.resourceUri);
  const historical = await service.readResource({ ...args, resourceUri: first.resourceUri, ...continuation });
  assert.deepEqual(historical, withoutSourceHash(byUri));
});

test('a repeated presentation path read takes no lock and rewrites no registry file', async t => {
  const fixture = presentationFixture();
  const worker = structuredWorker({ ...fixture, format: 'pptx', pageCount: 4 });
  const { service, registry } = await serviceFor(t, worker, { readMaxLineLength: 100 });
  const args = { source: memorySource('deck.pptx', 'synthetic presentation bytes'), format: 'pptx', limit: 3 };
  await assertRepeatedPathReadIsReadOnly(service, registry, args);
  assert.equal(worker.calls.filter(op => op === 'parse').length, 1);
});

function workbookFixture() {
  const cached = { status: 'present', kind: 'number', value: '20' };
  const formula = { address: 'B1', kind: 'formula', formula: '=A1*2', cached };
  const sheet = (name, order, cells, extra = {}) =>
    ({ name, order, state: 'visible', expanded: true, merges: [], cells, ...extra });
  return {
    dateSystem: '1900',
    valueOrigin: 'source-file',
    sheets: [
      sheet('Data', 1, [{ address: 'A1', kind: 'number', value: '10' }, formula]),
      sheet('Notes', 2, [{ address: 'A1', kind: 'string', value: 'note' }]),
      sheet('Hidden', 3, [], { state: 'hidden', expanded: false }),
    ],
  };
}

test('a workbook freezes sheet records and reads detail leaves on demand', async t => {
  const raw = workbookFixture();
  const worker = structuredWorker({ raw, format: 'xlsx', lines: ['placeholder'], blocks: [] });
  const { service, registry } = await serviceFor(t, worker);
  const args = { source: memorySource('book (1).xlsx', 'synthetic workbook bytes'), format: 'xlsx' };
  const whole = await assertRepeatedPathReadIsReadOnly(service, registry, { ...args, limit: 400 });
  assert.equal(whole.source.version, 1);
  assert.equal(whole.resourceUri, 'docio://book%20%281%29.xlsx/versions/1/reading.txt');

  const state = await registry.load(whole.source.mount);
  const leaf = state.resources['reading.txt'];
  const sheetLine = name => leaf.lines.findIndex(line => line.startsWith('[Sheet ') && line.includes(JSON.stringify(name))) + 1;
  assert.equal(sheetLine('Data'), 2, 'only the unread inventory precedes the first sheet');
  assert.equal(leaf.units.kind, 'sheet');
  assert.equal(leaf.units.total, 3);
  assert.deepEqual(leaf.units.spans.map(span => [span.unit, span.label, span.startLine]), [
    [1, 'Data', sheetLine('Data')], [2, 'Notes', sheetLine('Notes')],
  ]);
  assert.equal(leaf.units.spans[0].endLine, sheetLine('Notes') - 1);
  assert.deepEqual(whole.units, { ...leaf.units, exact: false });
  assert.ok(leaf.lines.some(line => line.includes('3 "Hidden" hidden')));
  assert.match(leaf.workbookEvidence.metadata, /^[a-f0-9]{64}\.json$/u);
  assert.equal(leaf.workbookEvidence.sheets.length, 3);
  assert.equal(leaf.raw, undefined);
  assert.equal(state.resources['formula-details.txt'], undefined);
  assert.equal(state.resources['meta/sheets/1/cells/A1.json'], undefined);
  assert.equal(state.resources['meta/sheets/1/ranges/A1:A1/report.json'], undefined);
  const cell = await service.readResource({ ...args, resourceUri: registry.uri(state.mount, 'meta/sheets/1/cells/A1.json') });
  assert.equal(JSON.parse(cell.lines.map(line => line.text).join('\n')).address, 'A1');
  const data = await service.readResource({ ...args, resourceUri: registry.uri(state.mount, 'meta/sheets/1/ranges/A1:A1/report.json') });
  assert.deepEqual(JSON.parse(data.lines.map(line => line.text).join('\n')).workbook.sheets[0].cells.map(item => item.address), ['A1']);
  const sheetUri = registry.uri(state.mount, 'sheets/2/reading.txt');
  const worksheet = await service.readResource({ ...args, resourceUri: sheetUri });
  assert.equal(worksheet.root, whole.root);
  const sheetLeaf = (await registry.load(whole.source.mount)).resources['sheets/2/reading.txt'];
  assert.deepEqual(sheetLeaf.workbookEvidence.selection, { sheet: 'Notes' });
  assert.equal(sheetLeaf.workbookEvidence.sheets.length, 3);
  assert.equal(state.resources['sheets/2/grid.txt'], undefined);
  const [sheetSpan] = sheetLeaf.units.spans;
  assert.deepEqual([sheetLeaf.units.total, sheetSpan.unit, sheetSpan.label], [3, 2, 'Notes']);
  assert.ok(sheetLeaf.lines[sheetSpan.startLine - 1].startsWith('[Sheet 2/3 "Notes"'));
  assert.equal(sheetSpan.endLine, sheetLeaf.lines.length);
  assert.equal(state.resources['sheets/3/reading.txt'], undefined);
  const exported = await service.exportResource({ ...args, exportFormat: 'json',
    resourceUri: sheetUri });
  const dataFile = exported.mainFiles.find(file => file.name === exported.main);
  assert.equal(dataFile.data.toString('utf8'), JSON.stringify({ ...raw, selection: { sheet: 'Notes' }, sheets: [raw.sheets[1]] }));
});

async function ebookFixture() {
  const png = await sharp({ create: { width: 3, height: 5, channels: 3, background: 'red' } }).png().toBuffer();
  const other = await sharp({ create: { width: 4, height: 4, channels: 3, background: 'blue' } }).png().toBuffer();
  const chapters = [
    '<h1>Opening</h1><p>First paragraph <a href="3.xhtml#target">jump ahead</a></p>'
      + '<p><img src="one.png" alt="single"/></p><p><img src="two.png" alt="twice"/></p>'
      + '<p><img src="two.png" alt="again"/></p>',
    '',
    '<h1>Closing</h1><p id="target">Target paragraph</p><script>synthetic()</script><iframe src="x"></iframe>'
      + '<math><mi>x</mi></math>',
  ];
  const items = chapters.map((_, index) =>
    `<item id="c${index + 1}" href="${index + 1}.xhtml" media-type="application/xhtml+xml"/>`).join('');
  const spine = chapters.map((_, index) => `<itemref idref="c${index + 1}"/>`).join('');
  const container = '<container><rootfiles><rootfile full-path="OPS/book.opf" '
    + 'media-type="application/oebps-package+xml"/></rootfiles></container>';
  const opf = `<package version="3.0"><metadata><title>Facts</title></metadata><manifest>${items}`
    + '<item id="i1" href="one.png" media-type="image/png"/><item id="i2" href="two.png" media-type="image/png"/>'
    + `</manifest><spine>${spine}</spine></package>`;
  const files = {
    mimetype: [strToU8('application/epub+zip'), { level: 0 }],
    'META-INF/container.xml': strToU8(container),
    'OPS/book.opf': strToU8(opf),
    'OPS/one.png': png,
    'OPS/two.png': other,
  };
  for (const [index, html] of chapters.entries()) {
    const body = `<html xmlns="http://www.w3.org/1999/xhtml"><head><title>Chapter ${index + 1}</title></head>`
      + `<body>${html}</body></html>`;
    files[`OPS/${index + 1}.xhtml`] = strToU8(body);
  }
  return Buffer.from(zipSync(files));
}

test('a book reading stores section units, section alerts and occurrence-bound references', async t => {
  const worker = {
    request: async () => {
      throw new Error('Unexpected Office worker request from ebook reading');
    },
    dispose: async () => {},
  };
  const { service, registry } = await serviceFor(t, worker, { parseTimeoutMs: 30000 });
  const args = { source: memorySource('facts.epub', await ebookFixture()), format: 'epub' };
  const whole = await assertRepeatedPathReadIsReadOnly(service, registry, { ...args, limit: 400 });
  assert.equal(whole.source.version, 1);

  const state = await registry.load(whole.source.mount);
  const leaf = await service.resources.materializeEbookText(state, state.resources['reading.txt'], false);
  const lineOf = text => leaf.lines.findIndex(line => line.includes(text)) + 1;
  assert.equal(leaf.units.kind, 'section');
  assert.equal(leaf.units.total, 3);
  assert.deepEqual(leaf.units.spans.map(span => span.unit), [1, 3], 'a section without lines has no span');
  assert.equal(leaf.units.spans[0].startLine, 1);
  assert.equal(leaf.units.spans[1].startLine, leaf.units.spans[0].endLine + 1);
  assert.equal(leaf.units.spans[1].startLine, lineOf('Closing'));
  assert.equal(leaf.units.spans[1].endLine, lineOf('[formula:'));
  assert.ok(leaf.units.spans.every(span => typeof span.label === 'string'));
  assert.deepEqual(whole.units, { ...leaf.units, exact: false });

  const alerts = code => leaf.alerts.filter(alert => alert.code === code);
  assert.deepEqual(alerts('EBOOK_EMPTY_SECTION').map(alert => alert.unit), [{ kind: 'section', index: 2 }]);
  const active = alerts('EBOOK_ACTIVE_CONTENT_OMITTED');
  assert.deepEqual(active.map(alert => alert.unit), [{ kind: 'section', index: 3 }]);
  assert.deepEqual(active[0].params, { elements: 'iframe,script', scriptOnly: false });
  assert.equal(active[0].impact, 'degraded');
  assert.deepEqual(alerts('EBOOK_FORMULA_UNVERIFIED').map(alert => alert.unit), [{ kind: 'section', index: 3 }]);
  assert.equal(alerts('EBOOK_IMAGE_PIXELS_DEFERRED')[0].unit, undefined);
  assert.deepEqual(whole.alerts.map(alert => alert.code).sort(), leaf.alerts.map(alert => alert.code).sort());

  const images = leaf.references.filter(reference => reference.kind === 'image');
  const single = images.find(reference => reference.label === 'Image: single');
  for (const [i, alt] of ['single', 'twice', 'again'].entries()) {
    const image = images.find(reference => reference.label === 'Image: ' + alt);
    const number = i + 1;
    const route = `figures/${number}/image.png`;
    assert.equal(image.inline, true);
    assert.equal(image.uri, registry.uri(state.mount, route));
    assert.equal(whole.references.find(reference => reference.label === image.label).uri, `${whole.root}/${route}`);
    const line = lineOf(`[figure ${route.slice(0, -'/image.png'.length)}; alt="${alt}"]`);
    assert.ok(line > 0);
    assert.deepEqual(image.lines, [{ start: line, end: line }]);
  }
  const secondImage = state.resources['figures/2/image.png'];
  const thirdImage = state.resources['figures/3/image.png'];
  assert.equal(secondImage.digest, thirdImage.digest, 'occurrence routes share the content-addressed image recipe');
  assert.ok(leaf.references.every(reference => reference.role !== 'navigation'));

  const closing = await service.readResource({ ...args, offset: lineOf('Closing'), limit: 1 });
  assert.deepEqual(closing.references, []);
  assert.deepEqual(closing.units.spans.map(span => span.unit), [3]);

  const uri = route => whole.resourceUri.replace(/reading\.txt$/, route);
  const third = await service.readResource({ ...args, resourceUri: uri('sections/3/reading.txt') });
  assert.equal(third.source.version, whole.source.version);
  assert.deepEqual(third.units.spans.map(span => [span.unit, span.startLine]), [[3, 1]]);
  assert.equal(third.units.total, 3);
  assert.deepEqual(third.part, { kind: 'section', index: 3, total: 3, label: third.units.spans[0].label });
  const unitOf = (window, code) => window.alerts.find(alert => alert.code === code).unit;
  assert.deepEqual(unitOf(third, 'EBOOK_ACTIVE_CONTENT_OMITTED'), { kind: 'section', index: 3 });
  assert.deepEqual(unitOf(third, 'EBOOK_EMPTY_SECTION'), { kind: 'section', index: 2 });
  const first = await service.readResource({ ...args, resourceUri: uri('sections/1/reading.txt') });
  assert.deepEqual(unitOf(first, 'EBOOK_ACTIVE_CONTENT_OMITTED'), { kind: 'section', index: 3 });
  const codes = window => window.alerts.map(alert => alert.code).sort();
  assert.deepEqual(codes(first), codes(third));
  const sectionImage = first.references.find(reference => reference.label === 'Image: single');
  assert.deepEqual(sectionImage.lines, single.lines, 'the first section starts at the first line of the book');
  const evidence = await service.readResource({ ...args, resourceUri: uri('meta/sections/1/report.json'), limit: 1 });
  assert.ok(evidence.lines.length);
  assert.ok(first.lines.every(line => !line.text.includes('[Section source and style evidence]')));

  const next = await service.readResource({ ...args, resourceUri: whole.resourceUri, offset: 2, limit: 1 });
  assert.equal(next.resourceUri, whole.resourceUri);
});

function pdfWorker(texts, failure) {
  return {
    async request(op, data) {
      if (op === 'health') {
        return { ...nativePdfHealth(data.config), renderFingerprint: 'facts-test' };
      }
      if (op === 'inspect') {
        return { pageCount: texts.length, warnings: [] };
      }
      if (op === 'pdf_text_document' || op === 'pdf_text_page') {
        if (failure) {
          throw failure();
        }
        return writePdfNativeFixture(data, { texts });
      }
      throw new Error(`unexpected worker operation ${op}`);
    },
    async dispose() {},
  };
}

test('a PDF reading presents page spans as units and binds alerts and page images to pages', async t => {
  const texts = ['First page\nsecond line\n', '', 'Third page\n'];
  const { service, registry } = await serviceFor(t, pdfWorker(texts));
  const args = { source: memorySource('paper.pdf', '%PDF-core-facts'), format: 'pdf' };
  const whole = await assertRepeatedPathReadIsReadOnly(service, registry, args);
  assert.equal(whole.source.version, 1);
  assert.deepEqual(whole.units, {
    kind: 'page',
    total: 3,
    exact: true,
    spans: [
      { unit: 1, startLine: 1, endLine: 3 },
      { unit: 2, startLine: 4, endLine: 5 },
      { unit: 3, startLine: 6, endLine: 7 },
    ],
  });
  assert.equal(whole.facts.pagesWithoutText, 1);
  const pageAlert = whole.alerts.find(alert => alert.code === 'PDF_NO_NATIVE_TEXT');
  assert.deepEqual(pageAlert.unit, { kind: 'page', index: 2 });
  assert.match(pageAlert.message, /^Physical page 2: /);

  const stored = Object.fromEntries(whole.references.map(reference => [reference.label, reference]));
  const sidecars = ['PDF page index', 'PDF issue ledger', 'Reading source map', 'Original native text', 'Whole PDF text diagnostics'];
  for (const label of sidecars) {
    assert.deepEqual([stored[label].inline, stored[label].scope, stored[label].lines], [false, 'document', undefined]);
  }
  assert.deepEqual([stored['Physical page 2 image'].inline, stored['Physical page 2 image'].lines], [
    true,
    [{ start: 4, end: 5 }],
  ]);

  const tail = await service.readResource({ ...args, offset: 6 });
  assert.deepEqual(tail.units.spans, [{ unit: 3, startLine: 6, endLine: 7 }]);
  assert.ok(tail.references.some(reference => reference.label === 'Physical page 3 image'));
  assert.ok(!tail.references.some(reference => reference.label === 'Physical page 1 image'));
  assert.ok(tail.references.some(reference => reference.label === 'PDF page index'));

  const page = await service.readResource({ ...args, page: 2 });
  assert.deepEqual(page.lines.map(line => line.text), ['[page 2]', '[visual-only page]']);
  assert.deepEqual(page.units, { kind: 'page', total: 3, exact: true, spans: [{ unit: 2, startLine: 1, endLine: 2 }] });
  assert.deepEqual(page.part, { kind: 'page', index: 2, total: 3 });
  assert.deepEqual(page.alerts.map(alert => alert.unit), [{ kind: 'page', index: 2 }]);
  const pageImage = page.references.find(reference => reference.kind === 'image');
  assert.deepEqual([pageImage.inline, pageImage.lines, pageImage.scope], [true, [{ start: 1, end: 2 }], undefined]);
  assert.notEqual(page.resourceUri, whole.resourceUri);
  assert.equal(page.source.version, whole.source.version);

  const next = await service.readResource({ ...args, resourceUri: whole.resourceUri, offset: 2, limit: 1 });
  assert.equal(next.lines.at(-1).number, 2);
  assert.equal(next.resourceUri, whole.resourceUri);
});

test('a failed PDF read offers a page image only when the file can have one', async t => {
  const mismatch = () => Object.assign(new Error('Native PDF text requires a PDF signature.'), {
    code: 'DOCUMENT_TYPE_MISMATCH',
    stage: 'pdf-text',
  });
  const first = await serviceFor(t, pdfWorker(['x\n'], mismatch));
  const args = { source: memorySource('not-a.pdf', 'plain bytes'), format: 'pdf', page: 1 };
  const refused = await first.service.readResource(args).catch(error => error);
  assert.equal(refused.code, 'DOCUMENT_TYPE_MISMATCH');
  assert.equal(refused.details.recovery, null);

  const timeout = () => Object.assign(new Error('The page timed out.'), {
    code: 'DOCUMENT_TIMEOUT',
    stage: 'pdf-text',
  });
  const second = await serviceFor(t, pdfWorker(['x\n'], timeout));
  const slow = await second.service.readResource({ ...args, source: memorySource('slow.pdf', '%PDF-slow') })
    .catch(error => error);
  assert.equal(slow.code, 'DOCUMENT_TIMEOUT');
  assert.deepEqual(slow.details.recovery, { tool: 'read_image', file_path: 'slow.pdf', pages: '1' });
});

test('a primitive thrown by the PDF text worker is stored as a fixed parse failure', async t => {
  const primitive = () => 'raw worker text with a private path';
  const { service, registry } = await serviceFor(t, pdfWorker(['x\n'], primitive));
  const args = { source: memorySource('thrown.pdf', '%PDF-thrown'), format: 'pdf' };
  const failure = await service.readResource(args).catch(error => error);
  assert.ok(!(failure instanceof TypeError), 'the failure path does not dereference the thrown value');
  const bound = await service.resources.bind({ ...args, intent: 'text' });
  const stored = (await registry.load(bound.state.mount)).failures.all;
  assert.equal(stored.code, 'DOCUMENT_PARSE_FAILED');
  assert.equal(stored.message, 'Document parsing failed unexpectedly.');
  assert.doesNotMatch(JSON.stringify(stored), /private path/);
});



test('a numbered Word reading preserves document navigation on continuation', async t => {
  const worker = wordWorker();
  const { service, registry } = await serviceFor(t, worker);
  const source = memorySource('notes.docx', 'first line\nsecond line\nthird line');
  const args = { source, format: 'docx' };
  const first = await assertRepeatedPathReadIsReadOnly(service, registry, { ...args, limit: 1 });
  assert.equal(first.source.version, 1);
  assert.equal(first.units, undefined);
  assert.equal(worker.calls.filter(op => op === 'word_build').length, 1);
  const facts = reference => [reference.label, reference.inline, reference.scope, reference.lines];
  assert.deepEqual(first.references.map(facts), [
    ['Word inventory', false, 'document', undefined],
    ['Complete Word issue ledger', false, 'document', undefined],
  ]);
  assert.ok(first.references.every(reference => reference.role === 'navigation'));

  const state = await registry.load(first.source.mount);
  assert.match(state.word.projections['reading.txt'], /^[0-9a-f]{64}\.json$/);
  const byPath = await service.readResource({ ...args, offset: 2, limit: 1 });
  const nextArgs = { resourceUri: first.resourceUri, offset: 2, limit: 1 };
  const byUri = await service.readResource({ ...args, ...nextArgs });
  assert.deepEqual(byPath, byUri);
  assert.equal(byPath.lines[0].text, 'second line');

  const index = await service.readResource({ ...args, resourceUri: registry.uri(state.mount, 'index.txt') });
  assert.equal(index.source.version, first.source.version);
  assert.notEqual(index.resourceUri, first.resourceUri);

  source.replace('changed first\nchanged second\nchanged third');
  const rebound = await service.readResource(args);
  assert.equal(rebound.lines[0].text, 'changed first');
  assert.equal(rebound.source.version, 2);
  assert.deepEqual(await service.readResource({ ...args, ...nextArgs }), withoutSourceHash(byUri));
});

test('a Word layout failure without a code is stored and printed as a fixed sentence', async t => {
  const { service, registry } = await serviceFor(t, wordWorker());
  const args = { source: memorySource('layout.docx', 'only line'), format: 'docx' };
  const first = await service.readResource(args);
  const state = await registry.load(first.source.mount);
  service.officePdf = {
    convert: async () => {
      throw new Error('renderer text with a private path');
    },
  };
  const uri = route => registry.uri(state.mount, route);
  await assert.rejects(service.readResource({ ...args, resourceUri: uri('layout/index.txt') }));
  const failure = (await registry.load(state.mount)).failures.layout;
  assert.equal(failure.code, 'DOCUMENT_RENDER_FAILED');
  assert.equal(failure.message, 'Document layout rendering failed unexpectedly.');
  const recovery = await service.readResource({ ...args, resourceUri: uri('layout/recovery.txt') });
  assert.equal(
    recovery.lines[0].text,
    'Layout failed: DOCUMENT_RENDER_FAILED: Document layout rendering failed unexpectedly',
  );
  assert.doesNotMatch(JSON.stringify(recovery), /private path/);
});

test('page diagnostics keep each affected location and link only identical explanations', () => {
  const issue = (index, code = 'PDF_X') => ({ code, severity: 'warning', unit: { kind: 'page', index },
    message: 'Physical page ' + index + ': A long explanation for this page.' });
  const { lines } = buildIssuesLedger([issue(2), issue(4), issue(5, 'PDF_Y')]);
  assert.equal(lines[1], '- degraded PDF_X ×2 (pages="2,4"): A long explanation for this page');
  assert.equal(lines[2], '- degraded PDF_Y (pages="5"): A long explanation for this page');
});

test('issue counts use alert records independently of the affected character count', () => {
  const alert = { code: 'SYMBOL_PUA_UNMAPPED', severity: 'warning', message: 'Unknown font mapping.' };
  const { lines } = buildIssuesLedger([{ ...alert, count: 3 }, { ...alert, count: 2 }]);
  assert.match(lines[1], /SYMBOL_PUA_UNMAPPED ×2 .*5 occurrences/);
  assert.match(lines[2], /2 actionable issues/);
});

test('Word issue alerts carry impact, count and the lines of their source objects', () => {
  const graph = wordGraph('symbol text');
  graph.objects.push({
    ...graph.objects[0],
    sourceId: 'q',
    route: 'body/paragraphs/2',
    childIds: ['o'],
    locator: { kind: 'ooxml', part: 'word/document.xml', nodePath: [0, 1] },
  }, {
    ...graph.objects[0],
    sourceId: 'o',
    kind: 'drawing',
    parentId: 'q',
    route: 'body/drawings/1',
    childIds: [],
    attributes: { disposition: 'unresolved' },
  });
  graph.stories[0].rootIds.push('q');
  graph.issues.push(
    { id: 'i1', sourceId: 't', code: 'SYMBOL_PUA_DECODED', severity: 'info', message: 'Symbol decoded.' },
    { id: 'i2', sourceId: 't', code: 'SYMBOL_PUA_DECODED', severity: 'info', message: 'Symbol decoded.' },
    { id: 'i3', code: 'PACKAGE_PART_UNEXPLAINED', message: 'A part is not interpreted.' },
    { id: 'i4', sourceId: 'o', code: 'DRAWING_CONTENT_UNSUPPORTED', message: 'Unrendered vector drawing.' },
  );
  const options = { uri: route => `docio://facts.docx/${route}`, lineWidth: 120 };
  const reading = projectWord(graph, options);
  assert.deepEqual(reading.lines, ['symbol text', '[drawing not rendered o; see issues.txt]']);

  const group = reading.alerts.find(alert => alert.code === 'SYMBOL_PUA_DECODED');
  assert.equal(group.message, 'Source issue SYMBOL_PUA_DECODED; see issues.txt.');
  assert.deepEqual([group.impact, group.count, group.lines], ['none', 2, [{ start: 1, end: 1 }]]);
  const unowned = reading.alerts.find(alert => alert.code === 'PACKAGE_PART_UNEXPLAINED');
  assert.deepEqual([unowned.impact, unowned.count, unowned.lines], ['none', 1, undefined]);
  assert.ok(!reading.alerts.some(alert => alert.code === 'WORD_CONTENT_UNRESOLVED'));
  const drawing = reading.alerts.find(alert => alert.code === 'DRAWING_CONTENT_UNSUPPORTED');
  assert.deepEqual([drawing.impact, drawing.count, drawing.lines], ['blocking', 1, [{ start: 2, end: 2 }]]);

  const named = reading.references.filter(reference => reference.uri.includes('/body/drawings/1/'));
  assert.deepEqual(named.map(reference => [reference.inline, reference.lines]), [
    [true, [{ start: 2, end: 2 }]],

  ]);
  const evidence = reading.references.filter(reference => !reference.inline);
  assert.deepEqual(evidence.map(reference => reference.label), [
    'Word content index',
    'Complete issue ledger',

  ]);
  assert.ok(evidence.every(reference => reference.lines === undefined && reference.scope === undefined));

  const recovery = projectWordResource(graph, 'meta/objects/body/drawings/1/record.json', options);
  assert.ok(recovery.raw.recoveryDetails.routes.length >= 1);
  for (const { uri } of recovery.raw.recoveryDetails.routes) {
    assert.ok(recovery.raw.recoveryText.join('\n').includes(uri));
  }
});

test('issue ledger separates unrelated losses of one code and merges actual locations', () => {
  const alert = (message, line, params) => ({ code: 'CELL_CONVERSION', message, severity: 'warning', params,
    ...(line && { lines: [{ start: line, end: line }] }) });
  const { lines } = buildIssuesLedger([alert('Unknown date', 1), alert('Unknown date', 4), alert('Loss of precision', 2),
    alert('Unknown date', 9, { format: 'year' }), alert('Unknown date')]);
  assert.match(lines[1], /×2 \(lines="1,4"\).*Unknown date/u);
  assert.match(lines[2], /lines="2".*Loss of precision/u);
  assert.match(lines[3], /lines="9".*see line 2/u);
  assert.match(lines[4], /scope unverified/u);
});
