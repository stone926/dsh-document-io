import assert from 'node:assert/strict';
import test from 'node:test';
import { zipSync, strToU8 } from 'fflate';
import { DocumentSchema as Config } from '../dist/index.js';
import {
  DEFAULT_CONFIG,
  MAX_RENDER_DPI,
  MAX_TIMEOUT_MS,
  MIN_LINE_WIDTH,
  MIN_RENDER_DPI,
  resolveAdapterCaps,
  resolveConfig,
  resolveWorkerHeapMb,
} from '../dist/config.js';
import { GRID_DEFAULTS, projectWorkbook, projectTable, exportDelimited } from '../dist/grid.js';
import { WorkbookBudget } from '../dist/xlsx-budget.js';
import { XlsxZip } from '../dist/xlsx-zip.js';
import { pdfProjectionPolicy } from '../dist/pdf-native-policy.js';
import { nativePdfRasterHealth } from '../dist/pdfium-raster.js';
import { officeParseConfig } from '../dist/office-parse-identity.js';
import { ebookMediaByteBudget } from '../dist/ebook-media.js';
import { DecodedStates } from '../dist/decoded-states.js';
import { workerEnvironment } from '../dist/worker-supervisor.js';

const workbook = { sheets: [{ name: 'Data', order: 0, expanded: true, cells: [
  { address: 'A1', kind: 'string', value: '首格' },
  { address: 'D6', kind: 'number', value: '0', rawNumericText: '0' },
  { address: 'E7', kind: 'string', value: 'outside selection' },
], merges: [] }] };

test('host configuration exposes every setting with visible UI metadata and omits retired options', () => {
  const defaultKeys = Object.keys(DEFAULT_CONFIG).sort();
  const schemaKeys = Object.keys(Config.dict).sort();
  assert.deepEqual(schemaKeys, defaultKeys);
  const resolved = Config({});
  assert.deepEqual(resolved, DEFAULT_CONFIG);
  assert.deepEqual(resolveConfig({}), DEFAULT_CONFIG);
  assert.deepEqual(resolveAdapterCaps({}), DEFAULT_CONFIG);
  for (const [key, field] of Object.entries(Config.dict)) {
    assert.notEqual(field.meta?.hidden, true, `${key} must be visible in DSH UI`);
    assert.equal(typeof field.meta?.description, 'string', `${key} must have a UI description`);
    assert.ok(field.meta.description.trim().length > 0, `${key} description must be non-empty`);
  }
  const gridKeys = Object.keys(DEFAULT_CONFIG.grid).sort();
  assert.deepEqual(Object.keys(Config.dict.grid.dict).sort(), gridKeys);
  for (const [key, field] of Object.entries(Config.dict.grid.dict)) {
    assert.notEqual(field.meta?.hidden, true, `grid.${key} must be visible in DSH UI`);
    assert.equal(typeof field.meta?.description, 'string', `grid.${key} must have a UI description`);
    assert.ok(field.meta.description.trim().length > 0, `grid.${key} description must be non-empty`);
  }
  const serialized = Config.toJSON();
  assert.deepEqual(Object.keys(serialized.refs[serialized.uid].dict).sort(), defaultKeys);
  assert.equal(Config({ enableWorksheetRangeImages: false }).enableWorksheetRangeImages, false);
  assert.equal(Config({}).recoveryMode, 'strict');
  assert.equal(Config({ recoveryMode: 'heuristic' }).recoveryMode, 'heuristic');
  assert.equal(resolveConfig({ recoveryMode: 'heuristic' }).recoveryMode, 'heuristic');
  assert.throws(() => Config({ recoveryMode: 'guess' }));
  assert.throws(() => resolveConfig({ recoveryMode: 'guess' }), /recoveryMode/u);
  for (const key of ['officeMode', 'officeEnvironmentEpoch', 'kitOptions', 'auxiliaryQueuedJobs', 'auxiliaryKitTimeoutMs', 'wordMath']) {
    assert.equal(Object.hasOwn(Config.dict, key), false, key);
  }
});

test('host defaults render workbooks, selected ranges and embedded tables without grid policy failures', () => {
  for (const input of [{}, { grid: {} }, { grid: { maxCellCharacters: 128 } }, { grid: { maxMergeChecks: 5000 } }]) {
    const { grid } = Config(input);
    for (const key of Object.keys(grid)) assert.equal(grid[key], input.grid?.[key] ?? GRID_DEFAULTS[key]);
    const full = projectWorkbook(workbook, grid);
    assert.match(full.text, /首格/);
    const selected = projectWorkbook(workbook, { ...grid, selection: { sheet: 'Data', range: 'A1:D6' } });
    assert.match(selected.text, /首格/);
    assert.doesNotMatch(selected.text, /outside selection/);
    const table = projectTable({ data: { num_rows: 1, num_cols: 1, table_cells: [
      { start_row_offset_idx: 0, start_col_offset_idx: 0, row_span: 1, col_span: 1, text: 'embedded table' },
    ] } }, grid);
    assert.match(table.text, /embedded table/);
    for (const result of [full, selected, table]) {
      assert.ok(result.lines.every(line => line.length <= 2000));
    }
    assert.equal(exportDelimited(workbook, ',', { ...grid, selection: { sheet: 'Data', range: 'D6' } }).bytes.toString(), '0\r\n');
  }
});

test('invalid configuration values are rejected when loading configuration', () => {
  for (const value of [0, 63, 64.5, Infinity, Number.MAX_SAFE_INTEGER + 1]) {
    assert.throws(() => Config({ grid: { maxCellCharacters: value } }));
    assert.throws(() => Config({ lineWidth: value }));
  }
  for (const value of [0, 1, 1.5, -5]) {
    assert.throws(() => Config({ readMaxLineLength: value }));
  }
  for (const value of [0, 23, 2401, 144.5]) {
    assert.throws(() => Config({ renderDpi: value }));
  }
  for (const value of [-1, 1.5]) {
    assert.throws(() => Config({ maxEmbeddedDepth: value }));
    assert.throws(() => Config({ workerMemoryLimitMb: value }));
    assert.throws(() => Config({ decodedStateCacheChars: value }));
  }
  for (const value of [0, 257, 2.5]) {
    assert.throws(() => Config({ workerThreads: value }));
  }
  for (const value of [0, MAX_TIMEOUT_MS + 1]) {
    assert.throws(() => Config({ parseTimeoutMs: value }));
    assert.throws(() => Config({ totalTimeoutMs: value }));
  }
  assert.throws(() => Config({ resourceNamespace: '' }));
  assert.equal(Config({ grid: { maxCellCharacters: MIN_LINE_WIDTH } }).grid.maxCellCharacters, MIN_LINE_WIDTH);
  assert.equal(Config({ renderDpi: MIN_RENDER_DPI }).renderDpi, MIN_RENDER_DPI);
  assert.equal(Config({ renderDpi: MAX_RENDER_DPI }).renderDpi, MAX_RENDER_DPI);
  assert.equal(Config({ maxEmbeddedDepth: 0 }).maxEmbeddedDepth, 0);
  assert.equal(Config({ workerMemoryLimitMb: 0 }).workerMemoryLimitMb, 0);
  assert.equal(Config({ decodedStateCacheChars: 0 }).decodedStateCacheChars, 0);
});

test('user-configured large budgets are honored without silent hardcoded ceilings', async () => {
  const high = Config({
    maxInputBytes: 2 * 1024 ** 3,
    maxUncompressedBytes: 8 * 1024 ** 3,
    maxArtifactBytes: 1024 ** 3,
    maxViewBytes: 512 * 1024 ** 2,
    maxXmlBytes: 1024 ** 3,
    maxXmlDepth: 1024,
    maxXmlNodes: 50_000_000,
    maxXmlTextChars: 128 * 1024 ** 2,
    maxWorkbookSheets: 2048,
    maxWorkbookCells: 10_000_000,
    maxSelectedCells: 10_000_000,
    maxRangeCells: 20_000_000,
    maxWorkbookObjects: 250_000,
    maxSharedStrings: 2_000_000,
    maxSharedStringBytes: 128 * 1024 ** 2,
    maxDocumentPages: 10_000,
    maxEmbeddedDepth: 8,
    readMaxLineLength: 4096,
    lineWidth: 4096,
    renderDpi: 1200,
    maxImageBytes: 128 * 1024 ** 2,
    maxImagePixels: 100_000_000,
    maxImageDimension: 32768,
    workerMemoryLimitMb: 6144,
    workerThreads: 8,
  });

  const wb = new WorkbookBudget(high);
  assert.equal(wb.maxDepth, 1024);
  assert.equal(wb.maxTextChars, 128 * 1024 ** 2);
  assert.equal(wb.maxSheets, 2048);
  assert.equal(wb.maxObjects, 250_000);
  assert.equal(wb.remaining('xmlBytes'), 1024 ** 3);
  assert.equal(wb.remaining('xmlNodes'), 50_000_000);
  assert.equal(wb.remaining('storedCells'), 10_000_000);
  assert.equal(wb.remaining('selectedCells'), 10_000_000);
  assert.equal(wb.remaining('expandedFormulaBytes'), 512 * 1024 ** 2);
  assert.equal(wb.remaining('artifactBytes'), 1024 ** 3);
  assert.equal(wb.remaining('sharedStrings'), 2_000_000);
  assert.equal(wb.remaining('sharedStringBytes'), 128 * 1024 ** 2);

  const policy = pdfProjectionPolicy(high);
  assert.equal(policy.lineWidth, 4096);
  assert.equal(policy.maxLineChars, 4096);

  const raster = await nativePdfRasterHealth(high);
  assert.equal(typeof raster.renderFingerprint, 'string');

  assert.equal(officeParseConfig(high).maxEmbeddedDepth, 8);
  assert.equal(ebookMediaByteBudget(high), 1024 ** 3);
  assert.equal(resolveWorkerHeapMb(high, 'default'), 6144);
  assert.equal(resolveWorkerHeapMb({ ...high, workerMemoryLimitMb: 0 }, 'default'), 2048);
  assert.equal(resolveWorkerHeapMb({ ...high, workerMemoryLimitMb: 0, maxArtifactBytes: 2 * 1024 ** 3 }, 'default'), 4096);
  assert.equal(workerEnvironment(process.cwd(), { workerThreads: high.workerThreads }).OMP_NUM_THREADS, '8');

  const disabledCache = new DecodedStates(0);
  disabledCache.keep('m1', 'p1', { ok: true });
  assert.equal(disabledCache.take('m1', 'p1'), undefined);
});

test('OOXML ZIP reading permits high compression ratios within configured uncompressed budgets', async () => {
  const repeated = 'a'.repeat(512 * 1024);
  const archive = Buffer.from(zipSync({ 'xl/sheet1.xml': strToU8(repeated) }, { level: 9 }));
  assert.ok(repeated.length / archive.length > 200);
  const opened = await XlsxZip.open(archive, DEFAULT_CONFIG);
  assert.equal(opened.size('xl/sheet1.xml'), repeated.length);
});
