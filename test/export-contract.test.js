import { escapePortableMarkdown } from '../dist/portable-text.js';
import { renderConnectionsMermaid } from '../dist/mermaid-projection.js';
import assert from 'node:assert/strict';
import test, { suite } from 'node:test';
import { createHash } from 'node:crypto';
import { mkdir, mkdtemp, readdir, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { assertSupportedJsonSchema, validateJsonSchemaValue } from '@deepseek-ai/dsh-tools';
import { zipSync, strToU8 } from 'fflate';
import sharp from 'sharp';
import { exportArgumentsSchema, exportSchema, exportSdkSchema } from '../dist/contracts.js';
import { publishExport } from '../dist/host/export-publisher.js';
import { classifyOutputPath, validateExportOptions } from '../dist/export/plan.js';
import { portableResource } from '../dist/portable-export.js';
import { hostHarness, makePdf as makeFixturePdf } from './host-document-fixture.js';
import { suiteConcurrency } from './helpers/worker-pool.js';
import { scriptText } from '../dist/office/office-scripts.js';

suite('export contract', { concurrency: suiteConcurrency(3) }, () => {

test('presentation HTML renders baseline pairs but leaves literal markup, code and attributes escaped', async () => {
  const lines = ['x' + scriptText('1 & 2', 'sub') + '+y' + scriptText('3', 'sup'),
    scriptText('<sub>a</sub>'), '<sup title="x">b</sup>', '~~~text', '<sub>c</sub>', '~~~'];
  for (const format of ['ppt', 'pptx']) {
    const out = await portableResource({}, { format }, { lines }, 'html');
    assert.match(out, /x<sub>1 &amp; 2<\/sub>\+y<sup>3<\/sup>/u);
    assert.match(out, /&lt;sub&gt;a&lt;\/sub&gt;/u);
    assert.match(out, /&lt;sub&gt;c&lt;\/sub&gt;/u);
    assert.doesNotMatch(out, /<sup title/u);
  }
  const other = await portableResource({}, { format: 'pdf' }, { lines: ['x<sub>1</sub>'] }, 'html');
  assert.match(other, /x&lt;sub&gt;1&lt;\/sub&gt;/u);
});

const RELS_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const DOC_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const makePdf = pages => makeFixturePdf(pages, { width: 300, height: 180, y: 110 });
const createHost = (t, options = {}) => hostHarness(t, { sessionId: 'export-v6-session', prefix: 'dsh-export-v6-', ...options });

async function makePng(width = 8, height = 6, color = { r: 40, g: 140, b: 220, alpha: 1 }) {
  return sharp({ create: { width, height, channels: 4, background: color } }).png().toBuffer();
}

function makeDocx({ text = 'Report body', tableRows, imagePng } = {}) {
  const rels = [];
  const parts = {
    '[Content_Types].xml': strToU8(
      '<?xml version="1.0" encoding="UTF-8"?>'
      + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Default Extension="xml" ContentType="application/xml"/>'
      + '<Default Extension="png" ContentType="image/png"/>'
      + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
      + '</Types>',
    ),
    '_rels/.rels': strToU8(
      '<?xml version="1.0" encoding="UTF-8"?>'
      + `<Relationships xmlns="${RELS_NS}">`
      + `<Relationship Id="rId1" Type="${DOC_REL}/officeDocument" Target="word/document.xml"/>`
      + '</Relationships>',
    ),
  };
  let body = `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
  if (tableRows) {
    const rows = tableRows.map(row => `<w:tr>${row.map(cell => `<w:tc><w:p><w:r><w:t>${cell}</w:t></w:r></w:p></w:tc>`).join('')}</w:tr>`).join('');
    body += `<w:tbl>${rows}</w:tbl>`;
  }
  if (imagePng) {
    rels.push(`<Relationship Id="rImg1" Type="${DOC_REL}/image" Target="media/pic1.png"/>`);
    parts['word/media/pic1.png'] = imagePng;
    body += '<w:p><w:r><w:pict><v:shape><v:imagedata r:id="rImg1"/></v:shape></w:pict></w:r></w:p>';
  }
  parts['word/document.xml'] = strToU8(
    '<?xml version="1.0" encoding="UTF-8"?>'
    + `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="${DOC_REL}" xmlns:v="urn:schemas-microsoft-com:vml">`
    + `<w:body>${body}</w:body></w:document>`,
  );
  parts['word/_rels/document.xml.rels'] = strToU8(
    `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="${RELS_NS}">${rels.join('')}</Relationships>`,
  );
  return Buffer.from(zipSync(parts));
}

function makeXlsx({ cachedB1 = '10', binarySource = false } = {}) {
  const sheets = binarySource ? ['Sheet1', 'Sheet2', 'Sheet3'] : ['Summary'];
  return Buffer.from(zipSync({
    '[Content_Types].xml': strToU8(
      '<?xml version="1.0" encoding="UTF-8"?>'
      + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Default Extension="xml" ContentType="application/xml"/>'
      + '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
      + sheets.map((_, n) => `<Override PartName="/xl/worksheets/sheet${n + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('')
      + '</Types>',
    ),
    '_rels/.rels': strToU8(
      `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="${RELS_NS}">`
      + `<Relationship Id="rId1" Type="${DOC_REL}/officeDocument" Target="xl/workbook.xml"/>`
      + '</Relationships>',
    ),
    'xl/workbook.xml': strToU8(
      `<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${DOC_REL}">`
      + '<sheets>' + sheets.map((name, n) => `<sheet name="${name}" sheetId="${n + 1}" r:id="rId${n + 1}"/>`).join('') + '</sheets></workbook>',
    ),
    'xl/_rels/workbook.xml.rels': strToU8(
      `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="${RELS_NS}">`
      + sheets.map((_, n) => `<Relationship Id="rId${n + 1}" Type="${DOC_REL}/worksheet" Target="worksheets/sheet${n + 1}.xml"/>`).join('')
      + '</Relationships>',
    ),
    ...Object.fromEntries(sheets.slice(1).map((_, n) => [`xl/worksheets/sheet${n + 2}.xml`,
      strToU8('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>')])),
    'xl/worksheets/sheet1.xml': strToU8(
      '<?xml version="1.0" encoding="UTF-8"?>'
      + '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
      + '<sheetData>'
      + (binarySource ? '<row r="1"><c r="A1" t="str"><v>replaceme</v></c></row>'
        + '<row r="2"><c r="A2" t="str"><v>replaceme</v></c></row>'
        + '<row r="3"><c r="A3" t="str"><f>CONCATENATE(A1,A2)</f><v>replacemereplaceme</v></c></row>'
        : `<row r="1"><c r="A1"><v>5</v></c><c r="B1"><f>A1*4</f><v>${cachedB1}</v></c></row>`)
      + '</sheetData></worksheet>',
    ),
  }));
}

test('v6 schemas satisfy DSH supported JSON Schema and output path classification follows exact rules', () => {
  assertSupportedJsonSchema(exportArgumentsSchema);
  assertSupportedJsonSchema(exportSchema);

  assert.equal(classifyOutputPath('spec.md/', 'markdown', 'docx'), 'directory');
  assert.equal(classifyOutputPath('spec.md\\', 'markdown', 'docx'), 'directory');
  assert.equal(classifyOutputPath('hello.world', 'markdown', 'docx'), 'directory');
  assert.equal(classifyOutputPath('exports/q4', 'pdf', 'docx'), 'directory');
  assert.equal(classifyOutputPath('report.docx', 'pdf', 'docx'), 'directory');
  assert.equal(classifyOutputPath('proposal.pdf', 'pdf', 'docx'), 'file');
  assert.equal(classifyOutputPath('docs/spec.md', 'markdown', 'docx'), 'file');
  assert.equal(classifyOutputPath('docs/spec.markdown', 'markdown', 'docx'), 'file');
  assert.equal(classifyOutputPath('backup.docx', 'original', 'docx'), 'file');
  assert.equal(classifyOutputPath('backup.pdf', 'original', 'docx'), 'directory');

  assert.throws(
    () => validateExportOptions({ format: 'markdown', output: 'docs/spec.md', assets: true }),
    { code: 'INVALID_ARGS' },
  );
  assert.throws(
    () => validateExportOptions({ format: 'markdown', output: 'docs/spec.md', evidence: true }),
    { code: 'INVALID_ARGS' },
  );
  assert.throws(
    () => validateExportOptions({ format: 'markdown', output: 'spec-dir', assets: 'other-assets' }),
    { code: 'INVALID_ARGS' },
  );
  assert.throws(
    () => validateExportOptions({ format: 'markdown', output: 'spec-dir', evidence: 'other-ev' }),
    { code: 'INVALID_ARGS' },
  );
  assert.throws(
    () => validateExportOptions({ format: 'markdown', assets: 'other-assets' }),
    { code: 'INVALID_ARGS' },
  );
  assert.throws(
    () => validateExportOptions({ format: 'source' }),
    error => error.code === 'INVALID_ARGS' && /original/.test(error.message) && /xml/.test(error.message),
  );
});

test('single-file and directory exports enforce three-layer separation, clean bodies, and managed defaults', async t => {
  const h = await createHost(t);
  const pic = await makePng(12, 8);
  await writeFile(join(h.directory, 'spec.docx'), makeDocx({ text: 'Clean specification', imagePng: pic }));
  await writeFile(join(h.directory, 'plain.docx'), makeDocx({ text: 'No images here' }));
  await writeFile(join(h.directory, 'two-pages.pdf'), await makePdf(['Page One', 'Page Two']));

  const cleanSingle = await h.call('export', { file_path: 'spec.docx', format: 'markdown', output: 'docs/spec.md' });
  assert.equal(cleanSingle.isError, false, JSON.stringify(cleanSingle.error));
  assert.deepEqual(validateJsonSchemaValue(exportSchema, cleanSingle.value), []);
  assert.equal(cleanSingle.value.delivery, 'file');
  assert.equal(cleanSingle.value.assets, undefined);
  assert.equal(cleanSingle.value.evidence, undefined);
  assert.equal(cleanSingle.value.coverage.assets, 'not-requested');
  assert.ok(cleanSingle.value.notes.some(note => note.code === 'ASSETS_OMITTED'));
  const singleBody = await readFile(join(h.directory, 'docs/spec.md'), 'utf8');
  assert.match(singleBody, /Clean specification/);
  assert.doesNotMatch(singleBody, /Diagnostics:/);
  assert.deepEqual(await readdir(join(h.directory, 'docs')), ['spec.md']);

  const separated = await h.call('export', {
    file_path: 'spec.docx',
    format: 'markdown',
    output: 'out/spec.md',
    assets: 'out/spec-media',
    evidence: 'audit/spec-ev',
  });
  assert.equal(separated.isError, false, JSON.stringify(separated.error));
  assert.deepEqual(validateJsonSchemaValue(exportSchema, separated.value), []);
  assert.equal(separated.value.delivery, 'file');
  assert.deepEqual(await readdir(join(h.directory, 'out/spec-media')), ['image-001.png']);
  const linkedBody = await readFile(join(h.directory, 'out/spec.md'), 'utf8');
  assert.match(linkedBody, /spec-media\/image-001\.png/);
  assert.match(linkedBody, /\.\.\/audit\/spec-ev\/objects\/body\/figures\/1\/record\.json/);
  assert.doesNotMatch(linkedBody, /Diagnostics:/);
  const evFiles = (await readdir(join(h.directory, 'audit/spec-ev'))).sort();
  assert.ok(evFiles.includes('manifest.json'));
  assert.ok(evFiles.includes('assets.json'));
  assert.ok(evFiles.includes('source-map.json'));
  const assetsManifest = JSON.parse(await readFile(join(h.directory, 'audit/spec-ev/assets.json'), 'utf8'));
  assert.equal(assetsManifest.schemaVersion, undefined);
  assert.equal(assetsManifest.items[0].relativePath, 'image-001.png');
  const manifest = JSON.parse(await readFile(join(h.directory, 'audit/spec-ev/manifest.json'), 'utf8'));
  assert.equal(manifest.schemaVersion, undefined);
  assert.equal(manifest.delivery, 'file');
  assert.equal(manifest.main, separated.value.file.path);
  assert.equal(manifest.files[0].relativePath, 'spec.md');

  const wordHtml = await h.call('export', { file_path: 'spec.docx', format: 'html', output: 'out/spec.html' });
  assert.equal(wordHtml.isError, false, JSON.stringify(wordHtml.error));
  assert.match(await readFile(join(h.directory, 'out/spec.html'), 'utf8'), /<title>spec<\/title>/);

  const wordTextEv = await h.call('export', { file_path: 'spec.docx', format: 'text', output: 'out/spec-text-ev', evidence: true });
  assert.equal(wordTextEv.isError, false, JSON.stringify(wordTextEv.error));
  const textEvFiles = await readdir(join(h.directory, 'out/spec-text-ev/evidence'));
  assert.ok(textEvFiles.includes('reading.txt'));
  const textSourceMap = JSON.parse(await readFile(join(h.directory, 'out/spec-text-ev/evidence/source-map.json'), 'utf8'));
  assert.equal(textSourceMap.textFile, 'reading.txt');

  const noEmptyAssets = await h.call('export', {
    file_path: 'plain.docx',
    format: 'markdown',
    output: 'out/plain.md',
    assets: 'out/plain-media',
  });
  assert.equal(noEmptyAssets.isError, false, JSON.stringify(noEmptyAssets.error));
  assert.equal(noEmptyAssets.value.assets, undefined);
  await assert.rejects(readdir(join(h.directory, 'out/plain-media')), { code: 'ENOENT' });

  const explicitDirWithDot = await h.call('export', { file_path: 'spec.docx', format: 'markdown', output: 'spec.md/' });
  assert.equal(explicitDirWithDot.isError, false, JSON.stringify(explicitDirWithDot.error));
  assert.equal(explicitDirWithDot.value.delivery, 'directory');
  assert.deepEqual((await readdir(join(h.directory, 'spec.md'))).sort(), ['assets', 'spec.md']);
  assert.deepEqual(await readdir(join(h.directory, 'spec.md/assets')), ['image-001.png']);
  assert.equal(explicitDirWithDot.value.evidence, undefined);

  const nonExtDir = await h.call('export', { file_path: 'two-pages.pdf', format: 'png', output: 'hello.world' });
  assert.equal(nonExtDir.isError, false, JSON.stringify(nonExtDir.error));
  assert.equal(nonExtDir.value.delivery, 'directory');
  assert.equal(nonExtDir.value.directory.mainFilePath, undefined);
  assert.equal(nonExtDir.value.evidence, undefined);
  assert.deepEqual((await readdir(join(h.directory, 'hello.world'))).sort(), ['page-0001.png', 'page-0002.png']);
  assert.doesNotMatch(nonExtDir.content[0].text, /\b2 pages\b/);

  const multiToFile = await h.call('export', { file_path: 'two-pages.pdf', format: 'png', output: 'pages.png' });
  assert.equal(multiToFile.isError, true);
  assert.equal(multiToFile.error.info.code, 'INVALID_ARGS');
  assert.match(multiToFile.error.message, /cannot be written to a single file path/);
  await assert.rejects(readFile(join(h.directory, 'pages.png')), { code: 'ENOENT' });

  const dirWithEvidence = await h.call('export', { file_path: 'two-pages.pdf', format: 'png', output: 'pages-ev', evidence: true });
  assert.equal(dirWithEvidence.isError, false, JSON.stringify(dirWithEvidence.error));
  assert.deepEqual(validateJsonSchemaValue(exportSchema, dirWithEvidence.value), []);
  assert.deepEqual((await readdir(join(h.directory, 'pages-ev'))).sort(), ['evidence', 'page-0001.png', 'page-0002.png']);
  assert.ok((await readdir(join(h.directory, 'pages-ev/evidence'))).includes('manifest.json'));

  const managedMd = await h.call('export', { file_path: 'spec.docx', format: 'markdown' });
  assert.equal(managedMd.isError, false, JSON.stringify(managedMd.error));
  assert.equal(managedMd.value.delivery, 'directory');
  assert.ok(managedMd.value.assets?.fileCount === 1);
  assert.equal(managedMd.value.evidence, undefined);

  const managedMdNoAssets = await h.call('export', { file_path: 'spec.docx', format: 'markdown', assets: false });
  assert.equal(managedMdNoAssets.isError, false, JSON.stringify(managedMdNoAssets.error));
  assert.equal(managedMdNoAssets.value.delivery, 'file');
  assert.match(managedMdNoAssets.value.file.path, /\.md$/);

  const overlap = await h.call('export', {
    file_path: 'spec.docx',
    format: 'markdown',
    output: 'overlap/spec.md',
    assets: 'overlap',
  });
  assert.equal(overlap.isError, true);
  assert.equal(overlap.error.info.code, 'INVALID_ARGS');

  for (const [legacyArgs, pattern] of [
    [{ file_path: 'spec.docx', format: 'markdown', output_dir: 'x' }, /use output/],
    [{ file_path: 'spec.docx', format: 'markdown', output_path: 'x.md' }, /use output/],
    [{ file_path: 'spec.docx', format: 'markdown', include_assets: false }, /Use assets \(boolean\)/],
    [{ file_path: 'spec.docx', format: 'markdown', include_evidence: true }, /Use evidence \(boolean\)/],
  ]) {
    const res = await h.call('export', legacyArgs);
    assert.equal(res.isError, true);
    assert.equal(res.error.info.code, 'INVALID_ARGS');
    assert.match(res.error.message, pattern);
  }
});

test('Word table CSV/TSV, universal original (including archived versions), Word XML, XLS recalc CSV, and recalculated URI auto-recalc all work', async t => {
  const officeRoot = await mkdtemp(join(tmpdir(), 'dsh-export-v6-office-'));
  t.after(() => rm(officeRoot, { recursive: true, force: true }));
  const recalculatedXlsx = makeXlsx({ cachedB1: '20' });
  const provider = {
    generation: 'export-v6-office',
    outputDirectory: officeRoot,
    async convertTo(request, signal) {
      await request.source.read(signal, 50 * 1024 * 1024);
      const outPath = join(officeRoot, request.output.name);
      const output = request.extension === 'xls' ? makeXlsx({ binarySource: true }) : recalculatedXlsx;
      await writeFile(outPath, output);
      return { path: outPath, bytes: output.length, missingFonts: [] };
    },
    async recalculate(request, signal) {
      await request.source.read(signal, 50 * 1024 * 1024);
      const outPath = join(officeRoot, request.output.name);
      const output = request.extension === 'xls' ? makeXlsx({ binarySource: true }) : recalculatedXlsx;
      await writeFile(outPath, output);
      return { path: outPath, bytes: output.length, missingFonts: [] };
    },
  };
  const h = await createHost(t, { provider });

  const docxBytes = makeDocx({
    text: 'Quarterly Table',
    tableRows: [['Item', 'Value'], ['Alpha', '42'], ['Beta', '99']],
  });
  await writeFile(join(h.directory, 'table.docx'), docxBytes);
  const wordRead = await h.call('read', { file_path: 'table.docx' });
  assert.equal(wordRead.isError, false, JSON.stringify(wordRead.error));

  const origHint = await h.call('read', { file_path: `${wordRead.value.root}/original.docx` });
  assert.equal(origHint.isError, false, JSON.stringify(origHint.error));
  assert.match(origHint.content[0].text, /format="original"/);
  assert.doesNotMatch(origHint.content[0].text, /format=source/);

  const tableUri = `${wordRead.value.root}/tables/1/reading.txt`;
  const wordCsv = await h.call('export', { file_path: tableUri, format: 'csv', output: 'table.csv' });
  assert.equal(wordCsv.isError, false, JSON.stringify(wordCsv.error));
  assert.equal(wordCsv.value.delivery, 'file');
  assert.match(await readFile(join(h.directory, 'table.csv'), 'utf8'), /Item,Value[\r\n]+Alpha,42[\r\n]+Beta,99/);

  const wordXml = await h.call('export', { file_path: tableUri, format: 'xml', output: 'table.xml' });
  assert.equal(wordXml.isError, false, JSON.stringify(wordXml.error));
  assert.equal(wordXml.value.delivery, 'file');
  assert.match(await readFile(join(h.directory, 'table.xml'), 'utf8'), /<w:tbl\b/);

  const pdfV1 = await makePdf(['Version One']);
  const pdfV2 = await makePdf(['Version Two']);
  await writeFile(join(h.directory, 'history.pdf'), pdfV1);
  const readV1 = await h.call('read', { file_path: 'history.pdf' });
  assert.equal(readV1.isError, false);
  await writeFile(join(h.directory, 'history.pdf'), pdfV2);

  const restoredV1 = await h.call('export', {
    file_path: 'docio://history.pdf/versions/1/reading.txt',
    format: 'original',
    output: 'restored-v1.pdf',
  });
  assert.equal(restoredV1.isError, false, JSON.stringify(restoredV1.error));
  assert.equal(restoredV1.value.delivery, 'file');
  assert.deepEqual(await readFile(join(h.directory, 'restored-v1.pdf')), pdfV1);

  await writeFile(join(h.directory, 'book.xlsx'), makeXlsx({ cachedB1: '10' }));
  const xlsxRead = await h.call('read', { file_path: 'book.xlsx' });
  assert.equal(xlsxRead.isError, false);
  const autoRecalcJson = await h.call('export', {
    file_path: `${xlsxRead.value.root}/recalculated/reading.txt`,
    format: 'json',
    output: 'recalc.json',
  });
  assert.equal(autoRecalcJson.isError, false, JSON.stringify(autoRecalcJson.error));
  assert.equal(autoRecalcJson.value.recalculated, true);
  const parsedJson = JSON.parse(await readFile(join(h.directory, 'recalc.json'), 'utf8'));
  assert.equal(parsedJson.sheets[0].cells.find(cell => cell.address === 'B1').recalculated.value, '20');

  const xlsFixture = await readFile(new URL('./fixtures/office/SimpleWithFormula.xls', import.meta.url));
  await writeFile(join(h.directory, 'legacy.xls'), xlsFixture);
  const xlsRecalcJson = await h.call('export', {
    file_path: 'legacy.xls',
    format: 'json',
    recalculate: true,
    output: 'legacy-recalc.json',
    evidence: 'audit/legacy-recalc-ev',
  });
  assert.equal(xlsRecalcJson.isError, false, JSON.stringify(xlsRecalcJson.error));
  assert.equal(xlsRecalcJson.value.recalculated, true);
  const xlsParsed = JSON.parse(await readFile(join(h.directory, 'legacy-recalc.json'), 'utf8'));
  assert.equal(xlsParsed.valueOrigin, 'recalculated-file');
  assert.equal(xlsParsed.sheets[0].cells.find(cell => cell.address === 'A3').recalculated.value, 'replacemereplaceme');
  const xlsManifest = JSON.parse(await readFile(join(h.directory, 'audit/legacy-recalc-ev/manifest.json'), 'utf8'));
  assert.equal(xlsManifest.recalculated, true);
  assert.equal(xlsManifest.files[0].relativePath, 'legacy-recalc.json');
  assert.equal(xlsManifest.alerts.some(item => item.code === 'WORKBOOK_CACHE_UNVERIFIED'), false);
});

test('pure text exports succeed on non-LocalFileSystem remote providers while binary exports report a clear capability error', async () => {
  const store = new Map();
  const workspace = resolve('/remote-workspace');
  const remoteFs = {
    async resolve(path) {
      const full = resolve(workspace, path);
      return { targetKey: full, displayPath: 'remote://project' + full.slice(workspace.length).replaceAll('\\', '/') };
    },
    contains(root, target) {
      return target.targetKey === root.targetKey || target.targetKey.startsWith(`${root.targetKey}/`) || target.targetKey.startsWith(`${root.targetKey}\\`);
    },
    async stat(target) {
      const value = store.get(target.targetKey);
      return value === undefined ? undefined : { type: 'file', size: Buffer.byteLength(value), version: 'v1' };
    },
    async writeText(target, content) {
      store.set(target.targetKey, content);
      return { version: 'v1' };
    },
    async deleteFile(target) {
      store.delete(target.targetKey);
    },
  };
  const ctx = { fs: remoteFs, emit() {}, waterfall: async () => undefined };
  const textPrepared = {
    format: 'markdown',
    category: 'extract',
    source: { displayPath: 'doc.docx', format: 'docx', mount: 'doc.docx', locationKind: 'structural' },
    representation: 'word-source',
    selection: 'reading.txt',
    defaultFileName: 'doc.md',
    main: 'doc.md',
    mainFiles: [{ name: 'doc.md', data: Buffer.from('# Remote Markdown\n', 'utf8'), encoding: 'utf8' }],
    assetFiles: [],
    assetRecords: [],
    evidenceFiles: [],
    coverage: { selectedProcessingComplete: true, projectionComplete: true, assets: 'not-applicable', semanticQuality: 'not-verified' },
    alerts: [
      { code: 'DUP_ALERT', severity: 'warning', message: 'Repeated warning.' },
      { code: 'DUP_ALERT', severity: 'warning', message: 'Repeated warning.' },
    ],
  };
  const fileResult = await publishExport(ctx, {}, {
    source: { path: 'doc.docx' },
    workspace,
    prepared: textPrepared,
    outputPlan: {
      kind: 'file',
      rawOutput: 'notes.md',
      assets: { enabled: false },
      evidence: { enabled: true, externalDir: 'notes-ev' },
      preferDirectoryWhenManaged: false,
    },
    assertFresh() {},
  });
  assert.equal(fileResult.delivery, 'file');
  assert.equal(store.get(resolve(workspace, 'notes.md')), '# Remote Markdown\n');
  const remoteManifest = JSON.parse(store.get(resolve(workspace, 'notes-ev', 'manifest.json')));
  assert.equal(remoteManifest.schemaVersion, undefined);
  assert.equal(remoteManifest.files[0].relativePath, 'notes.md');
  assert.equal(remoteManifest.alerts.length, 1);
  assert.equal(fileResult.evidence.manifestPath, 'remote://project/notes-ev/manifest.json');

  const publishDirectory = prepared => publishExport(ctx, {}, {
    source: { path: 'doc.docx' }, workspace, prepared,
    outputPlan: { kind: 'directory', rawOutput: 'bundle', assets: { enabled: false },
      evidence: { enabled: false }, preferDirectoryWhenManaged: false },
    assertFresh() {},
  });
  const before = store.size;
  await assert.rejects(publishDirectory({ ...textPrepared, main: 'missing.md' }), { code: 'DOCUMENT_WORKER_PROTOCOL' });
  assert.equal(store.size, before);
  const result = await publishDirectory(textPrepared);
  assert.equal(result.directory.path, 'remote://project/bundle');
  assert.equal(result.directory.mainFilePath, 'remote://project/bundle/doc.md');
  assert.equal(result.directory.files[0].relativePath, 'doc.md');
  assert.equal(store.get(resolve(workspace, 'bundle', 'doc.md')), '# Remote Markdown\n');

  const binaryPrepared = {
    ...textPrepared,
    format: 'pdf',
    category: 'convert',
    defaultFileName: 'doc.pdf',
    main: 'doc.pdf',
    mainFiles: [{ name: 'doc.pdf', data: Buffer.from('%PDF-1.4\n'), encoding: 'binary' }],
  };
  await assert.rejects(
    publishExport(ctx, {}, {
      source: { path: 'doc.docx' },
      workspace,
      prepared: binaryPrepared,
      outputPlan: {
        kind: 'file',
        rawOutput: 'doc.pdf',
        assets: { enabled: false },
        evidence: { enabled: false },
        preferDirectoryWhenManaged: false,
      },
      assertFresh() {},
    }),
    error => error.code === 'DOCUMENT_BACKEND_UNAVAILABLE' && /LocalFileSystem/.test(error.message),
  );

  const mergedMd = await portableResource(
    { config: { grid: {}, maxRangeCells: 1000, maxArtifactBytes: 1024 * 1024 }, registry: {} },
    { resources: {} },
    {
      lines: [
        'First part of a long paragraph',
        '[continued]  and continued text with [inline image 1].',
        'Second paragraph.',
      ],
      references: [],
    },
    'markdown',
    [{ route: 'figures/1/image.png', name: 'assets/image-001.png', label: 'Cover', lines: [{ start: 2, end: 2 }] }],
  );
  assert.equal(
    mergedMd,
    'First part of a long paragraph and continued text with ![Cover](assets/image-001.png).\nSecond paragraph.\n',
  );
});

test('Markdown fence protection preserves Mermaid arrows and adapts backtick length', async () => {
  const mdInput = [
    'Before <raw> & <s>strike</s> <mark>hi</mark> <span data-emphasis="underDot">dot</span>',
    '```mermaid',
    'flowchart LR',
    '  n1["A & B"] --> n2["C < D"]',
    '  n2 <--> n3["E"]',
    '```',
    'After <raw>',
  ].join('\n');
  const escaped = escapePortableMarkdown(mdInput);
  assert.match(escaped, /^Before &lt;raw&gt; &amp; <s>strike<\/s> <mark>hi<\/mark> <span data-emphasis="underDot">dot<\/span>/);
  assert.ok(escaped.includes('  n1["A & B"] --> n2["C < D"]'));
  assert.ok(escaped.includes('  n2 <--> n3["E"]'));
  assert.ok(!escaped.includes('--&gt;'));
  assert.ok(escaped.endsWith('After &lt;raw&gt;'));

  const resource = {
    lines: ['[Slide 1]', '[connections]', '```mermaid', 'flowchart LR', '  n1["A"] --> n2["B"]', '```'],
  };
  const exportedMd = await portableResource({}, {}, resource, 'markdown');
  assert.ok(exportedMd.includes('  n1["A"] --> n2["B"]'));
  assert.ok(!exportedMd.includes('--&gt;'));

  const exportedHtml = await portableResource({}, {}, resource, 'html');
  assert.ok(exportedHtml.includes('<pre><code class="language-mermaid">flowchart LR\n  n1[&quot;A&quot;] --&gt; n2[&quot;B&quot;]</code></pre>'));

  const adaptive = renderConnectionsMermaid([
    { fromId: '1', toId: '2', fromText: 'Code ``` block', toText: 'Next', relation: '->' },
  ]);
  assert.equal(adaptive?.[0], '````mermaid');
  assert.equal(adaptive?.at(-1), '````');
});

test('export SDK shares fields and the publisher contract requires exactly the selected delivery', () => {
  assert.equal('oneOf' in exportSdkSchema, false);
  const mainFileProp = exportSdkSchema.properties.directory.properties.mainFilePath;
  assert.equal(mainFileProp.type, 'string');
  assert.ok(mainFileProp.description && !mainFileProp.description.endsWith('.'));
  assert.equal(exportSdkSchema.properties.directory.properties.mainFile, undefined);

  const base = {
    kind: 'docio-export',
    status: 'complete',
    root: 'docio://a.docx',
    source: { displayPath: '/a.docx', format: 'docx', mount: 'a.docx', locationKind: 'structural' },
    format: 'markdown',
    category: 'extract',
    representation: 'word-source',
    selection: 'reading.txt',
    coverage: { selectedProcessingComplete: true, projectionComplete: true, assets: 'not-applicable', semanticQuality: 'not-verified' },
    notes: [],
  };
  const dirOk = {
    ...base,
    delivery: 'directory',
    directory: { path: '/out', mainFilePath: '/out/a.md', fileCount: 1, payloadBytes: 10, totalBytes: 10, files: [{ relativePath: 'a.md', bytes: 10, sha256: '0'.repeat(64) }] },
  };
  const dirLegacy = {
    ...base,
    delivery: 'directory',
    directory: { path: '/out', mainFile: '/out/a.md', fileCount: 1, payloadBytes: 10, totalBytes: 10, files: [{ relativePath: 'a.md', bytes: 10, sha256: '0'.repeat(64) }] },
  };
  const file = { path: '/out/a.md', bytes: 10, sha256: '0'.repeat(64) };
  assert.deepEqual(validateJsonSchemaValue(exportSchema, { ...base, delivery: 'file', file }), []);
  for (const invalid of [{ ...dirOk, file }, { ...base, delivery: 'file' }, { ...base, delivery: 'directory' },
    { ...dirOk, delivery: 'file' }]) assert.ok(validateJsonSchemaValue(exportSchema, invalid).length);
  assert.deepEqual(validateJsonSchemaValue(exportSchema, dirOk), []);
  assert.deepEqual(validateJsonSchemaValue(exportSdkSchema, dirOk), []);
  assert.ok(validateJsonSchemaValue(exportSchema, dirLegacy).length > 0);
});

test('Markdown fences match their delimiter and length, leaving surrounding prose escaped', async () => {
  const backticks = '\x60'.repeat(3);
  const body = [
    '~~~', backticks, '~~~~ extra', '  A --- B', '  B <--> C', 'a < b & <script>danger</script>',
  ];
  const lines = ['a < b & <script>unsafe</script>', '  ~~~~mermaid', ...body, ' ~~~~~\t',
    '| a<br>b | $a<b$ |', '<span style="color:red">answer</span> and <raw>'];
  const expected = ['a &lt; b &amp; &lt;script&gt;unsafe&lt;/script&gt;', ...lines.slice(1, -1),
    '<span style="color:red">answer</span> and &lt;raw&gt;'].join('\n');
  assert.equal(escapePortableMarkdown(lines.join('\r\n')), expected);
  assert.equal((await portableResource({}, {}, { lines }, 'markdown')).trimEnd(), expected);
  const html = await portableResource({}, {}, { lines }, 'html');
  assert.match(html, /class="language-mermaid"/);
  assert.doesNotMatch(html, /<script>/);
  assert.match(html, /&lt;script&gt;danger/);
  assert.equal(escapePortableMarkdown(backticks + 'bad\x60lang\n<raw>'), backticks + 'bad\x60lang\n&lt;raw&gt;');
  assert.equal(escapePortableMarkdown('    ~~~\n<raw>'), '    ~~~\n&lt;raw&gt;');
  const hostile = await portableResource({}, {}, { lines: ['~~~html" onclick="x', '<svg onload="x">', '~~~'] }, 'html');
  assert.doesNotMatch(hostile, /<svg|onclick|class=/);
  assert.match(hostile, /&lt;svg/);
});

test('paragraph columns are exported once from their typed cells with safe script markup', async () => {
  const blocks = [
    { heading: true, cells: ['Proof', 'Reason'] },
    { cells: ['Q<sub>2</sub>', 'x<y'] },
    { cells: ['P', '<img src="a">'] },
  ].map((alignedColumns, i) => ({ alignedColumns, startLine: i + 1, endLine: i + 1 }));
  const view = { lines: ['header', 'record 1', 'record 2'], blocks };
  const html = await portableResource({}, {}, view, 'html');
  assert.equal((html.match(/<tr>/gu) ?? []).length, 3);
  assert.match(html, /<th scope="col"[^>]*>Proof<\/th>/u);
  assert.match(html, /Q<sub>2<\/sub><\/td>/u);
  assert.match(html, /x&lt;y/u);
  assert.doesNotMatch(html, /<img|record|header/u);
  const md = await portableResource({}, {}, view, 'markdown');
  assert.match(md, /\| Proof \| Reason \|\n\| --- \| --- \|\n\| Q<sub>2<\/sub> \| x&lt;y \|/u);
  assert.doesNotMatch(md, /<img|record|header/u);
});

});
