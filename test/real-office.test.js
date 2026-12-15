import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFile, writeFile, mkdir, readdir } from 'node:fs/promises';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { inflateRawSync } from 'node:zlib';
import { Context } from '@deepseek-ai/cordis';
import { OfficeKit } from '@deepseek-ai/dsh-office-kit';
import { OfficeHost } from '../dist/office/office-host.js';
import { HostOfficeFiles } from '../dist/office/host-office-files.js';
import { OfficeNormalizer } from '../dist/office/office-normalizer.js';
import { OfficePdfAdapter } from '../dist/office/office-pdf-adapter.js';
import { nativeOfficeTest } from './native-office-scratch.js';

const enabled = process.env.DSH_DOCUMENT_OFFICE_REAL === '1';
const fixtures = fileURLToPath(new URL('./fixtures/office/', import.meta.url));
const cases = [['simple.doc', 'doc', 'docx', '4876e828e62d490fa188c7c4e47013e2e0dfdf02f5903dfd374bc0d2b2049ca1'],
  ['SimpleWithFormula.xls', 'xls', 'xlsx', '73a99975b9ad250669bd49ffe2223ed50df8324775acfbc612740d38827913c9'],
  ['basic_test_ppt_file.ppt', 'ppt', 'pptx', 'e8fd4c38ad72ce3735acbca0b60dd5870fb60f819c169e3947d166f4f1bcc79d']];
const hash = data => createHash('sha256').update(data).digest('hex');

function members(bytes) {
  const found = new Map();
  for (let pos = 0; pos + 46 <= bytes.length; pos++) {
    if (bytes.readUInt32LE(pos) !== 0x02014b50) continue;
    const nameLength = bytes.readUInt16LE(pos + 28), compressedSize = bytes.readUInt32LE(pos + 20), local = bytes.readUInt32LE(pos + 42);
    const name = bytes.subarray(pos + 46, pos + 46 + nameLength).toString();
    const offset = local + 30 + bytes.readUInt16LE(local + 26) + bytes.readUInt16LE(local + 28);
    const compressed = bytes.subarray(offset, offset + compressedSize);
    const content = bytes.readUInt16LE(pos + 10) === 0 ? compressed : inflateRawSync(compressed, { maxOutputLength: 16 * 1024 * 1024 });
    if (name.endsWith('.xml')) found.set(name, content.toString());
    pos += 45 + nameLength + bytes.readUInt16LE(pos + 30) + bytes.readUInt16LE(pos + 32);
  }
  return found;
}

nativeOfficeTest('shared DSH Office normalizes real CFB DOC/XLS/PPT with semantic readback and original hashes unchanged', { skip: !enabled && 'Set DSH_DOCUMENT_OFFICE_REAL=1 with the audited installed runtime; a skip is not real-backend evidence', timeout: 360000 }, async (t, root) => {
  const ctx = new Context();
  t.after(() => ctx.fiber.dispose());
  const limits = { maxInputBytes: 16 * 1024 * 1024, maxOutputBytes: 32 * 1024 * 1024 };
  const provider = new OfficeKit(ctx, OfficeKit.Config({ ...limits, outputDirectory: join(root, 'office-output'),
    timeoutMs: 120000, maxConcurrentConversions: 1, maxLoadedFontBytes: 128 * 1024 * 1024 }));
  await ctx.fiber.await();
  const host = new OfficeHost(() => ctx.get('officeKit'));
  const files = new HostOfficeFiles(host, limits);
  const health = await files.health('normalize');
  assert.equal(health.generation, provider.generation);
  const normalizer = new OfficeNormalizer({ files });
  const adapter = new OfficePdfAdapter({ host, ...limits });
  for (const [name, format, target, expectedHash] of cases) {
    const bytes = await readFile(join(fixtures, name));
    assert.equal(hash(bytes), expectedHash);
    assert.equal(bytes.subarray(0, 8).toString('hex'), 'd0cf11e0a1b11ae1');
    const directory = join(root, format); await mkdir(directory, { mode: 0o700 });
    const file = join(directory, `source.${format}`); await writeFile(file, bytes, { flag: 'wx', mode: 0o600 });
    const source = { identity: `public-poi-${format}`, scope: 'real-office-test', version: 'fixture-1', size: bytes.length,
      stat: async () => ({ kind: 'file', version: 'fixture-1', size: bytes.length }), open: async function* () { yield await readFile(file); } };
    const artifact = await normalizer.normalize({ directory, file, hash: expectedHash, version: source.version }, format,
      { source, sourceIdentity: source.identity, expectedGeneration: health.generation });
    assert.equal(artifact.format, target); assert.equal(artifact.manifest.explicitRecalculation, false);
    assert.equal(artifact.manifest.sourceSha256, expectedHash); assert.equal(hash(await readFile(file)), expectedHash);
    const output = await readFile(artifact.file), xml = members(output);
    assert.equal(artifact.manifest.normalizedSha256, hash(output));
    assert.equal(artifact.manifest.engineBackend, 'dsh-office-kit');
    assert.ok((await readdir(artifact.directory)).includes('manifest.json'));
    if (format === 'doc') assert.match(xml.get('word/document.xml'), /This is a simple file created with Word 97-SR2/);
    if (format === 'ppt') {
      const slides = [...xml].filter(([part]) => /^ppt\/slides\/slide\d+\.xml$/.test(part));
      assert.equal(slides.length, 2); assert.match(slides.map(([, text]) => text).join('\n'), /This is a test title/);
      assert.ok([...xml.keys()].some(part => /^ppt\/notesSlides\/notesSlide\d+\.xml$/.test(part)));
    }
    if (format === 'xls') {
      assert.match(xml.get('xl/workbook.xml'), /<sheet /);
      assert.ok([...xml].some(([part, text]) => part.startsWith('xl/worksheets/') && /<f(?:\s[^>]*)?>/.test(text)), 'Stored formula must survive XLS normalization');
    }
    const rendered = await adapter.convert({ source, format });
    assert.ok(rendered.pdf.length > 1000);
    assert.equal(Buffer.from(rendered.pdf.subarray(0, 5)).toString('ascii'), '%PDF-');
    assert.equal(hash(await readFile(join(fixtures, name))), expectedHash);
  }
});
