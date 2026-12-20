import test from 'node:test';
import assert from 'node:assert/strict';
import { deflateSync } from 'node:zlib';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import { createHash } from 'node:crypto';
import { decodeKindleFont, extractKindleFontResources, kindleResourceRecord } from '../dist/ebook/ebook-kindle-resources.js';
import { DEFAULTS } from '../dist/document-service.js';
import { parseEbook } from '../dist/ebook/ebook-parser.js';
import { fontWithCmap } from './word-embedded-font-fixture.js';
import { mobiFixture } from './ebook-fixtures.js';

function font() {
  const result = Buffer.alloc(1600);
  result.writeUInt32BE(0x00010000); result.writeUInt16BE(1, 4);
  result.write('name', 12); result.writeUInt32BE(28, 20); result.writeUInt32BE(result.length - 28, 24);
  for (let i = 28; i < result.length; i++) result[i] = i % 251;
  return result;
}

test('MOBI reading binds a private character to the numbered FONT record selected by CSS', async t => {
  const directory = await mkdtemp(join(tmpdir(), 'kindle-character-source-'));
  t.after(() => rm(directory, { recursive: true, force: true }));
  const html = '<html><head><style>@font-face{font-family:P;src:url("kindle:embed:0001?mime=font/ttf")}.p{font-family:P}</style></head>'
    + '<body><p class="p">Private &#xE123;</p><p>Other &#xE123;</p></body></html>';
  const program = fontWithCmap([[0xe123, 1], [0x0416, 1]]);
  const bytes = container(record(3, 16, program), mobiFixture({ html, exth: false }));
  const source = join(directory, 'book.mobi');
  await writeFile(source, bytes);
  const result = await parseEbook(source, 'mobi', DEFAULTS, directory);
  assert.match(result.view, /Private Ж\nOther \[unknown symbol\]/);
  const proof = result.document.sections[0].characterRecovery[0].changes[0].font;
  assert.equal(proof.href, 'kindle:embed:1');
  assert.equal(proof.programSha256, createHash('sha256').update(program).digest('hex'));
});
function record(flags = 0, keyLength = 16, raw = font()) {
  const key = flags & 2 ? Buffer.alloc(keyLength, 0xa5) : Buffer.alloc(0);
  const data = flags & 1 ? deflateSync(raw) : Buffer.from(raw);
  if (flags & 2) for (let i = 0; i < Math.min(keyLength === 16 ? 1024 : 1040, data.length); i++) data[i] ^= key[i % key.length];
  const header = Buffer.alloc(24); header.write('FONT'); header.writeUInt32BE(raw.length, 4); header.writeUInt32BE(flags, 8); header.writeUInt32BE(24 + key.length, 12); header.writeUInt32BE(key.length, 16); header.writeUInt32BE(key.length ? 24 : 0, 20);
  return Buffer.concat([header, key, data]);
}
function container(resource, source = mobiFixture()) {
  const count = source.readUInt16BE(76), offsets = Array.from({ length: count }, (_, i) => source.readUInt32BE(78 + i * 8));
  const records = offsets.map((at, i) => Buffer.from(source.subarray(at, offsets[i + 1] ?? source.length)));
  records[0].writeUInt32BE(records.length, 108); records.push(resource);
  const header = Buffer.alloc(78 + records.length * 8 + 2); source.copy(header, 0, 0, 78); header.writeUInt16BE(records.length, 76);
  let at = header.length; for (let i = 0; i < records.length; i++) { header.writeUInt32BE(at, 78 + i * 8); at += records[i].length; }
  return Buffer.concat([header, ...records]);
}

test('Kindle FONT decodes raw, compressed and XOR variants with original bytes intact', () => {
  for (const flags of [0, 1, 2, 3]) for (const keyLength of [16, 20]) {
    const raw = record(flags, keyLength), copy = Buffer.from(raw), decoded = decodeKindleFont(raw, 2048);
    assert.deepEqual(decoded.bytes, font()); assert.deepEqual(raw, copy); assert.equal(decoded.mimeType, 'font/ttf');
  }
});

test('Kindle FONT rejects bad XOR bounds, checksum, declared lengths and font table bounds before publication', () => {
  for (const change of [raw => raw.writeUInt32BE(999, 12), raw => raw.writeUInt32BE(0, 16), raw => raw.writeUInt32BE(999, 20), raw => raw.writeUInt32BE(8, 8)]) {
    const raw = record(3); change(raw); assert.throws(() => decodeKindleFont(raw, 2048), { code: 'DOCUMENT_CORRUPT' });
  }
  const checksum = record(1); checksum[checksum.length - 1] ^= 255; assert.throws(() => decodeKindleFont(checksum, 2048), { code: 'DOCUMENT_CORRUPT' });
  const tooShort = record(1); tooShort.writeUInt32BE(font().length - 1, 4); assert.throws(() => decodeKindleFont(tooShort, 2048), { code: 'DOCUMENT_CORRUPT' });
  const tooLong = record(0); tooLong.writeUInt32BE(font().length + 1, 4); assert.throws(() => decodeKindleFont(tooLong, 2048), { code: 'DOCUMENT_CORRUPT' });
  const table = record(0); table.writeUInt32BE(2000, 24 + 20); assert.throws(() => decodeKindleFont(table, 2048), { code: 'DOCUMENT_CORRUPT' });
  assert.throws(() => decodeKindleFont(record(1), 100), { code: 'DOCUMENT_TOO_LARGE' });
});

test('Kindle CSS fonts publish decoded hashes and deduplicated inventory while preserving source record hashes', async t => {
  const directory = await mkdtemp(join(tmpdir(), 'ebook-kindle-font-')); t.after(() => rm(directory, { recursive: true, force: true }));
  const raw = record(3), book = container(raw), refs = ['kindle:embed:0001', 'kindle:embed:0001?mime=font/ttf'];
  assert.deepEqual(kindleResourceRecord(book, refs[0], 2048), raw);
  assert.throws(() => kindleResourceRecord(book, 'kindle:embed:000w', 2048), { code: 'DOCUMENT_CORRUPT' });
  const result = await extractKindleFontResources(book, directory, refs, { ...DEFAULTS, maxArtifactBytes: font().length });
  assert.equal(result.resources.length, 2); assert.equal(result.files.length, 1); assert.equal(result.bytes, font().length); assert.deepEqual(result.issues, []);
  assert.equal(result.resources[0].sourceSha256, createHash('sha256').update(raw).digest('hex'));
  assert.equal(result.resources[0].decodedSha256, result.files[0].sha256);
  assert.deepEqual(await readFile(join(directory, result.files[0].path)), font());
});
