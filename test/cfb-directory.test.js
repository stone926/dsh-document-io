import test from 'node:test';
import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { detectCfbDocument, hasCfbSignature } from '../dist/cfb/cfb-directory.js';
import { compoundFile, rootWith, END, NONE, ROOT, STORAGE } from './cfb-fixture.js';

const config = { maxArchiveEntries: 50000 };

const fails = (bytes, code, limits = config) => assert.throws(() => detectCfbDocument(bytes, limits), { code });

test('real legacy documents name their format by their main stream', async () => {
  for (const [name, format] of [['simple.doc', 'doc'], ['SimpleWithFormula.xls', 'xls'], ['basic_test_ppt_file.ppt', 'ppt']]) {
    const bytes = await readFile(new URL(`./fixtures/office/${name}`, import.meta.url));
    assert.ok(hasCfbSignature(bytes));
    assert.equal(detectCfbDocument(bytes, config), format, name);
  }
  assert.equal(hasCfbSignature(Buffer.from('%PDF-1.7')), false);
});

test('root-level main streams decide the format; names compare without case', () => {
  assert.equal(detectCfbDocument(compoundFile(rootWith('WordDocument', '1Table')), config), 'doc');
  assert.equal(detectCfbDocument(compoundFile(rootWith('SummaryInformation', 'WORKBOOK')), config), 'xls');
  assert.equal(detectCfbDocument(compoundFile(rootWith('book')), config), 'xls');
  assert.equal(detectCfbDocument(compoundFile(rootWith('Current User', 'PowerPoint Document', 'Pictures')), config), 'ppt');
  assert.equal(detectCfbDocument(compoundFile(rootWith('Workbook', 'Book')), config), 'xls');
  assert.equal(detectCfbDocument(compoundFile(rootWith({ name: 'WordDocument', type: STORAGE })), config), 'doc');
  assert.equal(detectCfbDocument(compoundFile(rootWith('WordDocument', 'Data'), { shift: 12 }), config), 'doc');
  const many = rootWith(...Array.from({ length: 40 }, (_, index) => `Stream ${index}`), 'PowerPoint Document');
  assert.equal(detectCfbDocument(compoundFile(many), config), 'ppt');
});

test('containers without exactly one main stream are refused by what they hold', () => {
  fails(compoundFile(rootWith('WordDocument', 'Workbook')), 'DOCUMENT_TYPE_MISMATCH');
  fails(compoundFile(rootWith('Contents', 'CompObj')), 'DOCUMENT_TYPE_MISMATCH');
  fails(compoundFile(rootWith()), 'DOCUMENT_TYPE_MISMATCH');
  fails(compoundFile(rootWith('EncryptionInfo', 'EncryptedPackage')), 'DOCUMENT_ENCRYPTED');
  fails(compoundFile(rootWith('encryptedpackage')), 'DOCUMENT_ENCRYPTED');
  assert.equal(detectCfbDocument(compoundFile(rootWith('WordDocument', 'EncryptionInfo')), config), 'doc');
  const nested = [{ name: 'Root Entry', type: ROOT, child: 1 }, { name: 'ObjectPool', type: STORAGE, child: 2 }, { name: 'WordDocument' }];
  fails(compoundFile(nested), 'DOCUMENT_TYPE_MISMATCH');
});

test('the entry budget counts streams and storages of the whole tree', () => {
  const nested = [{ name: 'Root Entry', type: ROOT, child: 1 }, { name: 'WordDocument', right: 2 },
    { name: 'ObjectPool', type: STORAGE, child: 3 }, { name: 'Ole', right: 4 }, { name: 'Contents' }];
  assert.equal(detectCfbDocument(compoundFile(nested), { maxArchiveEntries: 4 }), 'doc');
  fails(compoundFile(nested), 'DOCUMENT_TOO_LARGE', { maxArchiveEntries: 3 });
});

test('a directory that cannot be read is a corrupt container', () => {
  const valid = compoundFile(rootWith('WordDocument'));
  for (const length of [8, 100, 511]) fails(valid.subarray(0, length), 'DOCUMENT_CORRUPT');
  fails(compoundFile(rootWith('WordDocument'), { change: file => { file.writeUInt32LE(400, 76); } }), 'DOCUMENT_CORRUPT');
  fails(valid.subarray(0, 512 + 100), 'DOCUMENT_CORRUPT');
  for (const first of [END, NONE, 5000]) fails(compoundFile(rootWith('WordDocument'), { change: file => { file.writeUInt32LE(first, 48); } }), 'DOCUMENT_CORRUPT');
  fails(compoundFile(rootWith('WordDocument'), { change: file => { file.writeUInt32LE(1, 72); file.writeUInt32LE(0, 68); } }), 'DOCUMENT_CORRUPT');
  fails(compoundFile(rootWith('WordDocument'), { change: file => { file.writeUInt32LE(110, 44); file.writeUInt32LE(1, 72); file.writeUInt32LE(1, 68); } }), 'DOCUMENT_CORRUPT');
  fails(compoundFile(rootWith('WordDocument'), { change: file => { file.writeUInt16LE(1, 30); } }), 'DOCUMENT_CORRUPT');
});

test('oddities that leave the directory readable are tolerated and never loop', () => {
  const odd = compoundFile(rootWith('WordDocument'), { change: file => {
    file.fill(7, 8, 24); file.writeUInt16LE(9, 26); file.writeUInt16LE(0x1234, 28); file.writeUInt16LE(11, 32); file.writeUInt32LE(3, 56);
  } });
  assert.equal(detectCfbDocument(odd, config), 'doc');
  assert.equal(detectCfbDocument(compoundFile(rootWith({ name: 'Workbook', left: 900 }, 'Other')), config), 'xls');
  const cyclic = [{ name: 'Root Entry', type: ROOT, child: 1 }, { name: 'A', right: 2 }, { name: 'PowerPoint Document', right: 1, left: 2 }];
  assert.equal(detectCfbDocument(compoundFile(cyclic), config), 'ppt');
  const taken = [{ name: 'Root Entry', type: ROOT, child: 1 }, { name: 'Z', left: 2, right: 3 }, { name: 'Pool', type: STORAGE, child: 3 }, { name: 'WordDocument' }];
  fails(compoundFile(taken), 'DOCUMENT_TYPE_MISMATCH');
  const kept = [{ name: 'Root Entry', type: ROOT, child: 1 }, { name: 'WordDocument', right: 2 }, { name: 'Pool', type: STORAGE, child: 1 }];
  assert.equal(detectCfbDocument(compoundFile(kept), config), 'doc');
  const looped = compoundFile(rootWith('WordDocument'), { change: (file, { table }) => { file.writeUInt32LE(1, table + 4); } });
  assert.equal(detectCfbDocument(looped, config), 'doc');
  const cut = compoundFile(rootWith('Workbook'));
  assert.equal(detectCfbDocument(cut.subarray(0, 2 * 512 + 300), config), 'xls');
  const long = 'N'.repeat(31);
  const named = compoundFile([{ name: 'Root Entry', type: ROOT, child: 1 }, { name: 'WordDocument', nameBytes: 26 + 40 }]);
  fails(named, 'DOCUMENT_TYPE_MISMATCH');
  assert.equal(detectCfbDocument(compoundFile(rootWith(long, 'Book')), config), 'xls');
});
