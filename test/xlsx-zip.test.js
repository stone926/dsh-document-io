import assert from 'node:assert/strict';
import test from 'node:test';
import { zipSync } from 'fflate';
import iconv from 'iconv-lite';
import { XlsxZip } from '../dist/xlsx/xlsx-zip.js';

function streamedMember({ wide, signed }) {
  const content = Buffer.from('Office ZIP streamed member');
  const base = Buffer.from(zipSync({ 'part.xml': [content, { level: 0 }] }));
  const directory = base.readUInt32LE(base.length - 22 + 16);
  const descriptor = Buffer.alloc((signed ? 4 : 0) + (wide ? 20 : 12));
  const crcOffset = signed ? 4 : 0;
  if (signed) descriptor.writeUInt32LE(0x08074b50);
  descriptor.writeUInt32LE(base.readUInt32LE(14), crcOffset);
  if (wide) {
    descriptor.writeBigUInt64LE(BigInt(content.length), crcOffset + 4);
    descriptor.writeBigUInt64LE(BigInt(content.length), crcOffset + 12);
  } else {
    descriptor.writeUInt32LE(content.length, crcOffset + 4);
    descriptor.writeUInt32LE(content.length, crcOffset + 8);
  }
  base.writeUInt16LE(wide ? 45 : 20, 4);
  base.writeUInt16LE(8, 6);
  base.fill(0, 14, 26);
  base.writeUInt16LE(8, directory + 8);
  base.writeUInt32LE(directory + descriptor.length, base.length - 22 + 16);
  return {
    bytes: Buffer.concat([base.subarray(0, directory), descriptor, base.subarray(directory)]),
    content, dataAt: directory - content.length, crcAt: directory + crcOffset,
  };
}

async function readMember(zip) {
  const chunks = [];
  for await (const chunk of zip.read('part.xml', 100)) chunks.push(chunk);
  return Buffer.concat(chunks);
}

test('Office ZIP admits a short zero suffix only beyond an intact directory and comment', async () => {
  const { bytes, content } = streamedMember({ wide: false, signed: true });
  const original = Buffer.from(bytes);
  for (const size of [0, 1, 8, 15, 16, 512]) {
    const comment = Buffer.from('saved');
    const file = Buffer.concat([original, comment, Buffer.alloc(size)]);
    file.writeUInt16LE(comment.length, original.length - 2);
    const expected = Buffer.from(file);
    assert.deepEqual(await readMember(await XlsxZip.open(file, {})), content);
    assert.deepEqual(file, expected);
  }
  const padded = Buffer.concat([bytes, Buffer.alloc(8)]);
  const truncated = Buffer.from(padded);
  truncated.writeUInt16LE(9, bytes.length - 2);
  const badDirectory = Buffer.from(padded);
  badDirectory[bytes.length - 6] ^= 1;
  for (const file of [truncated, badDirectory, Buffer.concat([original, Buffer.alloc(513)]),
    Buffer.concat([original, Buffer.of(0, 1, 0)])]) await assert.rejects(XlsxZip.open(file, {}), { code: 'DOCUMENT_CORRUPT' });
});

test('streamed ZIP descriptors support signed and unsigned 32-bit and ZIP64 member sizes', async () => {
  for (const wide of [false, true]) {
    for (const signed of [false, true]) {
      const { bytes, content } = streamedMember({ wide, signed });
      const archive = await XlsxZip.open(bytes, {});
      assert.deepEqual(await readMember(archive), content);
    }
  }
});

test('ZIP64 member size, CRC descriptor, and actual decompressed bytes are checked', async () => {
  const { bytes, dataAt, crcAt } = streamedMember({ wide: true, signed: true });
  const wrongSize = Buffer.from(bytes);
  wrongSize[crcAt + 12] ^= 1;
  await assert.rejects(XlsxZip.open(wrongSize, {}), { code: 'DOCUMENT_CORRUPT' });
  const wrongDescriptorCrc = Buffer.from(bytes);
  wrongDescriptorCrc[crcAt] ^= 1;
  await assert.rejects(XlsxZip.open(wrongDescriptorCrc, {}), { code: 'DOCUMENT_CORRUPT' });
  const wrongMember = Buffer.from(bytes);
  wrongMember[dataAt] ^= 1;
  const archive = await XlsxZip.open(wrongMember, {});
  await assert.rejects(readMember(archive), { code: 'DOCUMENT_CORRUPT' });
});

test('non-UTF-8 GB18030 ZIP member names resolve through reversible encoding aliases', async () => {
  const gbkBytes = iconv.encode('xl/表1.xml', 'gb18030');
  const placeholder = 'x'.repeat(gbkBytes.length);
  const content = Buffer.from('<worksheet/>');
  const raw = Buffer.from(zipSync({ [placeholder]: [content, { level: 0 }] }));
  const localPos = raw.indexOf(Buffer.from(placeholder, 'ascii'));
  const centralPos = raw.indexOf(Buffer.from(placeholder, 'ascii'), localPos + 1);
  gbkBytes.copy(raw, localPos);
  gbkBytes.copy(raw, centralPos);
  raw.writeUInt16LE(raw.readUInt16LE(6) & ~0x800, 6);
  const centralHeader = raw.readUInt32LE(raw.length - 22 + 16);
  raw.writeUInt16LE(raw.readUInt16LE(centralHeader + 8) & ~0x800, centralHeader + 8);
  const archive = await XlsxZip.open(raw, {});
  assert.equal(archive.has('xl/表1.xml'), true);
  const chunks = [];
  for await (const chunk of archive.read('xl/表1.xml', 100)) chunks.push(chunk);
  assert.deepEqual(Buffer.concat(chunks), content);
});

test('a 0-byte root directory entry "/" is ignored while non-empty or absolute member paths are rejected', async () => {
  const payload = Buffer.from('<document/>');
  for (const level of [0, 6]) {
    const raw = Buffer.from(zipSync({ '/': [Buffer.alloc(0), { level }], 'word/document.xml': [payload, { level: 0 }] }));
    const archive = await XlsxZip.open(raw, {});
    assert.equal(archive.has('/'), false);
    assert.deepEqual(archive.physicalNames, ['word/document.xml']);
    assert.deepEqual(archive.readSync('word/document.xml', 100), payload);
  }
  const nonEmptyRoot = Buffer.from(zipSync({ '/': [Buffer.from('x'), { level: 0 }], 'word/document.xml': [payload, { level: 0 }] }));
  await assert.rejects(XlsxZip.open(nonEmptyRoot, {}), { code: 'DOCUMENT_CORRUPT' });
  const absolutePath = Buffer.from(zipSync({ '/word/document.xml': [payload, { level: 0 }] }));
  await assert.rejects(XlsxZip.open(absolutePath, {}), { code: 'DOCUMENT_CORRUPT' });
});

