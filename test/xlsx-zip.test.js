import assert from 'node:assert/strict';
import test from 'node:test';
import { zipSync } from 'fflate';
import { XlsxZip } from '../dist/xlsx-zip.js';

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
