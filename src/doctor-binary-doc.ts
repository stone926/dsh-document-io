export const DOCTOR_DOC_TEXT = 'docio binary Word';

export function doctorBinaryDocument(): Buffer {
  const end = 0xfffffffe, free = 0xffffffff;
  const header = Buffer.alloc(512), fat = Buffer.alloc(512, 0xff), directory = Buffer.alloc(512);
  Buffer.from('d0cf11e0a1b11ae1', 'hex').copy(header);
  [0x3e, 3, 0xfffe, 9, 6].forEach((value, index) => header.writeUInt16LE(value, 24 + index * 2));
  [1, 1, 0, 4096, end, 0, end, 0].forEach((value, index) => header.writeUInt32LE(value, 44 + index * 4));
  header.fill(0xff, 80);
  fat.writeUInt32LE(0xfffffffd, 0);
  fat.writeUInt32LE(end, 4);
  for (let sector = 2; sector < 18; sector++) fat.writeUInt32LE(sector === 9 || sector === 17 ? end : sector + 1, sector * 4);
  function entry(id: number, name: string, kind: number, start: number, size: number, left = free, child = free) {
    const offset = id * 128;
    const bytes = directory.write(name + '\0', offset, 'utf16le');
    directory.writeUInt16LE(bytes, offset + 64);
    directory[offset + 66] = kind;
    directory[offset + 67] = 1;
    [left, free, child].forEach((value, index) => directory.writeUInt32LE(value, offset + 68 + index * 4));
    directory.writeUInt32LE(start, offset + 116);
    directory.writeUInt32LE(size, offset + 120);
  }
  entry(0, 'Root Entry', 5, end, 0, free, 1);
  entry(1, 'WordDocument', 2, 2, 4096, 2);
  entry(2, '0Table', 2, 10, 4096);
  directory[2 * 128 + 67] = 0;
  const doc = Buffer.alloc(4096), table = Buffer.alloc(4096);
  doc.writeUInt16LE(0xa5ec); doc.writeUInt16LE(0xc1, 2);
  doc.writeUInt16LE(14, 32); doc.writeUInt16LE(22, 62); doc.writeUInt16LE(93, 152);
  const text = DOCTOR_DOC_TEXT + '\r';
  doc.writeUInt32LE(text.length, 76);
  doc.write(text, 2048, 'utf16le');
  table[0] = 2; table.writeUInt32LE(16, 1); table.writeUInt32LE(text.length, 9); table.writeUInt32LE(2048, 15);
  doc.writeUInt32LE(21, 154 + 33 * 8 + 4);
  return Buffer.concat([header, fat, directory, doc, table]);
}
