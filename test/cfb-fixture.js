export const NONE = 0xffffffff, END = 0xfffffffe;
export const ROOT = 5, STORAGE = 1, STREAM = 2;
const FAT_SECTOR = 0xfffffffd;

function entry({ name = '', type = STREAM, left = NONE, right = NONE, child = NONE, nameBytes, start = 0, streamSize = 0 }) {
  const record = Buffer.alloc(128);
  const encoded = Buffer.from(name, 'utf16le');
  encoded.copy(record, 0, 0, 62);
  record.writeUInt16LE(nameBytes ?? Math.min(encoded.length, 62) + 2, 64);
  record[66] = type;
  record[67] = 1;
  record.writeUInt32LE(left, 68);
  record.writeUInt32LE(right, 72);
  record.writeUInt32LE(child, 76);
  record.writeUInt32LE(start, 116);
  record.writeUInt32LE(streamSize, 120);
  return record;
}

export function rootWith(...children) {
  const records = children.map((item, index) => ({ type: STREAM, ...(typeof item === 'string' ? { name: item } : item),
    right: index + 2 <= children.length ? index + 2 : NONE }));
  return [{ name: 'Root Entry', type: ROOT, child: children.length ? 1 : NONE }, ...records.map(record => ({ ...record, right: record.rightOverride ?? record.right }))];
}

export function compoundFile(entries, { shift = 9, change } = {}) {
  const size = 2 ** shift;
  const directory = Buffer.concat(entries.map(entry));
  const directorySectors = Math.max(1, Math.ceil(directory.length / size));
  const header = Buffer.alloc(size);
  Buffer.from('d0cf11e0a1b11ae1', 'hex').copy(header);
  header.writeUInt16LE(0x3e, 24);
  header.writeUInt16LE(shift === 12 ? 4 : 3, 26);
  header.writeUInt16LE(0xfffe, 28);
  header.writeUInt16LE(shift, 30);
  header.writeUInt16LE(6, 32);
  header.writeUInt32LE(1, 44);
  header.writeUInt32LE(1, 48);
  header.writeUInt32LE(4096, 56);
  header.writeUInt32LE(END, 60);
  header.writeUInt32LE(END, 68);
  header.fill(0xff, 76, 512);
  header.writeUInt32LE(0, 76);
  const table = Buffer.alloc(size, 0xff);
  table.writeUInt32LE(FAT_SECTOR, 0);
  for (let sector = 1; sector <= directorySectors; sector++) table.writeUInt32LE(sector === directorySectors ? END : sector + 1, sector * 4);
  const body = Buffer.alloc(directorySectors * size);
  directory.copy(body);
  const file = Buffer.concat([header, table, body]);
  return change ? change(file, { size, directory: 2 * size, table: size }) ?? file : file;
}

export function compoundFileWithStream(streamName, payload) {
  const paddedSize = Math.max(4096, Math.ceil(payload.length / 512) * 512);
  const dataSectors = paddedSize / 512;
  const header = Buffer.alloc(512, 0);
  Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]).copy(header, 0);
  header.writeUInt16LE(0x003e, 24);
  header.writeUInt16LE(0x0003, 26);
  header.writeUInt16LE(0xfffe, 28);
  header.writeUInt16LE(9, 30);
  header.writeUInt16LE(6, 32);
  header.writeUInt32LE(1, 44);
  header.writeUInt32LE(1, 48);
  header.writeUInt32LE(4096, 56);
  header.writeInt32LE(-2, 60);
  header.writeUInt32LE(0, 64);
  header.writeInt32LE(-2, 68);
  header.writeUInt32LE(0, 72);
  header.writeUInt32LE(0, 76);
  for (let i = 1; i < 109; i++) header.writeInt32LE(-1, 76 + i * 4);

  const fat = Buffer.alloc(512, 0xff);
  fat.writeInt32LE(-3, 0);
  fat.writeInt32LE(-2, 4);
  for (let s = 0; s < dataSectors; s++) {
    const sectorId = 2 + s;
    fat.writeInt32LE(s + 1 < dataSectors ? sectorId + 1 : -2, sectorId * 4);
  }

  const dir = Buffer.concat([
    entry({ name: 'Root Entry', type: ROOT, start: END, child: 1 }),
    entry({ name: streamName, type: STREAM, start: 2, streamSize: paddedSize }),
    Buffer.alloc(256),
  ]);
  const dataBuf = Buffer.alloc(paddedSize, 0);
  payload.copy(dataBuf, 0);
  return Buffer.concat([header, fat, dir, dataBuf]);
}
