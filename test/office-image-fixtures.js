export function standardWmf(records, inside = 0, outside = 0) {
  const parts = records.map(([type, ...args]) => {
    const record = Buffer.alloc(6 + args.length * 2);
    record.writeUInt32LE(record.length / 2); record.writeUInt16LE(type, 4);
    args.forEach((value, i) => record.writeInt16LE(value, 6 + i * 2));
    return record;
  });
  const header = Buffer.alloc(18);
  header.writeUInt16LE(1); header.writeUInt16LE(9, 2); header.writeUInt16LE(0x300, 4);
  header.writeUInt32LE(9 + (parts.reduce((n, p) => n + p.length, 0) + inside) / 2, 6);
  header.writeUInt16LE(1, 10);
  header.writeUInt32LE(Math.max(...parts.map(p => p.length / 2)), 12);
  return Buffer.concat([header, ...parts, Buffer.alloc(inside + outside)]);
}

export const redWmf = () => standardWmf([[0x020b, 0, 0], [0x020c, 150, 300], [0x02fc, 0, 255, 0, 0],
  [0x012d, 0], [0x041b, 120, 240, 30, 60], [0]]);

export function emfRecord(type, bytes, ...args) {
  const data = Buffer.alloc(bytes);
  data.writeUInt32LE(type);
  data.writeUInt32LE(bytes, 4);
  args.forEach((n, i) => data.writeUInt32LE(n >>> 0, 8 + 4 * i));
  return data;
}

export function emf(...parts) {
  const header = emfRecord(1, 108);
  header.write(' EMF', 40);
  header.writeUInt32LE(0x10000, 44);
  header.writeUInt16LE(4, 56);
  const bytes = Buffer.concat([header, ...parts, emfRecord(14, 20, 0, 16, 20)]);
  bytes.writeUInt32LE(bytes.length, 48);
  bytes.writeUInt32LE(parts.length + 2, 52);
  return bytes;
}

export function emfLabel(x, y, ch, flags = 0) {
  const b = emfRecord(84, 84, x, y - 16, x + 18, y + 3);
  b.writeUInt32LE(x, 36);
  b.writeUInt32LE(y, 40);
  b.writeUInt32LE(1, 44);
  b.writeUInt32LE(76, 48);
  b.writeUInt32LE(flags, 52);
  b.writeUInt32LE(80, 72);
  b.writeUInt16LE(ch.charCodeAt(0), 76);
  b.writeUInt32LE(20, 80);
  return b;
}

export function drawingEmf(...parts) {
  const font = emfRecord(82, 332, 1, -20);
  font.write('Arial', 40, 'utf16le');
  const data = emf(emfRecord(43, 24, 0, 0, 240, 120), emfRecord(22, 12, 24), font, emfRecord(37, 12, 1), ...parts);
  for (const [index, value] of [240, 120, 0, 0, 6000, 3000].entries()) data.writeUInt32LE(value, 16 + index * 4);
  for (const [index, value] of [240, 120, 60, 30, 0, 0, 0, 60000, 30000].entries()) data.writeUInt32LE(value, 72 + index * 4);
  return data;
}

export function fieldDiagram() {
  return drawingEmf(emfLabel(100, 100, '乙'), emfLabel(200, 30, '6'), emfLabel(20, 100, '甲'),
    emfLabel(100, 30, '5'), emfLabel(200, 100, '丙'), emfLabel(20, 30, '6'));
}

export function blueEmf() {
  const record = (type, values) => {
    const buffer = Buffer.alloc(8 + values.length * 4);
    buffer.writeUInt32LE(type);
    buffer.writeUInt32LE(buffer.length, 4);
    values.forEach((value, index) => buffer.writeUInt32LE(value, 8 + 4 * index));
    return buffer;
  };
  const records = [record(39, [1, 0, 0xff0000, 0]), record(37, [1]), record(43, [20, 10, 80, 50]), record(14, [0, 16, 20])];
  const header = record(1, [0, 0, 100, 60, 0, 0, 2540, 1524, 0x464d4520, 0x10000,
    108 + records.reduce((total, item) => total + item.length, 0), records.length + 1, 2, 0, 0, 0, 100, 60, 25, 15, 0, 0, 0, 25400, 15240]);
  return Buffer.concat([header, ...records]);
}

export function bitmap24(topDown = true) {
  const bytes = Buffer.alloc(54 + 2 * 12);
  bytes.write('BM'); bytes.writeUInt32LE(bytes.length, 2); bytes.writeUInt32LE(54, 10);
  bytes.writeUInt32LE(40, 14); bytes.writeInt32LE(3, 18); bytes.writeInt32LE(topDown ? -2 : 2, 22);
  bytes.writeUInt16LE(1, 26); bytes.writeUInt16LE(24, 28);
  bytes.writeInt32LE(3780, 38); bytes.writeInt32LE(3780, 42);
  for (const [y, pixels] of [[0, [0, 0, 255, 0, 255, 0, 255, 0, 0]], [1, [255, 255, 255, 0, 0, 0, 128, 128, 128]]]) {
    Buffer.from(pixels).copy(bytes, 54 + (topDown ? y : 1 - y) * 12);
  }
  return bytes;
}
