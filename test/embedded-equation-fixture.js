import assert from 'node:assert/strict';
import { compoundFile, END, rootWith } from './cfb-fixture.js';

const bytes = (...values) => Buffer.from(values);
const packet = (...parts) => Buffer.concat(parts);

function boxedString(text) {
  const spelling = Buffer.from(text, 'utf16le'), units = spelling.length / 2;
  if (units < 255) return packet(bytes(0xff, 0xfe, 0xff, units), spelling);
  const count = Buffer.alloc(2);
  count.writeUInt16LE(units);
  return packet(bytes(0xff, 0xfe, 0xff, 0xff), count, spelling);
}

export function axmath(body = Buffer.alloc(0), font = 'Times New Roman') {
  const dimensions = Buffer.alloc(8);
  dimensions.writeFloatLE(40); dimensions.writeFloatLE(20, 4);
  return packet(boxedString(font), boxedString('公式字体'), Buffer.alloc(392), bytes(1), Buffer.alloc(22), body, bytes(0, 0), dimensions);
}

export function axChar(char) {
  const node = Buffer.alloc(20);
  node[0] = 1;
  node.writeUInt32LE(2, 1);
  node.writeUInt16LE(char.charCodeAt(0), 6);
  return node;
}

export function embeddedStream(name, data) {
  assert.ok(data.length >= 4096);
  const entries = rootWith({ name, start: 2, streamSize: data.length });
  entries[0].start = END;
  const sectors = Math.ceil(data.length / 512);
  const shell = compoundFile(entries, { change(buffer, { table }) {
    for (let index = 0; index < sectors; index++) buffer.writeUInt32LE(index + 1 === sectors ? END : 3 + index, table + (2 + index) * 4);
  } });
  return packet(shell, data, Buffer.alloc(sectors * 512 - data.length));
}

export function mathTypeOle(data) {
  const stream = Buffer.alloc(4096);
  stream.writeUInt16LE(28); stream.writeUInt32LE(0x20000, 2); stream.writeUInt16LE(0xc1, 6); stream.writeUInt32LE(data.length, 8);
  data.copy(stream, 28);
  return embeddedStream('Equation Native', stream);
}
