import assert from 'node:assert/strict';
import { createHash, randomBytes } from 'node:crypto';
import test from 'node:test';
import sharp from 'sharp';
import { parseAxmathContents } from '../dist/word-axmath.js';
import { readEmbeddedObject } from '../dist/word-embedded-object.js';
import { parseMtef } from '../dist/word-mtef.js';
import { compoundFile, END, rootWith } from './cfb-fixture.js';
import { build, issueCodes, objectsOf, R } from './word-docx-fixture.js';

const digest = data => createHash('sha256').update(data).digest('hex');
const bytes = (...values) => Buffer.from(values);
const packet = (...parts) => Buffer.concat(parts);
const v5 = body => packet(bytes(5, 1, 0, 6, 0), Buffer.from('DSMT6\0\0'), body, bytes(0));
const v5Char = char => bytes(2, 0, 131, char.charCodeAt(0), 0);
const v5Line = (...parts) => packet(bytes(1, 0), ...parts, bytes(0));
const v3Char = char => bytes(2, 131, char.charCodeAt(0), 0);
const v3Line = (...parts) => packet(bytes(1), ...parts, bytes(0));
const v5Fraction = v5(v5Line(packet(bytes(3, 0, 11, 0, 0), v5Line(v5Char('x')), v5Line(v5Char('2')), bytes(0))));

function boxedString(text) {
  const spelling = Buffer.from(text, 'utf16le'), units = spelling.length / 2;
  if (units < 255) return packet(bytes(0xff, 0xfe, 0xff, units), spelling);
  const count = Buffer.alloc(2);
  count.writeUInt16LE(units);
  return packet(bytes(0xff, 0xfe, 0xff, 0xff), count, spelling);
}

function axmath(body = Buffer.alloc(0), font = 'Times New Roman') {
  const dimensions = Buffer.alloc(8);
  dimensions.writeFloatLE(40); dimensions.writeFloatLE(20, 4);
  return packet(boxedString(font), boxedString('公式字体'), Buffer.alloc(392), bytes(1), Buffer.alloc(22), body, bytes(0, 0), dimensions);
}

function axChar(char) {
  const node = Buffer.alloc(20);
  node[0] = 1;
  node.writeUInt32LE(2, 1);
  node.writeUInt16LE(char.charCodeAt(0), 6);
  return node;
}

function embeddedStream(name, data) {
  assert.ok(data.length >= 4096);
  const entries = rootWith({ name, start: 2, streamSize: data.length });
  entries[0].start = END;
  const sectors = Math.ceil(data.length / 512);
  const shell = compoundFile(entries, { change(buffer, { table }) {
    for (let index = 0; index < sectors; index++) buffer.writeUInt32LE(index + 1 === sectors ? END : 3 + index, table + (2 + index) * 4);
  } });
  return packet(shell, data, Buffer.alloc(sectors * 512 - data.length));
}

function mathTypeOle(data) {
  const stream = Buffer.alloc(4096);
  stream.writeUInt16LE(28); stream.writeUInt32LE(0x20000, 2); stream.writeUInt16LE(0xc1, 6); stream.writeUInt32LE(data.length, 8);
  data.copy(stream, 28);
  return embeddedStream('Equation Native', stream);
}

test('native MTEF decodes v3 template slots and preserves v5 future-record evidence', () => {
  const fraction = parseMtef(packet(bytes(3, 1, 1, 3, 0), v3Line(packet(bytes(3, 14, 0, 0), v3Line(v3Char('p')), v3Line(v3Char('q')), bytes(0))), bytes(0)));
  assert.equal(fraction.text, '\\frac{p}{q}');
  assert.equal(fraction.sourceCoverage, 'accounted');
  assert.equal(fraction.provenance.mtefVersion, 3);
  const unknown = bytes(102, 3, 0x61, 0x62, 0x63);
  const source = v5(v5Line(v5Char('p'), unknown, v5Char('q')));
  const found = parseMtef(source);
  assert.match(found.text, /^p.*q$/);
  assert.equal(found.sourceCoverage, 'partial');
  assert.equal(found.provenance.sourceFullyParsed, true);
  const offset = source.indexOf(unknown) + 2, payload = unknown.subarray(2);
  assert.deepEqual(found.provenance.uninterpretedRanges.map(value => [value.offset, value.byteLength, value.sha256]), [[offset, payload.length, digest(payload)]]);
  const wrapped = mathTypeOle(source);
  const result = readEmbeddedObject(undefined, 'word/embeddings/eq.bin', wrapped.length, wrapped, digest(wrapped));
  assert.equal(result.isEquation, true);
  assert.equal(result.result.typeEvidence.hasEquationNative, true);
  assert.equal(result.result.provenance.uninterpretedRanges[0].streamOffset, 28 + offset);
  assert.equal(result.result.provenance.objectSha256, digest(wrapped));
  assert.equal(result.issue.code, 'EMBEDDED_MATH_PARTIAL');
});

test('MTEF retains repeated one-point gaps that separate material inside a pile', () => {
  const point = bytes(2, 0, 152, 8, 239);
  const first = packet(...Array(7).fill(point));
  const second = packet(...Array(3).fill(point));
  const source = v5(v5Line(packet(bytes(4, 0, 1, 1),
    v5Line(v5Char('1'), first, v5Char('n'), v5Char('='), v5Char('1')),
    v5Line(v5Char('T'), second, v5Char('n'), v5Char('>'), v5Char('1')),
    bytes(0))));
  const result = parseMtef(source);
  const starts = [source.indexOf(first), source.lastIndexOf(second)];
  assert.equal(result.text, '\\begin{gathered}1\\hspace{7bp}n=1\\\\T\\hspace{3bp}n>1\\end{gathered}');
  assert.deepEqual(result.provenance.readability.sourceSpacing, [
    { start: starts[0], end: starts[0] + first.length, widthBp: 7, basis: 'MTCode EF08' },
    { start: starts[1], end: starts[1] + second.length, widthBp: 3, basis: 'MTCode EF08' },
  ]);
  assert.deepEqual(result.diagnostics, []);
});

test('MTEF keeps edge spacing and gaps before attached scripts out of the reading', () => {
  const point = bytes(2, 0, 152, 8, 239);
  const script = packet(bytes(3, 0, 28, 0, 0), v5Line(), v5Line(v5Char('2')), bytes(0));
  const result = parseMtef(v5(v5Line(point, point, v5Char('x'), point, point, script, point, point)));
  assert.equal(result.text, 'x^2');
  assert.deepEqual(result.provenance.readability.sourceSpacing, []);
});

test('empty AxMath retains its literal marker and its distinct source-completeness and fallback evidence', () => {
  const source = axmath();
  const decoded = parseAxmathContents(source);
  assert.equal(decoded.text, '\\text{[AxMath empty equation]}');
  assert.equal(decoded.provenance.readability.inputSha256, digest(Buffer.from(decoded.text)));
  assert.equal(decoded.provenance.sourceFullyParsed, true);
  assert.equal(decoded.provenance.fallbackRequired, true);
  assert.equal(decoded.sourceCoverage, 'partial');
  assert.deepEqual(decoded.diagnostics.map(value => value.code), ['AXMATH_EMPTY_OUTPUT']);
});

test('DOCX native graph locates MTEF and AxMath formulas, preserves source parts and keeps the saved preview', async () => {
  const mathType = mathTypeOle(v5Fraction);
  const axSource = axmath(packet(axChar('a'), axChar('b')), 'Times New Roman;'.repeat(150));
  const axOle = embeddedStream('Contents', axSource);
  const image = await sharp({ create: { width: 8, height: 4, channels: 3, background: 'navy' } }).png().toBuffer();
  const ole = (rel, id) => `<x:r><x:object><v:shape><v:imagedata r:id="drawing"/></v:shape><o:OLEObject r:id="${rel}" ProgID="${id}"/></x:object></x:r>`;
  const mtefPart = 'word/embeddings/m.bin', axmathPart = 'word/embeddings/a.bin';
  const graph = await build(`<x:p>${ole('m', 'Equation.3')}${ole('a', 'Equation.AxMath')}</x:p>`, {
    rels: [['m', R + 'oleObject', 'embeddings/m.bin', false], ['a', R + 'oleObject', 'embeddings/a.bin', false],
      ['drawing', R + 'image', 'media/outline.png', false]],
    extra: { [mtefPart]: mathType, [axmathPart]: axOle, 'word/media/outline.png': image },
  });
  const objects = objectsOf(graph, 'object');
  assert.deepEqual(objects.map(object => object.attributes.embeddedMath[0].text), ['\\frac{x}{2}', 'ab']);
  assert.deepEqual(objects.map(object => object.attributes.embeddedMath[0].provenance.part), [mtefPart, axmathPart]);
  assert.deepEqual(objects.map(object => object.attributes.embeddedMath[0].provenance.objectSha256), [digest(mathType), digest(axOle)]);
  assert.equal(objects[1].attributes.embeddedSources[0].sha256, digest(axOle));
  for (const object of objects) {
    const reps = graph.representations.filter(rep => object.representationIds.includes(rep.id));
    assert.ok(reps.some(rep => rep.kind === 'static-image' && rep.artifact.sourceSha256 === digest(image)));
    assert.ok(reps.some(rep => rep.kind === 'latex' && rep.sourceCoverage === 'accounted' && rep.provenance.activation === 'none'));
  }
  assert.ok(!issueCodes(graph).has('EMBEDDED_MATH_DECODE_FAILED'));
});

test('oversized embedded equations retain verified source evidence and a size diagnostic', async () => {
  const payload = randomBytes(8 * 1024 * 1024 + 1), part = 'word/embeddings/large.bin';
  const graph = await build('<x:p><x:r><x:object><o:OLEObject ProgID="Equation.3" Type="Embed" r:id="large"/></x:object></x:r></x:p>', {
    extra: { [part]: payload }, rels: [['large', R + 'oleObject', 'embeddings/large.bin', false]],
  });
  const [object] = graph.objects.filter(object => object.attributes.embeddedMath?.length);
  assert.equal(object.attributes.embeddedMath[0].code, 'MTEF_BUDGET_EXCEEDED');
  assert.equal(object.attributes.embeddedSources[0].sha256, digest(payload));
  assert.equal(object.attributes.embeddedSources[0].bytes, payload.length);
});
