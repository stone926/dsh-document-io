import assert from 'node:assert/strict';
import { createHash, randomBytes } from 'node:crypto';
import test from 'node:test';
import sharp from 'sharp';
import { withRecoveryMode } from '../dist/recovery-policy.js';
import { parseAxmathContents } from '../dist/word/word-axmath.js';
import { readEmbeddedObject } from '../dist/word/word-embedded-object.js';
import { projectWord, projectWordResource, exportWordPortable } from '../dist/word/word-projector.js';
import { parseMtef } from '../dist/word/word-mtef.js';
import { axChar, axmath, embeddedStream, mathTypeOle } from './embedded-equation-fixture.js';
import { build, issueCodes, objectsOf, R } from './word-docx-fixture.js';
import { placeableWmf } from '../dist/office/office-metafile.js';
import { wmfMathType, wmfPictureFormula } from '../dist/office/office-wmf-reading.js';
import { standardWmf, fieldDiagram } from './office-image-fixtures.js';

const digest = data => createHash('sha256').update(data).digest('hex');
const bytes = (...values) => Buffer.from(values);
const packet = (...parts) => Buffer.concat(parts);
const v5 = body => packet(bytes(5, 1, 0, 6, 0), Buffer.from('DSMT6\0\0'), body, bytes(0));
const v5Char = char => bytes(2, 0, 131, char.charCodeAt(0), 0);
const v5Line = (...parts) => packet(bytes(1, 0), ...parts, bytes(0));
const v3Char = char => bytes(2, 131, char.charCodeAt(0), 0);
const v3Line = (...parts) => packet(bytes(1), ...parts, bytes(0));
const v5Fraction = v5(v5Line(packet(bytes(3, 0, 11, 0, 0), v5Line(v5Char('x')), v5Line(v5Char('2')), bytes(0))));

function words(payload) {
  const padded = packet(payload, bytes(0));
  return Array.from({ length: Math.ceil(payload.length / 2) }, (_, i) => padded.readInt16LE(2 * i));
}
const comment = payload => [0x626, 15, payload.length, ...words(payload)];
function savedEquation(source) {
  const records = [[0x20b, 0, 0], [0x20c, 100, 150], comment(Buffer.from('MathType\0\0' + '0\0')),
    comment(packet(Buffer.from('MathTypeUU'), bytes(source.length, 0), source)), [0]];
  return placeableWmf(standardWmf(records), [0, 0, 150, 100]);
}

test('single painted characters require matching MathML, font bytes and a unique text record', () => {
  function single(token = '&#x7684;', extra = [], glyph = [0xb5, 0xc4]) {
    const font = Buffer.alloc(50);
    font.writeInt16LE(-60);
    font[13] = 134;
    font.write('SimSun', 18);
    const math = Buffer.from(`<math xmlns="http://www.w3.org/1998/Math/MathML"><mi>${token}</mi></math>`);
    const header = Buffer.alloc(39);
    header.write('AppsMFCC');
    header.writeUInt16LE(1, 8);
    header.writeUInt32LE(math.length, 10);
    header.writeUInt32LE(math.length, 14);
    header.write('Design Science, Inc.', 18);
    return placeableWmf(standardWmf([[0x12e, 25], comment(Buffer.from('MathType\0\0' + '0\0')),
      [0x214, 66, 5], [0x2fb, ...words(font)], [0x12d, 0], [0xa32, 0, 0, glyph.length, 0, ...words(bytes(...glyph))],
      ...extra, comment(packet(header, math)), [0]]), [0, 0, 110, 80]);
  }
  assert.equal(wmfPictureFormula(single(), 'original').text, '的');
  assert.equal(wmfPictureFormula(single('.', [], [46]), 'original').text, '.');
  for (const data of [single('是'), single('的</mi><mi>的'), single('&#xFFFFFF;'),
    single('的', [[0xa32, 0, 0, 1, 0, 46]]), single('的', [[0x213, 1, 10]])]) {
    assert.equal(wmfPictureFormula(data, 'original'), undefined);
  }
});

test('a placeable formula keeps the WMF container offset and rejects broken or partial equation comments', () => {
  const image = savedEquation(v5Fraction);
  const value = wmfMathType(image);
  assert.equal(value.text, '\\frac{x}{2}');
  assert.deepEqual(image.subarray(value.offset, value.offset + value.length), v5Fraction);
  assert.equal(wmfMathType(image.subarray(22)).offset, value.offset - 22);
  for (const offset of [1, 20, 25]) {
    const broken = Buffer.from(image);
    broken[offset] ^= 1;
    assert.equal(wmfMathType(broken), undefined);
  }
  assert.equal(wmfMathType(savedEquation(v5(v5Line(v5Char('x'), bytes(102, 1, 97))))), undefined);
});

test('Word resolves each missing formula from its unique full preview and preserves a bound OLE source', async () => {
  const image = (id, attrs = '') => `<v:imagedata r:id="${id}" ${attrs}/>`;
  const eq = (content, attrs = '', shape = 'local', type = 'Embed', prog = 'Equation.DSMT4') =>
    `<x:p><x:r><x:object><v:shape id="local" type="#_x0000_t75">${content}</v:shape>
    <o:OLEObject ShapeID="${shape}" ProgID="${prog}" Type="${type}" ${attrs}/></x:object></x:r></x:p>`;
  const first = savedEquation(v5Fraction), second = savedEquation(v5(v5Line(v5Char('z'))));
  const packageOptions = {
    extra: { 'word/a.wmf': first, 'word/b.wmf': second, 'word/embedded.bin': mathTypeOle(v5(v5Line(v5Char('y')))) },
    rels: [['a', R + 'image', 'a.wmf', false], ['b', R + 'image', 'b.wmf', false], ['o', R + 'oleObject', 'embedded.bin', false]],
  };
  const accepted = await build(eq(image('a')) + eq(image('b')) + eq(image('a')) + eq(image('b'), 'r:id="o"'), packageOptions);
  const out = projectWord(accepted, { uri: r => 'docio://fixture/' + r });
  assert.deepEqual(out.lines, ['$\\frac{x}{2}$', '$z$', '$\\frac{x}{2}$', '$y$']);
  const recovered = objectsOf(accepted, 'object')[0].attributes.embeddedMath[0];
  assert.equal(recovered.provenance.imageSha256, digest(first));
  assert.equal(recovered.objectSource.code, 'MTEF_SOURCE_UNAVAILABLE');
  assert.ok(!issueCodes(accepted).has('EMBEDDED_MATH_DECODE_FAILED'));
  const refused = await build(eq(image('a'), '', 'other') + eq(image('a') + image('b'))
    + eq(image('a', 'croptop="1000f"')) + eq(image('a'), '', 'local', 'Link')
    + eq(image('b'), '', 'local', 'Embed', 'Unknown.Object'), packageOptions);
  for (const o of objectsOf(refused, 'object')) assert.ok(!o.attributes.embeddedMath?.some(m => m.text));
});

test('whole inline equation pictures contribute searchable math independently of the image renderer', async () => {
  const picture = (attrs = '', fill = '', shape = '', effects = '') =>
    `<x:drawing xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
    xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><wp:inline><a:graphic><a:graphicData>
    <pic:pic><pic:blipFill><a:blip r:embed="a" ${attrs}>${effects}</a:blip>${fill}</pic:blipFill>
    <pic:spPr>${shape}<a:prstGeom prst="rect"/></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></x:drawing>`;
  const vml = (style = '') => `<x:pict><v:shape type="#_x0000_t75" style="${style}"><v:imagedata r:id="a"/></v:shape></x:pict>`;
  const options = { extra: { 'word/a.wmf': savedEquation(v5Fraction) }, rels: [['a', R + 'image', 'a.wmf']] };
  const body = '<x:p><x:r><x:t>eqId33 体积</x:t>' + picture('', '<a:stretch><a:fillRect/></a:stretch>')
    + '<x:t>，比值</x:t>' + vml() + '</x:r></x:p>';
  for (const metafileRenderer of [false, true]) {
    const graph = await build(body, { ...options, metafileRenderer });
    const out = projectWord(graph, { uri: r => 'docio://fixture/' + r });
    assert.deepEqual(out.lines, ['eqId33 体积$\\frac{x}{2}$，比值$\\frac{x}{2}$']);
    assert.ok(!issueCodes(graph).has('STATIC_IMAGE_UNAVAILABLE'));
    assert.equal(graph.representations.filter(r => r.kind === 'latex' && r.provenance.backend === 'wmf-mtef').length, 2);
  }
  const unsafe = [picture('r:link="b"'), picture('', '<a:tile/>'), picture('', '<a:srcRect l="7000"/>'),
    picture('', '', '<a:xfrm flipH="1"/>'), picture('', '', '', '<a:alphaModFix amt="0"/>'),
    vml('rotation:90'), vml('position:absolute'), vml('flip:x')];
  const rejected = await build(unsafe.map(xml => '<x:p><x:r>' + xml + '</x:r></x:p>').join(''), options);
  assert.equal(objectsOf(rejected, 'picture').length, unsafe.length);
  assert.ok(!rejected.representations.some(r => r.kind === 'latex'));
});

test('native MTEF decodes v3 template slots and preserves v5 future-record evidence', () => {
  const fraction = parseMtef(packet(bytes(3, 1, 1, 3, 0), v3Line(packet(bytes(3, 14, 0, 0), v3Line(v3Char('p')), v3Line(v3Char('q')), bytes(0))), bytes(0)));
  assert.equal(fraction.text, '\\frac{p}{q}');
  assert.equal(fraction.sourceCoverage, 'accounted');
  assert.equal(fraction.provenance.mtefVersion, 3);
  const unknown = bytes(102, 3, 0x61, 0x62, 0x63);
  const source = v5(v5Line(v5Char('p'), unknown, v5Char('q')));
  const found = parseMtef(source);
  assert.equal(found.text, 'p\\text{[unreadable part]}q');
  assert.equal(found.diagnostics[0].recordTag, 102);
  assert.equal(found.sourceCoverage, 'partial');
  assert.equal(found.provenance.sourceFullyParsed, true);
  const offset = source.indexOf(unknown) + 2, payload = unknown.subarray(2);
  assert.deepEqual(found.provenance.uninterpretedRanges.map(value => [value.offset, value.byteLength, value.sha256]), [[offset, payload.length, digest(payload)]]);
  const wrapped = mathTypeOle(source);
  const result = readEmbeddedObject(undefined, 'word/embeddings/eq.bin', wrapped.length, wrapped, digest(wrapped));
  assert.equal(result.isEquation, true);
  assert.equal(result.formula, found.text);
  assert.equal(result.result.typeEvidence.hasEquationNative, true);
  assert.equal(result.result.provenance.uninterpretedRanges[0].streamOffset, 28 + offset);
  assert.equal(result.result.provenance.objectSha256, digest(wrapped));
  assert.equal(result.issue.code, 'EMBEDDED_MATH_PARTIAL');
});

test('partial objects keep the missing span in place and leave decoder details in evidence only', async () => {
  const unknown = bytes(102, 1, 97);
  const payload = mathTypeOle(v5(v5Line(v5Char('x'), unknown, v5Char('y'))));
  const graph = await build(`<x:p><x:r><x:t>[MTEF record 102] #2044468584</x:t></x:r></x:p>
    <x:p><x:r><x:object><o:OLEObject r:id="eq" ProgID="Equation.3"/></x:object></x:r></x:p>
    <x:p><m:oMath><m:f><m:num><m:r><m:t>1</m:t></m:r></m:num></m:f></m:oMath></x:p>`, {
    rels: [['eq', R + 'oleObject', 'embeddings/eq.bin', false]], extra: { 'word/embeddings/eq.bin': payload },
  });
  const options = { uri: route => `docio://test.docx/${route}` };
  const reading = projectWord(graph, options);
  assert.deepEqual(reading.lines, ['[MTEF record 102] #2044468584', '$x\\text{[unreadable part]}y$', '$\\frac{1}{\\text{[missing denominator]}}$']);
  assert.doesNotMatch(reading.html, /MTEF_|OMML|streamOffset|at byte/);
  const issues = projectWordResource(graph, 'issues.txt', options);
  assert.match(issues.lines.join('\n'), /unreadable part.*\n.*missing denominator/u);
  assert.ok(issues.raw.issues.some(i => i.details?.diagnostics?.some(d => d.recordTag === 102)));
  assert.deepEqual(reading.coverage.readingImpact.degraded, 2);
});

test('legacy adjacent brace and empty-operator limits pair rows in visual order only with complete evidence', () => {
  const source = (...parts) => packet(bytes(3, 1, 1, 3, 0), v3Line(...parts), bytes(0));
  const brace = (glyph = 123, extra = []) => packet(bytes(3, 2, 1, 0, 4, 1, 1),
    v3Line(v3Char('x')), v3Line(v3Char('y')), ...extra, bytes(0, 2, 150, glyph, 0, 0));
  const limits = (lower = v3Line(v3Char('b')), tail = v3Line()) => packet(bytes(3, 42, 2, 0, 17, 11), lower,
    v3Line(v3Char('a')), bytes(13), tail, bytes(0));
  const parsed = parseMtef(source(brace(), limits()));
  const withPadding = parseMtef(packet(bytes(3, 1, 1, 3, 0, 4, 1, 1), v3Line(brace(), limits()), v3Line(), bytes(0, 0)));
  assert.equal(withPadding.text, parsed.text);
  assert.equal(withPadding.sourceCoverage, 'accounted');
  assert.equal(parsed.sourceCoverage, 'accounted');
  assert.equal(parsed.text, '\\begin{cases}x & a\\\\y & b\\end{cases}');
  assert.match(parsed.provenance.layoutNotes.at(-1), /brace.*offsets/);
  for (const malformed of [
    [brace(), v3Char('z'), limits()], [brace(91), limits()], [brace(123, [v3Line(v3Char('z'))]), limits()],
    [brace(), limits(v3Line())], [brace(), limits(undefined, v3Line(v3Char('q')))], [limits()],
  ]) {
    const partial = parseMtef(source(...malformed));
    assert.equal(partial.sourceCoverage, 'partial');
    assert.doesNotMatch(partial.text, /\\begin\{cases\}/);
    assert.ok(partial.diagnostics.some(entry => entry.code === 'MTEF_LEGACY_TEMPLATE_UNSUPPORTED'));
  }
});

test('MTEF separates a declared MTCode from optional font positions in both modes', () => {
  const symbolFont = packet(bytes(17, 3), Buffer.from('Symbol\0'));
  const unknownFont = packet(bytes(17, 2), Buffer.from('Wingdings\0'));
  const positionOnly = (font, position) => bytes(2, 0x24, 128 - font, position);
  const source = v5(packet(symbolFont, unknownFont, v5Line(
    bytes(2, 4, 126, 0x34, 0, 0x34),
    positionOnly(1, 0x6c),
    positionOnly(2, 0x34),
    bytes(2, 0, 127, 0x79, 0xf7),
    bytes(2, 0x20, 127),
  )));
  const read = mode => withRecoveryMode(mode, () => parseMtef(source));
  const strict = read('strict'), heuristic = read('heuristic');
  assert.match(strict.text, /^4\\lambda.*\[unknown symbol\]/);
  assert.ok(strict.diagnostics.some(d => d.message.includes('font position 0x34')));
  assert.match(heuristic.text, /^4\\lambda\{\}🗐/);
  assert.deepEqual(strict.provenance.characterMappings.map(item => [item.fontPosition, item.recovery.derivation]),
    [[0x6c, 'conventional-mapping']]);
  assert.deepEqual(heuristic.provenance.characterMappings.map(item => [item.fontPosition, item.recovery.derivation]),
    [[0x6c, 'conventional-mapping'], [0x34, 'heuristic']]);
  assert.equal(strict.provenance.sha256, digest(source));
  assert.equal(heuristic.provenance.sha256, digest(source));
  assert.match(heuristic.text, /\[unknown symbol\]/);
  assert.ok(heuristic.diagnostics.some(d => d.message.includes('MTCode 0xF779')));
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

test('MTEF v3 translates EB02 small spaces only for unflagged typeface 24 records', () => {
  const smallSpace = bytes(2, 152, 2, 235);
  const legacy = (...parts) => packet(bytes(3, 1, 1, 3, 10), v3Line(v3Char('x'), ...parts, v3Char(';')), bytes(0));
  const source = legacy(smallSpace, smallSpace);
  const result = parseMtef(source);
  const start = source.indexOf(smallSpace);
  assert.equal(result.text, 'x\\,\\,;');
  assert.equal(result.sourceCoverage, 'accounted');
  assert.deepEqual(result.diagnostics, []);
  assert.deepEqual(result.provenance.readability.sourceSpacing, [
    { start, end: start + 4, typeface: 24, basis: 'MTEF v3 EB02' },
    { start: start + 4, end: start + 8, typeface: 24, basis: 'MTEF v3 EB02' },
  ]);
  for (const unrelated of [legacy(bytes(2, 134, 2, 235)), legacy(bytes(0x12, 152, 2, 235)),
    v5(v5Line(v5Char('x'), bytes(2, 0, 152, 2, 235), v5Char(';')))]) {
    assert.equal(parseMtef(unrelated).sourceCoverage, 'partial');
  }
});

test('MTEF keeps edge spacing and gaps before attached scripts out of the reading', () => {
  const point = bytes(2, 0, 152, 8, 239);
  const script = packet(bytes(3, 0, 28, 0, 0), v5Line(), v5Line(v5Char('2')), bytes(0));
  const result = parseMtef(v5(v5Line(point, point, v5Char('x'), point, point, script, point, point)));
  assert.equal(result.text, 'x^2');
  assert.deepEqual(result.provenance.readability.sourceSpacing, []);
});

test('MTEF merges repeated EF04 thick spaces cleanly, keeps em-dash bare in text face, and preserves v3 trailing body offset', () => {
  const thick = bytes(2, 0, 152, 4, 239);
  const emDash = bytes(2, 0, 129, 0x14, 0x20);
  const spaced = parseMtef(v5(v5Line(v5Char('a'), thick, thick, v5Char('b'), thick, thick, thick, v5Char('c'), emDash)));
  assert.equal(spaced.text, 'a\\mspace{12mu}b\\quad c—');
  assert.deepEqual(spaced.diagnostics, []);

  // v3 equation with simple paren fence + nonzero trailing bytes preserves equationBodyTextEnd after fence simplification
  const paren = packet(bytes(3, 1, 0, 0), v3Line(v3Char('n')), bytes(0));
  const v3WithTail = packet(bytes(3, 1, 1, 3, 0), v3Line(v3Char('f'), paren), bytes(0, 0x01, 0x00));
  const trailing = parseMtef(v3WithTail);
  assert.equal(trailing.text, 'f(n)\\text{[unreadable tail]}');
  assert.equal(trailing.diagnostics.length, 1);
  assert.equal(trailing.diagnostics[0].code, 'MTEF_TRAILING_DATA');
  assert.equal(trailing.diagnostics[0].equationBodyTextEnd, 'f(n)'.length);
});

test('empty AxMath retains its literal marker and its distinct source-completeness and fallback evidence', () => {
  const source = axmath();
  const decoded = parseAxmathContents(source);
  assert.equal(decoded.text, '\\text{[empty formula]}');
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
  const picture = '<x:r><x:pict><v:shape><v:imagedata r:id="drawing"/></v:shape></x:pict></x:r>';
  const graph = await build(`<x:p>${ole('m', 'Equation.3')}${picture}${ole('a', 'Equation.AxMath')}</x:p>`, {
    rels: [['m', R + 'oleObject', 'embeddings/m.bin', false], ['a', R + 'oleObject', 'embeddings/a.bin', false],
      ['drawing', R + 'image', 'media/outline.png', false]],
    extra: { [mtefPart]: mathType, [axmathPart]: axOle, 'word/media/outline.png': image },
  });
  const objects = objectsOf(graph, 'object');
  assert.deepEqual(objects.map(object => object.attributes.embeddedMath[0].text), ['\\frac{x}{2}', 'ab']);
  assert.deepEqual(objects.map(object => object.attributes.embeddedMath[0].provenance.part), [mtefPart, axmathPart]);
  assert.deepEqual(objects.map(object => object.attributes.embeddedMath[0].provenance.objectSha256), [digest(mathType), digest(axOle)]);
  assert.deepEqual(objects.map(object => object.attributes.embeddedSources[0].sha256), [digest(mathType), digest(axOle)]);
  const options = { uri: route => `docio://sample.docx/${route}` };
  assert.deepEqual([1, 2, 3].map(index => projectWordResource(graph, `figures/${index}/image.png`, options).selection),
    [objects[0].route, objectsOf(graph, 'picture')[0].route, objects[1].route]);
  assert.equal(projectWordResource(graph, 'meta/figures/3/record.json', options).raw.object.sourceId, objects[1].sourceId);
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

test('Word exposes verified drawing labels only at the matching full preview', async () => {
  const picture = (id, crop = '', mode = '') =>
    `<x:p><x:r><x:object><v:shape id="full" type="#_x0000_t75"><v:imagedata r:id="saved" ${crop}/></v:shape>
    <o:OLEObject ShapeID="${id}" ProgID="Visio.Drawing.11" Type="Embed" r:id="drawing" ${mode}/></x:object></x:r></x:p>`;
  const graph = await build(picture('full') + picture('other') + picture('full', 'croptop="1000f"')
    + picture('full', '', 'DrawAspect="Icon"'), {
    extra: { 'word/a.emf': fieldDiagram(), 'word/a.bin': embeddedStream('Contents', Buffer.from('drawing')) },
    rels: [['saved', R + 'image', 'a.emf', false], ['drawing', R + 'oleObject', 'a.bin', false]],
  });
  const { lines } = projectWord(graph, { uri: r => 'docio://fixture/' + r });
  assert.match(lines[0], /Visio preview · labels "6 │ 5 │ 6 \/ 甲 │ 乙 │ 丙"/u);
  for (const row of lines.slice(1)) assert.doesNotMatch(row, /Visio|甲/u);
  const options = { uri: r => 'docio://fixture/' + r, lineWidth: 32 };
  const narrow = projectWord(graph, options);
  assert.match(narrow.lines.join('\n'), /\[image figures\/1 · Visio\]\n\[labels\] 6 │ 5 │ 6\n  甲 │ 乙 │ 丙/u);
  const exported = exportWordPortable(graph, 'reading.txt', options);
  for (const format of ['markdown', 'html', 'text']) {
    assert.match(exported[format], /甲 │ 乙 │ 丙/u);
    assert.ok(exported[format].includes('Visio preview'));
    assert.equal(exported[format].split('docio://fixture/meta/objects/body/objects/1/record.json').length, 2);
    if (format !== 'text') assert.equal(exported[format].match(/Unresolved content/gu)?.length, 3);
  }
  assert.equal(objectsOf(graph, 'object')[0].attributes.previewLabels?.textOffsets.length, 6);
  assert.ok(issueCodes(graph).has('EMBEDDED_OBJECT_UNINTERPRETED'));
});

test('embedded OLE diagnostics resolve ChemDraw CLSID when OOXML ProgID is Unknown', async () => {
  const ole = embeddedStream('Contents', Buffer.from('VCD0100'));
  const clsid = Buffer.from([0x21, 0x6d, 0xba, 0x41, 0x2e, 0xa0, 0xce, 0x11, 0x8f, 0xd9, 0x00, 0x20, 0xaf, 0xd1, 0xf2, 0x0c]);
  const rootOffset = ole.indexOf(Buffer.from('Root Entry', 'utf16le'));
  assert.ok(rootOffset >= 512);
  clsid.copy(ole, rootOffset + 80);
  const graph = await build('<x:p><x:r><x:object><o:OLEObject ProgID="Unknown" Type="Embed" r:id="chem"/></x:object></x:r></x:p>', {
    extra: { 'word/embeddings/chem.bin': ole }, rels: [['chem', R + 'oleObject', 'embeddings/chem.bin', false]],
  });
  const [object] = objectsOf(graph, 'object');
  assert.equal(object.attributes.embeddedObjects[0].resolvedProgId, 'ChemDraw.Document');
  assert.ok(graph.issues.some(issue => issue.code === 'EMBEDDED_OBJECT_UNINTERPRETED' && issue.message.includes('ChemDraw.Document')));
});

test('v3 text faces admit printable ASCII while symbolic positions require declared or corroborated mappings', () => {
  const glyph = (face, lo, hi = 0) => packet(bytes(8, 1, 0), Buffer.from(face, 'latin1'), bytes(0, 2, 127, lo, hi));
  const expression = (...parts) => packet(bytes(3, 1, 1, 3, 0), v3Line(...parts), bytes(0));
  assert.equal(parseMtef(expression(glyph('MingLiU', 73))).text, 'I');
  assert.equal(parseMtef(expression(glyph('\xcb\xce\xcc\xe5', 45))).text, '-');
  assert.equal(parseMtef(expression(glyph('Unlisted', 73))).sourceCoverage, 'partial');
  const source = expression(v3Char('z'), glyph('Webdings', 0x79, 0xf7));
  const letter = { text: 'z', font: 'Times New Roman', pos: 20 };
  const symbol = { text: '⊖', font: 'Webdings', pos: 42, symbolByte: 0x79 };
  const preview = { text: 'z⊖', runs: [letter, symbol], sha256: 'c'.repeat(64) };
  const result = parseMtef(source, 'original', preview);
  assert.equal(result.text, 'z⊖');
  assert.equal(result.sourceCoverage, 'accounted');
  assert.equal(result.provenance.characterMappings[0].previewSha256, preview.sha256);
  assert.equal(result.provenance.characterMappings[0].fontPosition, 0xf779);
  for (const bad of [undefined, { ...preview, text: 'z<sub>⊖</sub>' }, { ...preview, runs: [symbol, letter] },
    { ...preview, runs: [letter, { ...symbol, font: 'Wingdings' }] },
    { ...preview, runs: [letter, { ...symbol, symbolByte: 0x78 }] },
    { ...preview, runs: [letter, symbol, symbol] }]) {
    const unknown = parseMtef(source, 'original', bad);
    assert.equal(unknown.sourceCoverage, 'partial');
    assert.equal(unknown.provenance.characterMappings.length, 0);
  }
});

test('v3 floor consumes its exact bracket extensions and leaves unrelated private glyphs unresolved', () => {
  const floor = (right = 0xfb) => packet(bytes(3, 1, 1, 3, 0), v3Line(bytes(3, 6, 0, 0), v3Line(v3Char('n')),
    bytes(2, 150, 0xf0, 0xf8, 2, 150, right, 0xf8, 0)), bytes(0));
  const result = parseMtef(floor());
  assert.equal(result.sourceCoverage, 'accounted');
  assert.equal(result.text, '\\lfloor n\\rfloor');
  assert.equal(parseMtef(floor(0xff)).sourceCoverage, 'partial');
});

const legacyExpression = (...parts) => parseMtef(packet(bytes(3, 1, 1, 3, 10), v3Line(...parts), bytes(0)));
const legacyBox = (id, variant, ...children) => packet(bytes(3, id, variant, 0), ...children, bytes(0));
const legacyGlyph = (code, face = 22) => bytes(2, 128 + face, code & 255, code >> 8);

test('v3 slash fractions, ceilings, half-open intervals and horizontal braces verify their slots and decorations', () => {
  const x = v3Line(v3Char('x')), n = v3Line(v3Char('n'));
  for (const variation of [0, 1, 2]) {
    const result = legacyExpression(legacyBox(41, variation, x, n));
    assert.equal(result.sourceCoverage, 'accounted');
    assert.equal(result.text, '\\frac{x}{n}');
  }
  const ceiling = end => legacyExpression(legacyBox(7, 0, x, legacyGlyph(0xf8ee), legacyGlyph(end)));
  assert.equal(ceiling(0xf8f9).sourceCoverage, 'accounted');
  assert.equal(ceiling(0xf8f9).text, '\\lceil x\\rceil');
  const interval = (start, end) => legacyExpression(legacyBox(11, 0, v3Line(v3Char('0'), v3Char(','), v3Char('x')),
    legacyGlyph(start), legacyGlyph(end)));
  assert.equal(interval(91, 41).text, '[0,x)');
  const under = sign => legacyExpression(legacyBox(28, 0, x, n, sign));
  assert.equal(under(legacyGlyph(0xfe38)).text, '\\underbrace{x}_n');
  for (const bad of [legacyExpression(legacyBox(41, 1, n)), ceiling(0xf8f0), interval(40, 41),
    under(legacyGlyph(0xfe37)), under(legacyGlyph(0xfe38, 5))]) assert.equal(bad.sourceCoverage, 'partial');
});

test('v3 custom operators keep the sign and limit on one atom and distinguish empty layout gaps', () => {
  const empty = v3Line(), n = v3Line(v3Char('n')), i = v3Line(v3Char('i'));
  const lim = v3Line(...[...'lim'].map(x => legacyGlyph(x.charCodeAt(0), 2)));
  const toLimit = legacyExpression(legacyBox(43, 1, empty, n, empty, lim), v3Char('x'));
  assert.equal(toLimit.text, '\\lim_n x');
  const product = legacyExpression(legacyBox(43, 2, empty, i, n, v3Line(legacyGlyph(0x220f, 6))), v3Char('x'));
  assert.equal(product.text, '\\prod_i^n x');
  const pad = legacyBox(42, 1, empty, empty, empty, empty);
  const spaced = legacyExpression(v3Char('a'), pad, v3Char('b'));
  assert.equal(spaced.text, 'a\\quad b');
  assert.match(spaced.provenance.layoutNotes.at(-1), /gap/);
  assert.equal(legacyExpression(pad).provenance.mathematicalContent, 'empty-source');
  for (const bad of [legacyBox(43, 1, empty, i, n, lim), legacyBox(43, 2, empty, i, n, empty),
    legacyBox(42, 1, empty, n, empty, empty), legacyBox(43, 0, empty, empty, i, v3Line(v3Char('x'), v3Char('y')))]) {
    assert.equal(legacyExpression(bad).sourceCoverage, 'partial');
  }
});

test('MTEF spacing and the private medium dot require matching typeface and character evidence', () => {
  const dot = (face, position) => parseMtef(v5(v5Line(v5Char('i'), bytes(2, 4, 128 + face, 0x8f, 0xe9, position))));
  assert.equal(dot(11, 0x67).text, 'i\\centerdot');
  assert.match(dot(11, 0x67).provenance.characterMappings[0].basis, /E98F/);
  for (const bad of [dot(11, 0x75), dot(3, 0x67), legacyExpression(legacyGlyph(0xe98f, 11)),
    legacyExpression(legacyGlyph(0xeb05, 3)), legacyExpression(bytes(0x12, 152, 5, 235))]) {
    assert.equal(bad.sourceCoverage, 'partial');
  }
  for (const [code, gap] of [[0xeb01, ''], [0xeb05, '\\quad '], [0xeb08, '\\ ']]) {
    const result = legacyExpression(v3Char('a'), legacyGlyph(code, 24), v3Char('b'));
    assert.equal(result.text, 'a' + gap + 'b');
    assert.equal(result.sourceCoverage, 'accounted');
  }
  const medium = bytes(2, 0, 152, 4, 235);
  assert.equal(parseMtef(v5(v5Line(v5Char('x'), medium, v5Char('y')))).text, 'x\\mspace{6mu}y');
  const gap = face => parseMtef(v5(v5Line(v5Char('a'), bytes(2, 0, 128 + face, 1, 239), v5Char('b'))));
  assert.equal(gap(24).text, 'ab');
  assert.match(gap(24).provenance.readability.sourceSpacing[0].basis, /EF01/);
  assert.equal(gap(3).sourceCoverage, 'partial');
});

test('v3 FULL and END with a single alignment byte preserve byte evidence and empty mathematical content', () => {
  for (const slack of [0, 2, 0xef]) {
    const result = parseMtef(bytes(3, 1, 1, 3, 1, 10, 0, slack));
    assert.equal(result.provenance.mathematicalContent, 'empty-source');
    assert.equal(result.provenance.sourceFullyParsed, false);
    assert.equal((result.provenance.ignoredDwordSlackRange ?? result.provenance.ignoredZeroTailRange).offset, 7);
    assert.deepEqual(result.diagnostics.map(d => d.code), ['MTEF_EMPTY_OUTPUT']);
  }
  for (const source of [bytes(3, 1, 1, 3, 1, 10, 0, 2, 2), bytes(3, 1, 0, 3, 1, 10, 0, 2)]) {
    assert.equal(parseMtef(source).provenance.mathematicalContent, 'partial');
  }
});

test('MTEF v5 decodes TeX literal flag 0x80, EF00/EF07 spaces, EC09/EC0A double bars, harpoons, and F700 fnSYMBOL positions', () => {
  // flags 0x80 (MathType 7 literal TeX character) without truncating following records
  const texLiteral = v5(v5Line(
    v5Char('x'),
    bytes(2, 0x80, 129, 0x5c, 0),
    bytes(2, 0x80, 129, 0x74, 0),
    v5Char('='),
    v5Char('1'),
  ));
  assert.equal(parseMtef(texLiteral).sourceCoverage, 'accounted');
  assert.equal(parseMtef(texLiteral).text, 'x\\backslash{}\\mathrm{t}=1');

  // 0xEF00 alignment/zero-width mark (fnEXPAND=23) and 0xEF07 negative thin space (fnSPACE=24)
  const spaced = parseMtef(v5(v5Line(
    v5Char('C'),
    bytes(2, 0, 128 + 23, 0x00, 0xef),
    bytes(2, 0, 128 + 24, 0x07, 0xef),
    v5Char('y'),
  )));
  assert.equal(spaced.sourceCoverage, 'accounted');
  assert.equal(spaced.text, 'C\\!y');

  // 0xEC09 / 0xEC0A double vertical bars inside a norm fence template (selector 5)
  const norm = parseMtef(v5(v5Line(
    packet(bytes(3, 0, 5, 3, 0), v5Line(v5Char('s')), bytes(2, 0, 150, 0x09, 0xec), bytes(2, 0, 150, 0x0a, 0xec), bytes(0)),
  )));
  assert.equal(norm.sourceCoverage, 'accounted');
  assert.equal(norm.text, '\\Vert s\\Vert');

  // MTEF v5 embellishment 14/15 (harpoons) and template 31 harpoon with trailing combining glyph 0x20D1
  const embHarpoon = parseMtef(v5(v5Line(
    bytes(2, 1, 131, 0x61, 0, 6, 0, 14, 0),
    v5Char('='),
    bytes(2, 1, 131, 0x62, 0, 6, 0, 15, 0),
  )));
  assert.equal(embHarpoon.sourceCoverage, 'accounted');
  assert.equal(embHarpoon.text, '\\overset{\\rightharpoonup}{a}=\\overset{\\leftharpoonup}{b}');

  const tmplHarpoon = parseMtef(v5(v5Line(
    packet(bytes(3, 0, 31, 10, 0), v5Line(v5Char('a')), bytes(2, 0, 150, 0xd1, 0x20), bytes(0)),
  )));
  assert.equal(tmplHarpoon.sourceCoverage, 'accounted');
  assert.equal(tmplHarpoon.text, '\\overset{\\rightharpoonup}{a}');

  // MTCode 0xF700 + xfENC_CHAR_8 with Symbol Tiger Expert bound to fnSYMBOL (face=6, encoding=Unknown)
  const fontDef = packet(bytes(17, 2), Buffer.from('Symbol Tiger Expert\0'));
  const eqPrefs = bytes(18, 0, 0, 0, 6, 0, 0, 0, 0, 0, 1, 0);
  const f700 = parseMtef(v5(packet(fontDef, eqPrefs, v5Line(
    v5Char('X'),
    bytes(2, 4, 128 + 6, 0x00, 0xf7, 0x3d),
    v5Char('1'),
    bytes(2, 4, 128 + 6, 0x00, 0xf7, 0xb4),
    v5Char('2'),
  ))));
  assert.equal(f700.sourceCoverage, 'accounted');
  assert.equal(f700.text, 'X=1\\times2');
});

test('Word OMML decodes a nested Equation.KSEE3 OLE object inline with zero diagnostics', async () => {
  const mtef = packet(bytes(3, 1, 1, 3, 0), v3Line(bytes(3, 14, 0, 0), v3Line(v3Char('1')), v3Line(v3Char('a')), bytes(0)), bytes(0));
  const hdr = Buffer.alloc(28);
  hdr.writeUInt16LE(28, 0);
  hdr.writeUInt32LE(mtef.length, 8);
  const ole = embeddedStream('Equation Native', Buffer.concat([hdr, mtef]));
  const nestedXml = '<x:p><m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">'
    + '<m:r><m:t>a+</m:t></m:r>'
    + '<x:object><v:shape id="_x0000_i1025"><v:imagedata r:id="img1"/></v:shape>'
    + '<o:OLEObject Type="Embed" ProgID="Equation.KSEE3" r:id="ole1"><o:LockedField>false</o:LockedField></o:OLEObject></x:object>'
    + '</m:oMath></x:p>';
  const graph = await build(nestedXml, {
    extra: { 'word/embeddings/ole1.bin': ole },
    rels: [['ole1', R + 'oleObject', 'embeddings/ole1.bin', false]],
  });
  const [eq] = objectsOf(graph, 'equation');
  const reading = graph.representations.find(r => r.ownerId === eq.sourceId && r.role === 'reading');
  assert.equal(reading.sourceCoverage, 'accounted');
  assert.equal(reading.text, 'a+{\\frac{1}{a}}');
  assert.ok(!issueCodes(graph).has('MATH_SOURCE_UNSUPPORTED'));
});
