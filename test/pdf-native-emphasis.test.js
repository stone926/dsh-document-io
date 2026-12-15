import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import test from 'node:test';
import { bindPdfDeclarations } from '../dist/pdf/pdf-native-declaration-bind.js';
import { PdfNativeRanges, emphasisEvidence } from '../dist/pdf/pdf-native-declaration-reading.js';
import { bindUnderDots, possibleMarkPlacement } from '../dist/pdf/pdf-native-emphasis.js';
import { pdfInlineStyles, renderPdfInlineStyles, escapePdfInlineSource } from '../dist/pdf/pdf-native-inline-styles.js';
import { circularMarkOutline } from '../dist/pdf/pdf-native-mark-contour.js';
import { validatePdfDeclarations } from '../dist/pdf/pdf-declaration-validation.js';
import { withRecoveryMode } from '../dist/recovery-policy.js';
import { pdfPortableText } from '../dist/pdf/pdf-portable-text.js';
import { cff, declare } from './pdf-cff-fixture.js';

// A small independent Type 2 drawing: four tangent cubic arcs, radius 90.
// The synthetic font, code, geometry, and text differ from the document corpus.
const circle = [229, 139, 21, ...[50, -40, 40, -50, -50, -40, -40, -50,
  -50, 40, -40, 50, 50, 40, 40, 50].map(n => n + 139), 30, 14];
const square = [139, 139, 21, 239, 139, 139, 239, 39, 139, 139, 39, 5, 14];

async function fixture({ letter = '6', name = 'six', glyph = circle, embedded = true, clipped = false, conditional = false,
  digitBox = [4.9, 12.4, 7.1, 14.6], baseline = 81, duplicate = false, text = '字', nextBaseline = 88,
  fontSize = 6, normal = false, custom = false, repeated = 1, sameObject = false, extraLetter = false } = {}) {
  const code = letter === '•' ? 0x95 : letter === '…' ? 0x85 : letter.charCodeAt(0);
  const hex = code.toString(16).padStart(2, '0');
  const program = cff({ charset: extraLetter ? [0, 1, 135, 0, 34] : [0, 1, 135], strings: [name],
    encoding: extraLetter ? [0, 2, code, 65] : [0, 1, code], glyphCount: extraLetter ? 3 : 2,
    outlines: extraLetter ? [[14], glyph, square] : [[14], glyph] });
  const digest = createHash('sha256').update(program).digest('hex');
  const font = await declare({ program, codespace: normal ? '<00><FF>' : '<0000><FFFF>', flags: 32,
    pdfEncoding: custom ? { BaseEncoding: 'WinAnsiEncoding', Differences: [code, name] } : 'WinAnsiEncoding',
    mappings: ['<' + hex + '><' + letter.charCodeAt(0).toString(16).padStart(4, '0') + '>'] });
  const base = { text, fontName: 'Body', fontSize: 12, textObjectIndex: 1, textRenderMode: 0, bbox: [1, 1, 11, 11.6],
    horizontalBaseline: 88, generated: false, unicodeMapError: false };
  const marks = Array.from({ length: repeated }, (_, i) => ({ ...base, text: letter, fontName: 'TestCff',
    fontSize, textObjectIndex: sameObject ? 1 : 2, horizontalBaseline: baseline,
    bbox: [digitBox[0] + i * (digitBox[2] - digitBox[0]) / repeated, digitBox[1],
      digitBox[0] + (i + 1) * (digitBox[2] - digitBox[0]) / repeated, digitBox[3]] }));
  const chars = [...(duplicate ? [{ ...base, text: '重' }] : []), base, ...marks, { text: '\n', generated: true },
    { ...base, text: '。', bbox: [13, 8, 16, 11], horizontalBaseline: nextBaseline, textObjectIndex: 3 }];
  const show = { index: 0, operator: 'Tj', font, fontName: 'F1', conditional, streamId: '3 0 R', invocation: 'page', offset: 3,
    strings: [{ bytes: Uint8Array.of(code), range: { start: 0, end: 3 } }] };
  const objects = { source: { pageId: '1 0 R', shows: [show], actualText: [] }, usesEmbeddedFont: () => embedded,
    embeddedFontSha256: () => digest, shows: [{ path: [1], fullyVisible: !clipped, glyphs: marks.map(character =>
      ({ character, index: chars.indexOf(character) })) }] };
  const native = chars.map(c => c.text).join('');
  return { show, objects, chars, native, mark: alternate => bindUnderDots(objects, show, new PdfNativeRanges(chars, native), alternate),
    bind: () => bindPdfDeclarations(objects, chars, native, 500).logical };
}

test('a verified under-dot modifies its own character, rejoining only a generated break on the same baseline', async () => {
  for (const mode of ['strict', 'heuristic']) await withRecoveryMode(mode, async () => {
    const input = await fixture();
    const { text, characters, declarations } = input.bind();
    assert.equal(text, '字。');
    assert.equal(declarations[0].kind, 'EmphasisMark');
    assert.equal(declarations[0].source.sourceCode, '36');
    assert.equal(declarations[0].source.anchor, 0);
    assert.deepEqual(emphasisEvidence(declarations), { count: 1 });
    validatePdfDeclarations(text, input.native, declarations, undefined, mode);
    assert.equal(renderPdfInlineStyles(text, pdfInlineStyles(text, characters, [])).text,
      '<span data-emphasis="underDot">字</span>。');
    assert.equal((await fixture({ nextBaseline: 70 })).bind().text, '字\n。');
    assert.equal((await fixture({ text: 'ア' })).bind().text, 'ア。');
    const changed = structuredClone(declarations);
    changed[0].source.markBox[0] += 2;
    assert.throws(() => validatePdfDeclarations(text, input.native, changed), { code: 'DOCUMENT_WORKER_PROTOCOL' });
    assert.equal(escapePdfInlineSource('<span data-emphasis="underDot">字</span>'),
      '\\<span data-emphasis="underDot">字\\</span>');
  });
});

test('several dots bind one-to-one in stream order, with a single style and separate byte evidence', async () => {
  const { show, objects, chars: [left, mark, br, after] } = await fixture({ letter: 'Y', name: 'Y', text: '学' });
  const shift = (char, text) => ({ ...char, text, bbox: char.bbox.map((v, i) => i % 2 ? v : v + 12) });
  const right = shift(left, '生'), second = shift(mark, 'Y');
  const chars = [left, right, mark, { text: ' ', generated: true }, second, br, shift(after, '。')];
  show.strings = [{ bytes: Uint8Array.of(89, 89), range: { start: 0, end: 4 } }];
  objects.shows[0].glyphs = [{ character: mark, index: 2 }, { character: second, index: 4 }];
  const source = chars.map(c => c.text).join('');
  const logical = bindPdfDeclarations(objects, chars, source, 500).logical;
  assert.equal(logical.text, '学生。');
  assert.deepEqual(logical.declarations.map(d => [d.source.anchor, d.source.byteRange]), [[0, [0, 1]], [1, [1, 2]]]);
  assert.deepEqual(pdfInlineStyles(logical.text, logical.characters, []), [{ kind: 'underDot', start: 0, end: 2 }]);
  validatePdfDeclarations(logical.text, source, logical.declarations);
  second.bbox = mark.bbox;
  assert.equal(bindUnderDots(objects, show, new PdfNativeRanges(chars, source)), undefined);
});

test('generated gaps, real spaces and real paragraph boundaries keep separate ownership', async () => {
  for (const [generated, expected] of [[false, '字 。'], [true, '字。']]) {
    const { chars, objects } = await fixture();
    chars.splice(1, 0, { text: ' ', generated });
    const logical = bindPdfDeclarations(objects, chars, '字 6\n。', 500).logical;
    assert.equal(logical.text, expected);
    validatePdfDeclarations(expected, '字 6\n。', logical.declarations);
  }
  const { chars, objects } = await fixture();
  chars.splice(2, 0, { text: '\n', generated: true });
  const logical = bindPdfDeclarations(objects, chars, '字6\n\n。', 500).logical;
  assert.equal(logical.text, '字\n\n。');
  validatePdfDeclarations(logical.text, '字6\n\n。', logical.declarations);
});

test('the same round outline in ordinary text and real punctuation stay characters in both modes', async () => {
  for (const mode of ['strict', 'heuristic']) await withRecoveryMode(mode, async () => {
    for (const [letter, name] of [['.', 'period'], ['·', 'periodcentered'], ['•', 'bullet'], ['…', 'ellipsis'], ['6', 'six']]) {
      const valid = await fixture({ letter, name, normal: true });
      assert.ok(valid.show.font.cff.roundMarkId);
      assert.equal(valid.bind().text, '字' + letter + '\n。');
    }
    for (const options of [
      { letter: '.', name: 'period' }, { letter: '·', name: 'periodcentered' },
      { letter: '•', name: 'bullet' }, { letter: '…', name: 'ellipsis' },
      { digitBox: [13, 9, 15, 11], baseline: 88 }, { digitBox: [13, 12.4, 15.2, 14.6] },
      { baseline: 89 }, { fontSize: 12 }, { sameObject: true }, { duplicate: true }, { digitBox: [4.9, 42, 7.1, 44.2] },
      { text: '2' }, { text: 'x' }, { text: '。' }, { text: '⋅' }, { text: '•' }, { text: '…' },
      { conditional: true }, { clipped: true }, { embedded: false }, { custom: true },
      { glyph: square }, { extraLetter: true },
    ]) {
      const sample = await fixture(options);
      assert.equal(sample.mark(), undefined, JSON.stringify(options));
      assert.ok(!sample.bind()?.declarations.some(d => d.kind === 'EmphasisMark'));
    }
  });
});

test('ambiguous letter placement can veto textual repair without manufacturing an emphasis style', async () => {
  for (const mode of ['strict', 'heuristic']) await withRecoveryMode(mode, async () => {
    for (const [options, suspicious] of [
      [{}, true], [{ text: 'x' }, false], [{ baseline: 88 }, false], [{ sameObject: true }, false],
      [{ digitBox: [13, 12.4, 15.2, 14.6] }, false], [{ digitBox: [5, 12.4, 6.6, 15.6] }, false],
      [{ letter: '.', name: 'period' }, false], [{ letter: '·', name: 'periodcentered' }, false],
    ]) {
      const sample = await fixture(options);
      const { chars, native, show } = sample;
      assert.equal(possibleMarkPlacement(new PdfNativeRanges(chars, native), chars[1]), suspicious);
      // Isolate the binding decision after the encoding proof has succeeded.
      show.font = { ...show.font, subtype: 'TrueType', cff: undefined,
        trueType: () => ({ embedded: true, fontProgramId: '9 0 R', embeddedFontSha256: 'a'.repeat(64), glyphIds: [1] }) };
      const logical = sample.bind();
      if (suspicious) {
        assert.equal(logical, undefined);
        assert.equal(chars[1].glyphFinding.reason, 'unresolved-font-code');
      } else {
        assert.equal(logical.declarations[0].kind, 'TrueTypeEncoding');
        assert.equal(logical.text, native);
      }
    }
  });
});

test('replacement text on the owner is never decorated or spliced across, in either paint order', async () => {
  for (const first of [false, true]) {
    const sample = await fixture();
    const { chars, objects, show } = sample;
    const i = Number(first);
    const owner = { index: i, operator: 'Tj', strings: [], streamId: '3 0 R', invocation: 'page', offset: 1 };
    show.index = 1 - i;
    objects.source.shows.splice(i, 0, owner);
    objects.shows.splice(i, 0, { path: [2], fullyVisible: true, type: 1, glyphs: [{ character: chars[0], index: 0 }] });
    objects.source.holders = new Map();
    objects.source.actualText.push({ showStart: i, showEnd: i + 1, kind: 'marked-content', text: '原文',
      location: { streamId: '3 0 R', invocation: 'page', offset: 0 } });
    const logical = sample.bind();
    assert.equal(logical.text, '原文6\n。');
    assert.deepEqual(logical.declarations.map(s => s.kind), ['ActualText']);
    assert.equal(logical.characters.some(c => c.underDot), false);
  }
});

test('meaningful ActualText is preserved. Conflicting repeated placeholder text stays in the mark record', async () => {
  const item = await fixture({ repeated: 3 });
  const alternate = { kind: 'ActualText', text: '六六六', start: 1, end: 4, source: {
    pageId: '1 0 R', objectPaths: [[1]], type: 'marked-content', showRange: [0, 1],
    location: { streamId: '3 0 R', invocation: 'page', offset: 0 },
  } };
  assert.equal(item.mark(alternate), undefined);
  assert.equal(item.mark({ ...alternate, text: '6' }), undefined);
  for (const change of [
    { type: 'structure-tree', location: { structureId: '4 0 R' } }, { pageId: '2 0 R' }, { showRange: [0, 2] },
    { objectPaths: [[2]] }, { objectPaths: [[1], [2]] }, { paintRange: { invocation: 'page', start: 1, end: 3 } },
    { location: { streamId: '5 0 R', invocation: 'form', offset: 0 } },
  ]) assert.equal(item.mark({ ...alternate, text: '666', source: { ...alternate.source, ...change } }), undefined);
  const result = item.mark({ ...alternate, text: '666' });
  assert.equal(result.records[0].source.alternate.text, '666');
  item.chars[2].bbox[0] += .35;
  assert.equal(item.mark({ ...alternate, text: '666' }), undefined);
  assert.deepEqual(result.owners.map(c => c.text), ['字']);
});

test('portable emphasis requires a round trip to typed source offsets and escapes authored markup', () => {
  const text = '点<script>&</script><span data-emphasis="underDot">原文</span>';
  const inlineStyles = [{ kind: 'underDot', start: 0, end: 1 }];
  const map = { page: 1, origin: 'source', sourceLine: 1, rules: ['inline-style-annotation'], inlineStyles };
  const line = renderPdfInlineStyles(text, inlineStyles).text;
  for (const format of ['html', 'markdown']) {
    const rendered = pdfPortableText(format, '<title>', [line], [map], [{ page: 1, text }]);
    assert.equal(rendered.match(/data-emphasis="underDot"/gu).length, 1);
    assert.match(rendered, /text-emphasis-style:filled dot;text-emphasis-position:under right">点<\/span>/u);
    assert.match(rendered, /&lt;script&gt;&amp;&lt;\/script&gt;/u);
    assert.match(rendered, /&lt;span data-emphasis=&quot;underDot&quot;&gt;原文&lt;\/span&gt;/u);
    assert.doesNotMatch(rendered, /<script>/u);
  }
  const stale = pdfPortableText('html', 'Title', [line + ' changed'], [map], [{ page: 1, text }]);
  assert.doesNotMatch(stale, /<span|<script>/u);
});

test('contour recognition rejects holes, extra paths, truncated data, malformed curves and non-circles', () => {
  assert.equal(circularMarkOutline(Buffer.from(circle)), true);
  for (let i = 0; i < circle.length; i++) assert.equal(circularMarkOutline(Buffer.from(circle.slice(0, i))), false);
  for (const bytes of [square, [...circle, ...circle], [...circle.slice(0, -1), 8, 14], [10, ...circle], [28, 0], [255], [...circle.slice(0, 4), 253, ...circle.slice(5)],
    [139, 139, 21, ...circle], [...circle.slice(0, -1), ...circle], new Array(300).fill(0)]) {
    assert.equal(circularMarkOutline(Buffer.from(bytes)), false);
  }
});
