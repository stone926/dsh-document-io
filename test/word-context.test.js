import test from 'node:test';
import assert from 'node:assert/strict';
import { formatNumber, WordContext } from '../dist/word/word-context.js';
import { wordFailures } from '../dist/word/word-package.js';
import { readXmlTree, XmlBudget } from '../dist/word/word-xml.js';
import { W, buildLimits } from './word-docx-fixture.js';


const MAX_LETTER_REPEATS = 4096;
const MAX_CHINESE_COUNTING_VALUE = 99999999;
const CHINESE_FORMATS = ['chineseCounting', 'chineseCountingThousand', 'japaneseCounting'];

function parseXml(text) {
  const { maxXmlNodes, maxXmlDepth, maxXmlTextChars } = buildLimits();
  const source = (async function* () { yield Buffer.from(text); })();
  return readXmlTree(source, new XmlBudget(wordFailures, maxXmlNodes, maxXmlDepth, maxXmlTextChars));
}

async function numberingContext(levels) {
  return new WordContext(undefined, await parseXml(`<w:numbering xmlns:w="${W}">
    <w:abstractNum w:abstractNumId="5">${levels}</w:abstractNum>
    <w:num w:numId="3"><w:abstractNumId w:val="5"/></w:num>
  </w:numbering>`));
}

const level = (ilvl, format, text, { start = 1, content = '' } = {}) =>
  `<w:lvl w:ilvl="${ilvl}"><w:start w:val="${start}"/><w:numFmt w:val="${format}"/><w:lvlText w:val="${text}"/>${content}</w:lvl>`;

const levelFont = font => `<w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:hint="default"/></w:rPr>`;

async function numbered(context, properties, story = 'body') {
  const numPr = Object.entries(properties).map(([name, value]) => `<w:${name} w:val="${value}"/>`).join('');
  const [style, issues] = context.paragraph(await parseXml(`<w:p xmlns:w="${W}"><w:pPr><w:numPr>${numPr}</w:numPr></w:pPr></w:p>`), story);
  return [style.numbering, issues];
}

test('a paragraph keeps the localized names of its style chain and its direct outline level', async () => {
  const styles = await parseXml(`<w:styles xmlns:w="${W}">
    <w:style w:styleId="1"><w:name w:val="heading 1"/></w:style>
    <w:style w:styleId="2"><w:name w:val="本地标题"/><w:basedOn w:val="1"/></w:style>
  </w:styles>`);
  const paragraph = await parseXml(`<w:p xmlns:w="${W}"><w:pPr>
    <w:pStyle w:val="2"/><w:outlineLvl w:val="9"/>
  </w:pPr></w:p>`);
  const [resolved] = new WordContext(styles).paragraph(paragraph, 'body');
  assert.equal(resolved.styleName, '本地标题');
  assert.deepEqual(resolved.styleNames, ['本地标题', 'heading 1']);
  assert.equal(String(resolved.outlineLvl), '9');
});

test('style ilvl alone is inert and a style-bound list uses pStyle unless a paragraph specifies its level', async () => {
  const style = (id, ref) => `<w:style w:type="paragraph" w:styleId="${id}"><w:pPr><w:numPr>
    <w:ilvl w:val="5"/>${ref ? '<w:numId w:val="3"/>' : ''}</w:numPr></w:pPr></w:style>`;
  const styles = await parseXml(`<w:styles xmlns:w="${W}">${style('Caption', false)}${style('List', true)}</w:styles>`);
  const levels = level(0, 'decimal', '%1.') + level(1, 'lowerLetter', '%2)', { content: '<w:pStyle w:val="List"/>' });
  const listing = await parseXml(`<w:numbering xmlns:w="${W}"><w:abstractNum w:abstractNumId="5">${levels}</w:abstractNum>
    <w:num w:numId="3"><w:abstractNumId w:val="5"/></w:num></w:numbering>`);
  const context = new WordContext(styles, listing);
  async function marker(name, own = '') {
    const xml = `<w:p xmlns:w="${W}"><w:pPr><w:pStyle w:val="${name}"/>${own}</w:pPr></w:p>`;
    const [value, issues] = context.paragraph(await parseXml(xml), 'body');
    assert.deepEqual(issues, []);
    return value.numbering?.resolvedMarker;
  }
  assert.equal(await marker('Caption'), undefined);
  assert.equal(await marker('List'), 'a)');
  assert.equal(await marker('List'), 'b)');
  assert.equal(await marker('List', '<w:numPr><w:ilvl w:val="0"/></w:numPr>'), '1.');
  assert.equal(await marker('List'), 'a)');
  assert.equal(await marker('List', '<w:numPr><w:numId w:val="0"/></w:numPr>'), undefined);
});

for (const [number, lower] of [[1, 'a'], [25, 'y'], [26, 'z'], [27, 'aa'], [28, 'bb'], [51, 'yy'], [52, 'zz'], [53, 'aaa'], [54, 'bbb'], [78, 'zzz'],
  [79, 'aaaa'], [104, 'zzzz']]) {
  test(`the letter formats write ${number} as ${lower}, each in its case`, () => {
    assert.equal(formatNumber(number, 'lowerLetter'), lower);
    assert.equal(formatNumber(number, 'upperLetter'), lower.toUpperCase());
  });
}

for (const format of ['lowerLetter', 'upperLetter']) {
  test(`${format} has no marker below one and none of more than ${MAX_LETTER_REPEATS} letters`, () => {
    assert.equal(formatNumber(0, format), undefined);
    assert.equal(formatNumber(-1, format), undefined);
    assert.equal(formatNumber(26 * MAX_LETTER_REPEATS, format), (format === 'lowerLetter' ? 'z' : 'Z').repeat(MAX_LETTER_REPEATS));
    assert.equal(formatNumber(26 * MAX_LETTER_REPEATS + 1, format), undefined);
    assert.equal(formatNumber(10 ** 100, format), undefined);
  });
}

for (const [number, expected] of [
  [1, '一'], [2, '二'], [9, '九'], [10, '一十'], [11, '一十一'], [19, '一十九'], [20, '二十'], [21, '二十一'], [50, '五十'], [99, '九十九'], [100, '一百'],
  [101, '一百〇一'], [110, '一百一十'], [111, '一百一十一'], [200, '二百'], [999, '九百九十九'], [1000, '一千'], [1001, '一千〇一'], [1010, '一千〇一十'],
  [1100, '一千一百'], [9999, '九千九百九十九'], [10000, '一万'], [10001, '一万一'], [10005, '一万五'], [10010, '一万一十'], [10100, '一万一百'], [11000, '一万一千'],
  [100000, '一十万'], [100001, '一十万一'], [101000, '一十万一千'], [110000, '一十一万'], [999999, '九十九万九千九百九十九'], [1000000, '一百万'], [10000001, '一千万一'],
  [10010001, '一千〇一万一'], [99999999, '九千九百九十九万九千九百九十九'],
]) {
  test(`the Chinese and Japanese counting formats all write ${number} as ${expected}`, () => {
    for (const format of CHINESE_FORMATS) assert.equal(formatNumber(number, format), expected);
  });
}

for (const number of [-1, 0, MAX_CHINESE_COUNTING_VALUE + 1, 10 ** 12, 1.5, '3']) {
  test(`a counting format spells no numeral for ${JSON.stringify(number)}`, () => {
    for (const format of CHINESE_FORMATS) assert.equal(formatNumber(number, format), undefined);
  });
}

test('Taiwanese thousand numbering follows Word at tens, zero gaps, myriads and the upper limit', async () => {
  for (const [number, expected] of [
    [-1, undefined], [0, '零'], [3, '三'], [10, '十'], [11, '十一'], [19, '十九'], [101, '一百零一'],
    [1010, '一千零一十'], [10001, '一萬零一'], [11000, '一萬一千'], [100000, '一十萬'],
    [109999, '一十萬零九千九百九十九'], [909090, '九十萬零九千零九十'], [999999, '九十九萬九千九百九十九'],
    [1000000, ''],
  ]) assert.equal(formatNumber(number, 'taiwaneseCountingThousand'), expected, String(number));

  const context = await numberingContext(level(0, 'taiwaneseCountingThousand', '%1、', { start: 1 }));
  for (const expected of ['一、', '二、', '三、']) {
    const [numbering, issues] = await numbered(context, { numId: 3, ilvl: 0 });
    assert.deepEqual([numbering.resolvedMarker, numbering.status, issues], [expected, 'resolved', []]);
  }
  const capped = await numberingContext(level(0, 'taiwaneseCountingThousand', '%1', { start: 1_000_000 }));
  const [empty, issues] = await numbered(capped, { numId: 3, ilvl: 0 });
  assert.deepEqual([empty.resolvedMarker, empty.status, empty.markerFatalCodes, issues], ['', 'resolved', [], []]);
});

for (const [number, expected] of [[1, '①'], [9, '⑨'], [10, '⑩'], [20, '⑳'], [21, '㉑'], [22, '㉒'], [35, '㉟'], [36, '㊱'], [37, '㊲'], [50, '㊿']]) {
  test(`the enclosed circle format writes ${number} as ${expected}`, () => {
    assert.equal(formatNumber(number, 'decimalEnclosedCircle'), expected);
  });
}

for (const number of [-1, 0, 51, 100, 1000]) {
  test(`the enclosed circle format has no glyph for ${number}`, () => {
    assert.equal(formatNumber(number, 'decimalEnclosedCircle'), undefined);
  });
}

for (const [number, expected] of [[1, '⑴'], [20, '⒇']]) {
  test(`the enclosed parenthesis format writes ${number} as ${expected}`, () => {
    assert.equal(formatNumber(number, 'decimalEnclosedParen'), expected);
  });
}

test('the enclosed parenthesis format has no glyph past its block of twenty', () => {
  assert.equal(formatNumber(21, 'decimalEnclosedParen'), undefined);
});

test('the full-width decimal format writes the full-width digits', () => {
  assert.equal(formatNumber(1207, 'decimalFullWidth'), '１２０７');
});

test('a multilevel list counts apart in each list and in each story', async () => {
  const context = new WordContext(undefined, await parseXml(`<w:numbering xmlns:w="${W}">
    <w:abstractNum w:abstractNumId="1">
      <w:lvl w:ilvl="0"><w:start w:val="27"/><w:numFmt w:val="upperLetter"/><w:lvlText w:val="%1."/></w:lvl>
      <w:lvl w:ilvl="1"><w:start w:val="28"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="%1.%2"/></w:lvl>
    </w:abstractNum>
    <w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>
    <w:num w:numId="2"><w:abstractNumId w:val="1"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="52"/></w:lvlOverride></w:num>
  </w:numbering>`));
  const marker = async ({ numId = '1', ilvl = '0', story = 'body' } = {}) => {
    const [numbering, issues] = await numbered(context, { numId, ilvl }, story);
    assert.deepEqual(issues, []);
    return numbering.resolvedMarker;
  };
  assert.equal(await marker(), 'AA.');
  assert.equal(await marker({ ilvl: '1' }), 'AA.bb');
  assert.equal(await marker({ ilvl: '1' }), 'AA.cc');
  assert.equal(await marker(), 'BB.');
  assert.equal(await marker({ ilvl: '1' }), 'BB.bb');
  assert.equal(await marker({ numId: '2' }), 'ZZ.');
  assert.equal(await marker({ numId: '2' }), 'AAA.');
  assert.equal(await marker({ story: 'textbox' }), 'AA.');
});

for (const [properties, code] of [
  [{ numId: 'missing' }, 'NUMBERING_REFERENCE_UNRESOLVED'],
  [{ numId: 'missing', ilvl: '9' }, 'NUMBERING_LEVEL_UNSUPPORTED'],
]) {
  test(`numbering that fails with ${code} before its level is read keeps an explicit null marker`, async () => {
    const [numbering, issues] = await numbered(new WordContext(), properties);
    assert.equal(numbering.resolvedMarker, null);
    assert.equal(numbering.status, 'unresolved');
    assert.deepEqual(issues, [code]);
  });
}

test('a level in an unknown format leaves the replacements of the other levels visible', async () => {
  const context = await numberingContext(level(0, 'koreanCounting', '%1') + level(1, 'decimal', '%1-%2'));
  const [numbering, issues] = await numbered(context, { numId: '3', ilvl: '1' });
  assert.equal(numbering.resolvedMarker, '[#1?]-1');
  assert.equal(numbering.status, 'partial');
  assert.deepEqual(numbering.unresolvedLevels, [1]);
  assert.deepEqual(numbering.markerFatalCodes, []);
  assert.deepEqual(issues, ['NUMBERING_FORMAT_UNSUPPORTED']);
});

test('a mixed list keeps the Arabic markers of a level beside a Chinese one', async () => {
  const context = await numberingContext(level(0, 'chineseCounting', '%1、') + level(1, 'decimal', '（%2）'));
  const [outer, outerIssues] = await numbered(context, { numId: '3', ilvl: '0' });
  const [inner, innerIssues] = await numbered(context, { numId: '3', ilvl: '1' });
  assert.deepEqual([outer.resolvedMarker, outer.status, outerIssues], ['一、', 'resolved', []]);
  assert.deepEqual([inner.resolvedMarker, inner.status, innerIssues], ['（1）', 'resolved', []]);
});

test('a defect in the definition of a level empties the marker of that level', async () => {
  const context = await numberingContext(level(0, 'decimal', '%1.', { content: '<w:isLgl/>' }));
  const [numbering, issues] = await numbered(context, { numId: '3', ilvl: '0' });
  assert.equal(numbering.resolvedMarker, null);
  assert.equal(numbering.status, 'unresolved');
  assert.deepEqual(numbering.markerFatalCodes, ['NUMBERING_FORMAT_UNSUPPORTED']);
  assert.deepEqual(issues, ['NUMBERING_FORMAT_UNSUPPORTED']);
});

for (const [text, font, expected] of [
  ['\uf0b7', 'Symbol', '•'], ['\uf0a7', 'Wingdings', '▪'], ['\uf06c', 'Wingdings', '⚫'], ['\uf0d8', 'Wingdings', '⮚'], ['\uf0fc', 'Wingdings', '✓'],
  ['\uf0b7', null, null], ['\uf0b7', 'Arial', null], ['\uf0b7', 'Wingdings', '🕐'],
  ['\uf07f', 'Wingdings', null],
  ['•', null, null],
]) {
  const point = text.codePointAt(0), code = `U+${point.toString(16).toUpperCase().padStart(4, '0')}`, privateUse = point >= 0xf000 && point <= 0xf0ff;
  const outcome = expected !== null ? `is read as ${expected} through the locked symbol tables` : privateUse ? 'stays undecoded' : 'is not read through a symbol table';
  test(`a ${privateUse ? 'private use' : 'plain'} bullet ${code} in ${font ?? 'no named font'} ${outcome}`, async () => {
    const context = await numberingContext(level(0, 'bullet', text, { content: font === null ? '' : levelFont(font) }));
    const [numbering] = await numbered(context, { numId: '3', ilvl: '0' });
    if (expected === null) {
      assert.equal(numbering.resolvedMarker, privateUse ? '[unknown symbol]' : text);
      assert.equal(numbering.provenance, undefined);
    } else {
      assert.equal(numbering.resolvedMarker, expected);
      const [symbol] = numbering.provenance.symbols;
      assert.ok(symbol.mapVersion && symbol.mapSha256);
    }
  });
}

test('a bullet level in a locked font is decoded and records the table its character comes from', async () => {
  const context = await numberingContext(level(0, 'bullet', '\uf0a7', { content: levelFont('Wingdings') }));
  const [numbering, issues] = await numbered(context, { numId: '3', ilvl: '0' });
  assert.equal(numbering.resolvedMarker, '▪');
  assert.equal(numbering.status, 'resolved');
  assert.deepEqual(issues, []);
  const [symbol] = numbering.provenance.symbols;
  assert.equal(symbol.font, 'Wingdings');
  assert.equal(symbol.mappedByte, 0xa7);
  assert.equal(symbol.mapVersion, 'unicode-n4115-n4384-wingdings-v1');
  assert.equal(symbol.mapSha256.length, 64);
});

test('a bullet level without a locked font keeps a visible placeholder', async () => {
  const [numbering, issues] = await numbered(await numberingContext(level(0, 'bullet', '\uf0a7')), { numId: '3', ilvl: '0' });
  assert.equal(numbering.resolvedMarker, '[unknown symbol]');
  assert.equal(numbering.status, 'partial');
  assert.deepEqual(numbering.unresolvedLevels, [0]);
  assert.deepEqual(numbering.markerFatalCodes, []);
  assert.deepEqual(issues, ['NUMBERING_SYMBOL_UNRESOLVED']);
});

test('a bullet byte that its locked font does not define stays visible', async () => {
  const context = await numberingContext(level(0, 'bullet', '\uf07f', { content: levelFont('Wingdings') }));
  const [numbering, issues] = await numbered(context, { numId: '3', ilvl: '0' });
  assert.equal(numbering.resolvedMarker, '[unknown symbol]');
  assert.equal(numbering.status, 'partial');
  assert.deepEqual(issues, ['NUMBERING_SYMBOL_UNRESOLVED']);
});

test('a marker in a Chinese counting format records the convention its numerals follow', async () => {
  const [numbering, issues] = await numbered(await numberingContext(level(0, 'japaneseCounting', '%1、', { start: 10 })), { numId: '3', ilvl: '0' });
  assert.deepEqual([numbering.resolvedMarker, numbering.status, issues], ['一十、', 'resolved', []]);
  assert.deepEqual(numbering.provenance.levelFormats[1], { numFmt: 'japaneseCounting', profile: 'ecma-376-17.18.59-chinese-grouping',
    zeroDigit: '〇', tensConvention: 'leading-one-spelled', maxValue: MAX_CHINESE_COUNTING_VALUE });
});
