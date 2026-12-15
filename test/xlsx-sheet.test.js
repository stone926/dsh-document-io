import assert from 'node:assert/strict';
import test from 'node:test';
import { WorkbookBudget } from '../dist/xlsx/xlsx-budget.js';
import { unknownExcelFormat } from '../dist/xlsx/xlsx-cell-date.js';
import { parseWorksheet } from '../dist/xlsx/xlsx-sheet.js';
import v8 from 'node:v8';
import { parseXlsxXml, SpreadsheetRichText } from '../dist/xlsx/xlsx-xml.js';
import { createNamespaceXmlParser, createPlainXmlParser } from '../dist/xml-feed.js';

const namespace = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

async function sheetWithRows(rows, numberFormats = [], options = {}) {
  const worksheet = `<worksheet xmlns="${namespace}"><sheetData>${rows}</sheetData></worksheet>`;
  return parseWorksheet({
    xml: (async function* () { yield Buffer.from(worksheet); })(), name: 'Data', sharedStrings: [], numberFormats,
    dateSystem: '1900', origin: 'source-file', relationships: new Map(), budget: new WorkbookBudget({}),
    ...options,
  });
}

test('unknown number formats retain precise numeric cells and formula caches', async () => {
  const format = unknownExcelFormat(23);
  const sheet = await sheetWithRows(`<row r="1">
    <c r="A1" s="1"><v>45292.5</v></c>
    <c r="B1" s="1"><f>A1</f><v>45292.5</v></c>
    <c r="C1" s="2"><v>45292.5</v></c>
  </row>`, ['General', format, 'yyyy-mm-dd hh:mm']);
  const [numeric, formula, date] = sheet.cells;
  assert.equal(numeric.numberFormat, 'unknown-format-23');
  assert.equal(numeric.kind, 'number');
  assert.equal(numeric.value, '45292.5');
  assert.equal(numeric.normalizedValue, undefined);
  assert.equal(formula.numberFormat, 'unknown-format-23');
  assert.equal(formula.cached.kind, 'number');
  assert.equal(formula.cached.rawNumericText, '45292.5');
  assert.equal(formula.cached.normalizedValue, undefined);
  assert.equal(date.kind, 'date');
  assert.equal(date.normalizedValue, '2024-01-01T12:00:00');
});

test('worksheet coordinates can be omitted or mixed with explicit row and cell coordinates', async () => {
  const rows = `<row><c><v>1</v></c><c r="C1"><v>2</v></c><c><v>3</v></c></row>
    <row r="4"><c r="B4"><v>4</v></c><c><v>5</v></c></row>
    <row><c><v>6</v></c></row>`;
  const sheet = await sheetWithRows(rows);
  assert.deepEqual(sheet.cells.map(cell => cell.address), ['A1', 'C1', 'D1', 'B4', 'C4', 'A5']);
  assert.equal(sheet.contentRange, 'A1:D5');
  const selected = await sheetWithRows(rows, [], { selection: { sheet: 'Data', range: 'C4:D4' } });
  assert.deepEqual(selected.cells.map(cell => [cell.address, cell.value]), [['C4', '5']]);
  for (const invalid of ['<row><c/><c r="A1"/></row>', '<row r="1048576"/><row/>', '<row><c r="XFD1"/><c/></row>']) {
    await assert.rejects(sheetWithRows(invalid), { code: 'DOCUMENT_CORRUPT' });
  }
});

async function readRichText(maxBytes) {
  const rich = new SpreadsheetRichText(100, maxBytes, 'Shared strings exceed their byte budget.');
  const xml = (async function* () {
    yield Buffer.from(`<si xmlns="${namespace}"><r><t>_xD8<![CDATA[3D_]]></t></r><r><t>_xDE00_é</t></r>`);
    yield Buffer.from('<rPh sb="0" eb="1"><t>ignored phonetic text</t></rPh></si>');
  })();
  let depth = 0;
  await parseXlsxXml(xml, new WorkbookBudget({}), {
    open(tag) { if (++depth > 1) rich.open(tag); },
    close(tag) { if (depth-- > 1) rich.close(tag); },
    text(value) { rich.text(value); },
  });
  return rich.finish();
}

test('rich strings charge decoded UTF-8 across runs and split escapes before assembly', async () => {
  assert.deepEqual(await readRichText(6), { value: '😀é', bytes: 6 });
  await assert.rejects(readRichText(5), { code: 'DOCUMENT_TOO_LARGE' });
});

test('conditional and signed number formats use the section selected by the saved numeric value', async () => {
  const sheet = await sheetWithRows('<row><c s="1"><v>42</v></c><c s="1"><v>45292</v></c><c s="2"><v>0</v></c><c s="2"><f>A1</f><v>-1</v></c></row>',
    ['General', '[>=1000]yyyy-mm-dd;0', 'yyyy-mm-dd;0;0']);
  const [number, date, zero, formula] = sheet.cells;
  assert.equal(number.kind, 'number');
  assert.equal(date.normalizedValue, '2024-01-01T00:00:00');
  assert.equal(zero.kind, 'number');
  assert.equal(formula.cached.kind, 'number');
});

test('implicit CJK number format 57 preserves its date category and the saved serial', async () => {
  const sheet = await sheetWithRows('<row r="4"><c r="M4" s="1"><v>45901</v></c></row>',
    ['General', unknownExcelFormat(57)]);
  const [date] = sheet.cells;
  assert.equal(date.kind, 'date');
  assert.equal(date.rawNumericText, '45901');
  assert.equal(date.normalizedValue, '2025-09-01T00:00:00');
});

for (const [label, create] of [['namespace-resolving', createNamespaceXmlParser], ['plain', createPlainXmlParser]]) {
  test(`the ${label} XML parser keeps fast properties after every handler is installed`, () => {
    v8.setFlagsFromString('--allow-natives-syntax');
    const hasFastProperties = new Function('object', 'return %HasFastProperties(object);');
    const events = ['error', 'doctype', 'xmldecl', 'comment', 'processinginstruction', 'opentagstart', 'attribute',
      'opentag', 'closetag', 'text', 'cdata'];
    const parser = create();
    const seen = [];
    for (const event of events) parser.on(event, value => seen.push([event, value?.name ?? value]));
    assert.equal(hasFastProperties(parser), true);
    parser.write('<a x="1">t</a>').close();
    assert.deepEqual(seen.map(([event]) => event), ['opentagstart', 'attribute', 'opentag', 'text', 'closetag']);
  });
}
