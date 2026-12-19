import assert from 'node:assert/strict';
import test from 'node:test';
import { readFile, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { compoundFileWithStream } from './cfb-fixture.js';
import { hostHarness } from './host-document-fixture.js';
import { DEFAULT_CONFIG } from '../dist/config.js';
import { biffFormula } from '../dist/xlsx/biff-formula.js';
import { readBiffWorkbook, inspectBiffInventory } from '../dist/xlsx/biff-workbook.js';
import { prepareBiffRange } from '../dist/xlsx/biff-visibility.js';

const raw = (...values) => Buffer.from(values);
const words = (...values) => {
  const bytes = Buffer.alloc(values.length * 2);
  values.forEach((v, index) => bytes.writeUInt16LE(v, index * 2));
  return bytes;
};
const uint = n => { const bytes = Buffer.alloc(4); bytes.writeUInt32LE(n >>> 0); return bytes; };
const dbl = n => { const bytes = Buffer.alloc(8); bytes.writeDoubleLE(n); return bytes; };
const record = (type, ...fields) => {
  const bytes = Buffer.concat(fields);
  return Buffer.concat([words(type, bytes.length), bytes]);
};
function binary(sheet, { version = 0x600, globals = [], hidden = 0 } = {}) {
  const bof = sub => record(0x809, words(version, sub, 0, 0));
  const label = version === 0x600 ? Buffer.concat([raw(4, 0), Buffer.from('Data')])
    : Buffer.concat([raw(4), Buffer.from('b9a4d7f7', 'hex')]);
  const dir = record(0x85, uint(0), raw(hidden, 0), label);
  const header = Buffer.concat([bof(5), ...globals, dir, record(10)]);
  header.writeUInt32LE(header.length, header.length - dir.length);
  return compoundFileWithStream(version === 0x600 ? 'Workbook' : 'Book', Buffer.concat([header, bof(16), ...sheet, record(10)]));
}
const formula = (row, cached, tokens, flags = 0) =>
  record(6, words(row, 1, 0), cached, words(flags), uint(0), words(tokens.length), tokens);

test('BIFF5 decodes the original code page for names and values, and the filter does not expand hidden sheets', async () => {
  const bytes = binary([record(0x204, words(0, 0, 0, 4), Buffer.from('b1edb8f1', 'hex'))],
    { version: 0x500, hidden: 2, globals: [record(0x42, words(936))] });
  const sheet = '工作';
  assert.deepEqual((await inspectBiffInventory(bytes, DEFAULT_CONFIG)).sheetNames, [sheet]);
  assert.equal((await readBiffWorkbook(bytes, DEFAULT_CONFIG)).book.sheets[0].expanded, false);
  const { book } = await readBiffWorkbook(bytes, DEFAULT_CONFIG, { sheet });
  assert.equal(book.sheets[0].cells[0].value, '表格');
  const { prepared } = prepareBiffRange(bytes, DEFAULT_CONFIG, { sheet, range: 'A1' });
  assert.equal((await readBiffWorkbook(prepared, DEFAULT_CONFIG)).book.sheets[0].state, 'visible');
  assert.equal((await readBiffWorkbook(bytes, DEFAULT_CONFIG)).book.sheets[0].state, 'veryHidden');
});

test('BIFF8 follows CONTINUE width changes only within text, preserving runs and adjacent strings', async () => {
  const globals = [
    record(0xfc, uint(2), uint(2), words(3), raw(8), words(1), Buffer.from('A')),
    record(0x3c, raw(1), Buffer.from('中文', 'utf16le')),
    record(0x3c, words(0, 0), words(1), raw(0, 90)),
  ];
  const data = binary([record(0xfd, words(0, 0, 0), uint(0)), record(0xfd, words(1, 0, 0), uint(1))], { globals });
  const { book } = await readBiffWorkbook(data, DEFAULT_CONFIG);
  assert.deepEqual(book.sheets[0].cells.map(c => c.value), ['A中文', 'Z']);
  await assert.rejects(readBiffWorkbook(binary([], { globals: globals.slice(0, 2) }), DEFAULT_CONFIG), { code: 'DOCUMENT_CORRUPT' });
});

test('BIFF shared followers translate relative references even when the anchor is outside the selected range', async () => {
  const ptr = raw(1, 0, 0, 1, 0);
  const expression = raw(0x4c, 0, 0, 255, 192, 0x1e, 2, 0, 5);
  const bytes = binary([
    record(0x27e, words(0, 0, 0), uint((-125 << 2) | 3)),
    formula(0, dbl(-2.5), ptr, 8),
    record(0x4bc, words(0, 1), raw(1, 1, 0, 2), words(expression.length), expression),
    record(0x203, words(1, 0, 0), dbl(7.25)),
    formula(1, dbl(14.5), ptr, 8),
  ]);
  const { book } = await readBiffWorkbook(bytes, DEFAULT_CONFIG);
  assert.deepEqual(book.sheets[0].cells.map(c => c.value ?? c.formula), ['-1.25', '=A1*2', '7.25', '=A2*2']);
  const selected = await readBiffWorkbook(bytes, DEFAULT_CONFIG, { sheet: 'Data', range: 'B2' });
  const [cell] = selected.book.sheets[0].cells;
  assert.equal(cell.formula, '=A2*2');
  assert.equal(cell.formulaAnchor, 'B1');
  assert.equal(cell.cached.value, '14.5');
  assert.equal(cell.cached.origin, 'source-file');
});

test('formula parsing keeps precedence, internal sheet identity and unresolved source bytes', async () => {
  const env = { version: 0x600, externalSheets: ["'Sales Q1'!"], names: [] };
  const ref = raw(0x5a, 0, 0, 2, 0, 1, 0);
  assert.equal(biffFormula(Buffer.concat([ref, raw(30, 1, 0, 3, 30, 2, 0, 5)]), env, 1, 1),
    "('Sales Q1'!$B$3+1)*2");
  assert.equal(biffFormula(raw(0x41, 0xff, 0x7f), env, 1, 1), undefined);
  const bytes = binary([formula(0, dbl(9), raw(0x7f)), formula(1, raw(2, 0, 7, 0, 0, 0, 255, 255), raw(28, 7))]);
  const cells = (await readBiffWorkbook(bytes, DEFAULT_CONFIG)).book.sheets[0].cells;
  assert.equal(cells[0].formula, undefined);
  assert.equal(cells[0].cached.value, '9');
  assert.equal(cells[0].binary.formulaTokens, '7f');
  assert.equal(cells[1].cached.value, '#DIV/0!');
  assert.equal(cells[1].cached.status, 'error');
});

test('BIFF rejects damaged or encrypted records, admits only a verified unused tail', async () => {
  await assert.rejects(readBiffWorkbook(binary([], { globals: [record(0x2f, words(1))] }), DEFAULT_CONFIG),
    { code: 'DOCUMENT_ENCRYPTED' });
  await assert.rejects(readBiffWorkbook(binary([record(0xbd, words(1, 0, 0, 7))]), DEFAULT_CONFIG), { code: 'DOCUMENT_CORRUPT' });
  const bytes = binary([record(0x205, words(0, 0, 0), raw(1, 0))]);
  const trailing = Buffer.concat([bytes, Buffer.alloc(16, 1)]);
  const book = (await readBiffWorkbook(trailing, DEFAULT_CONFIG)).book;
  assert.equal(book.sheets[0].cells[0].value, true);
  assert.equal(book.coverage.unusedTailBytes, 496);
  await assert.rejects(readBiffWorkbook(bytes.subarray(0, -1), DEFAULT_CONFIG), { code: 'DOCUMENT_CORRUPT' });
});

test('the host follows native XLS aliases, evidence, search, continuation and export without conversion', async t => {
  const h = await hostHarness(t);
  const file_path = 'native.xls';
  await writeFile(join(h.directory, file_path), await readFile(new URL('./fixtures/office/SimpleWithFormula.xls', import.meta.url)));
  const first = await h.call('read', { file_path, range: 'Sheet1!A:A', limit: 2 });
  assert.equal(first.isError, false, JSON.stringify(first.error));
  assert.doesNotMatch(first.content[0].text, /via XLSX|cachedValue/);
  const next = await h.call('read', first.value.window.next);
  assert.match(next.content[0].text, /Saved cache .* unverified .*cachedValue/);
  assert.match(next.content[0].text, /replacemereplaceme.*=CONCATENATE\(A1,A2\)/);
  const base = 'docio://native.xls/versions/1/';
  const index = await h.call('read', { file_path: base + 'index.txt' });
  assert.match(index.content[0].text, /sheets\/1 "Sheet1"/);
  assert.doesNotMatch(index.content[0].text, /converted|via XLSX/i);
  const found = await h.call('read', { file_path: base + 'sheets/1', find: 'CONCATENATE' });
  assert.match(found.content[0].text, /A3=.*CONCATENATE/);
  const cell = await h.call('read', { file_path: base + 'meta/sheets/1/cells/A3.json' });
  assert.match(cell.content[0].text, /"stream": "Workbook"/);
  assert.match(cell.content[0].text, /"origin": "source-file"/);
  const exported = await h.call('export', { file_path, format: 'csv', range: 'Sheet1!A1:A3', output: 'native.csv' });
  assert.match(await readFile(exported.value.file.path, 'utf8'), /"=CONCATENATE\(A1,A2\)"/);
});

test('saved validation, conditional expressions and string formula results stay tied to BIFF coordinates', async () => {
  const attr = Buffer.from('甲\0乙', 'utf16le');
  const list = Buffer.concat([raw(0x17, 3, 1), attr]);
  const target = words(1, 0, 1, 1, 1);
  const str = Buffer.from('saved-before-edit!', 'latin1');
  const pending = raw(0, 0, 0, 0, 0, 0, 255, 255);
  const data = binary([
    formula(0, pending, raw(0x17, 3, 0, 110, 101, 119)),
    record(0x207, words(str.length), raw(0), str),
    record(0x1be, uint(0x183), ...Array.from({ length: 4 }, () => words(1, 0)),
      words(list.length, 0), list, words(0, 0), target),
    record(0x1b0, words(1, 0, 0, 1, 1, 1), target),
    record(0x1b1, raw(1, 5), words(3, 0), Buffer.alloc(6), raw(0x1e, 4, 0)),
  ]);
  const { book } = await readBiffWorkbook(data, DEFAULT_CONFIG);
  const [sheet] = book.sheets;
  assert.equal(sheet.cells[0].formula, '="new"');
  assert.equal(sheet.cells[0].cached.value, 'saved-before-edit!');
  assert.equal(sheet.dataValidations[0].sqref, 'B1:B2');
  assert.equal(sheet.dataValidations[0].formula1, '"甲,乙"');
  assert.deepEqual(sheet.conditionalFormattings[0].rules,
    [{ type: 'cellIs', operator: 'greaterThan', priority: 1, formulas: ['4'] }]);
});

test('a BIFF date uses the workbook date system while preserving its raw number and style', async () => {
  const globals = [record(0x22, words(1)), record(0xe0, words(0, 14), Buffer.alloc(16))];
  const data = binary([record(0x203, words(0, 0, 0), dbl(1))], { globals });
  const { book } = await readBiffWorkbook(data, DEFAULT_CONFIG);
  const cell = book.sheets[0].cells[0];
  assert.equal(cell.kind, 'date');
  assert.equal(cell.rawNumericText, '1');
  assert.match(cell.normalizedValue, /^1904-01-02/);
  assert.equal(cell.numericEncoding, 'ieee754');
  assert.equal(cell.binary.xf, 0);
});
