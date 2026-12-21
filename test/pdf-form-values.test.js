import assert from 'node:assert/strict';
import test from 'node:test';
import { writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { PDFDocument, PDFHexString, PDFName } from '@cantoo/pdf-lib';
import { openPdfDeclarationSource } from '../dist/pdf/pdf-native-declaration-source.js';
import { validPdfStructure } from '../dist/pdf/pdf-structure.js';
import { hostHarness } from './host-document-fixture.js';
import { readQuery } from './query-test-support.js';

const text = s => PDFHexString.fromText(s);
const save = pdf => pdf.save({ updateFieldAppearances: false });

test('form text groups sibling widgets per physical page and preserves the original controls and values', async t => {
  const pdf = await PDFDocument.create();
  const form = pdf.getForm();
  const a = pdf.addPage(), b = pdf.addPage();
  const radio = form.createRadioGroup('Delivery');
  for (const [i, name] of ['Standard', 'Express', 'Collect', 'Other'].entries()) {
    radio.addOptionToPage(name, i === 3 ? b : a, { x: 25 + i * 80, y: 270, width: 14, height: 14 });
  }
  radio.select('Express');
  const { dict } = radio.acroField;
  // Deliberately move the selected appearance /1 to slot 0.
  for (const key of ['Kids', 'Opt']) {
    const values = dict.lookup(PDFName.of(key));
    const first = values.get(0);
    values.set(0, values.get(1));
    values.set(1, first);
  }
  assert.equal(radio.getSelected(), 'Express');
  const choice = form.createDropdown('Location');
  choice.setOptions(['New York', 'Los Angeles']);
  choice.select('Los Angeles');
  choice.addToPage(a, { x: 15, y: 140, width: 150, height: 30 });
  form.updateFieldAppearances();
  choice.acroField.dict.set(PDFName.of('Opt'), pdf.context.obj([[text('NY'), text('New York')], [text('LA'), text('Los Angeles')]]));
  choice.acroField.dict.set(PDFName.of('V'), text('LA'));
  const bytes = await save(pdf);
  const parsed = (await openPdfDeclarationSource(bytes)).structure({});
  assert.ok(validPdfStructure(JSON.parse(JSON.stringify(parsed)), 2, 8192));
  assert.equal(parsed.annotations.length, 5);
  const controls = parsed.annotations.filter(a => a.name === 'Delivery');
  assert.equal(controls.length, 4);
  assert.equal(new Set(controls.map(c => c.id)).size, 4);
  assert.equal(new Set(controls.map(c => c.fieldId)).size, 1);
  assert.ok(controls.every(c => c.fieldId && c.rect.length === 4 && c.value === '1' && c.exportValue === 'Express'));
  const host = await hostHarness(t);
  await writeFile(join(host.directory, 'options.pdf'), bytes);
  const base = await host.call('read', { query: readQuery('options.pdf', { pages: '1' }) });
  assert.match(base.content[0].text, /pages\/1\/forms\.txt/);
  for (const path of ['forms.txt', 'pages/1/forms.txt', 'pages/2/forms.txt']) {
    const response = await host.call('read', { query: readQuery('docio://options.pdf/versions/1/' + path) });
    assert.equal(response.isError, false, JSON.stringify(response.error));
    const output = response.content[0].text;
    assert.equal(output.match(/Delivery = Express/g)?.length, path === 'forms.txt' ? 2 : 1);
    if (path.includes('/2/')) assert.doesNotMatch(output, /Location/);
    else assert.match(output, /Location = Los Angeles \(LA\)/);
  }
});

async function readFields(make) {
  const pdf = await PDFDocument.create();
  pdf.addPage();
  const c = pdf.context;
  const fields = make(c).map(field => c.register(c.obj(field)));
  pdf.catalog.set(PDFName.of('AcroForm'), c.obj({ Fields: fields }));
  return openPdfDeclarationSource(await save(pdf));
}

test('choice fields preserve stored order, disambiguate by matching indices and reject conflicting captions', async () => {
  const city = [[text('A'), text('上海')], [text('A'), text('北京')], [text('B'), text('成都')], text('C')];
  const choice = (name, v, i) => ({ FT: 'Ch', T: text(name), Ff: 1 << 21, Opt: city, V: v, ...(i && { I: i }) });
  const source = await readFields(() => [
    choice('single', text('A'), [1]), choice('multi', [text('A'), text('B')], [0, 2]),
    choice('ambiguous', text('A')), choice('mismatch', text('A'), [2]),
    choice('invalid', text('B'), [80]), choice('plain', text('C')), choice('literal', text(' A ')),
    choice('reordered', [text('C'), text('B')], [2, 3]),
    { FT: 'Tx', Ff: 8192, T: text('secret'), V: text('PRIVATE'), Opt: [[text('PRIVATE'), text('secret display')]] },
  ]);
  const fields = source.structure({}).annotations;
  assert.deepEqual(fields.map(f => [f.value, f.displayValue]), [
    ['A', '北京'], ['A, B', '上海, 成都'], ['A', undefined], ['A', undefined], ['B', '成都'],
    ['C', undefined], ['A', undefined], ['C, B', 'C, 成都'], ['[password]', undefined],
  ]);
  assert.doesNotMatch(JSON.stringify(fields), /PRIVATE|secret display/);
  assert.equal(source.structure({ maxPdfStructureNodes: 6 }).incomplete, true);
});

test('button names require matching appearance evidence and choice arrays respect the byte budget', async () => {
  const source = await readFields(c => {
    const label = c.register(text('repeated'.repeat(30)));
    const check = (v, opt) => ({ FT: 'Btn', T: text('Flag'), V: v, Opt: opt, AP: { N: { Yes: {}, Off: {} } } });
    return [check('Yes', [text('同意')]), check('Off', [text('同意')]), check('Yes', [text('A'), text('B')]),
      check('Unlisted', [text('同意')]),
      { FT: 'Btn', T: text('Saved'), V: 'Yes', AS: 'Yes', Opt: [text('已确认')] },
      { FT: 'Btn', T: text('Stale'), V: 'Yes', AS: 'Off', Opt: [text('已确认')] },
      { FT: 'Ch', T: text('Bulk'), V: Array(200).fill(label) }];
  });
  const data = source.structure({ maxPdfStructureBytes: 2048 });
  assert.equal(data.incomplete, true);
  assert.deepEqual(data.annotations.map(item => [item.value, item.exportValue]), [
    ['[x] Yes', '同意'], ['[ ]', undefined], ['[x] Yes', undefined], ['[x] Unlisted', undefined],
    ['[x] Yes', '已确认'], ['[x] Yes', undefined],
  ]);
  assert.ok(Buffer.byteLength(JSON.stringify(data)) <= 2048);
});
