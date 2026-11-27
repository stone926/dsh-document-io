import { mkdir, writeFile } from 'node:fs/promises';
import { join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { fixtureWorkbook } from './fixture-workbook.mjs';

const rowValues = [
  ['Alpha probe', 123456.75, '中文文本', 'VISIBLE'],
  ['Beta', 42, 'Borders', 'Row three'],
  ['Gamma', 0, 'Purple cells', 'No other sheet'],
  ['Delta', false, 'Saved grid', 'A1:D6'],
  ['Last row', 7.5, 'End marker', 'END'],
];
const centered = 'horizontal="center" vertical="center"';
const inputFont = { name: 'Microsoft YaHei', size: 16 };
const largeRows = 60000;

function styledWorkbook() {
  const first = { name: '预算 表', merges: ['A1:D1'], columns: [{ min: 1, max: 4 }], rows: [
    { cells: ['区域验证 RANGE PROBE'], styles: [1], height: 40 },
    ...rowValues.map((cells, index) => ({ cells, height: 32, styles: index === 0 ? [2, 3, 4, 4] : [5, 5, 6, 6] })),
  ] };
  const distractor = { name: 'Other sheet', rows: Array.from({ length: 6 }, () => ({
    cells: Array(4).fill('WRONG SHEET'), styles: Array(4).fill(7),
  })) };
  const hidden = (name, state, style) => ({ name, state, zeroHeight: state === 'veryHidden', columns: [{ min: 3, max: 5, hidden: true, width: 13 }], rows: [
    { number: 5, hidden: true, cells: [undefined, undefined], styles: [0, style] },
    { number: 6, cells: [undefined, undefined, undefined], styles: [0, 0, style] },
  ] });
  return fixtureWorkbook([first, distractor, hidden('Hidden', 'hidden', 8), hidden('Very hidden', 'veryHidden', 9)], {
    fonts: [{ ...inputFont, size: 22, bold: true }, { ...inputFont, bold: true }, inputFont],
    fills: ['FFFF00', 'CC99FF', 'FF0000'], borders: ['medium'], formats: [
      { font: 1, align: 'horizontal="center"' },
      { font: 2, fill: 2, border: 1, align: centered },
      { font: 2, fill: 2, border: 1, numFmt: 4, align: centered },
      { font: 2, fill: 3, border: 1, align: centered },
      { font: 3, fill: 2, border: 1, align: centered },
      { font: 3, fill: 3, border: 1, align: centered },
      { fill: 4 }, { fill: 3 }, { fill: 2 },
    ],
  });
}

function* cancellationRows() {
  for (let row = 0; row < largeRows; row++) yield { cells: [`Synthetic row ${row}`, row, row * 3, 'Native cancellation test'] };
}

export async function generateRangeFixtures(root) {
  await mkdir(root, { recursive: true });
  await Promise.all([
    writeFile(join(root, 'range-styled.xlsx'), styledWorkbook()),
    writeFile(join(root, 'cancel-large.xlsx'), fixtureWorkbook([{ name: 'Cancellation synthetic', rows: cancellationRows() }])),
  ]);
  return { generated: true, sheet: '预算 表', range: 'A1:D6', rows: largeRows };
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const [root] = process.argv.slice(2);
  if (!root) throw new Error('Usage: node scripts/generate-office-range.mjs <output-directory>');
  console.log(JSON.stringify(await generateRangeFixtures(resolve(root))));
}
