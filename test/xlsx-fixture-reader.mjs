import { readFile } from 'node:fs/promises';
import { readXlsxWorkbook } from '../dist/xlsx-package.js';
import { projectWorkbook } from '../dist/grid.js';
import { normalizeSelection } from '../dist/selection.js';

let input = '';
for await (const chunk of process.stdin) input += chunk;
const { op, config = {}, source, selection, origin, book } = JSON.parse(input);
try {
  let value;
  if (op === 'select') value = normalizeSelection('xlsx', selection, config) ?? {};
  else if (op === 'project') value = projectWorkbook(book, config).lines;
  else {
    const result = await readXlsxWorkbook(await readFile(source), config, selection, origin);
    value = op === 'parse' ? result : result.book;
  }
  process.stdout.write(JSON.stringify({ value }));
} catch (error) {
  process.stdout.write(JSON.stringify({ error: { code: error.code, reason: error.reason, message: error.message } }));
}
