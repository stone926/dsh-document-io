import assert from 'node:assert/strict';
import test from 'node:test';
import { tableFormulaCases } from '../dist/office/formula-cases.js';
import { standaloneFormula, inlineFormula, delimitedFormula } from '../dist/office/formula-reading.js';
import { uniformFormulaWeight } from '../dist/office/formula-weight.js';
import { projectTable } from '../dist/grid.js';
import { optimizationReading } from '../dist/office/formula-optimization.js';

const raw = String.raw;

test('uniform bold scopes preserve operator boundaries, distinct alphabets and compound bases', () => {
  const examples = [
    [raw`\boldsymbol{a}\to\boldsymbol{b}`, raw`\boldsymbol{a\to b}`],
    [raw`\boldsymbol{a}\text{→(}\boldsymbol{b}\text{→}\boldsymbol{a})`, raw`\boldsymbol{a\to(b\to a)}`],
    [raw`\forall\boldsymbol{x}(\boldsymbol{P}(\boldsymbol{x})\neq\boldsymbol{Q}(\boldsymbol{x}))`,
      raw`\boldsymbol{\forall x(P(x)\neq Q(x))}`],
    [raw`\boldsymbol{ab}^2+\boldsymbol{bc}^2`, raw`\boldsymbol{{ab}^2+{bc}^2}`],
    [raw`\boldsymbol{A}+\mathbf{B}=\boldsymbol{C}`, raw`\boldsymbol{A+\mathrm{B}=C}`],
    [raw`\boldsymbol{x}\neq\boldsymbol{\alpha}\boldsymbol{v}`, raw`\boldsymbol{x\neq\alpha v}`],
    [raw`\boldsymbol{u}_{\boldsymbol{i}}`, raw`\boldsymbol{u_i}`],
    [raw`{\boldsymbol{g}_{\boldsymbol{i}}\boldsymbol{(u}}_{\boldsymbol{i}}\boldsymbol{)}`, raw`\boldsymbol{g_i(u_i)}`],
    [raw`\boldsymbol{n}^{\boldsymbol{\log}_{\boldsymbol{b}} {\boldsymbol{a}}}`, raw`\boldsymbol{n^{\log_b a}}`],
    [raw`\boldsymbol{P}\text{与}\boldsymbol{Q}`, raw`\boldsymbol{P}$ 与 $\boldsymbol{Q}`],
  ];
  for (const [source, display] of examples) {
    assert.equal(inlineFormula(source), '$' + display + '$', source);
    assert.equal(delimitedFormula(' $' + source + '$ '), ' $' + display + '$ ');
  }
  for (const expression of [
    raw`\boldsymbol{A}\boldsymbol{x}=b`,
    raw`\boldsymbol{A}+\boldsymbol{b}=\alpha`,
    raw`\boldsymbol{T}(\boldsymbol{x})+\mathbb{R}`,
    raw`\boldsymbol{x}+\boldsymbol{y}=\mathrm{kg}`,
    raw`\boldsymbol{x}+\boldsymbol{y}=\text{[unknown symbol]}`,
    raw`\boldsymbol{x}+\boldsymbol{y}+\notacommand`,
    raw`\boldsymbol{x}+\boldsymbol{y}_{`,
  ]) assert.equal(uniformFormulaWeight(expression), expression);
});

test('optimization words distinguish an objective and domain from ordinary matrix data', () => {
  const matrix = raw`$\begin{matrix}\underset{x,y}{\mathrm{minimize}} {} & f(x)+g(y) \\ \mathrm{subject}\ \ \mathrm{to} & x+y=1 \\ & x\geq 0\end{matrix}$`;
  const lines = ['minimize $f(x)+g(y)$ over $x,y$', 'subject to $x+y=1$', '  $x\\geq 0$'];
  assert.equal(standaloneFormula(matrix), lines.join('\n'));
  assert.equal(inlineFormula(matrix.slice(1, -1), '$$'), lines.join(' · '));
  for (const other of [
    matrix.replace('minimize', 'mean'), matrix.replace('subject', 'item'),
    matrix.replace('x+y=1', ''), matrix.replace('x+y=1', 'x & y'), matrix.replace('x+y=1', '\\begin{matrix}a&b\\end{matrix}'),
    matrix.replace('x+y=1', '\\text{[unknown symbol]}'),
  ]) assert.equal(optimizationReading(other), undefined);
});

function casesTable() {
  const cell = (r, c, text, row_span = 1) => ({
    start_row_offset_idx: r, start_col_offset_idx: c, row_span, col_span: 1, text, ...(text.startsWith('$') && { formulaSource: 'math' }),
  });
  return { data: { num_rows: 2, num_cols: 3, table_cells: [
    cell(0, 0, raw`$f(x)=\left\{\begin{gathered}x\quad \\ -x\quad\end{gathered}\ \right.$`, 2),
    cell(0, 1, raw`$\mathrm{if}\ x\geq 0$`), cell(0, 2, '①'),
    cell(1, 1, raw`$\boldsymbol{if\ x<0}$`), cell(1, 2, '②'),
  ] } };
}

test('a spanning case array binds each value to exactly one marked condition and preserves the grid', () => {
  const table = casesTable(), original = structuredClone(table);
  const grid = projectTable(table);
  assert.deepEqual(grid.lines, ['$f(x)=$', '  ① $x$  if $x\\geq 0$', '  ② $-x$  if $\\boldsymbol{x<0}$']);
  assert.equal(grid.coverage.projection, 'formula-cases');
  assert.deepEqual(grid.tableRows.map(row => row.row), [1, 1, 2]);
  assert.deepEqual(table, original);
  for (const patch of [
    c => { c[0].row_span = 1; }, c => { delete c[0].formulaSource; },
    c => { c[0].text = c[0].text.replace('x\\quad', 'x\\\\y'); },
    c => { c[1].text = '$x+y$'; }, c => { c[4].text = 'Something else'; },
    c => { c[2].headerScope = 'row'; }, c => { c[2].imageSources = [{}]; },
  ]) {
    const changed = casesTable();
    patch(changed.data.table_cells);
    assert.equal(tableFormulaCases(changed), undefined);
  }
});
