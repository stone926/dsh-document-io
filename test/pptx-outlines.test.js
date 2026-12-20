import assert from 'node:assert/strict';
import test from 'node:test';
import { projectTable } from '../dist/grid.js';
import { shapeGraph } from '../dist/office/shape-graph.js';
import { slideConnections, relationLines } from '../dist/office/shape-reading.js';
import { tableHtml, tableMarkdown } from '../dist/portable-text.js';
import { addOutline, placeOutlines } from '../dist/pptx/pptx-outlines.js';
import { binaryOutline } from '../dist/pptx/ppt-binary-shapes.js';
import { tableImageResolver } from '../dist/pptx/pptx-region.js';
import { spatialReading } from '../dist/pptx/pptx-spatial-reading.js';
import { timingSubjects } from '../dist/pptx/pptx-timing-subjects.js';
import { pptxProvenance } from '../dist/pptx/pptx-types.js';

function slide() {
  const page = { page_no: 1, sourcePart: 'slide', size: { width: 1000, height: 700 }, inventory: { shapes: [] } };
  const structure = { texts: [], pictures: [], tables: [] };
  function shape(id, bounds, kind = 'sp') {
    page.inventory.shapes.push({ order: page.inventory.shapes.length + 1, id, bounds, kind, viewport: 'inside' });
    return { sourceObject: 'slide#shape-' + id, content_layer: 'body', prov: [pptxProvenance(1, bounds)], self_ref: 'ref' + id };
  }
  function mark(id, box, preset = 'rect', color = 'red') {
    shape(id, box);
    addOutline(page, id, box, preset, color, color);
  }
  function paragraph(id, box, text) {
    const item = { ...shape(id, box), label: 'paragraph', text };
    structure.texts.push(item);
    return item;
  }
  function picture(id, box) {
    const item = { ...shape(id, box, 'pic'), label: 'picture', sourceOrdinal: structure.pictures.length + 1 };
    structure.pictures.push(item);
    return item;
  }
  const place = () => placeOutlines(page, structure);
  return { page, structure, paragraph, picture, mark, shape, place };
}

function fixture() {
  const s = slide();
  s.paragraph(11, [0, 0, 1000, 690], 'Title with a large placeholder');
  const owner = s.shape(20, [100, 100, 900, 500], 'graphicFrame');
  const table = { ...owner, label: 'table', sourceOrdinal: 1, sourceObject: owner.sourceObject + '/table', geometryTrusted: true,
    columnWidths: [160, 240, 400], rowHeights: [150, 250],
    data: { num_cols: 3, num_rows: 2, table_cells: ['A','B','C','D','E','F'].map((text, i) => ({
      text, rawText: text, row_span: 1, col_span: 1, start_row_offset_idx: Math.floor(i/3), start_col_offset_idx: i%3,
    })) } };
  s.structure.tables.push(table);
  return { ...s, table };
}

test('table outlines use actual weights, sorted coordinates and a single crop, leaving values intact', () => {
  const { page, structure, table, mark, place } = fixture();
  mark(25, [261, 251, 899, 496]);
  mark(26, [275, 117, 327, 153], 'ellipse');
  mark(27, [370, 160, 466, 180], 'ellipse');
  place();
  const reading = projectTable(table);
  assert.equal(reading.lines[0], '[overlay · red oval (r1c2 ×2) · red box (r2c2:r2c3)]');
  assert.equal(reading.preview.lines[0], reading.lines[0]);
  assert.equal(reading.tableRows[0].row, 0);
  assert.ok(projectTable(table, { maxLineChars: 24 }).lines.every(line => line.length <= 24));
  assert.match(tableHtml(table), /<caption>\[overlay/);
  assert.match(tableMarkdown(table), /r1c2 ×2/);
  assert.deepEqual(table.data.table_cells.map(c => c.text), ['A','B','C','D','E','F']);
  assert.equal(tableImageResolver({ 1: page })(table, 1).slideRegion.overlay, true);
  const timing = { nodes: [{ target: '27' }] };
  timingSubjects(timing, page, structure);
  assert.match(timing.subjects['27'].line, /^red oval · table 1 r1c2/);
});

test('merged owners, uncertain borders, missing row heights and ambiguous stacking remain distinct', () => {
  const merged = fixture();
  merged.table.data.table_cells[0].col_span = 2;
  merged.table.data.table_cells.splice(1, 1);
  merged.mark(30, [280, 110, 480, 210]);
  merged.mark(31, [260, 110, 855, 210]);
  merged.place();
  assert.deepEqual(merged.table.visualOverlays.map(m => m.outline.address), ['r1c1:r1c2', undefined]);
  const uncertain = fixture();
  uncertain.mark(40, [180, 150, 375, 200]);
  uncertain.place();
  assert.equal(uncertain.table.visualOverlays[0].outline.address, undefined);
  const missing = fixture();
  missing.table.rowHeights = [0, 0];
  missing.mark(30, [261, 318, 899, 480]);
  missing.place();
  assert.match(missing.table.visualOverlays[0].outline.address, /columns 2–3$/);
  for (const conflict of [s => s.shape(30, [40, 20, 50, 40]), s => s.picture(22, [120,110,700,400]),
    s => { s.table.overlappingTables = [{}]; }, s => { s.page.inventory.shapes[1].order = 8; },
    s => { s.page.inventory.shapes[1].hidden = true; }]) {
    const s = fixture();
    conflict(s);
    s.mark(30, [285, 150, 445, 210]);
    s.place();
    assert.equal(s.table.visualOverlays, undefined);
  }
});

test('explicit screenshot references stay local and side labels never create extra edges', () => {
  const s = slide();
  s.picture(9, [150, 60, 800, 600]);
  s.mark(20, [200, 120, 275, 167]);
  s.mark(21, [210, 180, 255, 213]);
  s.paragraph(22, [10, 100, 120, 130], 'Select');
  const graph = s.page.shapeGraph = shapeGraph([{ id: 22, text: 'Select' }, { id: 20 }, { id: 21 }], [
    { start: { id: 22 }, end: { id: 20 }, tail: 'triangle' }, { end: { id: 21 }, tail: 'arrow' },
  ]);
  s.place();
  const body = slideConnections(graph, 1, 130);
  const detail = relationLines(graph, { slide: 1 }).join('\n');
  assert.match(body[0].text, /\[Callouts\]\n"Select" -> figure 1 · red box \(x\d+%, y\d+%\)/);
  assert.match(detail, /\? -> figure 1 · red box/);
  assert.doesNotMatch(detail, /mermaid|#shape|unnamed/);
  assert.equal(graph.edges.length, 1);
});

test('one box around stacked equations keeps an adjacent note outside the group', () => {
  const s = slide();
  const a = s.paragraph(3, [330, 320, 490, 405], '$a$');
  const b = s.paragraph(4, [330, 410, 490, 510], '$b$');
  const other = s.picture(5, [560, 30, 710, 180]);
  const note = s.paragraph(6, [525, 390, 666, 440], 'Check');
  s.mark(2, [310, 310, 525, 530]);
  s.place();
  const rows = [...spatialReading(s.page, [b, a, other, note], 160)];
  assert.deepEqual(rows.map(row => row.item), [other, a, b, note]);
  assert.deepEqual(rows.map(row => row.prefix), [undefined, '[red box]\n  - ', '  - ', '[right] ']);
});

test('OfficeArt picture strokes frame their own formulas and never mark an underlying picture', () => {
  for (const [extra, expected] of [[[], '[red box] '], [[[0x1ff, 0]], undefined], [[[0x1ff, 0x80000]], undefined],
    [[[0x1cb, 0]], undefined], [[[0x1c1, 30000]], undefined], [[[0x1c0, 0x08000002]], undefined]]) {
    const s = slide(), box = [130, 150, 380, 200];
    const background = s.picture(1, [50, 100, 950, 670]);
    const math = s.paragraph(2, box, '$x$');
    math.placedShape = math.sourceObject;
    math.sourceObject = 'object/preview';
    binaryOutline(s.page, { id: 2, type: 75, picture: 18, box, props: {
      values: new Map([[0x1ff, 0x80008], [0x1cb, 31750], [0x1c0, 255], ...extra]),
    } });
    s.place();
    assert.deepEqual([...spatialReading(s.page, [background, math], 100)].map(row => row.prefix), [undefined, expected]);
  }
});

test('OfficeArt outlines require a visible direct stroke, an empty fill and a visible owner', () => {
  const s = slide();
  const photo = s.picture(1, [50, 100, 950, 670]);
  for (const [i, extra] of [[], [[0x1c0, 0x08000002]], [[0x1ff, 0x80000]], [[0x1bf, 0x100010]], [[4, 90 * 65536]]].entries()) {
    const id = i + 2, box = [100, 120, 180, 170];
    s.shape(id, box);
    binaryOutline(s.page, { id, box, type: 3, props: { values: new Map([[0x1c0, 255], [0x1bf, 0x100000], ...extra]) } });
  }
  s.place();
  assert.equal(s.page.outlines.length, 1);
  assert.equal([...spatialReading(s.page, [photo], 200)][0].prefix, '[overlay · red oval (top left)] ');
});

test('a three-part operator group uses box positions for limits and requires a matching indexed operand', () => {
  const make = () => {
    const s = slide();
    s.shape(1, [0,0,900,600], 'grpSp');
    s.shape(2, [100,140,200,310], 'grpSp');
    const op = s.paragraph(3, [100,184,200,264], '∩');
    const below = s.paragraph(4, [115,270,179,315], '<sup>i=1</sup>');
    const above = s.paragraph(5, [110,155,184,202], '<sub>∞</sub>');
    const body = s.paragraph(6, [0,120,900,340], '       A<sub>i</sub> = X');
    const nodes = s.page.inventory.shapes;
    nodes[1].parent = nodes[5].parent = 1;
    for (const i of [2,3,4]) nodes[i].parent = 2;
    return { nodes, op, above, below, body, rows: () => [...spatialReading(s.page, [op, above, below, body], 130)] };
  };
  const source = make(), rows = source.rows();
  assert.equal(rows.length, 1);
  assert.equal(rows[0].layoutText, '$\\bigcap_{i=1}^{\\infty} A_i$ = X');
  assert.equal(rows[0].joined.length, 4);
  assert.equal(source.below.text, '<sup>i=1</sup>');
  for (const conflict of [s => s.nodes[4].hidden = true, s => s.nodes[3].parent = 1,
    s => s.body.text = '    A<sub>j</sub>', s => s.nodes[4].bounds = [350,150,425,210],
    s => s.nodes[4].id = s.nodes[3].id, s => s.op.text = '∩∪']) {
    const sample = make();
    conflict(sample);
    assert.equal(sample.rows().length, 4);
  }
});
