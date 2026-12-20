import test from 'node:test';
import assert from 'node:assert/strict';
import { shapeGraph } from '../dist/office/shape-graph.js';
import { relationLines, hasSlideRelations, slideConnections } from '../dist/office/shape-reading.js';
import { presentationFields } from '../dist/office/office-field-readings.js';
import { slideView } from '../dist/pptx/pptx-serializer.js';
import { pptxProvenance } from '../dist/pptx/pptx-types.js';

const box = (x, y) => [x - 6, y - 6, x + 6, y + 6].map(n => n * 12700);
const node = (id, text, group, x, y, geometry = 'ellipse') => ({
  id, text, group, sourceObject: `p#shape-${id}`, geometry, box: box(x, y),
});
const edge = (a, b, extra) => ({ sourceObject: 'connection', start: a && { id: a }, end: b && { id: b }, ...extra });
const read = g => relationLines(g, { slide: 1 }).join('\n');

test('the per-line budget keeps complete multi-line diagrams and atomic route names', () => {
  const g = shapeGraph([node(15, 'Source containing a long series name', 8, 10, 10),
    node(16, 'Target containing a long series name', 8, 90, 10)], [edge(15, 16, { tail: 'triangle' })]);
  const [diagram] = slideConnections(g, 8, 64);
  assert.ok(diagram.text.length > 64);
  assert.ok(diagram.text.split('\n').every(line => line.length <= 64));
  assert.match(diagram.text, /n1\(\("Source.*\n  n2\(\("Target.*\n  n1 --> n2/);
  const [short] = slideConnections(g, 888, 40);
  assert.match(short.text, /slides\/888\/relations\.txt\]$/);
  assert.ok(short.text.length <= 40);
  assert.equal(diagram.complete, true);
});

test('unbound strokes carry only their appearance, separate counts and any literal label', () => {
  const g = shapeGraph([node(812345, 'Title', null, 50, 20)], [
    edge(null, null, { stroke: 'blue', head: 'arrow', label: 'out' }),
    edge(null, null, { stroke: 'red' }), edge(null, null, { stroke: 'red' }),
    edge(null, null, { stroke: 'blue', dash: 'dot', head: 'arrow', tail: 'triangle' }),
  ]);
  assert.equal(read(g), 'Unbound · blue "out" arrow · red line ×2 · blue dashed two-way arrow');
  assert.ok(hasSlideRelations(g));
  delete g.unresolved[0].label;
  assert.deepEqual(slideConnections(g, 1, 500), []);
  assert.equal(hasSlideRelations(g), false);
  assert.deepEqual(presentationFields({ pages: { 1: { page_no: 1, shapeGraph: g } } }, {}), []);
});

test('a disconnected anonymous board has row and column addresses separate from a named graph', () => {
  const board = Array.from({ length: 6 }, (_, i) => node(160000 + i, undefined, 59, 10 + i % 3 * 30, 10 + Math.floor(i / 3) * 30));
  const stages = [node(7, 'A', 60, 20, 80), node(8, 'B', 60, 80, 80)];
  const g = shapeGraph([...board, ...stages], [
    edge(160000, 160001), edge(160000, 160003),
    edge(null, 160002), edge(null, 160004), edge(160005), edge(160005), edge(7, 8, { tail: 'arrow' }),
  ]);
  const text = read(g);
  assert.match(text, /n1\(\("A"\)\) --> n2\(\("B"\)\)/u);
  assert.match(text, /2×3 ellipses · r1c1 at top left/u);
  assert.match(text, /r1c1 -- r1c2, r2c1/);
  assert.match(text, /At · r1c3, r2c2, r2c3 ×2/);
  assert.doesNotMatch(text, /16\d{4}|unnamed|private/);
  const markers = slideConnections(g, 1, 2000);
  assert.deepEqual(markers[0].diagramMembers, [7, 8]);
  assert.match(markers[1].text, /2×3 ellipses · 4 unresolved · slides\/1\/relations\.txt/);
  g.edges.push({ ...edge(160004, 7), fromShape: 160004, toShape: 7, relation: '--' });
  assert.doesNotMatch(read(g), /2×3 ellipses/);
});

test('identical partial endpoints retain node count and independent arrows stay separate', () => {
  const g = shapeGraph(['A', 'B', '…', '…'].map((s, i) => node(i + 1, s, 22, i * 30, 20)), [
    edge(1, 2), edge(null, 3, { tail: 'arrow' }), edge(3, null, { head: 'arrow' }),
    edge(4, null, { head: 'arrow' }), edge(2, null, { tail: 'arrow' }), edge(null, null, { head: 'triangle' }),
  ]);
  assert.match(read(g), /To · "…" ×3 \(2 nodes\)\nFrom · n2\nUnbound · arrow/u);
  assert.doesNotMatch(read(g), /\? .+ \?/);
});

test('a field of free labels keeps multiplicity and vertical order without turning them into link weights', () => {
  const network = Array.from({ length: 6 }, (_, i) => node(i + 1, i ? null : '源', 33, i % 3 * 60 + 40, Math.floor(i / 3) * 60 + 50));
  const labels = ['2', '1', '2', '3', 'x'].map((s, i) => node(i + 10, s, 33, 20 + i * 35, 81, 'rect'));
  const edges = network.slice(1).map((n, i) => edge(i + 1, n.id, { stroke: i === 2 ? 'red' : 'black' }));
  const g = shapeGraph([...network, ...labels, node(77, 'Other subject', 55, 10, 490, 'rect')], edges);
  const text = read(g);
  assert.match(text, /```text\n.*n1\(源\).*n2.*n3\n.*"2".*"1".*"2".*"3".*"x"\n.*n4.*n5.*n6\n```/);
  assert.equal(text.match(/"2"/g).length, 2);
  assert.match(text, /\[Connections · red\]\nn3 -- n4/);
  assert.doesNotMatch(text, /Other subject|Independent text ·|-- \["2"/);
  assert.equal(slideConnections(g, 1, 2000)[0].diagramMembers.length, 11);
  labels[0].box = labels[1].box;
  assert.doesNotMatch(read(g), /Node layout/);
  assert.match(read(g), /"2" ×2/);
});

test('a continuous diagonal of separate text boxes keeps its slope without adding directed links', () => {
  const nodes = ['do', 'every', 'hear', 'heart'].map((s, i) => node(i + 1, s, 8, i * 30, i * 30));
  const items = nodes.map(({ text, sourceObject, box }, i) => ({ label: 'paragraph', text, content_layer: 'body',
    self_ref: '#/texts/' + i, sourceObject, prov: [pptxProvenance(1, box)] }));
  const strokes = [10, 40, 70].map(p => edge(null, null,
    { group: 8, segment: [p, p, p + 10, p + 10].map(v => v * 12700) }));
  const page = { page_no: 1, shapeGraph: shapeGraph(nodes, strokes) };
  const result = [...slideView(page, items, new Set())];
  assert.equal(result[1].text, '[Layout · down right · unbound lines]\ndo ╲ every ╲ hear ╲ heart');
  assert.equal(result[1].block.locations.length, 4);
});

test('a diagram of disconnected short slashes preserves slope and positions and declines ambiguous groups', () => {
  const nodes = [node(1, 'one', 8, 20, 20), node(2, 'two', 8, 50, 50), node(3, 'three', 8, 20, 80), node(4, 'four', 8, 80, 80)];
  const items = nodes.map(({ text, sourceObject, box }, i) => ({ label: 'paragraph', text, content_layer: 'body',
    self_ref: '#/texts/' + i, sourceObject: sourceObject + '/paragraph-1', prov: [pptxProvenance(1, box)] }));
  const strokes = [[30, 30, 40, 40], [40, 60, 30, 70], [60, 63, 70, 73]].map(coords =>
    edge(null, null, { group: 8, segment: coords.map(v => v * 12700) }));
  const graph = shapeGraph(nodes, strokes);
  const view = () => [...slideView({ page_no: 1, shapeGraph: graph }, items, new Set())].slice(1);
  assert.equal(view().length, 1);
  assert.match(view()[0].text, /unbound lines\]\n```text\n.*one\n.*╲\n.*two\n.*╱.*╲\n.*three.*four\n```/);
  assert.equal(view()[0].block.locations.length, 4);
  assert.doesNotMatch(view()[0].text, /mermaid|-->/);
  strokes[0].tail = 'triangle';
  assert.deepEqual(view().map(v => v.text), ['one', 'two', 'three', 'four']);
});
