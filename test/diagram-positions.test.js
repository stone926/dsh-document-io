import test from 'node:test';
import assert from 'node:assert/strict';
import { shapeGraph } from '../dist/office/shape-graph.js';
import { relationLines, hasSlideRelations, slideConnections } from '../dist/office/shape-reading.js';
import { presentationFields } from '../dist/office/office-field-readings.js';
import { slideView } from '../dist/pptx/pptx-serializer.js';
import { pptxProvenance } from '../dist/pptx/pptx-types.js';
import { portableResource } from '../dist/portable-export.js';
import { fieldReading } from '../dist/document-fields.js';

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

function twoRows() {
  const top = [20, 40, 60, 100, 120].map((x, i) => node(1001 + i, null, i < 3 ? 70 : 71, x, 50));
  const bottom = [20, 40, 60, 80, 100].map((x, i) => i === 2
    ? node(2003, '…', 77, x, 110, 'rect') : node(2001 + i, null, 77, x, 110));
  const labels = [node(301, 'group A', 80, 40, 36, 'rect'), node(302, 'group B', 80, 110, 36, 'rect'),
    node(303, '…', 71, 80, 50, 'rect'), node(304, 'end', 80, 116, 110, 'rect')];
  const spokes = [1001, 1001, 1002, 1004, 1005].map((i, j) => edge(j % 2 ? 2003 : i, j % 2 ? i : 2003,
    { dash: 'dash', stroke: i < 1004 ? 'green' : 'orange' }));
  return shapeGraph([...bottom.reverse(), ...labels, ...top.reverse()],
    [...[2004, 2001, 2005, 2002].map(n => edge(1005, n)), ...spokes]);
}

function graphReading(graph, width, labels = []) {
  const page = { page_no: 7, shapeGraph: graph, sourcePart: 'p' };
  const items = slideConnections(graph, 7, width).map((entry, i) => ({
    ...entry, diagram: entry.diagram ?? 'connection-note', generated: true,
    prov: [pptxProvenance(7)], label: 'object_marker', content_layer: 'body', self_ref: 'text' + i,
  }));
  for (const [id, text] of labels) items.push({ self_ref: 'placed' + id, label: 'paragraph',
    text, prov: [pptxProvenance(7)], content_layer: 'body', sourceObject: 'p#shape-' + id + '/paragraph' });
  const lines = [], blocks = [];
  for (const { block, text } of slideView(page, items, new Set(), width)) {
    const startLine = lines.length + 1;
    lines.push(...text.split('\n'));
    blocks.push({ ...block, startLine, endLine: lines.length });
  }
  const config = { readMaxLineLength: width, maxArtifactBytes: 1e6 };
  const resources = Object.fromEntries(presentationFields({ pages: { 7: page } }, config));
  return { view: { lines, blocks }, resources };
}

test('portable slides include the off-page connections once after any inline layout', async () => {
  for (const width of [26, 120]) {
    const { view, resources } = graphReading(twoRows(), width);
    const original = view.lines.join('\n');
    assert.match(original, /slides\/7\/relations.txt/);
    const rows = relationLines(twoRows(), { slide: 7, width });
    for (const format of ['ppt', 'pptx']) {
      const html = await portableResource({}, { format, resources }, view, 'html');
      const md = await portableResource({}, { format, resources }, view, 'markdown');
      assert.doesNotMatch(html + md, /relations\.txt|\[continued\]/);
      const unwrapped = md.replaceAll('&quot;', '"').replaceAll('&gt;', '>').replaceAll('&lt;', '<')
        .split('\n').slice(1).filter(Boolean).map(line => line.trimEnd());
      assert.deepEqual(unwrapped, rows);
      assert.equal((html.match(/group A/g) ?? []).length, 1);
      assert.match(html, /r1c5/);
    }
    assert.equal(original, view.lines.join('\n'));
  }
});

test('an inline Mermaid graph and its additional endpoint records share one portable reading', async () => {
  const g = shapeGraph([node(1, 'Start', 5, 10, 10), node(2, 'Next', 5, 30, 10)],
    [edge(1, 2, { tail: 'arrow' }), edge(null, 2, { tail: 'arrow' })]);
  const { view, resources } = graphReading(g, 60);
  assert.match(view.lines.join('\n'), /mermaid.+relations\.txt/s);
  const md = await portableResource({}, { format: 'pptx', resources }, view, 'markdown');
  assert.equal((md.match(/```mermaid/g) ?? []).length, 1);
  assert.match(md, /\? -&gt; n2/);
  assert.doesNotMatch(md, /relations\.txt/);
});

test('loose labels fold only into a delivered detail, with the same source shape and complete text', async () => {
  const g = shapeGraph([node(1, 'A', 5, 10, 10), node(2, 'B', 5, 30, 10), node(3, '入口', 5, 40, 10),
    node(4, '出口', 5, 50, 10)], [edge(1, 2, { tail: 'arrow' }), edge(null, 2, { tail: 'arrow' })]);
  const { resources, view } = graphReading(g, 100, [[3, '入口'], [4, '出口 · more'], [5, '入口']]);
  // Resource publication gives each paragraph a page-local identity.
  for (const block of view.blocks) block.blockId = 'slide:7:' + block.blockId;
  const md = await portableResource({}, { format: 'pptx', resources }, view, 'markdown');
  assert.match(md, /Independent text · "入口" · "出口"/);
  assert.match(md, /出口 · more/);
  assert.equal(md.split('入口').length - 1, 2);
  const plain = await portableResource({}, { format: 'pptx', resources: {} }, view, 'markdown');
  assert.equal(plain.split('入口').length - 1, 2);
  assert.match(plain, /relations\.txt/);
});

test('portable animation uses its own slide, joins wrapped actions and leaves authored addresses alone', async () => {
  const rows = ['[Diagram · slides/7/relations.txt]', '    on click · 1 s · <a attr="hi"> long target text on this slide'];
  const config = { readMaxLineLength: 24, maxArtifactBytes: 1e4 };
  const resources = { 'slides/7/timing.txt': fieldReading('timing', rows, config),
    'slides/8/timing.txt': fieldReading('timing', ['other slide'], config) };
  const marker = '[animation · slides/8/timing.txt]';
  const view = { lines: [marker, '[slides/7/timing.txt]', 'After'], blocks: [
    { startLine: 1, endLine: 1, locations: [{ page: 8 }], label: 'paragraph' },
    { startLine: 2, endLine: 2, locations: [{ page: 7 }], label: 'object_marker', generated: true, slideDetail: { field: 'timing' } },
  ] };
  for (const output of ['html', 'markdown']) {
    const text = await portableResource({}, { format: 'ppt', resources }, view, output);
    assert.ok(text.includes(marker));
    assert.match(text, /<details><summary>Animation<\/summary><pre>    on click · 1 s · &lt;a .+long target text on this slide<\/pre><\/details>[\s\S]*After/);
    assert.doesNotMatch(text, /slides\/7|other slide|\[continued\]|<a attr/);
  }
});

test('two rows share group captions, endpoint keys and a precise inventory of parallel lines', () => {
  const g = twoRows();
  const [layout, note] = slideConnections(g, 7, 120);
  const detail = read(g);
  assert.ok(detail.startsWith(layout.text + '\n[Connections]'));
  assert.equal(layout.diagramMembers.length, g.nodes.length);
  assert.match(layout.text, /r1c1–r1c3 · group A · unconnected r1c3\n…\nr1c4–r1c5 · group B/);
  assert.match(layout.text, /r2c1–r2c2, r2c4–r2c5 ellipses · r2c3 "…" · right "end"/);
  assert.match(note.text, /9 connected nodes · 9 edges · slides\/7\/relations.txt/);
  assert.match(detail, /r1c5 -- r2c1–r2c2, r2c4–r2c5/);
  assert.match(detail, /\[Dashed lines at r2c3\]\ngreen · r1c1 ×2, r1c2\norange · r1c4, r1c5/);
  assert.doesNotMatch(detail, /Independent text|100\d|200\d|mermaid/);
  const narrow = relationLines(g, { slide: 7, width: 54 });
  assert.match(narrow.join('\n'), /labels above/);
  assert.ok(narrow.every(line => line.length <= 54));
  g.edges.at(-1).relation = '<-';
  assert.doesNotMatch(read(g), /Dashed lines at/);
  assert.match(read(g), /r2c3 -> \[dashed\] r1c5/);
  g.edges.at(-1).relation = '--';
  g.edges.at(-1).label = 'return';
  assert.match(read(g), /r1c5 -- \[dashed · "return"\] r2c3/);
});

test('ambiguous row headings, hidden nodes and narrow views decline positional grouping', () => {
  for (const change of [
    n => { n(302).group = 89; },
    n => { n(302).box = n(301).box; },
    n => { n(301).box[2] = n(302).box[2]; },
    n => { n(1002).hidden = true; },
    n => { n(1002).group = 71; n(1003).group = 70; },
    n => { n(1003).id = 301; },
  ]) {
    const g = twoRows();
    change(id => g.nodes.find(n => n.id === id));
    assert.doesNotMatch(read(g), /labels above/);
    assert.match(read(g), /group A/);
    assert.doesNotMatch(slideConnections(g, 7, 120)[0].text, /labels above/);
  }
  assert.doesNotMatch(slideConnections(twoRows(), 7, 26)[0].text, /labels above/);
});

function rectangularPaths() {
  const rectangle = (i, x, y) => ({ ...node(i, undefined, null, x, y, 'rect'), fill: 'blue', border: 'black' });
  const row = Array.from({ length: 5 }, (_, i) => rectangle(200 + i, 40 + i * 12, 35));
  const network = Array.from({ length: 6 }, (_, i) => rectangle(901 + i, 40 + i % 3 * 34, i < 3 ? 70 : 98));
  const labels = [node(12, '数组：', null, 33, 19, 'rect'), node(13, '链：', null, 33, 54, 'rect')];
  const link = (a, b) => edge(a, b, { stroke: 'green', tail: 'triangle' });
  return shapeGraph([...row, ...network.reverse(), ...labels],
    [edge(902, 901, { stroke: 'green', head: 'triangle' }), link(902, 903), link(903), link(null, 904),
      link(906, 905), link(904, 906), edge(null, null, { segment: [100, 10, 200, 10] })]);
}

test('anonymous boxes retain positions and the two missing endpoints break the path', () => {
  const g = rectangularPaths();
  const [entry, extra] = slideConnections(g, 3, 64);
  assert.equal(entry.text, relationLines(g, { width: 64, slide: 3 }).join('\n'));
  assert.equal(extra, undefined);
  assert.equal(entry.complete, false);
  assert.deepEqual(entry.diagramMembers, [901, 902, 903, 904, 905, 906, 12, 13]);
  assert.match(entry.text, /^数组： \[5 adjacent blue rectangles\]\n链： \[6 blue rectangles\]\n```text/);
  assert.match(entry.text, /\[n1\] +\[n2\] +\[n3\]\n *\[n4\] +\[n5\] +\[n6\]/);
  assert.match(entry.text, /\[Arrows · green · \? = unknown endpoint\]\nn1 → n2 → n3 → \?\n\? → n4 → n6 → n5/);
  assert.match(entry.text, /Unbound · horizontal line/);
  assert.doesNotMatch(entry.text, /n3 → n4|90\d|shape-|Independent text/);
  assert.ok(entry.text.split('\n').every(line => line.length <= 64));
  g.nodes[1].box = box(49, 36);
  assert.doesNotMatch(read(g), /adjacent/);
  assert.match(read(g), /n1 → n2 → n3/);
});

test('a cycle, competing target, parallel edge, unresolved reference or inconsistent style keeps per-edge readings', () => {
  for (const change of [
    g => { g.edges.push({ ...g.edges[1] }); },
    g => { g.unresolved.shift(); g.edges.push({ ...g.edges[1], fromShape: 903, toShape: 901 }); },
    g => { g.edges[0].stroke = 'blue'; },
    g => { g.edges[0].inferred = true; },
    g => { g.edges[0].label = 'weight'; },
    g => { g.unresolved[0].end = { id: 99 }; },
    g => { g.edges[1].toShape = 905; },
    g => { g.nodes[6].box = g.nodes[7].box; },
    g => { g.nodes[6].range = 'A1'; },
  ]) {
    const g = rectangularPaths();
    change(g);
    assert.doesNotMatch(read(g), /\[Arrows|adjacent/);
  }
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
