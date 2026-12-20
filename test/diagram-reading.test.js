import test from 'node:test';
import assert from 'node:assert/strict';
import { shapeGraph } from '../dist/office/shape-graph.js';
import { graphSummary, relationLines, slideConnections } from '../dist/office/shape-reading.js';
import { diagramReading } from '../dist/office/diagram-reading.js';
import { renderConnectionsMermaid } from '../dist/mermaid-projection.js';

const node = (id, text, geometry, box) => ({ id, text, geometry, box, sourceObject: 'private-key-' + id });
const link = (start, end, extra) => ({ sourceObject: 'private-link', start: start && { id: start }, end: end && { id: end }, ...extra });

test('flowcharts use shape roles, preserve directed cycles and keep independent text off edges', () => {
  const g = shapeGraph([
    node(300000081, 'Read', 'flowChartTerminator'), node(2, 'Already seen?', 'flowChartDecision'),
    node(3, 'Read', 'flowChartProcess'), node(4, 'Yes'), node(5, 'No'), node(6, 'Yes'),
  ], [
    link(300000081, 2, { tail: 'arrow' }), link(3, 2, { head: 'stealth' }),
    link(3, 300000081, { dash: 'dash', tail: 'triangle' }), link(2, 2),
  ]);
  const lines = relationLines(g);
  assert.deepEqual(lines, ['```mermaid', 'flowchart TD', '  n1(["Read"]) --> n2{"Already seen?"}',
    '  n2 --> n3["Read"]', '  n3 -.-> n1', '  n2 --- n2', '```', 'Independent text · "Yes" ×2 · "No"']);
  assert.deepEqual(slideConnections(g, 2, 2000)[0].text, lines.slice(0, -1).join('\n'));
  assert.equal(g.nodes[0].id, 300000081);
  assert.equal(g.edges[0].label, undefined);
  assert.doesNotMatch(lines.join('\n'), /private-|300000081|flowChart|#2|-->\|/);
});

test('narrow or dense diagrams retain free text, coincident edges, local positions and unresolved arrow direction', () => {
  const row = [1, 2, 3].map(id => ({ ...node(id, undefined, 'ellipse', [id * 100, 0, id * 100 + 10, 10]), group: 34231343 }));
  const g = shapeGraph([row[2], row[0], row[1], node(4, 'B', 'rect', [250, 100000, 300, 110000]), node(5, 'Loose')],
    [link(1, 4, { dash: 'dot' }), link(1, 4, { dash: 'dot' }), link(3, 4), link(1, 99, { head: 'arrow' })]);
  const text = relationLines(g).join('\n');
  assert.match(text, /r1c2 ellipse \(unconnected\)/);
  assert.match(text, /r1c1 -- \[dashed\] r2c1 ×2/);
  assert.match(text, /r1c3 -- r2c1/);
  assert.match(text, /\? \(unavailable\) -> r1c1/);
  assert.doesNotMatch(text, /99|34231343|private-/);
  const partial = shapeGraph([node(1, 'Known'), node(2, 'Loose')], [link(1, undefined), link(undefined, undefined)]);
  assert.match(graphSummary(partial), /1 independent text/);
  assert.match(relationLines(partial).join('\n'), /n1 "Known"[\s\S]*n1 -- \?[\s\S]*Independent text · "Loose"/);
});

test('graph text fallback separates inferred links from explicit bindings and never splits a Mermaid label', () => {
  const g = shapeGraph([node(1, 'Start'), node(2, 'Finish'), node(4, 'Mark')],
    [link(1, 2, { label: 'Mark', tail: 'arrow' }), link(2, 1)]);
  g.edges[0].inferredLabel = true;
  g.edges[0].labelShape = 4;
  assert.match(relationLines(g).join('\n'), /-->\|"inferred label: Mark"\|/);
  assert.doesNotMatch(relationLines(g, { width: 30 }).join('\n'), /mermaid/);
  g.edges[1].inferred = true;
  const mixed = relationLines(g).join('\n');
  assert.match(mixed, /\[Connections\]\nn1 -> \["inferred label: Mark"\] n2\n\[inferred connections · verify visually\]\nn2 -- n1/);
  assert.doesNotMatch(mixed, /Independent text|mermaid/);
});

test('separate slide diagrams keep their caption, legend and isolated group member in reading order', () => {
  const entry = (id, name, x, y, group, fill) => ({
    ...node(id, name, 'ellipse', [x, y, x + 20, y + 20].map(v => v * 12700)), group, fill,
  });
  const members = [
    entry(11, 'first', 0, 10, 111, 'red'), entry(22, 'second', 40, 10, 111, 'red'),
    entry(33, 'third', 80, 10, 111, 'red'), entry(44, 'watch', 120, 10, 111, 'blue'),
    entry(55, 'first', 0, 110, 222, 'blue'), entry(66, 'second', 40, 110, 222, 'blue'),
    entry(77, 'third', 80, 110, 222, 'blue'),
    node(9, 'Sort "end"', 'rect', [30, 38, 110, 54].map(v => v * 12700)),
    node(10, 'Search', 'rect', [15, 145, 85, 161].map(v => v * 12700)),
  ];
  const edges = [link(55, 66), link(77, 66), link(11, 22), link(22, 33)];
  const g = shapeGraph(members, edges);
  const body = slideConnections(g, 5, 2000)[0];
  const details = relationLines(g, { slide: 5 }).join('\n');
  assert.match(body.text, /subgraph p1\["Sort #quot;end#quot;"\]\n    n1/);
  assert.match(body.text, /\n    n4\(\("watch"\)\)\n  end\n  subgraph p2\["Search"\]\n    n5/);
  assert.match(body.text, /Fills · red n1–n3 · blue n4–n7/);
  assert.equal(details, body.text);
  assert.ok(body.diagramMembers.includes(44) && body.diagramMembers.includes(9));
  assert.doesNotMatch(details, /111|222|private-key/);
  const repeated = shapeGraph([...members, { ...members[7], id: 18 }], edges);
  assert.match(slideConnections(repeated, 5, 2000)[0].text, /p1\["Top"\]/);
  const cross = shapeGraph(members, [...edges, link(22, 55)]);
  assert.doesNotMatch(slideConnections(cross, 5, 2000)[0].text, /subgraph|watch/);
});

test('graph labels use literal entity escapes and never introduce a declaration, directive or extra line', () => {
  const edge = { fromId: 'A', toId: 'B', fromText: '"A" --> X\n%%{abc}', toText: '<a href="x">hi</a> #35;',
    relation: '<->', label: 'A | B\nend', dashed: true };
  const code = renderConnectionsMermaid([edge]);
  assert.equal(code.length, 4);
  assert.match(code[2], /#quot;A#quot; --> X #37;%\{abc\}/u);
  assert.match(code[2], /<-.->\|"A \| B end"\|/u);
  assert.doesNotMatch(code[2], /<a|%%|\n/);
  assert.equal(renderConnectionsMermaid([edge, { ...edge, fromText: 'other' }]), undefined);
});

test('radial and hierarchical SmartArt retain parent meaning and uncertain order never invents a process', () => {
  const points = [{ ordinal: 1, text: 'Concept', id: 'a', depth: 1 },
    { ordinal: 2, text: 'Blue', parentId: 'a', depth: 2 }, { ordinal: 3, text: 'Red', parentId: 'a', depth: 2 }];
  const radial = diagramReading({ layoutKind: 'radial', points });
  assert.equal(radial.mermaid, undefined);
  assert.deepEqual(radial.lines, ['Center Concept', 'Around Blue', 'Around Red']);
  const tree = diagramReading({ layoutKind: 'hierarchy', points });
  assert.deepEqual(tree.lines, ['- Concept', '  - Blue', '  - Red']);
  const flat = points.map(({ text, ordinal }) => ({ text, ordinal, depth: 1 }));
  for (const flags of [{ uncertainOrder: true }, { source: 'drawing-fallback' }, { truncated: true }]) {
    const reading = diagramReading({ layoutKind: 'process', points: flat, ...flags });
    assert.equal(reading.mermaid, undefined);
    assert.equal(reading.visual, true);
    assert.equal(reading.rows.length, 3);
  }
});
