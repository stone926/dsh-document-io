import assert from 'node:assert/strict';
import test from 'node:test';
import { slideTiming } from '../dist/pptx/pptx-timing.js';
import { diagramSubjects, timingSubjects } from '../dist/pptx/pptx-timing-subjects.js';
import { timingMarker, timingLines } from '../dist/pptx/pptx-timing-reading.js';
import { fieldReading } from '../dist/document-fields.js';
import { readXmlTree, XmlBudget } from '../dist/word/word-xml.js';

const drawing = 'http://schemas.openxmlformats.org/drawingml/2006/';
const p = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const parse = xml => readXmlTree((async function* () { yield Buffer.from(xml); })(),
  new XmlBudget({ corrupt: assert.fail, tooLarge: assert.fail }, 10_000, 64, 100_000));
const markup = body => parse(`<p:sld xmlns:p="${p}" xmlns:a="${drawing}main"><p:timing><p:tnLst>
  ${body}</p:tnLst></p:timing></p:sld>`);
const target = (id, inner = '', time = '') => `<p:cBhvr><p:cTn dur="500">${time}</p:cTn>
  <p:tgtEl><p:spTgt spid="${id}">${inner}</p:spTgt></p:tgtEl></p:cBhvr>`;
const shape = shapeId => ({ shapeId, children: [], shapeName: '文本框 ' + shapeId });
const page = shapes => ({ sourcePart: 'slide9', inventory: { shapes } });
const structure = (...texts) => ({ texts, pictures: [], tables: [] });

test('animation presents only bound SmartArt text in presentation order and factors repeated actions once', async () => {
  const links = await parse(`<dgm:dataModel xmlns:dgm="${drawing}diagram"><dgm:cxnLst>
    <dgm:cxn type="presOf" srcId="third" destId="box2" destOrd="1"/>
    <dgm:cxn type="presOf" srcId="second" destId="box2" destOrd="0"/>
    <dgm:cxn type="presOf" srcId="first" destId="box1"/>
    <dgm:cxn type="presOf" srcId="last" destId="box3"/>
    <dgm:cxn type="presOf" srcId="last" destId="unused"/>
    </dgm:cxnLst></dgm:dataModel>`);
  const outline = { points: [{ id: 'first', text: '开始' }, { id: 'second', text: '售后' },
    { id: 'third', text: '保修' }, { id: 'last', text: '交付' }] };
  const diagram = diagramSubjects(outline, links);
  const root = await markup(['box1', 'box2', 'box3'].map(part => {
    const ref = target(2044468584, `<p:graphicEl><a:dgm id="${part}"/></p:graphicEl>`);
    return `<p:par><p:cTn presetClass="entr" nodeType="clickEffect"><p:childTnLst>
      <p:animEffect filter="fade" transition="in">${ref}</p:animEffect>
      <p:anim>${ref.replace('</p:cBhvr>', '<p:attrNameLst><p:attrName>ppt_x</p:attrName></p:attrNameLst></p:cBhvr>')}
        <p:tavLst>${['0', '100000'].map(tm =>
          `<p:tav tm="${tm}"><p:val><p:strVal val="#ppt_x"/></p:val></p:tav>`).join('')}</p:tavLst>
      </p:anim></p:childTnLst></p:cTn></p:par>`;
  }).join(''));
  const timing = slideTiming(root, [shape(2044468584)]);
  timingSubjects(timing, page([{ id: 2044468584 }]), structure(), new Map([[2044468584, diagram]]));
  assert.deepEqual([...timingLines(timing)], [
    '[Each target · entrance · fade in (500 ms) + fixed horizontal position (500 ms)]',
    'on click · "开始"', 'on click · "售后 / 保修"', 'on click · "交付"',
  ]);
  assert.match(timingMarker(timing, 9), /fade in · 3 targets · slides\/9\/timing.txt/);
  assert.equal(timing.subjects[2044468584].parts.unused, undefined);
  assert.equal(timing.nodes[1].diagramPart, 'box1');
  delete timing.subjects[2044468584].parts.box2;
  const uncertain = [...timingLines(timing)].join('\n');
  assert.match(uncertain, /unresolved diagram element/);
  assert.doesNotMatch(uncertain, /Each target|售后|保修|box2|2044468584|ppt_x/);
  assert.deepEqual(Object.keys(diagramSubjects({ ...outline, uncertainOrder: true }, links).parts), []);
});

test('different paragraphs, delays or externally referenced cues in one parallel group remain separate', async () => {
  const ref = (n, time = '') => target(9, `<p:txEl><p:pRg st="${n}" end="${n}"/></p:txEl>`, time);
  const root = await markup(`<p:par><p:cTn><p:childTnLst>
    <p:animEffect filter="fade">${ref(0).replace('dur=', 'id="8777" dur=')}</p:animEffect>
    <p:animEffect filter="wipe(left)">${ref(1)}</p:animEffect>
    <p:animEffect filter="fade">${ref(1, '<p:stCondLst><p:cond evt="onEnd" delay="100"><p:tn val="8777"/></p:cond></p:stCondLst>')}</p:animEffect>
    </p:childTnLst></p:cTn></p:par>`);
  const timing = slideTiming(root, [shape(9)]);
  timingSubjects(timing, page([{ id: 9 }]), structure(...['$\\sum x_i$', '订单 #302'].map((text, i) => ({
    text, sourceObject: 'slide9#shape-9/paragraph-' + (i + 1), content_layer: 'body',
  }))));
  assert.deepEqual([...timingLines(timing)], [
    '[parallel]', '  cue 1 · $\\sum x_i$ (paragraph 1) · fade (500 ms)',
    '  "订单 #302" (paragraph 2) · wipe left (500 ms)',
    '  on end cue 1 +100 ms · "订单 #302" (paragraph 2) · fade (500 ms)',
  ]);
});

test('animation names only visible group content and separates brace orientation from its position', () => {
  const slide = page([
    { order: 1, id: 4200, kind: 'grpSp' },
    { order: 2, id: 4201, kind: 'sp', parent: 1 },
    { order: 3, id: 4202, kind: 'sp', parent: 1, hidden: true },
    { order: 4, id: 4203, kind: 'sp', bounds: [10, 10, 15, 90] },
  ]);
  slide.layoutBraces = [{ shapeId: 4203, openRight: true, kind: 'brace' }];
  slide.size = { width: 100, height: 100 };
  const timing = { nodes: [
    { ordinal: 1, kind: 'animEffect', effect: 'barn(outHorizontal)', transition: 'in', target: '4200' },
    { ordinal: 2, kind: 'animEffect', effect: 'wipe(up)', transition: 'in', target: '4203', targetName: '左大括号 14' },
  ] };
  timingSubjects(timing, slide, structure(...['Overview', 'Hidden'].map((text, i) => ({
    text, sourceObject: 'slide9#shape-' + (4201 + i), content_layer: 'body',
  }))));
  assert.deepEqual([...timingLines(timing)], ['group "Overview" · barn in (horizontal, outward)', 'left brace (left) · wipe in (up)']);
});

test('ink cues use the painted region and count disjoint strokes only', () => {
  const slide = page([{ order: 1, id: 13, kind: 'grpSp', bounds: [72, 35, 90, 52] },
    { order: 2, id: 14, kind: 'pic', parent: 1, bounds: [72, 35, 90, 36] },
    { order: 3, id: 15, kind: 'pic', parent: 1, bounds: [72, 37, 90, 52] },
    { order: 4, id: 16, kind: 'pic', bounds: [70, 77, 90, 89] }]);
  slide.size = { width: 100, height: 100 };
  const pictures = [14, 15, 16].map((id, i) => ({
    sourceObject: 'slide9#shape-' + id, sourceOrdinal: i + 1, content_layer: 'body', ink: { traces: i + 1 },
  }));
  const nodes = [13, 16, 14].map((id, i) => ({ ordinal: i + 1, kind: 'animEffect', effect: 'fade', target: String(id) }));
  const timing = { nodes };
  timingSubjects(timing, slide, { ...structure(), pictures });
  assert.match(timingMarker(timing, 9), /3 targets/u);
  assert.deepEqual([...timingLines(timing)], ['3 ink strokes (right) · fade', '3 ink strokes (bottom right) · fade',
    'horizontal ink stroke (right) · fade']);
  assert.match(timingMarker({ ...timing, nodes: nodes.slice(0, 2) }, 9), /6 ink strokes \(right\)/u);
});

test('repeated media actions and triggers share one named address per target', () => {
  const timing = { nodes: [
    { ordinal: 1, kind: 'cmd', effect: 'play', target: '1', presetClass: 'mediacall' },
    { ordinal: 2, kind: 'cmd', effect: 'togglePause', target: '1',
      conditions: ['start', 'next'].map(phase => ({ event: 'onClick', phase, shape: '1' })) },
  ], subjects: { '1': { kind: 'audio', label: 'Sample #1', mediaRoute: 'slides/9/media/1.wav' } } };
  assert.deepEqual([...timingLines(timing)], [
    '[audio · "Sample #1" · slides/9/media/1.wav]', 'audio · play', 'start/next on click audio · audio · toggle pause',
  ]);
});

test('hidden and duplicate shapes keep their state, repeated titles use local aliases and opaque commands stay in metadata', () => {
  const hidden = { id: 11, order: 1, hidden: true };
  const nodes = [12, 13, 14, 15, 16].map((id, i) => ({ ordinal: i + 1, kind: 'cmd', effect: 'exec(99198)',
    target: String(id), targetName: 'Picture ' + id }));
  const timing = { nodes, effects: nodes.length };
  const shapes = [hidden, { id: 12, parent: 1 }, { id: 13 }, { id: 13 }, { id: 14 }, { id: 15 }, { id: 16 }];
  timingSubjects(timing, page(shapes), structure(...[12, 13, 14, 15].map(id =>
    ({ text: id < 14 ? 'hidden' + id : '同名', sourceObject: 'slide9#shape-' + id, content_layer: 'body' }))));
  const result = [...timingLines(timing)].join('\n');
  assert.match(result, /hidden object/);
  assert.match(result, /unresolved object/);
  assert.match(result, /同名" \(object 1\)[^\n]*\n"同名" \(object 2\)/);
  assert.doesNotMatch(result, /hidden\d|99198|Picture|exec/);
  assert.match(timingMarker(timing, 9), /3 targets/);
  assert.equal(nodes[0].effect, 'exec(99198)');
});

test('identical single-click steps share one description only within a sequential run', () => {
  const timing = { nodes: [{ ordinal: 1, kind: 'seq', role: 'mainSeq' }], subjects: {}, effects: 4 };
  for (const [i, label] of ['Intake', 'Check', 'Ship', 'Retry'].entries()) {
    const target = String(720000 + i);
    timing.subjects[target] = { kind: 'shape', label };
    timing.nodes.push({ kind: 'set', ordinal: i + 2, parent: 1, role: 'clickEffect', target,
      property: 'style.visibility', setTo: 'visible', duration: '1', presetClass: 'entr',
      conditions: [{ phase: 'start', delay: i === 3 ? '800' : '450' }] });
  }
  const reading = [...timingLines(timing)].join('\n');
  assert.match(reading, /\[Each click · entrance · \+450 ms · show \(1 ms\)\]/u);
  assert.match(reading, /1\. "Intake"\s+2\. "Check"\s+3\. "Ship"/u);
  assert.match(reading, /on click · entrance · \+800 ms · "Retry"/u);
  timing.nodes[0].kind = 'par';
  assert.doesNotMatch([...timingLines(timing)].join('\n'), /Each click/u);
});

test('narrow timing leaves keep click numbers, entire duration tokens and independent simultaneous targets', () => {
  const timing = { nodes: [{ ordinal: 1, kind: 'seq', role: 'mainSeq' }], subjects: {}, effects: 8 };
  for (let i = 0; i < 4; i++) {
    const parent = timing.nodes.length + 1;
    timing.nodes.push({ ordinal: parent, parent: 1, kind: 'par' });
    for (let j = 0; j < 2; j++) {
      const ordinal = timing.nodes.length + 1, target = String(4000 + i * 2 + j);
      timing.subjects[target] = { kind: 'shape', label: (j ? 'Second ' : 'First ') + 'position ' + i };
      timing.nodes.push({ ordinal, parent, kind: 'par', role: j ? 'withEffect' : 'clickEffect', presetClass: 'entr', preset: 'entr/3' },
        { ordinal: ordinal + 1, parent: ordinal, kind: 'animEffect', effect: 'fade', transition: 'in', duration: '500', target });
    }
  }
  const steps = [...timingLines(timing, 64)];
  assert.deepEqual(steps, [...timingLines(timing)]);
  assert.match(steps.join('\n'), /Each click.*fade in \(500 ms\)[\s\S]+4\. together · "First position 3", "Second position 3"/);
  const event = '[on click · entrance · show (1 ms) + blinds in (horizontal) (500 ms) · together]';
  for (let width = 48; width <= 68; width++) {
    const { lines } = fieldReading('animation timing', [event], { readMaxLineLength: width, maxArtifactBytes: 8192 });
    assert.equal(lines.map(s => s.replace(/^\[continued\] /u, '')).join(''), event);
    for (const value of ['blinds', 'horizontal', '(500 ms)', 'together']) assert.ok(lines.some(s => s.includes(value)));
    assert.ok(lines.every(s => s.length <= width));
  }
});

test('only a single unrotated layout segment gives the motion a direction', async () => {
  const segments = [
    'path="M .2 1 L .2 1.4 E"', 'path="M 1 .2 l -1E-1 -1e-11"',
    'path="M 0 0 L .5 -.2 E"', 'path="M 0 0 C 1 0 .5 0 .3 0 E"',
    'path="M 0 0 L 1 0 E" rAng="90"', 'path="M 0 0 L 0 0 E"',
  ];
  const root = await markup(segments.map(s => `<p:animMotion origin="layout" ${s}>${target(1)}</p:animMotion>`).join(''));
  const timing = slideTiming(root, [shape(1)]);
  assert.deepEqual(timing.nodes.map(n => n.motion), ['down', 'left', 'right and up', undefined, undefined, undefined]);
  assert.match([...timingLines(timing)][0], /move down \(500 ms\)/);
  assert.match([...timingLines(timing)][3], /move \(500 ms\)/);
});

function animatedNetwork() {
  const ids = [1220001, 1220002, 1220003, 1220004, 1220005];
  const slide = page(ids.map((id, i) => ({ id, order: i + 1, kind: i < 3 ? 'sp' : 'cxnSp' })));
  slide.page_no = 9;
  const source = id => 'slide9#shape-' + id;
  const nodes = ids.slice(0, 3).map((id, i) => ({ id, sourceObject: source(id), text: ['in', 'test', 'out'][i] }));
  const edges = ids.slice(3).map((id, i) => ({ sourceObject: source(id), fromShape: ids[i], toShape: ids[i + 1], relation: '->', stroke: 'red' }));
  slide.shapeGraph = { nodes, edges, unresolved: [] };
  const content = structure(...nodes.map(n => ({ ...n, content_layer: 'body' })));
  const timing = { nodes: [{ ordinal: 1, kind: 'par' }], effects: ids.length };
  for (const [i, id] of ids.entries()) {
    const ordinal = timing.nodes.length + 1;
    timing.nodes.push({ ordinal, parent: 1, kind: 'par', role: i ? 'withEffect' : 'clickEffect', presetClass: 'entr', preset: 'entr/3' },
      { ordinal: ordinal + 1, parent: ordinal, kind: 'animEffect', effect: 'fade', transition: 'in', duration: '500', target: String(id) });
  }
  return { timing, slide, content };
}

test('one click may cite a whole graph only when every animated member matches', () => {
  const reading = (mutate = () => {}) => {
    const { timing, slide, content } = animatedNetwork();
    mutate(timing.nodes, slide.shapeGraph);
    timingSubjects(timing, slide, content);
    return [...timingLines(timing)].join('\n');
  };
  assert.equal(reading(), '[Diagram · slides/9/relations.txt]\n[on click · entrance · fade in (500 ms) · together] all 3 connected nodes and 2 links');
  const partial = reading(nodes => nodes.splice(-2));
  assert.match(partial, /"in", "test", "out", red n1→n2/);
  assert.doesNotMatch(partial, /122000|all 3/);
  for (const change of [
    nodes => { nodes[2].paragraphs = [1, 1]; },
    nodes => { nodes.at(-1).target = nodes[2].target; },
    (_, graph) => { graph.edges[0].inferred = true; },
    (_, graph) => { graph.unresolved.push({ start: { id: graph.nodes[0].id }, sourceObject: 'slide9#shape-8' }); },
  ]) assert.doesNotMatch(reading(change), /all 3/);
  for (const change of [
    nodes => { nodes[3].role = 'afterEffect'; },
    nodes => { nodes[3].preset = 'entr/4'; },
    nodes => { nodes[3].repeat = '2000'; },
    nodes => { nodes[3].conditions = [{ phase: 'start', delay: '25' }]; },
    nodes => { nodes[4].duration = '250'; },
  ]) assert.doesNotMatch(reading(change), /together|all 3/);
});

test('delayed exit, plain strokes and repeated shapes stay distinguishable', async () => {
  const connector = await parse(`<p:cxnSp xmlns:p="${p}" xmlns:a="${drawing}main"><p:spPr><a:ln><a:noFill/></a:ln></p:spPr></p:cxnSp>`);
  const timing = slideTiming(await markup(`<p:animEffect filter="fade">${target(6)}</p:animEffect>`), [{ ...shape(6), element: connector }]);
  assert.match([...timingLines(timing)][0], /^unpainted connector · fade/);
  const slide = page([1, 2].map(id => ({ id, order: id, kind: 'sp', bounds: [id * 10, 10, id * 10 + 4, 16] })));
  slide.size = { width: 100, height: 100 };
  slide.shapeGraph = { nodes: [1, 2].map(id => ({ id, geometry: 'ellipse' })), edges: [], unresolved: [] };
  const exit = { effects: 3, nodes: [
    { ordinal: 1, kind: 'par', role: 'clickEffect', presetClass: 'exit' },
    { ordinal: 2, parent: 1, kind: 'animEffect', effect: 'fade', transition: 'out', target: '1', duration: '500' },
    { ordinal: 3, parent: 1, kind: 'set', property: 'style.visibility', setTo: 'hidden', target: '1', duration: '1',
      conditions: [{ phase: 'start', delay: '499' }] },
    { ordinal: 4, kind: 'animMotion', target: '2', motion: 'right' },
  ] };
  timingSubjects(exit, slide, structure());
  assert.deepEqual([...timingLines(exit)], [
    'on click · exit · ellipse (x12%, y13%) · fade out (500 ms) + hide (1 ms) at +499 ms',
    'ellipse (x22%, y13%) · move right',
  ]);
});

test('a shared start keeps its cue and collapses only contiguous figures or paragraphs from one box', () => {
  const timing = { nodes: [{ ordinal: 1, kind: 'seq', role: 'mainSeq', id: '999' }, {
    ordinal: 2, parent: 1, kind: 'par', conditions: [{ phase: 'start', event: 'onBegin', node: '999' }],
  }] };
  const slide = page([1, 2, 3, 4, 5].map(id => ({ order: id, id, kind: id < 5 ? 'pic' : 'sp' })));
  const content = structure(...['Alpha', 'Beta', 'Gamma', 'Delta'].map((text, i) => ({
    text, sourceObject: 'slide9#shape-5/paragraph-' + (i + 1), content_layer: 'body',
  })));
  content.pictures = [1, 2, 3, 4].map(id => ({
    sourceOrdinal: id === 4 ? 6 : id, content_layer: 'body', sourceObject: 'slide9#shape-' + id,
  }));
  for (const [i, id] of [1, 2, 3, 4, 5, 5, 5].entries()) {
    const ordinal = timing.nodes.length + 1;
    timing.nodes.push({ ordinal, parent: 2, kind: 'par', role: 'withEffect', presetClass: 'entr' },
      { ordinal: ordinal + 1, parent: ordinal, target: String(id), kind: 'animEffect', effect: 'fade',
        paragraphs: id === 5 ? [i - 3, i - 3] : undefined });
  }
  timingSubjects(timing, slide, content);
  const lines = () => [...timingLines(timing)].join('\n');
  assert.match(lines(), /on start cue 1 · with previous · entrance · fade · together\] figures 1–3, figure 6, "Alpha" … \(paragraphs 1–3\)/u);
  timing.nodes.at(-1).paragraphs = [4, 4];
  assert.match(lines(), /"Beta" \(paragraph 2\), "Delta" \(paragraph 4\)/u);
  assert.doesNotMatch(lines(), /on click|paragraphs 1–/u);
});
