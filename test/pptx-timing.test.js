import assert from 'node:assert/strict';
import test from 'node:test';
import { slideTiming } from '../dist/pptx/pptx-timing.js';
import { diagramSubjects, timingSubjects } from '../dist/pptx/pptx-timing-subjects.js';
import { timingMarker, timingLines } from '../dist/pptx/pptx-timing-reading.js';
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
  assert.deepEqual([...timingLines(timing)], ['group "Overview" · barn in (out horizontal)', 'left brace (left) · wipe in (up)']);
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
