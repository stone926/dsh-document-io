import assert from 'node:assert/strict';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { makePptx } from './host-document-fixture.js';
import { snapArrow } from '../dist/pptx/pptx-connectors.js';
import { parsePresentation } from '../dist/pptx/pptx-parser.js';
import { DEFAULT_CONFIG } from '../dist/config.js';
import { withRecoveryMode } from '../dist/recovery-policy.js';

test('PPTX rotated block arrows snap into clean Mermaid connections only in heuristic mode', async t => {
  const dir = await mkdtemp(join(tmpdir(), 'docio-pptx-arrows-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const shapeTree = `
    <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
    <p:grpSpPr/>
    <p:sp><p:nvSpPr><p:cNvPr id="6" name="A"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
      <p:spPr><a:xfrm><a:off x="3500000" y="1000000"/><a:ext cx="2000000" cy="460000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
      <p:txBody><a:bodyPr/><a:p><a:r><a:t>Top</a:t></a:r></a:p></p:txBody></p:sp>
    <p:sp><p:nvSpPr><p:cNvPr id="7" name="B"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
      <p:spPr><a:xfrm><a:off x="3500000" y="2000000"/><a:ext cx="2000000" cy="460000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
      <p:txBody><a:bodyPr/><a:p><a:r><a:t>Middle</a:t></a:r></a:p></p:txBody></p:sp>
    <p:sp><p:nvSpPr><p:cNvPr id="8" name="C"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
      <p:spPr><a:xfrm><a:off x="1500000" y="3400000"/><a:ext cx="1500000" cy="500000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
      <p:txBody><a:bodyPr/><a:p><a:r><a:t>Left</a:t></a:r></a:p></p:txBody></p:sp>
    <p:sp><p:nvSpPr><p:cNvPr id="9" name="D"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
      <p:spPr><a:xfrm><a:off x="4800000" y="3400000"/><a:ext cx="1500000" cy="500000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
      <p:txBody><a:bodyPr/><a:p><a:r><a:t>Right</a:t></a:r></a:p></p:txBody></p:sp>
    <p:sp><p:nvSpPr><p:cNvPr id="11" name="Down"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
      <p:spPr><a:xfrm><a:off x="4300000" y="1500000"/><a:ext cx="400000" cy="460000"/></a:xfrm><a:prstGeom prst="downArrow"><a:avLst/></a:prstGeom></p:spPr>
      <p:txBody><a:bodyPr/><a:p><a:r><a:t>Start</a:t></a:r></a:p></p:txBody></p:sp>
    <p:sp><p:nvSpPr><p:cNvPr id="12" name="RotBi"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
      <p:spPr><a:xfrm rot="5400000"><a:off x="3660000" y="3110000"/><a:ext cx="480000" cy="1080000"/></a:xfrm><a:prstGeom prst="upDownArrow"><a:avLst/></a:prstGeom></p:spPr></p:sp>
`;
  const pptxPath = join(dir, 'arrows.pptx');
  await writeFile(pptxPath, makePptx([{ shapeTree }]));

  const strictOut = join(dir, 'strict');
  await parsePresentation(pptxPath, strictOut, DEFAULT_CONFIG, 'test', { start: 1 });
  const strictView = await readFile(join(strictOut, 'view.txt'), 'utf8');
  assert.doesNotMatch(strictView, /\[connections\]/);
  assert.match(strictView, /Start/);

  const heurOut = join(dir, 'heuristic');
  await withRecoveryMode('heuristic', () => parsePresentation(pptxPath, heurOut, DEFAULT_CONFIG, 'test', { start: 1 }));
  const heurView = await readFile(join(heurOut, 'view.txt'), 'utf8');
  assert.match(heurView, /\[inferred connections or labels · verify visually\]/);
  assert.match(heurView, /```mermaid/);
  assert.match(heurView, /"Top"\] -->\|"Start"\| n2\["Middle"\]/);
  assert.match(heurView, /"Right"\] <--> n4\["Left"\]|"Left"\] <--> n4\["Right"\]/);
  assert.doesNotMatch(heurView, /\[connections\]/);
});

test('block arrow endpoints respect flips and reject ambiguous targets and excessive gaps', () => {
  const left = { shapeId: 1, text: 'A', box: [0, 0, 900000, 400000] };
  const right = { shapeId: 2, text: 'B', box: [2100000, 0, 3000000, 400000] };
  const transform = { width: 1000000, height: 400000, matrix: [-1, 0, 0, 1, 2000000, 0] };
  const snap = (geometry, ...targets) => snapArrow({ geometry }, transform, targets, 180000);
  assert.deepEqual(snap('rightArrow', left, right), { from: right, to: left });
  assert.deepEqual(snap('leftArrow', left, right), { from: left, to: right });
  const close = { shapeId: 3, text: 'C', box: [0, 0, 910000, 400000] };
  assert.equal(snap('rightArrow', left, close, right), undefined);
  assert.equal(snap('rightArrow', left, { ...right, box: [3000000, 0, 3900000, 400000] }), undefined);
  const acrossGap = { ...right, box: [2450000, 0, 3500000, 400000] };
  assert.deepEqual(snap('rightArrow', left, acrossGap), { from: acrossGap, to: left });
  assert.equal(snap('rightArrow', left, acrossGap, { ...acrossGap, shapeId: 4 }), undefined);
});
