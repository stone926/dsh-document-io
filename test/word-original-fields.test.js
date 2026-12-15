import test from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { restoreOriginalFields } from '../dist/word/word-original-fields.js';
import { WordPackage } from '../dist/word/word-package.js';
import { buildGraph, buildLimits, docx, objectsOf, sourceXmlOf } from './word-docx-fixture.js';


const NAME = `dshEq_${'e'.repeat(24)}`;
const MATH = '<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>';
const START = `<w:bookmarkStart w:id="7" w:name="${NAME}"/>`;
const END = '<w:bookmarkEnd w:id="7"/>';
const sha = digit => digit.repeat(64);

function equationCase(body = `<w:p>${START}${MATH}<w:r><w:rPr><w:sz w:val="24"/></w:rPr></w:r>${END}</w:p>`) {
  const field = { sourceId: 'legacy-field-11', beginCp: 11, separatorCp: 20, endCp: 22, cachedResultCpRange: [21, 22], originalSha256: sha('a'),
    mappingStatus: 'mapped', currentViewAdmission: 'accepted', storagePath: 'ObjectPool/_71', locator: { kind: 'doc-binary-field', cpStart: 11, cpEnd: 23 },
    equation: { text: 'x+y=18,\\ 1\\leq x\\leq9', status: 'ready', sourceCoverage: 'accounted', diagnostics: [], provenance: { streamSha256: sha('b') } } };
  const legacy = { originalSha256: sha('a'), fieldEvidence: { entries: [field] } };
  const preparation = { schema: 'doc-field-bookmarks-v1', status: 'prepared', originalSha256: sha('a'), preparedSha256: sha('c'),
    mapping: [{ name: NAME, beginCp: 11, endCpExclusive: 23, fieldSourceId: field.sourceId, streamSha256: sha('b'), storagePath: field.storagePath }] };
  return { bytes: docx(body), field, legacy, preparation };
}

function emptyRangeCase(body = `<w:p><w:r><w:t>v=</w:t></w:r>${START}${END}<w:r><w:t>R</w:t></w:r></w:p>`) {
  const fixture = equationCase(body), { field, preparation: { mapping: [mapping] } } = fixture;
  Object.assign(field, { sourceKind: 'eq-instruction', fieldType: 49, fieldTypeName: 'EQ', depth: 0, separatorCp: null, cachedResultCpRange: null,
    instruction: 'EQ \\f(v0,g)', instructionRuns: [], instructionSha256: sha('d') });
  field.equation.text = '\\frac{v_0}{g}';
  Object.assign(field.locator, { separatorCp: null, resultCpStart: null });
  Object.assign(mapping, { sourceKind: 'eq-instruction', instructionSha256: sha('d') });
  delete mapping.streamSha256;
  delete mapping.storagePath;
  return fixture;
}

function emptyRangesCase(count) {
  const names = Array.from({ length: count }, (_, number) => `dshEq_${number.toString(16).padStart(24, '0')}`);
  const { bytes, field: template, legacy, preparation } = emptyRangeCase(`<w:p><w:r><w:t>left</w:t></w:r>${names.map((name, number) =>
    `<w:bookmarkStart w:id="${number}" w:name="${name}"/><w:bookmarkEnd w:id="${number}"/><w:r><w:t>${number}</w:t></w:r>`).join('')}</w:p>`);
  const entries = [], mappings = [];
  for (const [number, name] of names.entries()) {
    const field = structuredClone(template), begin = 100 + 10 * (count - number);
    Object.assign(field, { sourceId: `legacy-field-${number}`, beginCp: begin, endCp: begin + 5 });
    Object.assign(field.locator, { cpStart: begin, cpEnd: begin + 6 });
    entries.push(field);
    mappings.push({ name, beginCp: begin, endCpExclusive: begin + 6, fieldSourceId: field.sourceId, sourceKind: 'eq-instruction', instructionSha256: sha('d') });
  }
  legacy.fieldEvidence.entries = entries;
  preparation.mapping = mappings.reverse();
  return { bytes, legacy, preparation };
}

const unknownMappings = count => Array.from({ length: count }, (_, index) => ({ name: `dshEq_${index.toString(16).padStart(24, '0')}`,
  fieldSourceId: `field-${index}`, beginCp: index, endCpExclusive: index + 1, sourceKind: 'eq-instruction', instructionSha256: sha('c') }));

const unbound = ({ bytes }) => buildGraph(bytes, { origin: 'normalized' });

const bound = ({ bytes, legacy, preparation }, limits) => buildGraph(bytes, { origin: 'normalized', original: { legacy, preparation, limits } });

async function bindTo(graph, { bytes, legacy, preparation }, { limits, objects = graph.objects } = {}) {
  const added = { issues: [], representations: [] };
  const builder = { objects, byId: new Map(graph.objects.map(object => [object.sourceId, object])) };
  const { report } = await restoreOriginalFields(await WordPackage.open(bytes, buildLimits()), builder, { legacy, preparation, limits }, graph.source.sha256,
    buildLimits(), added);
  return { report, ...added };
}

function assertNothingBound(report) {
  assert.deepEqual(report.bindings, []);
  assert.notEqual(report.rejected.length, 0);
}

const reasons = report => new Set(report.rejected.map(entry => entry.reason));

function counted(list) {
  const count = { walks: 0 };
  const view = new Proxy(list, { get(target, key, receiver) {
    const value = Reflect.get(target, key, receiver);
    if (typeof value === 'function' && key !== 'push' && key !== 'constructor') count.walks++;
    return value;
  } });
  return [view, count];
}

test('a complete original formula is bound through its bookmark and not by the similarity of its content', async () => {
  const fixture = equationCase(), { bytes, field } = fixture;
  const [converted] = objectsOf(await unbound(fixture), 'equation');
  const xml = (await sourceXmlOf(bytes, [converted])).get(converted);
  const graph = await bound(fixture), report = graph.originalFieldBindings;
  assert.equal(report.bindings.length, 1);
  assert.deepEqual(report.rejected, []);
  const [equation] = objectsOf(graph, 'equation');
  const reading = graph.representations.find(representation => representation.id === equation.representationIds[0]);
  assert.equal(reading.text, field.equation.text);
  assert.equal(equation.attributes.sourceXmlKind, 'reserialized-fragment');
  assert.equal((await sourceXmlOf(bytes, [equation])).get(equation), xml);
  assert.doesNotMatch(xml, /x\+y=18/);
  assert.equal(equation.attributes.disposition, 'represented');
  assert.deepEqual(equation.locator.originalField, field.locator);
  const proof = reading.provenance.normalizationBinding;
  assert.equal(proof.originalSha256, sha('a'));
  assert.equal(proof.normalizedSha256, graph.source.sha256);
  assert.equal(reading.provenance.normalizedCorrespondence, 'explicit-bookmark-bound');
});

test('a source equation body can replace converted math while retaining post-END loss evidence', async () => {
  const fixture = equationCase();
  const text = '\\begin{gathered}x\\\\0\\end{gathered}';
  const diagnostic = { code: 'MTEF_TRAILING_DATA', offset: 25, byteLength: 3, previewHex: '0000f0', equationBodyTextEnd: text.length };
  Object.assign(fixture.field.equation, { text: text + '\\text{[MTEF\\ trailing\\ data]}', status: 'partial',
    sourceCoverage: 'partial', diagnostics: [diagnostic] });
  const graph = await bound(fixture);
  assert.equal(graph.originalFieldBindings.bindings.length, 1);
  const [equation] = objectsOf(graph, 'equation');
  const reading = graph.representations.find(representation => representation.id === equation.representationIds[0]);
  assert.equal(reading.text, text);
  assert.equal(reading.sourceCoverage, 'partial');
  assert.equal(equation.attributes.disposition, 'unresolved');
  assert.deepEqual(equation.attributes.embeddedMath[0].diagnostics, [diagnostic]);
  assert.equal(graph.issues.find(issue => issue.sourceId === equation.sourceId).code, 'DOC_FIELD_MATH_PARTIAL');

  fixture.field.equation.diagnostics.push({ code: 'MTEF_LATEX_PARTIAL', offset: 14 });
  assertNothingBound((await bound(fixture)).originalFieldBindings);
});

for (const [name, body] of [
  ['an equation without a bookmark', `<w:p>${MATH}</w:p>`],
  ['a bookmark that starts twice', `<w:p>${START}${START}${MATH}${END}</w:p>`],
  ['a bookmark that ends twice', `<w:p>${START}${MATH}${END}${END}</w:p>`],
  ['a bookmark that ends before it starts', `<w:p>${END}${MATH}${START}</w:p>`],
  ['a bookmark that ends in another paragraph', `<w:p>${START}${MATH}</w:p><w:p>${END}</w:p>`],
  ['a bookmark around two equations', `<w:p>${START}${MATH}${MATH}${END}</w:p>`],
  ['a bookmark around text beside the equation', `<w:p>${START}<w:r><w:t>visible</w:t></w:r>${MATH}${END}</w:p>`],
  ['a bookmark around another bookmark', `<w:p>${START}<w:bookmarkStart w:id="8" w:name="old"/>${MATH}<w:bookmarkEnd w:id="8"/>${END}</w:p>`],
  ['a bookmark around a deleted equation', `<w:p>${START}<w:del>${MATH}</w:del>${END}</w:p>`],
  ['a bookmark inside one whose identifier is the same number',
    `<w:p><w:bookmarkStart w:id="07" w:name="other"/>${START}${MATH}${END}<w:bookmarkEnd w:id="07"/></w:p>`],
  ['a bookmark around an equation inside run properties', `<w:p>${START}<w:r><w:rPr>${MATH}</w:rPr></w:r>${MATH}${END}</w:p>`],
  ['a bookmark followed by an end whose identifier is the same number', `<w:p>${START}${MATH}${END}<w:bookmarkEnd w:id="07"/></w:p>`],
  ['a bookmark around a break inside run properties', `<w:p>${START}<w:r><w:rPr><w:br/></w:rPr></w:r>${MATH}${END}</w:p>`],
  ['a bookmark around a tab inside run properties', `<w:p>${START}<w:r><w:rPr><w:tab/></w:rPr></w:r>${MATH}${END}</w:p>`],
  ['a bookmark whose start has a table column attribute', `<w:p>${START.replace('/>', ' w:colFirst="0"/>')}${MATH}${END}</w:p>`],
]) {
  test(`the converted reading is kept for ${name}`, async () => {
    const fixture = equationCase(body), before = await unbound(fixture), graph = await bound(fixture);
    assertNothingBound(graph.originalFieldBindings);
    assert.deepEqual(graph.objects, before.objects);
    assert.deepEqual(graph.representations, before.representations);
  });
}

for (const [name, change] of [
  ['the preparation names another original', ({ preparation }) => { preparation.originalSha256 = sha('d'); }],
  ['the field names another original', ({ field }) => { field.originalSha256 = sha('d'); }],
  ['its character positions differ', ({ preparation }) => { preparation.mapping[0].beginCp = 12; }],
  ['its stream digest differs', ({ preparation }) => { preparation.mapping[0].streamSha256 = sha('d'); }],
  ['its storage path differs', ({ preparation }) => { preparation.mapping[0].storagePath = 'ObjectPool/_72'; }],
  ['the current view excludes the field', ({ field }) => { field.currentViewAdmission = 'excluded'; }],
  ['its equation covers the source partially', ({ field }) => { field.equation.sourceCoverage = 'partial'; }],
  ['the field has diagnostics', ({ field }) => { field.diagnostics = [{ code: 'SOURCE_UNKNOWN' }]; }],
  ['its mapping is repeated', ({ preparation }) => { preparation.mapping.push(structuredClone(preparation.mapping[0])); }],
  ['the binding may do no work', () => ({ maxBindingWork: 0 })],
]) {
  test(`a field is not bound when ${name}`, async () => {
    const fixture = equationCase(), graph = await bound(fixture, change(fixture));
    assertNothingBound(graph.originalFieldBindings);
    assert.ok(!graph.objects.some(object => object.attributes.normalizedFieldBinding));
  });
}

test('a list of 20001 mappings is within the binding budget and each mapping is answered by itself', async () => {
  const fixture = equationCase();
  fixture.preparation.mapping = unknownMappings(20001);
  const report = (await bound(fixture)).originalFieldBindings;
  assert.notEqual(report.rejected.length, 0);
  assert.deepEqual(reasons(report), new Set(['original-field-not-admitted-or-identity-mismatch']));
});

test('the binding budget is the 200000 fields that the preparation of an original may bookmark', async () => {
  const fixture = equationCase(), graph = await unbound(fixture);
  fixture.preparation.mapping = unknownMappings(200000);
  assert.deepEqual(reasons((await bindTo(graph, fixture)).report), new Set(['original-field-not-admitted-or-identity-mismatch']));
  fixture.preparation.mapping = unknownMappings(200001);
  assert.deepEqual((await bindTo(graph, fixture)).report.rejected.map(entry => entry.reason), ['binding-budget-or-shape']);
});

test('a package whose preparation holds as many mappings as the binding budget admits is built', async () => {
  const fixture = equationCase();
  fixture.preparation.mapping = unknownMappings(200000);
  assert.equal((await bound(fixture)).originalFieldBindings.rejected.length, 200000);
});

for (const [name, alias] of [['after 5000 zeros', `${'0'.repeat(5000)}7`], ['with a sign', '+7'], ['between spaces', ' 7 ']]) {
  test(`a second bookmark end that writes the identifier ${name} makes the pair ambiguous`, async () => {
    const report = (await bound(equationCase(`<w:p>${START}${MATH}${END}<w:bookmarkEnd w:id="${alias}"/></w:p>`))).originalFieldBindings;
    assert.deepEqual(report.bindings, []);
    assert.equal(report.rejected[0].reason, 'bookmark-pair-not-unique');
  });
}

test('an unrelated bookmark with a huge identifier does not disturb a valid binding', async () => {
  const extra = `<w:bookmarkStart w:id="${'9'.repeat(5000)}" w:name="unrelated"/>`;
  const report = (await bound(equationCase(`<w:p>${extra}${START}${MATH}${END}</w:p>`))).originalFieldBindings;
  assert.equal(report.bindings.length, 1);
  assert.deepEqual(report.rejected, []);
});

for (const [name, start, end] of [
  ['of another namespace beside Word attributes of other values',
    `<w:bookmarkStart xmlns:x="urn:other" x:id="7" w:id="8" x:name="${NAME}" w:name="other"/>`, '<w:bookmarkEnd xmlns:x="urn:other" x:id="7" w:id="9"/>'],
  ['of another namespace alone', `<w:bookmarkStart xmlns:x="urn:other" x:id="7" x:name="${NAME}"/>`, '<w:bookmarkEnd xmlns:x="urn:other" x:id="7"/>'],
  ['without a namespace', `<w:bookmarkStart id="7" name="${NAME}"/>`, '<w:bookmarkEnd id="7"/>'],
  ['with an identifier of another namespace on the start', START.replace('/>', ' xmlns:x="urn:other" x:id="8"/>'), END],
  ['with an identifier of another namespace on the end', START, END.replace('/>', ' xmlns:x="urn:other" x:id="8"/>')],
]) {
  test(`bookmark attributes ${name} prove no binding`, async () => {
    const fixture = equationCase(`<w:p>${start}${MATH}${end}</w:p>`), before = await unbound(fixture), graph = await bound(fixture);
    assertNothingBound(graph.originalFieldBindings);
    assert.deepEqual(graph.objects, before.objects);
  });
}

test('bookmark attributes in the strict Word namespace bind', async () => {
  const body = `<s:p xmlns:s="http://purl.oclc.org/ooxml/wordprocessingml/main"><s:bookmarkStart s:id="7" s:name="${NAME}"/>${MATH}<s:bookmarkEnd s:id="7"/></s:p>`;
  const report = (await bound(equationCase(body))).originalFieldBindings;
  assert.equal(report.bindings.length, 1);
  assert.deepEqual(report.rejected, []);
});

test('an original EQ field that the conversion deleted is restored at its empty bookmark, between the runs around it', async () => {
  const fixture = emptyRangeCase(), { bytes, field } = fixture;
  const before = objectsOf(await unbound(fixture), 'paragraph')[0].childIds;
  const graph = await bound(fixture), report = graph.originalFieldBindings;
  assert.equal(report.bindings.length, 1);
  assert.deepEqual(report.rejected, []);
  const [paragraph] = objectsOf(graph, 'paragraph'), object = graph.objects.find(item => item.attributes.normalizedFieldBinding);
  assert.deepEqual(paragraph.childIds, [before[0], object.sourceId, before[1]]);
  assert.equal(object.kind, 'field');
  assert.equal(object.attributes.disposition, 'represented');
  const reading = graph.representations.find(representation => representation.id === object.representationIds[0]);
  assert.equal(reading.text, field.equation.text);
  assert.equal(reading.provenance.normalizationBinding.instructionSha256, sha('d'));
  assert.equal(object.attributes.sourceXmlKind, 'reserialized-bookmark-range');
  const xml = (await sourceXmlOf(bytes, [object])).get(object);
  assert.match(xml, /bookmarkStart/);
  assert.match(xml, /bookmarkEnd/);
  assert.deepEqual(object.locator.originalField, field.locator);
});

test('a partial original EQ field keeps the responsibility for its place in the source', async () => {
  const fixture = emptyRangeCase(), { field } = fixture;
  Object.assign(field.equation, { status: 'partial', sourceCoverage: 'partial', diagnostics: [{ code: 'EQ_PATTERN_UNSUPPORTED' }] });
  delete field.equation.text;
  const graph = await bound(fixture);
  assert.equal(graph.originalFieldBindings.bindings.length, 1);
  const object = graph.objects.find(item => item.attributes.normalizedFieldBinding);
  assert.equal(object.attributes.disposition, 'unresolved');
  assert.deepEqual(object.representationIds, []);
  assert.equal(object.attributes.originalField.instruction, field.instruction);
  assert.ok(graph.issues.some(issue => issue.sourceId === object.sourceId && issue.knownLoss));
});

for (const [name, change] of [
  ['its instruction has another digest', { field: field => { field.instructionSha256 = sha('e'); } }],
  ['its field is of another kind', { field: field => { field.sourceKind = 'not-eq'; } }],
  ['its field has a cached result', { field: field => { field.separatorCp = 20; } }],
  ['its field is nested', { field: field => { field.depth = 1; } }],
  ['the range holds content', { body: `<w:p>${START}<w:r><w:t>kept</w:t></w:r>${END}</w:p>` }],
  ['the range lies inside another field', { body: '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>REF other</w:instrText></w:r>'
    + `${START}${END}<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>` }],
]) {
  test(`an empty range is not bound when ${name}`, async () => {
    const fixture = emptyRangeCase(change.body);
    change.field?.(fixture.field);
    const before = await unbound(fixture), graph = await bound(fixture);
    assertNothingBound(graph.originalFieldBindings);
    assert.deepEqual(graph.objects, before.objects);
  });
}

test('an empty range is not bound when its paragraph is out of the default reading', async () => {
  const fixture = emptyRangeCase(), graph = await unbound(fixture);
  objectsOf(graph, 'paragraph')[0].attributes.excludedFromDefault = true;
  const before = structuredClone(graph.objects), { report } = await bindTo(graph, fixture);
  assertNothingBound(report);
  assert.deepEqual(graph.objects, before);
});

test('empty ranges are filled in the order of the package, against the order of their mappings and of the original', async () => {
  const fixture = emptyRangesCase(2), original = objectsOf(await unbound(fixture), 'paragraph')[0].childIds;
  const graph = await bound(fixture), report = graph.originalFieldBindings;
  assert.equal(report.bindings.length, 2);
  assert.deepEqual(report.rejected, []);
  const byField = new Map(graph.objects.filter(object => object.attributes.normalizedFieldBinding)
    .map(object => [object.attributes.originalField.sourceId, object.sourceId]));
  assert.deepEqual(objectsOf(graph, 'paragraph')[0].childIds,
    [original[0], byField.get('legacy-field-0'), original[1], byField.get('legacy-field-1'), original[2]]);
  assert.equal(new Set(objectsOf(graph, 'field').map(object => object.route)).size, 2);
});

test('many empty ranges walk the objects of the graph twice and the children of their paragraph once', async () => {
  const fixture = emptyRangesCase(500), graph = await unbound(fixture), [paragraph] = objectsOf(graph, 'paragraph');
  const [objects, objectWalks] = counted(graph.objects), [children, childWalks] = counted(paragraph.childIds);
  paragraph.childIds = children;
  const { report } = await bindTo(graph, fixture, { objects });
  assert.equal(report.bindings.length, 500);
  assert.deepEqual(report.rejected, []);
  assert.equal(objectWalks.walks, 2);
  assert.equal(childWalks.walks, 1);
  assert.equal(paragraph.childIds.length, 1001);
});

for (const [name, change] of [
  ['its mapping is repeated', ({ preparation }) => { preparation.mapping.push(structuredClone(preparation.mapping[0])); }],
  ['two objects have the source id of a child of its paragraph', ({ graph, child }) => { graph.objects.push(structuredClone(child)); }],
  ['an object already has the source id of the field', ({ graph, child, preparation }) => {
    const digest = createHash('sha256').update(`${graph.source.sha256}:${preparation.mapping[0].fieldSourceId}`).digest('hex');
    graph.objects.push({ ...structuredClone(child), sourceId: `src-original-eq-${digest.slice(0, 24)}` });
  }],
  ['its paragraph names a child twice', ({ paragraph, child }) => { paragraph.childIds.unshift(child.sourceId); }],
  ['its paragraph names a child that is no object', ({ paragraph }) => { paragraph.childIds[0] = 'missing-source'; }],
  ['the children of its paragraph are out of order', ({ paragraph }) => { paragraph.childIds.reverse(); }],
  ['a child of its paragraph lies in the range', ({ paragraph, child }) => { child.locator.nodePath = [...paragraph.locator.nodePath, 1]; }],
]) {
  test(`an empty range is not bound when ${name}`, async () => {
    const fixture = emptyRangeCase(), graph = await unbound(fixture), [paragraph] = objectsOf(graph, 'paragraph');
    change({ ...fixture, graph, paragraph, child: graph.objects.find(object => object.sourceId === paragraph.childIds[0]) });
    const before = structuredClone(graph.objects), { report } = await bindTo(graph, fixture);
    assertNothingBound(report);
    assert.deepEqual(graph.objects, before);
  });
}

for (const [name, body, reason] of [
  ['inside a field that begins and ends in other paragraphs', '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>REF other</w:instrText></w:r></w:p>'
    + `<w:p>${START}${END}</w:p><w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>`, 'empty-range-inside-normalized-field'],
  ['that ends in another paragraph', `<w:p>${START}</w:p><w:p>${END}</w:p>`, 'bookmark-range-crosses-content-container'],
]) {
  test(`an empty range ${name} is not bound`, async () => {
    const fixture = emptyRangeCase(body), before = await unbound(fixture), graph = await bound(fixture), report = graph.originalFieldBindings;
    assert.deepEqual(report.bindings, []);
    assert.deepEqual(graph.objects, before.objects);
    assert.equal(report.rejected[0].reason, reason);
  });
}

test('a field that ends before an empty range does not hide an earlier field that encloses the range', async () => {
  const fixture = emptyRangeCase(), graph = await unbound(fixture), { part, nodePath: path } = objectsOf(graph, 'paragraph')[0].locator;
  for (const [number, end] of [10, 0].entries()) {
    graph.objects.push({ sourceId: `normalized-field-${number}`, kind: 'field', route: `body/fields/${number + 1}`,
      locator: { part, nodePath: [...path, 0, number] }, attributes: { sourceSpan: { end: { part, nodePath: [...path, end] } } } });
  }
  const before = structuredClone(graph.objects), { report } = await bindTo(graph, fixture);
  assert.deepEqual(report.bindings, []);
  assert.deepEqual(graph.objects, before);
  assert.equal(report.rejected[0].reason, 'empty-range-inside-normalized-field');
});

for (const [kind, maxBindingWork] of [['objects', 1000], ['fields', 3000]]) {
  test(`the work of indexing the ${kind} of a graph is paid before an empty range changes the graph`, async () => {
    const fixture = emptyRangeCase(), graph = await unbound(fixture), part = 'word/document.xml';
    for (let number = 0; number < 2000; number++) {
      graph.objects.push({ sourceId: `extra-${number}`, kind: kind === 'fields' ? 'field' : 'run', route: kind === 'fields' ? `body/fields/${number + 1}` : `extras/${number}`,
        locator: { part, nodePath: [99, number] }, attributes: { sourceSpan: { end: { part, nodePath: [99, number, 1] } } } });
    }
    const before = structuredClone(graph.objects), { report, representations } = await bindTo(graph, fixture, { limits: { maxBindingWork } });
    assert.deepEqual(report.bindings, []);
    assert.deepEqual(graph.objects, before);
    assert.deepEqual(representations, []);
    assert.equal(report.rejected[0].reason, 'binding-work-budget');
  });
}

for (const [nested, inside] of [[false, false], [true, false], [true, true]]) test(`段尾只剩字段分隔符时，书签${inside ? '仍在外层字段内' : '已在字段外'}，嵌套=${nested}`, async () => {
  const begin = '<w:fldChar w:fldCharType="begin"/><w:instrText>REF cached</w:instrText><w:fldChar w:fldCharType="separate"/>', end = '<w:fldChar w:fldCharType="end"/>';
  const f = emptyRangeCase(`<w:p><w:r>${begin.repeat(nested ? 2 : 1)}<w:t>FIRST</w:t></w:r></w:p>`
    + `<w:p><w:r>${end.repeat(nested && !inside ? 2 : 1)}</w:r>${START}${END}${inside ? `<w:r>${end}</w:r>` : ''}<w:r><w:t>AFTER</w:t></w:r></w:p>`);
  const graph = await bound(f), fragments = objectsOf(graph, 'field-fragment');
  assert.equal(fragments.length, nested ? 2 : 1);
  const innermost = objectsOf(graph, 'field').filter(o => o.attributes.sourceSpan).at(-1);
  for (const frag of fragments) {
    assert.deepEqual(frag.locator, innermost.attributes.sourceSpan.end);
    assert.equal(frag.attributes.delimiterFieldId, innermost.sourceId);
  }
  assert.equal(graph.originalFieldBindings.bindings.length, inside ? 0 : 1);
  if (inside) assert.equal(graph.originalFieldBindings.rejected[0].reason, 'empty-range-inside-normalized-field');
  else assert.deepEqual(objectsOf(graph, 'paragraph')[1].childIds, [fragments[0].sourceId,
    graph.objects.find(o => o.attributes.normalizedFieldBinding).sourceId, objectsOf(graph, 'text').at(-1).sourceId]);
});

test('a work budget that runs out after one binding leaves only complete objects in the graph', async () => {
  const graph = await bound(emptyRangesCase(2), { maxBindingWork: 30 }), report = graph.originalFieldBindings;
  assert.equal(report.bindings.length, 1);
  assert.equal(report.rejected[0].reason, 'binding-work-budget');
  assert.equal(report.unprocessedCount, 0);
  const created = graph.objects.filter(object => object.sourceId.startsWith('src-original-eq-'));
  assert.equal(created.length, 1);
  assert.ok(created[0].attributes.normalizedFieldBinding);
  assert.equal(objectsOf(graph, 'paragraph')[0].childIds.filter(id => id === created[0].sourceId).length, 1);
  assert.ok(graph.representations.some(representation => representation.sourceId === created[0].sourceId));
});

test('an empty range inside a direct top-level table cell paragraph is bound cleanly', async () => {
  const fixture = emptyRangeCase(`<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Cell </w:t></w:r>${START}${END}</w:p></w:tc></w:tr></w:tbl>`);
  const graph = await bound(fixture);
  assert.equal(graph.originalFieldBindings.bindings.length, 1);
  assert.deepEqual(graph.originalFieldBindings.rejected, []);
  const inserted = graph.objects.find(item => item.attributes.normalizedFieldBinding);
  assert.ok(inserted);
  const reading = graph.representations.find(rep => rep.id === inserted.representationIds[0]);
  assert.equal(reading.text, fixture.field.equation.text);
});
