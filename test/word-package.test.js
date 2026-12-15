import test from 'node:test';
import assert from 'node:assert/strict';
import { isWord, WordPackage, wordFailures } from '../dist/word/word-package.js';
import { readSourceXml } from '../dist/word/word-source-xml.js';
import { eachNode, nodePath, readXml, readXmlTree, serializeXmlFragment, XmlBudget } from '../dist/word/word-xml.js';
import { XlsxZip } from '../dist/xlsx/xlsx-zip.js';
import { MC, W, buildGraph, buildLimits, docx, objectsOf, sourceXmlOf } from './word-docx-fixture.js';


const open = (bytes, limits = {}) => WordPackage.open(bytes, buildLimits(limits));

test('replayed formatting retains namespace bindings, occurrence paths, literal markup and XML budgets', async () => {
  const properties = '<w:rPr><w:color w:val="A&amp;B"/><w:sz w:val="24"/></w:rPr>';
  const xml = '<w:root xmlns:w="urn:one"><a>' + properties.repeat(3) + '</a><b xmlns:w="urn:two">'
    + properties.repeat(2) + '</b><c>' + properties + 'tail<![CDATA[' + properties + ']]><!--' + properties
    + '--><?example ' + properties + '?> \r\n' + properties + '</c></w:root>';
  async function parse(text, cache, step, maxNodes = 500) {
    const bytes = Buffer.from(text);
    async function* pieces() { for (let i = 0; i < bytes.length; i += step) yield bytes.subarray(i, i + step); }
    const budget = new XmlBudget(wordFailures, maxNodes, 12, 8192);
    let root;
    await readXml(pieces(), budget, { open: () => 'keep', element: node => { root = node; } }, undefined, undefined, cache);
    const paths = [];
    eachNode(root, n => paths.push([nodePath(n), n.ns, n.qname, n.text, n.tail]));
    return { paths, xml: serializeXmlFragment(root), nodes: budget.nodes };
  }
  const reference = await parse(xml, false, 8192);
  for (const step of [8192, 153, 17, 1]) assert.deepEqual(await parse(xml, true, step), reference);
  await assert.rejects(parse(xml, true, 8192, reference.nodes - 1), { code: 'DOCUMENT_TOO_LARGE' });
  await assert.rejects(parse(xml.replace('</c>', '<bad open="' + properties + '"/> </c>'), true, 8192), { code: 'DOCUMENT_CORRUPT' });
});

async function readTrees(bytes, limits) {
  const pkg = await open(bytes, limits), trees = new Map();
  for (const part of pkg.parts) if (pkg.isXml(part.name)) trees.set(part.name, await pkg.tree(part.name));
  return { pkg, trees };
}

async function mainTree(bytes) {
  const pkg = await open(bytes);
  return pkg.tree(pkg.main);
}

function parseXml(text) {
  const { maxXmlNodes, maxXmlDepth, maxXmlTextChars } = buildLimits();
  const source = (async function* () { yield Buffer.from(text); })();
  return readXmlTree(source, new XmlBudget(wordFailures, maxXmlNodes, maxXmlDepth, maxXmlTextChars));
}

const innerText = node => node.text + node.children.map(child => innerText(child) + child.tail).join('');

function elements(root) {
  const nodes = [];
  eachNode(root, node => nodes.push(node));
  return nodes;
}

function qualifiedAttr(node, namespace, name) {
  for (let at = 0; at < node.attrs.length; at += 2) {
    const [prefix, local] = node.attrs[at].split(':');
    if (local === name && node.scope.get(prefix) === namespace) return node.attrs[at + 1];
  }
  return undefined;
}

const SCOPED = `<w:document xmlns:w="${W}" xmlns:q="urn:outer" xmlns:mc="${MC}"><w:body><w:p><q:outer><q:inner xmlns:q="urn:inner" mc:Ignorable="q">`
  + '<q:leaf/></q:inner><q:sibling xmlns:q="urn:outer"/><q:clear xmlns="urn:default"><q:empty xmlns=""/></q:clear></q:outer></w:p></w:body></w:document>';
const OUTER_SCOPE = { w: W, q: 'urn:outer', mc: MC };

test('each element of each XML part has the path of its child positions, whatever the name of its part', async () => {
  const bytes = docx('<x:p><x:r><x:t>A</x:t><x:t>B</x:t></x:r></x:p><x:p/>', { main: 'docs/main.payload',
    extra: { 'docs/custom.payload': '<a><b/><b><c/></b></a>' }, contentTypes: { 'docs/custom.payload': 'application/xml' } });
  const { pkg, trees } = await readTrees(bytes);
  assert.deepEqual([...trees.keys()], ['[Content_Types].xml', '_rels/.rels', 'docs/main.payload', 'docs/custom.payload']);
  const visit = (node, path) => {
    assert.deepEqual(nodePath(node), path);
    for (const [ordinal, child] of node.children.entries()) visit(child, [...path, ordinal]);
  };
  for (const root of trees.values()) visit(root, []);
  const root = trees.get(pkg.main), leaf = root.children[0].children[0].children[0].children[1];
  assert.deepEqual(nodePath(root), []);
  nodePath(leaf).push(999);
  assert.deepEqual(nodePath(leaf), [0, 0, 0, 1]);
});

test('each element holds the namespace bindings in force at it, and its XML evidence keeps them', async () => {
  const bytes = docx('', { rawDocument: SCOPED });
  const nodes = elements(await mainTree(bytes)), [root, body, paragraph, outer, inner, leaf, sibling, clear] = nodes;
  const innerScope = { ...OUTER_SCOPE, q: 'urn:inner' };
  assert.deepEqual(nodes.slice(0, 8).map(node => Object.fromEntries(node.scope)),
    [OUTER_SCOPE, OUTER_SCOPE, OUTER_SCOPE, OUTER_SCOPE, innerScope, innerScope, OUTER_SCOPE, { ...OUTER_SCOPE, '': 'urn:default' }]);
  for (const node of [body, paragraph, outer, sibling]) assert.deepEqual(node.scope, root.scope);
  assert.deepEqual(leaf.scope, inner.scope);
  assert.equal(inner.scope.get('q'), 'urn:inner');
  assert.equal(clear.scope.get(''), 'urn:default');
  const [unresolved] = objectsOf(await buildGraph(bytes), 'unresolved');
  assert.deepEqual(unresolved.locator.nodePath, nodePath(outer));
  assert.equal(unresolved.attributes.sourceXmlKind, 'reserialized-fragment');
  const evidence = await parseXml((await sourceXmlOf(bytes, [unresolved])).get(unresolved));
  assert.equal(evidence.children[0].scope.get('q'), 'urn:inner');
  assert.equal(evidence.children[0].children[0].scope.get('q'), 'urn:inner');
  assert.equal(evidence.children[1].scope.get('q'), 'urn:outer');
  assert.equal(qualifiedAttr(evidence.children[0], MC, 'Ignorable'), 'q');
});

test('an element that takes the default namespace back binds the empty prefix to no namespace',
  async () => {
    const empty = elements(await mainTree(docx('', { rawDocument: SCOPED }))).at(-1);
    assert.equal(empty.qname, 'q:empty');
    assert.deepEqual(Object.fromEntries(empty.scope), { ...OUTER_SCOPE, '': '' });
    assert.equal(empty.scope.get(''), '');
  });

test('the namespace bindings of an element cannot be changed',
  async () => {
    const inner = elements(await mainTree(docx('', { rawDocument: SCOPED })))[4];
    assert.equal(inner.qname, 'q:inner');
    assert.throws(() => inner.scope.set('q', 'urn:changed'), TypeError);
  });

test('an XML part is read in bounded pieces and never as a whole member', async t => {
  const text = Array.from({ length: 60000 }, (_, index) => `字${String(index).padStart(5, '0')}`).join('');
  const bytes = docx(`<x:p><x:r><x:t>${text}</x:t></x:r></x:p>`, { main: 'docs/main.payload' });
  const readMember = XlsxZip.prototype.read, pieces = [];
  t.mock.method(XlsxZip.prototype, 'read', async function* (name, maxBytes) {
    for await (const piece of readMember.call(this, name, maxBytes)) {
      pieces.push(piece.length);
      yield piece;
    }
  });
  t.mock.method(XlsxZip.prototype, 'readSync', () => assert.fail('An XML part was read as a whole member.'));
  const read = innerText(await mainTree(bytes));
  assert.equal(read.length, text.length);
  assert.ok(read === text);
  assert.ok(pieces.every(size => size <= 64 * 1024));
  assert.ok(pieces.length > 5);
});

for (const [limits, label] of [[{ maxNestingDepth: 3 }, 'depth'], [{ maxXmlNodes: 3 }, 'node'], [{ maxXmlTextChars: 3 }, 'text node']]) {
  test(`XML beyond the ${label} budget is refused while the parts of a package are read`, async () => {
    await assert.rejects(readTrees(docx('<x:p><x:r><x:t>1234</x:t></x:r></x:p>'), limits),
      { code: 'DOCUMENT_TOO_LARGE', message: new RegExp(`Word XML ${label}.*budget exceeded`) });
  });
}

test('重读同一已验 XML 部件不再次消耗整包节点预算', async () => {
  const bytes = docx('<x:p><x:r><x:t>值</x:t></x:r></x:p>'), measure = await open(bytes);
  await measure.tree(measure.main);
  const pkg = await open(bytes, { maxXmlNodes: measure.budget.nodes });
  const first = await pkg.tree(pkg.main);
  let count = 0;
  await pkg.stream(pkg.main, { open: () => 'keep', element: node => { count = elements(node).length; } });
  assert.equal(count, elements(first).length);
  assert.equal(pkg.budget.nodes, measure.budget.nodes);
});

test('a part that declares a document type and entities is refused', async () => {
  const bytes = docx('', { main: 'docs/main.payload', rawDocument: `<!DOCTYPE doc [<!ENTITY secret "expanded">]><w:document xmlns:w="${W}">`
    + '<w:body><w:p><w:r><w:t>&secret;</w:t></w:r></w:p></w:body></w:document>' });
  await assert.rejects(readTrees(bytes), { code: 'DOCUMENT_CORRUPT', message: /DTD/ });
});

test('story blocks are handed over one at a time at their places in the document and none of them is kept', async () => {
  const paragraph = '<x:p><x:pPr><x:spacing/><x:ind/><x:rPr><x:b/><x:i/></x:rPr></x:pPr><x:r><x:rPr><x:color/><x:sz/></x:rPr><x:t>text</x:t></x:r></x:p>';
  const count = 1000, pkg = await open(docx(paragraph.repeat(count)));
  let root, body, last, ordinal = 0;
  await pkg.stream(pkg.main, {
    open(node) {
      if (!node.parent) root = node;
      else if (node.parent === root && isWord(node, 'body')) body = node;
      else return 'keep';
      return 'stream';
    },
    element(node) {
      assert.deepEqual(nodePath(node), [0, ordinal++]);
      last = node;
    },
  });
  assert.equal(ordinal, count);
  assert.deepEqual(nodePath(last.children[1].children[1]), [0, count - 1, 1, 1]);
  assert.deepEqual([root.children.length, body.children.length], [0, 0]);
});

test('comments and processing instructions are dropped and the text around them stays together', async () => {
  const bytes = docx('<x:p><x:r><x:t>甲<!--comment-->乙<?source data?>丙</x:t></x:r><!--paragraph comment--><?other data?><x:r><x:t>丁</x:t></x:r></x:p>');
  const [paragraph] = (await mainTree(bytes)).children[0].children;
  assert.equal(paragraph.children.length, 2);
  assert.equal(innerText(paragraph), '甲乙丙丁');
  assert.deepEqual(nodePath(paragraph.children[1].children[0]), [0, 0, 1, 0]);
});

for (const [groups, maxXmlTextChars] of [[8000, 32768], [20000, 65536]]) {
  test(`text of ${groups * 5} characters after an end tag is measured against a text budget of ${maxXmlTextChars}`, async () => {
    const tail = Array.from({ length: groups }, (_, index) => String(index).padStart(5, '0')).join('');
    await assert.rejects(readTrees(docx(`<x:p><x:r/>${tail}<x:r/></x:p>`), { maxXmlTextChars }), { code: 'DOCUMENT_TOO_LARGE',
      message: `Word XML text node budget exceeded (actual=${tail.length} characters; limit=${maxXmlTextChars} characters).` });
  });
}

test('a text node of more than ten mebibytes is read whole under the default text budget', async () => {
  const text = Array.from({ length: 660000 }, (_, index) => index.toString(16).padStart(16, '0')).join('');
  assert.ok(text.length > 10 * 1024 ** 2 && text.length < 16 * 1024 ** 2);
  const root = await mainTree(docx(`<x:p><x:r><x:t>${text}</x:t></x:r></x:p>`)), read = root.children[0].children[0].children[0].children[0].text;
  assert.equal(read.length, text.length);
  assert.ok(read === text);
});

test('nesting one level beyond the default depth budget is refused at that level', async () => {
  await assert.rejects(readTrees(docx('<x:p>'.repeat(3000) + '</x:p>'.repeat(3000))),
    { code: 'DOCUMENT_TOO_LARGE', message: 'Word XML depth budget exceeded (actual=257 levels; limit=256 levels).' });
});

test('多个 XML 片段的预算按 UTF-8 总字节计算，而非 UTF-16 长度', async () => {
  const bytes = docx('<x:p><x:r><x:t>书😀</x:t></x:r></x:p><x:p><x:r><x:t>证据</x:t></x:r></x:p>');
  const owners = objectsOf(await buildGraph(bytes), 'paragraph');
  const evidence = await sourceXmlOf(bytes, owners), total = [...evidence.values()].reduce((sum, s) => sum + Buffer.byteLength(s), 0);
  assert.ok([...evidence.values()].reduce((sum, s) => sum + s.length, 0) < total);
  assert.deepEqual(await readSourceXml(await open(bytes), owners, total), evidence);
  await assert.rejects(readSourceXml(await open(bytes), owners, total - 1), { code: 'DOCUMENT_TOO_LARGE', stage: 'export' });
});

for (const separate of [true, false]) {
  test(`the XML evidence of late fields ${separate ? 'in paragraphs of their own' : 'in one run'} is read in one pass over their part`, async () => {
    const prefixCount = 2000, fieldCount = 200;
    const fields = Array.from({ length: fieldCount }, (_, index) => '<x:fldChar x:fldCharType="begin"/>'
      + `<x:instrText xmlns:q="urn:field-${index}" q:kind="q:token">REF f${index}</x:instrText><x:fldChar x:fldCharType="separate"/>`
      + `<x:t>v${index}</x:t><x:fldChar x:fldCharType="end"/><x:t>outside${index}</x:t>`);
    const bytes = docx('<x:p/>'.repeat(prefixCount) + (separate ? fields.map(field => `<x:p><x:r>${field}</x:r></x:p>`).join('') : `<x:p><x:r>${fields.join('')}</x:r></x:p>`));
    const values = objectsOf(await buildGraph(bytes), 'field');
    assert.equal(values.length, fieldCount);
    const pkg = await open(bytes), before = pkg.budget.nodes, found = await readSourceXml(pkg, values);
    assert.ok(pkg.budget.nodes - before <= elements(await mainTree(bytes)).length);
    for (const [index, object] of values.entries()) {
      assert.equal(object.attributes.sourceXmlKind, 'reserialized-field-span');
      const fragment = await parseXml(found.get(object)), [, instruction, , saved] = fragment.children;
      assert.deepEqual([fragment.ns, fragment.local], [W, 'r']);
      assert.deepEqual(fragment.children.map(node => node.local), ['fldChar', 'instrText', 'fldChar', 't', 'fldChar']);
      assert.equal(instruction.text, `REF f${index}`);
      assert.equal(instruction.scope.get('q'), `urn:field-${index}`);
      assert.equal(qualifiedAttr(instruction, `urn:field-${index}`, 'kind'), 'q:token');
      assert.equal(saved.text, `v${index}`);
      const paragraph = separate ? prefixCount + index : prefixCount, first = separate ? 0 : index * 6, span = object.attributes.sourceSpan;
      assert.deepEqual(span.start.nodePath, [0, paragraph, 0, first]);
      assert.deepEqual(span.end.nodePath, [0, paragraph, 0, first + 4]);
    }
  });
}
