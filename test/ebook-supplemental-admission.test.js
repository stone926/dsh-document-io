import test from 'node:test';
import assert from 'node:assert/strict';
import { validateResult } from '../dist/validate-result.js';
import { DEFAULTS } from '../dist/document-service.js';

function checked(sections, navigation = []) {
  const document = { schema: 'ebook-document-v1', metadata: { title: 'Supplemental provenance' }, sections, navigation, pictures: [], tables: [], texts: [] };
  const artifacts = {
    'document.json': Buffer.from(JSON.stringify(document)),
    'view.txt': Buffer.from(sections.map(section => section.title).join('\n') + '\n'),
    'line-index.json': Buffer.from(JSON.stringify({ totalLines: sections.length, blocks: sections.map(section => ({
      blockId: `#/texts/${section.order - 1}`, startLine: section.order, endLine: section.order,
      locations: [{ section: section.order, href: section.href, coordinateSpace: section.supplemental ? 'ebook-linked-resource' : 'ebook-spine' }],
    })) })),
  };
  const metadata = { format: 'epub', parserFingerprint: 'supplemental-test', serializerVersion: 'ebook-test', locationKind: 'ebook-section',
    pageCount: null, sectionCount: sections.length, processing: 'complete', totalLines: sections.length, coverage: {}, warnings: [] };
  return () => validateResult('parse', metadata, artifacts, DEFAULTS, 'epub');
}
function section(order, href, overrides = {}) {
  return { order, id: `s${order}`, href, title: `Section ${order}`, blocks: [], anchors: [], links: [], formulas: [], sourceHtml: '<p>Source body</p>', ...overrides };
}
const link = href => ({ href, text: 'Linked resource' });
const supplemental = (order, href, from, reference, links = []) => section(order, href, { supplemental: true, linkedFrom: { href: from, reference }, links });

test('worker validation rejects supplemental cycles with no path from the spine or navigation', () => {
  const spine = section(1, 'OPS/spine.xhtml', { spineOrdinal: 1 });
  const a = supplemental(2, 'OPS/a.xhtml', 'OPS/b.xhtml', 'a.xhtml', [link('b.xhtml')]);
  const b = supplemental(3, 'OPS/b.xhtml', 'OPS/a.xhtml', 'b.xhtml', [link('a.xhtml')]);
  assert.throws(checked([spine, a, b]), { code: 'DOCUMENT_WORKER_PROTOCOL' });
  const self = supplemental(2, 'OPS/self.xhtml', 'OPS/self.xhtml', '#self', [link('#self')]);
  assert.throws(checked([spine, self]), { code: 'DOCUMENT_WORKER_PROTOCOL' });
});

test('worker validation admits supplemental chains rooted in spine and navigation evidence', () => {
  const spine = section(1, 'OPS/spine.xhtml', { spineOrdinal: 1, links: [link('a.xhtml')] });
  const a = supplemental(2, 'OPS/a.xhtml', 'OPS/spine.xhtml', 'a.xhtml', [link('b.xhtml')]);
  const b = supplemental(3, 'OPS/b.xhtml', 'OPS/a.xhtml', 'b.xhtml', [link('a.xhtml')]);
  assert.doesNotThrow(checked([spine, a, b]));
  const navRoot = supplemental(2, 'OPS/nav-extra.xhtml', 'OPS/toc.ncx', 'nav-extra.xhtml', [link('b.xhtml')]);
  const navChild = supplemental(3, 'OPS/b.xhtml', 'OPS/nav-extra.xhtml', 'b.xhtml');
  assert.doesNotThrow(checked([section(1, spine.href, { spineOrdinal: 1 }), navRoot, navChild], [
    { sourceHref: 'OPS/toc.ncx', href: 'nav-extra.xhtml', text: 'Navigation supplement', depth: 1 },
  ]));
});
