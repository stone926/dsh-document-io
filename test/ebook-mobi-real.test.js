import test from 'node:test';
import assert from 'node:assert/strict';
import { readFile, writeFile, mkdtemp, rm } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import { registerHooks } from 'node:module';
import { decodeMobiText } from '../dist/ebook/ebook-mobi.js';
import { Kf8Text } from '../dist/ebook/ebook-kf8-text.js';
import { parseEbook } from '../dist/ebook/ebook-parser.js';
import { DEFAULTS } from '../dist/document-service.js';
import { mobiFixture } from './ebook-fixtures.js';

const limits = { entries: 20_000, expanded: 256 << 20, depth: 256, objects: 1_000_000, xml: 16 << 20 };
function kf8Fixture({ compression = 1, length = 'main', flows, splitAt, svg = '',
  main = '<html><body><p>First, middle and final text.</p></body></html>', css = 'p { color: black; }', ...options } = {}) {
  const text = main + css + svg;
  const fixture = mobiFixture({ html: text, version: 8, compression, declaredLength: length === 'main' ? Buffer.byteLength(main) : Buffer.byteLength(text), ...options });
  const count = fixture.readUInt16BE(76);
  const offsets = Array.from({ length: count }, (_, i) => fixture.readUInt32BE(78 + i * 8));
  const records = offsets.map((offset, i) => Buffer.from(fixture.subarray(offset, offsets[i + 1] ?? fixture.length)));
  const mainEnd = Buffer.byteLength(main), cssEnd = mainEnd + Buffer.byteLength(css);
  const ranges = flows ?? [[0, mainEnd], [mainEnd, cssEnd], ...(svg ? [[cssEnd, Buffer.byteLength(text)]] : [])];
  if (splitAt !== undefined) {
    assert.equal(compression, 1);
    records.splice(1, 1, records[1].subarray(0, splitAt), records[1].subarray(splitAt));
    records[0].writeUInt16BE(2, 8);
  }
  const fdst = Buffer.alloc(12 + ranges.length * 8);
  fdst.write('FDST'); fdst.writeUInt32BE(12, 4); fdst.writeUInt32BE(ranges.length, 8);
  for (const [i, [start, end]] of ranges.entries()) { fdst.writeUInt32BE(start, 12 + i * 8); fdst.writeUInt32BE(end, 16 + i * 8); }
  records[0].writeUInt32BE(records.length, 192); records[0].writeUInt32BE(ranges.length, 196); records.push(fdst);
  const pdb = Buffer.alloc(78 + records.length * 8 + 2); fixture.copy(pdb, 0, 0, 78); pdb.writeUInt16BE(records.length, 76);
  let offset = pdb.length;
  for (const [i, record] of records.entries()) { pdb.writeUInt32BE(offset, 78 + i * 8); offset += record.length; }
  return { bytes: Buffer.concat([pdb, ...records]), main, text, fdst: offset - fdst.length, header: pdb.length };
}

test('KF8 verifies both textLength conventions against all FDST flows and retains CSS bytes', () => {
  for (const compression of [1, 2, 17480]) for (const length of ['main', 'all']) {
    const fixture = kf8Fixture({ compression, length });
    const verified = decodeMobiText(fixture.bytes, limits);
    assert.equal(verified.total, Buffer.byteLength(fixture.text));
    assert.equal(Buffer.concat(verified.records).toString(), fixture.text);
  }
});

test('KF8 rejects unknown length, gaps, overlaps, missing bytes, extra bytes and inconsistent FDST counts', () => {
  const original = kf8Fixture(), main = Buffer.byteLength(original.main), all = Buffer.byteLength(original.text);
  for (const flows of [[[0, main], [main + 1, all]], [[0, main], [main - 1, all]], [[0, main], [main, all + 1]], [[0, main], [main, all - 1]], [[0, main], [main, main]]]) {
    assert.throws(() => decodeMobiText(kf8Fixture({ flows }).bytes, limits), { code: 'DOCUMENT_CORRUPT' });
  }
  for (const change of [
    f => f.bytes.writeUInt32BE(main - 1, f.header + 4),
    f => f.bytes.writeUInt32BE(3, f.header + 196),
    f => f.bytes.writeUInt32BE(1, f.header + 192),
    f => f.bytes.writeUInt32BE(0xffffffff, f.fdst + 8),
    f => f.bytes.write('NOPE', f.fdst),
  ]) { const fixture = kf8Fixture(); change(fixture); assert.throws(() => decodeMobiText(fixture.bytes, limits), { code: 'DOCUMENT_CORRUPT' }); }
});

test('KF8 validates complete flow budget even when declared main flow fits', () => {
  const fixture = kf8Fixture();
  assert.throws(() => decodeMobiText(fixture.bytes, { ...limits, expanded: Buffer.byteLength(fixture.main) }), { code: 'DOCUMENT_TOO_LARGE' });
});

test('KF8 Unicode chapters, CSS, SVG and byte positions use verified records with a public-only spine', async () => {
  const prefix = '<html><body>', tail = '</body></html>', fragmentPrefix = '<p>前😀';
  const link = `kindle:pos:fid:0000:off:${Buffer.byteLength(fragmentPrefix).toString(32)}`;
  const fragment = `${fragmentPrefix}<a aid="target" href="${link}">Read target</a><span aid="toc-only">Contents only</span></p>`;
  const tocLink = `kindle:pos:fid:0000:off:${Buffer.byteLength(fragment.slice(0, fragment.indexOf('<span'))).toString(32)}`;
  const toc = [{ label: 'Parent', href: link, children: [{ label: 'Child', href: tocLink }] }];
  const css = 'p { color: red; }', svg = '<svg xmlns="http://www.w3.org/2000/svg"><text>图</text></svg>';
  const main = prefix + tail + fragment;
  const splitAt = Buffer.from(main).indexOf(Buffer.from('😀')) + 2;
  const fixture = kf8Fixture({ main, css, svg, splitAt });
  const spine = [{ id: '0', length: Buffer.byteLength(main),
    skel: { offset: 0, length: Buffer.byteLength(prefix + tail), numFrag: 1 },
    frags: [{ index: 0, insertOffset: Buffer.byteLength(prefix), offset: 0, length: Buffer.byteLength(fragment) }] }];
  const publicUri = 'data:text/javascript,' + encodeURIComponent(`export function initMobiFile() { throw Error('unexpected factory') };
export async function initKf8File() { return Object.freeze({getSpine: () => ${JSON.stringify(spine)}, getMetadata: () => ({title: 'Raw KF8'}), getToc: () => ${JSON.stringify(toc)}}) }`);
  const hook = registerHooks({ resolve(specifier, context, next) {
    if (specifier === '@lingo-reader/mobi-parser' && context.parentURL?.endsWith('ebook-mobi.js?public-spine-test')) {
      return { url: publicUri, shortCircuit: true };
    }
    return next(specifier, context);
  } });
  try {
    const { parseMobi } = await import('../dist/ebook/ebook-mobi.js?public-spine-test');
    const picture = { source: 'kindle:flow:0002?mime=image/svg+xml' };
    const document = { metadata: {}, pictures: [picture] };
    const sections = [];
    await parseMobi(fixture.bytes, 'azw3', { lim: limits, document, section(id, href, html, { stylesheet }) {
      sections.push({ id, href, html, css: stylesheet('kindle:flow:0001?mime=text/css') });
      return { links: [{ href: link }] };
    } }, 'unused');
    assert.deepEqual(sections, [{ id: 'kf8-0', href: 'kindle:section:0', html: prefix + fragment + tail, css }]);
    assert.deepEqual(document.metadata, { title: 'Raw KF8' });
    assert.equal(picture.inlineSvg, svg);
    assert.deepEqual(document.navigation.map(({ text, depth, href }) => [text, depth, href]), [['Parent', 1, link], ['Child', 2, tocLink]]);
    assert.deepEqual(document.linkTargets[tocLink], { href: 'kindle:section:0', attribute: 'aid', value: 'toc-only' });
    assert.deepEqual(document.linkTargets[link], { href: 'kindle:section:0', attribute: 'aid', value: 'target' });
  } finally { hook.deregister(); }
});

test('KF8 inserts fragments in index order and refuses excerpt boundaries outside flow zero', () => {
  const raw = Buffer.from('abcdXY');
  const text = new Kf8Text([raw.subarray(0, 2), raw.subarray(2, 5), raw.subarray(5)]);
  const fragments = new Map();
  const chapter = { id: '0', length: raw.length, skel: { offset: 0, length: 4, numFrag: 2 }, frags: [
    { index: 4, insertOffset: 3, offset: 0, length: 1 }, { index: 9, insertOffset: 1, offset: 1, length: 1 },
  ] };
  assert.equal(text.chapter(chapter, 6, 8, 2, fragments).toString(), 'aYbcXd');
  assert.deepEqual([...fragments], [[4, { section: '0', start: 4, length: 1 }], [9, { section: '0', start: 5, length: 1 }]]);
  assert.throws(() => text.chapter(chapter, 5, 8, 2, new Map()), { code: 'DOCUMENT_CORRUPT' });
  assert.throws(() => text.chapter(chapter, 6, 5, 2, new Map()), { code: 'DOCUMENT_TOO_LARGE' });
  assert.throws(() => text.range(2, 7), { code: 'DOCUMENT_CORRUPT' });
});

function multiRecordMobi(parts) {
  const fixture = mobiFixture({ html: Buffer.concat(parts).toString('latin1'), exth: false });
  const count = fixture.readUInt16BE(76);
  const offsets = Array.from({ length: count }, (_, index) => fixture.readUInt32BE(78 + index * 8));
  const header = Buffer.from(fixture.subarray(offsets[0], offsets[1]));
  const total = parts.reduce((sum, part) => sum + part.length, 0);
  header.writeUInt32BE(total, 4); header.writeUInt16BE(parts.length, 8);
  const records = [header, ...parts];
  const pdb = Buffer.alloc(78 + records.length * 8 + 2); fixture.copy(pdb, 0, 0, 78); pdb.writeUInt16BE(records.length, 76);
  let offset = pdb.length;
  for (const [index, record] of records.entries()) { pdb.writeUInt32BE(offset, 78 + index * 8); offset += record.length; }
  return Buffer.concat([pdb, ...records]);
}

test('UTF-8 text is verified across record boundaries: a split character is whole, a broken one is refused', async t => {
  const resources = await mkdtemp(join(tmpdir(), 'mobi-records-')); t.after(() => rm(resources, { recursive: true, force: true }));
  const html = Buffer.from('<html><body><p>前半 正文😀 后半</p></body></html>');
  for (let at = 1; at < html.length; at++) {
    const bytes = multiRecordMobi([html.subarray(0, at), html.subarray(at)]);
    const verified = decodeMobiText(bytes, limits);
    assert.equal(verified.records.length, 2);
    assert.equal(Buffer.concat(verified.records).toString(), html.toString());
  }
  const emoji = html.indexOf(Buffer.from('😀'));
  const source = join(resources, 'split.mobi');
  await (await import('node:fs/promises')).writeFile(source, multiRecordMobi([html.subarray(0, emoji + 2), html.subarray(emoji + 2)]));
  assert.match((await parseEbook(source, 'mobi', DEFAULTS, resources)).view, /前半 正文😀 后半/);
  const broken = [
    [html.subarray(0, emoji + 2), html.subarray(emoji + 3)],
    [html.subarray(0, emoji), html.subarray(emoji + 1)],
    [html.subarray(0, emoji + 1)],
    [Buffer.concat([html.subarray(0, emoji), Buffer.from([0xff])]), html.subarray(emoji)],
  ];
  for (const [index, parts] of broken.entries()) {
    const file = join(resources, `broken-${index}.mobi`);
    await (await import('node:fs/promises')).writeFile(file, multiRecordMobi(parts));
    await assert.rejects(parseEbook(file, 'mobi', DEFAULTS, resources), {
      code: 'DOCUMENT_CORRUPT', message: /Invalid UTF-8/,
      details: { backend: 'node-ebook', source: 'decompressed MOBI text', encoding: 'utf-8', byteOffset: emoji },
    });
  }
});

test('MOBI6 still rejects declared lengths that discard or invent tail bytes', () => {
  for (const declaredLength of [1, 999]) assert.throws(() => decodeMobiText(mobiFixture({ declaredLength }), limits), { code: 'DOCUMENT_CORRUPT' });
});

test('optional private Kindle corpus preserves chapter count and reading probes', async t => {
  const manifest = process.env.DOCIO_KINDLE_CORPUS;
  if (!manifest) { t.skip('Set DOCIO_KINDLE_CORPUS to a private corpus manifest.'); return; }
  const { files } = JSON.parse(await readFile(manifest, 'utf8'));
  assert.ok(Array.isArray(files) && files.length > 0);
  const directory = await mkdtemp(join(tmpdir(), 'docio-private-kindle-'));
  t.after(() => rm(directory, { recursive: true, force: true }));
  for (const [i, file] of files.entries()) {
    const parsed = await parseEbook(file.source, file.format, DEFAULTS, join(directory, String(i)));
    assert.equal(parsed.document.sections.length, file.sections);
    assert.ok(file.probes.length >= 3);
    for (const probe of file.probes) {
      const section = parsed.document.sections[probe.section]; assert.ok(section);
      const blocks = new Set(section.blocks);
      const text = parsed.document.texts.filter(block => blocks.has(block.blockId)).map(block => block.text).join('\n');
      assert.ok(text.includes(probe.includes), `Missing reading probe at section ${probe.section}`);
    }
  }
});

test('a MOBI page-break trailer made of unaddressed empty anchors keeps its ordinal without a loss warning', async t => {
  const directory = await mkdtemp(join(tmpdir(), 'docio-mobi-trailer-'));
  t.after(() => rm(directory, { recursive: true, force: true }));
  const parse = async (id, tail) => {
    const source = join(directory, id + '.mobi');
    const html = '<html><body><p>Main</p><mbp:pagebreak/>' + tail + '</body></html>';
    await writeFile(source, mobiFixture({ html }));
    return parseEbook(source, 'mobi', DEFAULTS, join(directory, id));
  };
  const trailer = '<a ></a> <a></a>';
  const book = await parse('empty', trailer);
  assert.equal(book.document.sections.length, 2);
  assert.equal(book.document.sections[1].sourceHtml, trailer + '</body></html>');
  assert.equal(book.warnings.some(w => w.startsWith('EBOOK_EMPTY_SECTION:')), false);
  const addressed = await parse('named', '<a id="target"></a>');
  assert.ok(addressed.warnings.some(w => w.startsWith('EBOOK_EMPTY_SECTION:')));
  const interior = await parse('interior', trailer + '<mbp:pagebreak/><p>Last</p>');
  assert.ok(interior.document.sections[1].issueCodes.includes('EBOOK_EMPTY_SECTION'));
  assert.match(interior.view, /Last/);
});
