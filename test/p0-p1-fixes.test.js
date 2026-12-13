import assert from 'node:assert/strict';
import { mkdir, readdir, readFile, rm, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import test from 'node:test';
import { strToU8, unzipSync, zipSync } from 'fflate';
import { Config, resolveConfig } from '../dist/config.js';
import { DocumentService } from '../dist/document-service.js';
import { resolveEbookTarget } from '../dist/ebook-parser.js';
import { readEbook } from '../dist/ebook-reader.js';
import { chineseInlineOrder } from '../dist/pdf-native-inline-order.js';
import { planOutline } from '../dist/presentation/outline.js';
import { ResourceRegistry } from '../dist/resource-registry.js';
import { projectWordReading, projectWordResource, wordResourceProjector } from '../dist/word-projector.js';
import { memorySource } from './core-facts-fixtures.js';
import { docx } from './word-docx-fixture.js';
import { workspaceTemporary } from './workspace-temporary.js';

const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const P14 = 'http://schemas.microsoft.com/office/powerpoint/2010/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG = 'http://schemas.openxmlformats.org/package/2006/relationships';
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const W15 = 'http://schemas.microsoft.com/office/word/2012/wordml';

test('P0-1: chineseInlineOrder never merges non-generated displaced spaces into overlapping spans', () => {
  // Mirrors the real failure pattern on 高考文言文.pdf page 135:
  // Source order: "答"(0) "案"(1) "："(2) "市"(3) "一"(4) "棺"(5) " "(6, non-generated displaced left) "终"(7)
  // Plus a generated space between index 2 and 3.
  const line = '答案： 市一棺 终';
  const mk = (text, left, obj, generated = false, width = 10) => ({
    text,
    generated,
    unicodeMapError: false,
    textObjectIndex: obj,
    horizontalBaseline: 100,
    fontSize: 12,
    bbox: [left, 90, left + width, 102],
  });
  const chars = [
    mk('答', 10, 1),
    mk('案', 20, 1),
    mk('：', 30, 1),
    mk(' ', 40, 1, true, 2),   // generated space at index 3
    mk('市', 50, 2),
    mk('一', 60, 2),
    mk('棺', 70, 2),
    mk(' ', 43, 3, false, 4),  // real non-generated space displaced between '：' and '市'
    mk('终', 80, 2),
  ];
  const spans = chineseInlineOrder(line, chars);
  assert.ok(spans && spans.length > 0);
  // Must pass verifyInlineOrder invariant: strictly non-overlapping, start < end, only spaces outside spans
  const sorted = [...spans].sort((a, b) => a[0] - b[0]);
  let offset = 0;
  for (const [start, end] of sorted) {
    assert.ok(start < end, `empty span [${start}, ${end}]`);
    assert.ok(start >= offset, `overlapping span [${start}, ${end}] after ${offset}`);
    assert.match(line.slice(offset, start), /^ *$/);
    offset = end;
  }
  assert.match(line.slice(offset), /^ *$/);
});

test('P0-2: PPTX filters single default whole-deck section while keeping meaningful sections', async t => {
  const buildDeck = (sectionName) => Buffer.from(zipSync({
    '[Content_Types].xml': strToU8(`<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/slides/slide2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
</Types>`),
    '_rels/.rels': strToU8(`<Relationships xmlns="${PKG}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="ppt/presentation.xml"/></Relationships>`),
    'ppt/_rels/presentation.xml.rels': strToU8(`<Relationships xmlns="${PKG}">
      <Relationship Id="rId1" Type="${R}/slide" Target="slides/slide1.xml"/>
      <Relationship Id="rId2" Type="${R}/slide" Target="slides/slide2.xml"/>
    </Relationships>`),
    'ppt/presentation.xml': strToU8(`<p:presentation xmlns:a="${A}" xmlns:r="${R}" xmlns:p="${P}">
      <p:sldIdLst><p:sldId id="256" r:id="rId1"/><p:sldId id="257" r:id="rId2"/></p:sldIdLst>
      <p:sldSz cx="9144000" cy="6858000"/>
      <p:extLst><p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}">
        <p14:sectionLst xmlns:p14="${P14}">
          <p14:section name="${sectionName}" id="{S1}"><p14:sldIdLst><p14:sldId id="256"/><p14:sldId id="257"/></p14:sldIdLst></p14:section>
        </p14:sectionLst>
      </p:ext></p:extLst>
    </p:presentation>`),
    'ppt/slides/slide1.xml': strToU8(`<p:sld xmlns:a="${A}" xmlns:p="${P}"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="T"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:p><a:r><a:t>One</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>`),
    'ppt/slides/slide2.xml': strToU8(`<p:sld xmlns:a="${A}" xmlns:p="${P}"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="T"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:p><a:r><a:t>Two</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>`),
  }));

  const workspace = await workspaceTemporary('dsh-p0-pptx-sec-');
  const service = new DocumentService({ resourceNamespace: 'p0-pptx-sec' }, { workspace });
  t.after(async () => {
    await service.close();
    await rm(workspace, { recursive: true, force: true });
  });

  const defaultSrc = memorySource('default-sec.pptx', buildDeck('默认节'));
  const r1 = await service.readResource({ source: defaultSrc, format: 'pptx', limit: 50 });
  const out1 = await planOutline(await service.readNavigation({ source: defaultSrc, format: 'pptx', resourceUri: r1.resourceUri }), { offset: 1, limit: 50, maxBytes: 16384 });
  assert.doesNotMatch(out1.lines.map(l => l.text).join('\n'), /默认节/);

  const namedSrc = memorySource('named-sec.pptx', buildDeck('Core Topics'));
  const r2 = await service.readResource({ source: namedSrc, format: 'pptx', limit: 50 });
  const out2 = await planOutline(await service.readNavigation({ source: namedSrc, format: 'pptx', resourceUri: r2.resourceUri }), { offset: 1, limit: 50, maxBytes: 16384 });
  assert.match(out2.lines.map(l => l.text).join('\n'), /Section: Core Topics \(slides 1-2\)/);
});

test('P1-1: Streaming Word index.txt and worker pre-projected index.txt match full-body projection byte-for-byte', async t => {
  const bodyXml = `
    <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Chapter 1 Overview</w:t></w:r></w:p>
    <w:p><w:r><w:t>Intro paragraph with comment.</w:t></w:r><w:r><w:commentReference w:id="1"/></w:r></w:p>
    <w:tbl><w:tr><w:tc><w:p><w:r><w:t>ColA</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>ColB</w:t></w:r></w:p></w:tc></w:tr>
      <w:tr><w:tc><w:p><w:r><w:t>V1</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>V2</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
    <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Chapter 2 Details</w:t></w:r></w:p>
    <w:p><w:r><w:t>Second section body text.</w:t></w:r></w:p>
    <w:p>
      <w:r><w:drawing><wp:inline><a:graphic><a:graphicData uri="${WPS}"><wps:wsp><wps:txbx id="3"><w:txbxContent><w:p><w:r><w:t>Box part 1</w:t></w:r></w:p></w:txbxContent></wps:txbx></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>
      <w:r><w:drawing><wp:inline><a:graphic><a:graphicData uri="${WPS}"><wps:wsp><wps:linkedTxbx id="3" seq="1"/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>
    </w:p>
  `;
  const base = docx(bodyXml);
  const files = unzipSync(base);
  const docXml = Buffer.from(files['word/document.xml']).toString('utf8');
  const needed = [['wp', WP], ['a', A], ['wps', WPS], ['r', R]]
    .filter(([prefix]) => !docXml.includes(`xmlns:${prefix}=`)).map(([p, uri]) => `xmlns:${p}="${uri}"`).join(' ');
  files['word/document.xml'] = strToU8(docXml.replace(/<([a-z]+:document)\s/, `<$1 ${needed} `));
  files['word/styles.xml'] = strToU8(`<?xml version="1.0" encoding="UTF-8"?>
<w:styles xmlns:w="${W}">
  <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>
</w:styles>`);
  files['word/_rels/document.xml.rels'] = strToU8(`<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="${PKG}">
  <Relationship Id="rIdStyles" Type="${R}/styles" Target="styles.xml"/>
  <Relationship Id="rIdComments" Type="${R}/comments" Target="comments.xml"/>
  <Relationship Id="rIdCommentsEx" Type="http://schemas.microsoft.com/office/2011/relationships/commentsExtended" Target="commentsExtended.xml"/>
</Relationships>`);
  files['word/comments.xml'] = strToU8(`<?xml version="1.0" encoding="UTF-8"?>
<w:comments xmlns:w="${W}" xmlns:w14="${W14}">
  <w:comment w:id="1" w:author="Reviewer"><w:p w14:paraId="AAAAAAAA"><w:r><w:t>Looks good.</w:t></w:r></w:p></w:comment>
</w:comments>`);
  files['word/commentsExtended.xml'] = strToU8(`<?xml version="1.0" encoding="UTF-8"?>
<w15:commentsEx xmlns:w15="${W15}"><w15:commentEx w15:paraId="AAAAAAAA" w15:done="1"/></w15:commentsEx>`);
  files['[Content_Types].xml'] = strToU8(Buffer.from(files['[Content_Types].xml']).toString('utf8').replace(
    '</Types>',
    `<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
     <Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>
     <Override PartName="/word/commentsExtended.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml"/></Types>`,
  ));

  const workspace = await workspaceTemporary('dsh-p1-word-idx-');
  const service = new DocumentService({ resourceNamespace: 'p1-word-idx' }, { workspace });
  t.after(async () => {
    await service.close();
    await rm(workspace, { recursive: true, force: true });
  });

  const src = memorySource('multi-chapter.docx', Buffer.from(zipSync(files)));
  const reading = await service.readResource({ source: src, format: 'docx', limit: 200 });
  const rootUri = reading.resourceUri.replace(/\/reading\.txt$/, '');
  const liveIdx = await service.readResource({ source: src, format: 'docx', resourceUri: `${rootUri}/index.txt`, limit: 200 });

  const bound = await service.resources.bind({ source: src, format: 'docx', resourceUri: `${rootUri}/index.txt` });
  const state = await service.resources.registry.load(bound.state.mount);

  // Compare byte-for-byte against: (a) direct streaming projectWordResource and (b) shared full-body projector
  const graph = await service.resources.word.graph(state);
  const opts = service.resources.word.options(state);
  const streamedIdx = projectWordResource(graph, 'index.txt', opts);
  const projector = wordResourceProjector(graph, opts);
  const fullBodyIdx = projector('index.txt');
  assert.ok(streamedIdx && streamedIdx.type === 'text');
  assert.ok(fullBodyIdx && fullBodyIdx.type === 'text');

  const expectedText = fullBodyIdx.lines.join('\n');
  assert.equal(streamedIdx.lines.join('\n'), expectedText);
  assert.equal(liveIdx.lines.map(l => l.text).join('\n'), expectedText);
  assert.match(expectedText, /Chapter 1 Overview — lines .*\[1 table\]/);
  assert.match(expectedText, /Chapter 2 Details — lines /);
  assert.match(expectedText, /\[Comments\] \(1 total: 0 open, 1 resolved\)/);
  assert.match(expectedText, /\[Linked Textbox Chains\]/);

  // Also verify large-document (>1 MiB XML) worker pre-projection populates projections['index.txt']
  // and stays byte-for-byte identical to full-body projection.
  const largePad = ('<w:p><w:r><w:t>' + 'Word '.repeat(250) + '</w:t></w:r></w:p>').repeat(900);
  const largeDocx = docx(
    `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Large Section</w:t></w:r></w:p>${largePad}`,
    {
      extra: {
        'word/styles.xml': `<?xml version="1.0" encoding="UTF-8"?>
<w:styles xmlns:w="${W}">
  <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>
</w:styles>`,
      },
      rels: [['rIdStyles', `${R}/styles`, 'styles.xml', false]],
      contentTypes: { 'word/styles.xml': 'application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml' },
    },
  );
  const largeSrc = memorySource('large-doc.docx', largeDocx);
  const largeRead = await service.readResource({ source: largeSrc, format: 'docx', limit: 20 });
  const largeRoot = largeRead.resourceUri.replace(/\/reading\.txt$/, '');
  const largeIdx = await service.readResource({ source: largeSrc, format: 'docx', resourceUri: `${largeRoot}/index.txt`, limit: 50 });
  const largeBound = await service.resources.bind({ source: largeSrc, format: 'docx', resourceUri: `${largeRoot}/index.txt` });
  const largeState = await service.resources.registry.load(largeBound.state.mount);
  assert.ok(largeState.word?.projections?.['index.txt'], 'large Word build should pre-project index.txt in worker');
  const largeGraph = await service.resources.word.graph(largeState);
  const largeFullIdx = wordResourceProjector(largeGraph, service.resources.word.options(largeState))('index.txt');
  assert.equal(largeIdx.lines.map(l => l.text).join('\n'), largeFullIdx.lines.join('\n'));

  const plain = memorySource('plain-large.docx', docx(largePad));
  const body = await service.readResource({ source: plain, format: 'docx', limit: 2 });
  const indexUri = body.resourceUri.replace(/reading\.txt$/, 'index.txt');
  const build = t.mock.method(service.wordReader, 'build');
  const plainIndex = await service.readResource({ source: plain, format: 'docx', resourceUri: indexUri, limit: 50 });
  assert.equal(build.mock.calls[0].arguments[0].headinglessLines, body.totalLines);
  const plainState = await service.resources.registry.load(body.source.mount);
  const plainGraph = await service.resources.word.graph(plainState);
  const expected = projectWordResource(plainGraph, 'index.txt', service.resources.word.options(plainState));
  assert.deepEqual(plainIndex.lines.map(line => line.text), expected.lines);
});

test('P1-2: ResourceRegistry enforces configurable resourceStoreMaxBytes via LRU eviction and transparently rebuilds evicted sources', async t => {
  assert.equal(Config({}).resourceStoreMaxBytes, 2 * 1024 * 1024 * 1024);
  assert.equal(resolveConfig({ resourceStoreMaxBytes: 0 }).resourceStoreMaxBytes, 0);

  const workspace = await workspaceTemporary('dsh-p1-prune-');
  // Set tight 300 KiB limit so 3 x 180 KiB mounts exceed capacity and trigger LRU eviction
  const registry = new ResourceRegistry(workspace, 16 * 1024 * 1024, 30_000, undefined, 16 * 1024 * 1024, 300 * 1024);
  t.after(async () => {
    await registry.flushPrune();
    await rm(workspace, { recursive: true, force: true });
  });
  const mkSource = (name, byteVal) => ({
    sourcePath: name,
    sourceIdentity: `id:${name}`,
    sourceHash: byteVal.toString(16).repeat(64).slice(0, 64),
    world: 'prune-test',
    scope: 's1',
  });
  const recipe = { format: 'docx', version: 'v1', backend: null, lineWidth: 2000, recoveryMode: 'strict' };

  const s1 = await registry.findOrCreate('k1', mkSource('doc1.docx', 1), 'docx', recipe, Buffer.alloc(180 * 1024, 1));
  await new Promise(r => setTimeout(r, 20));
  const s2 = await registry.findOrCreate('k2', mkSource('doc2.docx', 2), 'docx', recipe, Buffer.alloc(180 * 1024, 2));
  await new Promise(r => setTimeout(r, 20));
  const s3 = await registry.findOrCreate('k3', mkSource('doc3.docx', 3), 'docx', recipe, Buffer.alloc(180 * 1024, 3));

  await registry.flushPrune();
  await registry.pruneMounts(s3.mount);

  const dirs = (await readdir(registry.root, { withFileTypes: true })).filter(e => e.isDirectory() && /^r_[0-9a-f]{24}$/.test(e.name));
  assert.equal(dirs.length, 1);
  assert.equal(dirs[0].name, s3.mount);

  // Evicted mount directories return DOCUMENT_RESOURCE_EXPIRED on direct mount lookup
  await assert.rejects(() => registry.directory(s1.mount), err => err.code === 'DOCUMENT_RESOURCE_EXPIRED');
  await assert.rejects(() => registry.directory(s2.mount), err => err.code === 'DOCUMENT_RESOURCE_EXPIRED');

  // Re-reading the original source via findOrCreate cleanly recovers from expired key index
  const rebuilt = await registry.findOrCreate('k1', mkSource('doc1.docx', 1), 'docx', recipe, Buffer.alloc(180 * 1024, 1));
  assert.notEqual(rebuilt.mount, s1.mount);
  assert.equal(rebuilt.key, 'k1');
});

test('P2: EPUB indexed target resolution, pre-indexed navigation depth, and streamed JSON artifacts match JSON.stringify byte-for-byte', async t => {
  const dir = await workspaceTemporary('dsh-p2-epub-');
  t.after(() => rm(dir, { recursive: true, force: true }));

  const epubBytes = Buffer.from(zipSync({
    mimetype: [strToU8('application/epub+zip'), { level: 0 }],
    'META-INF/container.xml': strToU8(`<?xml version="1.0" encoding="UTF-8"?>
<container version="1.0" xmlns="urn:oasis:names:tc:opendocument:xmlns:container">
  <rootfiles><rootfile full-path="OEBPS/content.opf" media-type="application/oebps-package+xml"/></rootfiles>
</container>`),
    'OEBPS/content.opf': strToU8(`<?xml version="1.0" encoding="UTF-8"?>
<package xmlns="http://www.idpf.org/2007/opf" version="2.0" unique-identifier="uid">
  <metadata xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>Indexed Book</dc:title><dc:language>en</dc:language></metadata>
  <manifest>
    <item id="ncx" href="toc.ncx" media-type="application/x-dtbncx+xml"/>
    <item id="c1" href="ch1.xhtml" media-type="application/xhtml+xml"/>
    <item id="c2" href="ch2.xhtml" media-type="application/xhtml+xml"/>
  </manifest>
  <spine toc="ncx"><itemref idref="c1"/><itemref idref="c2"/></spine>
</package>`),
    'OEBPS/toc.ncx': strToU8(`<?xml version="1.0" encoding="UTF-8"?>
<ncx xmlns="http://www.daisy.org/z3986/2005/ncx/" version="2005-1">
  <navMap>
    <navPoint id="n1" playOrder="1"><navLabel><text>Part One</text></navLabel><content src="ch1.xhtml#h1"/>
      <navPoint id="n2" playOrder="2"><navLabel><text>Part Two</text></navLabel><content src="ch2.xhtml#dup"/></navPoint>
    </navPoint>
  </navMap>
</ncx>`),
    'OEBPS/ch1.xhtml': strToU8(`<?xml version="1.0" encoding="UTF-8"?>
<html xmlns="http://www.w3.org/1999/xhtml"><head><title>Ch1</title></head><body>
  <h1 id="h1">Chapter One</h1>
  <p>See <a href="ch2.xhtml#dup">target anchor</a>.</p>
</body></html>`),
    'OEBPS/ch2.xhtml': strToU8(`<?xml version="1.0" encoding="UTF-8"?>
<html xmlns="http://www.w3.org/1999/xhtml"><head><title>Ch2</title></head><body>
  <p id="dup">First duplicate anchor target.</p>
  <p id="dup">Second duplicate anchor target.</p>
</body></html>`),
  }));

  const epubPath = join(dir, 'indexed.epub');
  const outDir = join(dir, 'out');
  await writeFile(epubPath, epubBytes);
  await mkdir(outDir, { recursive: true });

  const result = await readEbook(epubPath, outDir, 'epub', resolveConfig());
  assert.equal(result.sectionCount, 2);

  // Verify streamed JSON files are byte-for-byte identical to standard JSON.stringify output
  for (const name of ['ebook.json', 'line-index.json', 'ebook-images.json']) {
    const raw = await readFile(join(outDir, name), 'utf8');
    assert.equal(raw, JSON.stringify(JSON.parse(raw)), `${name} streamed JSON must match JSON.stringify byte-for-byte`);
  }

  // Verify first-match anchor semantics and target resolution match Array.prototype.find
  const doc = JSON.parse(await readFile(join(outDir, 'ebook.json'), 'utf8'));
  const resolved = resolveEbookTarget(doc, 'OEBPS/ch1.xhtml', 'ch2.xhtml#dup');
  assert.equal(resolved.kind, 'internal');
  assert.equal(resolved.section, 2);
  assert.equal(resolved.blockId, doc.sections[1].blocks[0]);
  assert.equal(doc.sections[0].links[0].target.blockId, doc.sections[1].blocks[0]);
  assert.equal(doc.navigation[1].target.blockId, doc.sections[1].blocks[0]);

  // Verify tight maxArtifactBytes rejects cleanly with DOCUMENT_TOO_LARGE
  const tinyOut = join(dir, 'out-tiny');
  await mkdir(tinyOut, { recursive: true });
  await assert.rejects(
    () => readEbook(epubPath, tinyOut, 'epub', resolveConfig({ maxArtifactBytes: 256 })),
    err => err.code === 'DOCUMENT_TOO_LARGE',
  );
});
