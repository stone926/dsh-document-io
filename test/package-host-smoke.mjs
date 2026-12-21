import { ToolStep } from '@deepseek-ai/dsh-tools/pipeline';
import assert from 'node:assert/strict';
import { copyFile, mkdir, readFile, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { createRequire } from 'node:module';
import { Context, Service } from '@deepseek-ai/cordis';
import { ToolRuntime } from '@deepseek-ai/dsh-tools';
import { apply as applyNativeRegistry } from '@deepseek-ai/dsh-tool-registry-native';
import { SystemPrompt } from '@deepseek-ai/dsh-system-prompt';
import { LocalFileSystem } from '@deepseek-ai/dsh-fs-local';
import { LocalAttachmentStore } from '@deepseek-ai/dsh-attachment-local';
import { createScope } from '@deepseek-ai/dsh-scope';
import * as fsPlugin from '@deepseek-ai/dsh-tool-fs';
import * as observations from '@deepseek-ai/dsh-fs-observation-policy';
import { pdfDocumentBytes, pdfRenderCalibration } from './pdf-native-fixture.js';
import { compoundFile, END, ROOT, rootWith } from './cfb-fixture.js';
import { blueEmf, redWmf } from './office-image-fixtures.js';
import { apply, Config } from 'dsh-document-io';

const nativeOffice = [
  ['simple.doc', /This is a simple file created with Word 97-SR2/],
  ['SimpleWithFormula.xls', /replacemereplaceme/],
  ['basic_test_ppt_file.ppt', /This is a test title/],
];

const quoteQueryPath = path => "'" + String(path).replaceAll("'", "''") + "'";
const documentRoot = value => `docio://${value.source.mount}`;

const sharpFailure = process.argv[2];
const workspace = join(process.cwd(), sharpFailure ? `workspace-${sharpFailure}` : 'workspace');
const rangeFixture = process.env.DSH_DOCUMENT_PACKAGED_RANGE_FIXTURE;
await mkdir(workspace);
process.env.DSH_HOME = join(process.cwd(), 'test-home');
const ctx = new Context();
async function runHostChecks() {
  new SystemPrompt(ctx, SystemPrompt.Config({})); new ToolRuntime(ctx); applyNativeRegistry(ctx);
  if (rangeFixture) {
    const { OfficeKit } = await import('@deepseek-ai/dsh-office-kit');
    new OfficeKit(ctx, OfficeKit.Config({ outputDirectory: join(process.cwd(), 'office-output') }));
  }
  new LocalFileSystem(ctx, LocalFileSystem.Config({ cwd: workspace }));
  const attachments = new LocalAttachmentStore(ctx, LocalAttachmentStore.Config({ dshHome: process.env.DSH_HOME }));
  const llm = new Service(ctx, 'llm');
  llm.resolveModelInfo = async () => ({ inputModalities: ['text', 'image'] });
  const agents = new Service(ctx, 'agents');
  const workingDirectory = new Service(ctx, 'workingDirectory');
  workingDirectory.ensure = async agent => agent.session.header.cwd;
  workingDirectory.get = session => session.header.cwd;
  const presetKey = {}, preset = createScope(ctx, presetKey);
  fsPlugin.apply(preset.ctx, fsPlugin.Config({})); observations.apply(ctx);
  const agent = { session: { header: { id: 'package-acceptance', cwd: workspace }, requestHeader: () => ({ config: { provider: 'package-test', model: 'vision' } }) }, options: {} };
  agent.ctx = createScope(ctx, agent, { parent: presetKey }).ctx;
  const liveAgents = [agent];
  agents.list = () => [...liveAgents];
  await ctx.fiber.await();
  if (rangeFixture) assert.equal(typeof ctx.officeKit?.renderImages, 'function');
  const owner = ctx.plugin({ name: 'installed-docio-acceptance', apply: scope => apply(scope, Config({})) });
  await owner.await();
  const toolStep = ToolStep.capture(ctx.tools, agent);
  const admittedRead = ctx.tools.get('read', agent);
  const removeProbe = ctx.tools.register({ ...ctx.tools.get('read', presetKey), name: 'package-admission-probe' });
  const child = { session: agent.session, options: {} };
  child.ctx = createScope(ctx, child, { parent: agent }).ctx;
  liveAgents.push(child);
  await ctx.serial('agent/created', { agent: child });
  await ctx.serial('agent/disposed', { agent: child });
  removeProbe();
  assert.ok(toolStep.declares(admittedRead) && ctx.tools.get('read', agent) === admittedRead, 'installed plugin revoked read after unrelated registration or child lifecycle');
  const call = async (name, args) => {
    const batch = await ctx.tools.execute({
      calls: [{ type: 'tool-call', id: `package-${name}`, name, arguments: JSON.stringify(args) }],
      agent,
      toolStep,
      signal: new AbortController().signal,
    });
    return batch.results[0].result;
  };
  const pluginRequire = createRequire(createRequire(import.meta.url).resolve('dsh-document-io/package.json'));
  if (sharpFailure) {
    if (sharpFailure === 'missing-package') {
      assert.throws(() => pluginRequire.resolve('sharp'), { code: 'MODULE_NOT_FOUND' });
    } else {
      assert.equal(sharpFailure, 'missing-binding');
      assert.doesNotThrow(() => pluginRequire.resolve('sharp'));
      assert.throws(() => pluginRequire('sharp'), 'Sharp still has a usable binding');
    }
    const cases = [
      ['word-images.docx', /Installed Word ⊆/],
      ['word-math.docx', /\\frac\{x\}\{y\}/],
      ...nativeOffice,
      ['installed.epub', /Packaged worker reads the complete tail/],
      ['installed.pptx', /Installed native slide/],
      ['installed.pdf', /Installed PDFium text/],
      ['installed.xlsx', /130\{=B2\*0\.13\}/],
    ];
    for (const [name, expected] of cases) {
      await copyFile(join(process.cwd(), 'workspace', name), join(workspace, name));
      const read = await call('read', { query: quoteQueryPath(name) });
      assert.equal(read.isError, false, JSON.stringify(read));
      const body = read.value.lines.map(line => line.text).join('\n');
      assert.match(body, expected, name);
      if (name === 'installed.pptx') {
        assert.match(body, /\[figure slides\/1\/figures\/1 · name "Saved artwork"\]/);
        assert.doesNotMatch(body, /\/image\.png/);
        const provenance = await call('read', { query: quoteQueryPath(`${documentRoot(read.value)}/meta/slides/1/figures/1/record.json`) });
        assert.equal(provenance.isError, false, JSON.stringify(provenance));
        assert.match(provenance.value.lines.map(line => line.text).join('\n'), /embedded-asset/);
      }
    }
    const preview = await call('read_image', { query: 'installed.pdf | pages 1' });
    assert.equal(preview.isError, true, 'Missing Sharp should be reported for PDF image encoding');
    assert.match(JSON.stringify(preview), /DOCUMENT_BACKEND_UNAVAILABLE/);
    const text = await call('read', { query: 'installed.pdf' });
    assert.equal(text.isError, false, JSON.stringify(text));
    assert.match(JSON.stringify(text.value), /Installed PDFium text/);
    console.log(JSON.stringify({ sharpFailure, textReads: cases.length, imageFailureIsolated: true }));
    return;
  }
  await writeFile(join(workspace, 'hello.txt'), 'installed package ordinary text fixture\n');
  const ordinary = await call('read', { query: 'hello.txt' });
  assert.equal(ordinary.isError, false, JSON.stringify(ordinary));
  assert.equal(ordinary.value.kind, 'docio-view');
  const match = await call('read', { query: "hello.txt | lines -2 | rg --raw '^installed (package|plugin)'" });
  assert.equal(match.isError, false, JSON.stringify(match));
  assert.equal(match.value.lines[0].role, 'hit');
  assert.match(JSON.stringify(ordinary), /installed package ordinary text fixture/);
  const { zipSync, strToU8 } = pluginRequire('fflate');
  const epub = zipSync({
    mimetype: [strToU8('application/epub+zip'), { level: 0 }],
    'META-INF/container.xml': strToU8('<container><rootfiles><rootfile full-path="book.opf" media-type="application/oebps-package+xml"/></rootfiles></container>'),
    'book.opf': strToU8('<package><metadata><title>Installed ebook</title></metadata><manifest><item id="c1" href="c1.xhtml" media-type="application/xhtml+xml"/><item id="diagram" href="diagram.svg" media-type="image/svg+xml"/></manifest><spine><itemref idref="c1"/></spine></package>'),
    'c1.xhtml': strToU8('<html><body><h1>Installed EPUB chapter</h1><img src="diagram.svg" alt="Diagram"/><p>Packaged worker reads the complete tail.</p></body></html>'),
    'diagram.svg': strToU8('<svg xmlns="http://www.w3.org/2000/svg" width="8" height="8"><rect width="8" height="8" fill="green"/></svg>'),
  });
  await writeFile(join(workspace, 'installed.epub'), epub);
  const ebook = await call('read', { query: 'installed.epub' });
  assert.equal(ebook.isError, false, JSON.stringify(ebook));
  assert.match(JSON.stringify(ebook), /Packaged worker reads the complete tail/);
  const ebookExport = await call('export', { query: 'installed.epub', format: 'text', output: 'ebook-export' });
  assert.equal(ebookExport.isError, false, JSON.stringify(ebookExport));
  assert.match(await readFile(ebookExport.value.directory.mainFilePath, 'utf8'), /complete tail/);
  const relationships = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const relationshipRoot = 'http://schemas.openxmlformats.org/package/2006/relationships';
  const windowsMetafile = process.platform === 'win32' && (process.arch === 'x64' || process.arch === 'arm64');
  const parts = {
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="bmp" ContentType="image/bmp"/><Default Extension="png" ContentType="image/png"/><Default Extension="wmf" ContentType="image/wmf"/><Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.oleObject"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
    '_rels/.rels': `<Relationships xmlns="${relationshipRoot}"><Relationship Id="main" Type="${relationships}/officeDocument" Target="word/document.xml"/></Relationships>`,
  };
  const writeDocx = (name, body, targets = [], extras = {}) => {
    const pkg = { ...parts, ...extras,
      'word/document.xml': `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:r="${relationships}" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"><w:body>${body}</w:body></w:document>`,
      'word/_rels/document.xml.rels': `<Relationships xmlns="${relationshipRoot}">${targets.map(([id, type, path]) =>
        `<Relationship Id="${id}" Type="${relationships}/${type}" Target="${path}"/>`).join('')}</Relationships>`,
    };
    return writeFile(join(workspace, name), zipSync(Object.fromEntries(Object.entries(pkg).map(([part, bytes]) =>
      [part, typeof bytes === 'string' ? strToU8(bytes) : bytes]))));
  };
  const wordText = '<w:p><w:r><w:t xml:space="preserve">Installed Word </w:t><w:sym w:font="Symbol" w:char="F0CD"/></w:r></w:p>';
  const wordTable = '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Packaged table cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';
  await writeDocx('installed.docx', wordText + wordTable);
  const wordRead = await call('read', { query: 'installed.docx' });
  assert.equal(wordRead.isError, false, JSON.stringify(wordRead));
  const wordLines = wordRead.value.lines.map(line => line.text);
  assert.match(wordLines.join('\n'), /Installed Word ⊆[\s\S]*Packaged table cell/);
  const wordCached = await call('read', { query: quoteQueryPath(wordRead.value.groups[0].file_path) });
  assert.equal(wordCached.isError, false, JSON.stringify(wordCached));
  assert.deepEqual(wordCached.value.lines, wordRead.value.lines);
  await writeDocx('word-export.docx', wordText + wordTable);
  const wordExport = await call('export', { query: 'word-export.docx', format: 'text', output: 'word-export.txt' });
  assert.equal(wordExport.isError, false, JSON.stringify(wordExport));
  assert.match(await readFile(wordExport.value.file.path, 'utf8'), /Installed Word ⊆[\s\S]*Packaged table cell/);

  const nativeMath = '<w:p><m:oMath><m:f><m:num><m:r><m:t>x</m:t></m:r></m:num><m:den><m:r><m:t>y</m:t></m:r></m:den></m:f></m:oMath></w:p>'
    + String.raw`<w:p><w:fldSimple w:instr=" EQ \r(z) "/></w:p>`;
  const expectMath = text => {
    assert.match(text, /\\frac\{x\}\{y\}[\s\S]*\\sqrt\{z\}/);
  };
  await writeDocx('word-math.docx', nativeMath);
  const mathRead = await call('read', { query: 'word-math.docx' });
  assert.equal(mathRead.isError, false, JSON.stringify(mathRead));
  expectMath(mathRead.value.lines.map(line => line.text).join('\n'));
  await writeDocx('word-math-export.docx', nativeMath);
  const mathExport = await call('export', { query: 'word-math-export.docx', format: 'text', output: 'word-math-export.txt' });
  assert.equal(mathExport.isError, false, JSON.stringify(mathExport));
  expectMath(await readFile(mathExport.value.file.path, 'utf8'));

  const nativeEquation = Buffer.alloc(4096);
  const mtef = Buffer.from('050100060044534d54360000010003000b000001000200837800000100020083320000000000', 'hex');
  nativeEquation.writeUInt16LE(28);
  nativeEquation.writeUInt32LE(0x20000, 2);
  nativeEquation.writeUInt16LE(0xc1, 6);
  nativeEquation.writeUInt32LE(mtef.length, 8);
  mtef.copy(nativeEquation, 28);
  const ole = compoundFile(rootWith({ name: 'Equation Native', start: 2, streamSize: nativeEquation.length })
    .map(entry => entry.type === ROOT ? { ...entry, start: END } : entry), { change: (file, { table }) => {
    for (let id = 2; id < 10; id++) file.writeUInt32LE(id === 9 ? END : id + 1, table + id * 4);
    return Buffer.concat([file, nativeEquation]);
  } });
  await writeDocx('word-ole.docx', wordText + '<w:p><w:r><w:object><o:OLEObject ProgID="Equation.3" r:id="object"/></w:object></w:r></w:p>',
    [['object', 'oleObject', 'embeddings/math.bin']], { 'word/embeddings/math.bin': ole });
  const oleReading = await call('read', { query: 'word-ole.docx' });
  assert.equal(oleReading.isError, false, JSON.stringify(oleReading));
  assert.match(oleReading.value.lines.map(line => line.text).join('\n'), /\\frac\{x\}\{2\}/);
  for (const [name, expected] of nativeOffice) {
    await copyFile(join(process.cwd(), name), join(workspace, name));
    const native = await call('read', { query: quoteQueryPath(name) });
    assert.equal(native.isError, false, JSON.stringify(native));
    assert.match(native.value.lines.map(line => line.text).join('\n'), expected, name);
    assert.deepEqual(await readFile(join(workspace, name)), await readFile(join(process.cwd(), name)));
  }

  const bitmap = Buffer.alloc(58);
  bitmap.write('BM'); bitmap.writeUInt32LE(58, 2); bitmap.writeUInt32LE(54, 10);
  bitmap.writeUInt32LE(40, 14); bitmap.writeInt32LE(1, 18); bitmap.writeInt32LE(1, 22);
  bitmap.writeUInt16LE(1, 26); bitmap.writeUInt16LE(24, 28); bitmap.writeUInt32LE(4, 34);
  const sharp = pluginRequire('sharp');
  const png = await sharp({ create: { width: 1, height: 1, channels: 3, background: '#a05090' } }).png().toBuffer();
  const picture = id => `<w:p><w:r><w:pict><v:shape><v:imagedata r:id="${id}"/></v:shape></w:pict></w:r></w:p>`;
  await writeDocx('word-images.docx', wordText + picture('png') + picture('bmp'),
    [['png', 'image', 'media/image.png'], ['bmp', 'image', 'media/image.bmp']], { 'word/media/image.png': png, 'word/media/image.bmp': bitmap });
  const pictureReading = await call('read', { query: 'word-images.docx' });
  assert.equal(pictureReading.isError, false, JSON.stringify(pictureReading));
  const pictureUri = index => `docio://word-images.docx/figures/${index}/image.png`;
  for (let round = 0; round < 2; round++) {
    const nativeImage = await call('read_image', { query: quoteQueryPath(pictureUri(1)) });
    assert.equal(nativeImage.isError, false, JSON.stringify(nativeImage));
    const image = nativeImage.content.find(block => block.type === 'image')?.attachment;
    assert.ok(image);
    const pixels = await sharp((await attachments.readImage(image)).data).removeAlpha().raw().toBuffer();
    assert.deepEqual([...pixels], [160, 80, 144]);
  }
  const bitmapPreview = await call('read_image', { query: quoteQueryPath(pictureUri(2)) });
  assert.equal(bitmapPreview.isError, false, JSON.stringify(bitmapPreview));
  const bitmapImage = bitmapPreview.content.find(block => block.type === 'image')?.attachment;
  assert.ok(bitmapImage);
  const bitmapPixels = await sharp((await attachments.readImage(bitmapImage)).data).removeAlpha().raw().toBuffer();
  assert.deepEqual([...bitmapPixels], [0, 0, 0]);

  const metafileCenter = async uri => {
    const rendered = await call('read_image', { query: quoteQueryPath(uri) });
    assert.equal(rendered.isError, false, JSON.stringify(rendered));
    const found = rendered.content.find(block => block.type === 'image')?.attachment;
    assert.ok(found);
    const image = sharp((await attachments.readImage(found)).data);
    const { width, height } = await image.metadata();
    return [...await image.ensureAlpha().extract({ left: width >> 1, top: height >> 1, width: 1, height: 1 }).raw().toBuffer()];
  };
  if (windowsMetafile) {
    const binding = `@koromix/koffi-win32-${process.arch}`;
    assert.ok(pluginRequire.resolve(binding));
    await writeDocx('word-vector.docx', picture('wmf'), [['wmf', 'image', 'media/image.wmf']], { 'word/media/image.wmf': redWmf() });
    const vectorReading = await call('read', { query: 'word-vector.docx' });
    assert.equal(vectorReading.isError, false, JSON.stringify(vectorReading));
    assert.deepEqual(await metafileCenter('docio://word-vector.docx/figures/1/image.png'), [255, 0, 0, 255]);
  }

  const presentation = 'http://schemas.openxmlformats.org/presentationml/2006/main';
  const drawing = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  const pptxMime = 'application/vnd.openxmlformats-officedocument.presentationml';
  const slides = {
    '[Content_Types].xml': `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/ppt/presentation.xml" ContentType="${pptxMime}.presentation.main+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="${pptxMime}.slide+xml"/></Types>`,
    '_rels/.rels': `<Relationships xmlns="${relationshipRoot}"><Relationship Id="main" Type="${relationships}/officeDocument" Target="ppt/presentation.xml"/></Relationships>`,
    'ppt/presentation.xml': `<p:presentation xmlns:p="${presentation}" xmlns:r="${relationships}"><p:sldIdLst><p:sldId id="256" r:id="slide"/></p:sldIdLst></p:presentation>`,
    'ppt/_rels/presentation.xml.rels': `<Relationships xmlns="${relationshipRoot}"><Relationship Id="slide" Type="${relationships}/slide" Target="slides/slide1.xml"/></Relationships>`,
    'ppt/slides/slide1.xml': `<p:sld xmlns:p="${presentation}" xmlns:a="${drawing}"><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="Installed slide title"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1000" cy="1000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Installed native slide</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>`,
  };
  async function writeSlideDeck(file, imageType, image) {
    const parts = { ...slides,
      '[Content_Types].xml': slides['[Content_Types].xml'].replace('</Types>', `<Default Extension="${imageType}" ContentType="image/${imageType}"/></Types>`),
      'ppt/slides/slide1.xml': slides['ppt/slides/slide1.xml'].replace('</p:spTree>',
        `<p:pic xmlns:r="${relationships}"><p:nvPicPr><p:cNvPr id="3" name="Saved artwork"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="art"/></p:blipFill><p:spPr><a:xfrm><a:off x="0" y="2000"/><a:ext cx="1000" cy="1000"/></a:xfrm></p:spPr></p:pic></p:spTree>`),
      'ppt/slides/_rels/slide1.xml.rels': `<Relationships xmlns="${relationshipRoot}"><Relationship Id="art" Type="${relationships}/image" Target="../media/art.${imageType}"/></Relationships>`,
      [`ppt/media/art.${imageType}`]: image,
    };
    await writeFile(join(workspace, file), zipSync(Object.fromEntries(Object.entries(parts).map(([name, value]) =>
      [name, typeof value === 'string' ? strToU8(value) : value]))));
  }
  await writeSlideDeck('installed.pptx', 'png', png);
  const slideshow = await call('read', { query: 'installed.pptx' });
  assert.equal(slideshow.isError, false, JSON.stringify(slideshow));
  assert.match(slideshow.value.lines.map(line => line.text).join('\n'), /Installed native slide/);
  for (const [format, extension] of [['jpeg', 'jpg'], ['gif', 'gif'], ['webp', 'webp'], ['png', 'png']]) {
    const photo = await sharp({ create: { width: 18, height: 12, channels: 3, background: '#ab6840' } })[format]().toBuffer();
    const deck = `photo-${format}.pptx`;
    await writeSlideDeck(deck, format, photo);
    const reading = await call('read', { query: quoteQueryPath(deck) });
    assert.equal(reading.isError, false, JSON.stringify(reading));
    const uri = `${documentRoot(reading.value)}/slides/1/figures/1/image.${extension}`;
    const saveImages = attachments.saveImages.bind(attachments);
    const imageLimits = attachments.imageLimits;
    let submitted;
    try {
      attachments.imageLimits = { ...imageLimits, mediaTypes: ['image/' + format] };
      attachments.saveImages = inputs => { submitted = inputs[0]; return saveImages(inputs); };
      const shown = await call('read_image', { query: quoteQueryPath(uri) });
      assert.equal(shown.isError, false, JSON.stringify(shown));
      assert.equal(submitted.mediaType, 'image/' + format);
      assert.ok(submitted.name.endsWith('.' + extension));
      assert.deepEqual(Buffer.from(submitted.data), photo);
      assert.ok(shown.content.some(block => block.type === 'image'));
    } finally {
      attachments.imageLimits = imageLimits;
      attachments.saveImages = saveImages;
    }
    const output = `export-${format}-as-png`;
    const exported = await call('export', { query: quoteQueryPath(uri), format: 'png', output });
    assert.equal(exported.isError, false, JSON.stringify(exported));
    const metadata = await sharp(await readFile(join(workspace, output, 'image.png'))).metadata();
    assert.deepEqual([metadata.format, metadata.width, metadata.height], ['png', 18, 12]);
  }
  if (windowsMetafile) {
    await writeSlideDeck('presentation-metafile.pptx', 'emf', blueEmf());
    const metafileReading = await call('read', { query: 'presentation-metafile.pptx' });
    assert.equal(metafileReading.isError, false, JSON.stringify(metafileReading));
    assert.deepEqual(await metafileCenter('docio://presentation-metafile.pptx/slides/1/figures/1/image.png'), [0, 0, 255, 255]);
  }
  const slideExport = await call('export', { query: 'installed.pptx', format: 'text', output: 'slide-export' });
  assert.equal(slideExport.isError, false, JSON.stringify(slideExport));
  assert.match(await readFile(slideExport.value.directory.mainFilePath, 'utf8'), /Installed native slide/);
  const invalidSelection = await call('read', { query: 'missing.pdf | range Sheet1!B:A' });
  assert.equal(invalidSelection.isError, true);
  assert.match(invalidSelection.error.message, /range endpoints must be in increasing order/);
  const pdf = pdfDocumentBytes([['Installed PDFium text']]);
  await writeFile(join(workspace, 'installed.pdf'), pdf);
  const pdfRead = await call('read', { query: 'installed.pdf' });
  assert.equal(pdfRead.isError, false, JSON.stringify(pdfRead));
  assert.match(JSON.stringify(pdfRead.value), /Installed PDFium text/);
  assert.deepEqual(await readFile(join(workspace, 'installed.pdf')), pdf);

  const calibration = pdfRenderCalibration();
  await writeFile(join(workspace, 'calibration.pdf'), calibration.bytes);
  const pdfImage = await call('read_image', { query: 'calibration.pdf | pages 1' });
  assert.equal(pdfImage.isError, false, JSON.stringify(pdfImage));
  const attachment = pdfImage.content.find(block => block.type === 'image')?.attachment;
  assert.ok(attachment);
  const stored = await attachments.readImage(attachment);
  const pdfExport = await call('export', { query: 'calibration.pdf | pages 1', format: 'png', output: 'pdf-export' });
  assert.equal(pdfExport.isError, false, JSON.stringify(pdfExport));
  const exported = await readFile(join(workspace, 'pdf-export/page-0001.png'));
  for (const png of [stored.data, exported]) {
    const { data, info } = await sharp(png).removeAlpha().raw().toBuffer({ resolveWithObject: true });
    assert.deepEqual([info.width, info.height], calibration.size);
    for (const { name, pixel: [x, y], rgb } of calibration.samples) {
      const offset = (y * info.width + x) * info.channels;
      assert.deepEqual([...data.subarray(offset, offset + 3)], rgb, name);
    }
  }
  assert.deepEqual(await readFile(join(workspace, 'calibration.pdf')), calibration.bytes);

  if (rangeFixture) {
    const bytes = await readFile(rangeFixture);
    await writeFile(join(workspace, 'range-styled.xlsx'), bytes);
    const result = await call('read_image', { query: "range-styled.xlsx | range '预算 表'!A1:D6" });
    assert.equal(result.isError, false, JSON.stringify(result));
    assert.equal(result.value.images[0].label.evidence, 'worksheet range');
    assert.equal(result.value.images[0].label.sheet, '预算 表');
    assert.equal(result.value.images[0].label.range, 'A1:D6');
    const record = result.content.find(block => block.type === 'image')?.attachment;
    assert.ok(record);
    const rendered = await attachments.readImage(record);
    const { data } = await sharp(rendered.data).removeAlpha().raw().toBuffer({ resolveWithObject: true });
    let yellow = 0, purple = 0, red = 0;
    for (let index = 0; index < data.length; index += 3) {
      const r = data[index], g = data[index + 1], b = data[index + 2];
      if (r > 230 && g > 230 && b < 60) yellow++;
      if (r >= 160 && r <= 225 && g >= 100 && g <= 185 && b > 225) purple++;
      if (r > 230 && g < 60 && b < 60) red++;
    }
    assert.ok(yellow > 1000 && purple > 1000 && red === 0, JSON.stringify({ yellow, purple, red }));
    assert.deepEqual(await readFile(join(workspace, 'range-styled.xlsx')), bytes);
  }
  console.log(JSON.stringify({ publicApply: true, toolRegistration: true, stepAdmissionStable: true, agentLifecycleDuringStep: true, textDelegation: true, ebookReadingAndExport: true, wordReadingAndExport: true, wordMathReadingAndExport: true, wordPreview: true, wordOleAndBitmap: true, pptxReadingAndExport: true, binaryDocReading: true, selectionContract: true, pdfImage: true, pdfExport: true, ...(windowsMetafile && { nativeWindowsMetafilePixels: true }), ...(rangeFixture && { worksheetRange: true }) }));
}
try { await runHostChecks(); } finally { await ctx.fiber.dispose(); }
