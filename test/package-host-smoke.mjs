import assert from 'node:assert/strict';
import { mkdir, readFile, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { createRequire } from 'node:module';
import { Context, Service } from '@deepseek-ai/cordis';
import { ToolRuntime } from '@deepseek-ai/dsh-tools';
import { apply as applyNativeExecutor } from '@deepseek-ai/dsh-tool-executor-native';
import { SystemPrompt } from '@deepseek-ai/dsh-system-prompt';
import { LocalFileSystem } from '@deepseek-ai/dsh-fs-local';
import { LocalAttachmentStore } from '@deepseek-ai/dsh-attachment-local';
import { createScope } from '@deepseek-ai/dsh-scope';
import { TypertRegistry } from '@deepseek-ai/dsh-typert-registry';
import { TypertGatewayService } from '@deepseek-ai/dsh-api-gateway';
import * as fsPlugin from '@deepseek-ai/dsh-tool-fs';
import * as observations from '@deepseek-ai/dsh-fs-observation-policy';
import { pdfDocumentBytes, pdfRenderCalibration } from './pdf-native-fixture.js';
import { apply, Config } from 'dsh-document-io';

const workspace = join(process.cwd(), 'workspace');
const rangeFixture = process.env.DSH_DOCUMENT_PACKAGED_RANGE_FIXTURE;
await mkdir(workspace);
process.env.DSH_HOME = join(process.cwd(), 'test-home');
const ctx = new Context();
let toolSet;
try {
  ctx.provide('dshHomePath', () => process.env.DSH_HOME);
  const packages = new Service(ctx, 'pluginPackages');
  const profilesDir = join(process.env.DSH_HOME, 'profiles');
  packages.resolution = { profilesDir, profileDir: join(profilesDir, 'package-profile') };
  new SystemPrompt(ctx, {}); new ToolRuntime(ctx); applyNativeExecutor(ctx);
  new TypertRegistry(ctx);
  const gateway = new TypertGatewayService(ctx, TypertGatewayService.Config({}));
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
  const peer = { id: 'package-owner', ctx, principal: { kind: 'owner' }, signal: new AbortController().signal, interactions: 'none', dispose: async () => {} };
  const information = await gateway.invoke({ namespace: 'docioSetup', method: 'inspect', args: { request: {} }, peer });
  assert.equal(information.profile, 'package-profile');
  assert.equal(information.environment.state, 'missing');
  assert.deepEqual(Object.keys(information.capabilities).sort(), ['structured', 'word', 'workbook']);
  assert.ok(Object.values(information.capabilities).every(capability => !capability.ready));
  assert.equal(information.binding, undefined);
  for (const name of ['read', 'read_image', 'export']) assert.ok(ctx.tools.get(name, agent), `Missing installed Host tool ${name}`);
  toolSet = await ctx.tools.resolve({ agent, modelSelection: { provider: 'package-test', model: 'vision' }, signal: new AbortController().signal });
  const admittedRead = toolSet.view(agent).get('read');
  const removeProbe = ctx.tools.register({ ...ctx.tools.get('read', presetKey), name: 'package-admission-probe' });
  const child = { session: agent.session, options: {} };
  child.ctx = createScope(ctx, child, { parent: agent }).ctx;
  liveAgents.push(child);
  await ctx.serial('agent/created', { agent: child });
  await ctx.serial('agent/disposed', { agent: child });
  removeProbe();
  assert.ok(toolSet.view(agent).get('read') === admittedRead, 'installed plugin revoked read after unrelated registration or child lifecycle');
  const call = async (name, args) => {
    const batch = await ctx.tools.execute({
      calls: [{ type: 'tool-call', id: `package-${name}`, name, arguments: JSON.stringify(args) }],
      agent,
      toolSet,
      signal: new AbortController().signal,
    });
    return batch.results[0].result;
  };
  await writeFile(join(workspace, 'hello.txt'), 'installed package ordinary text fixture\n');
  const ordinary = await call('read', { file_path: 'hello.txt' });
  assert.equal(ordinary.isError, false, JSON.stringify(ordinary));
  assert.match(JSON.stringify(ordinary), /installed package ordinary text fixture/);
  const pluginRequire = createRequire(createRequire(import.meta.url).resolve('dsh-document-io/package.json'));
  const { zipSync, strToU8 } = pluginRequire('fflate');
  const epub = zipSync({
    mimetype: [strToU8('application/epub+zip'), { level: 0 }],
    'META-INF/container.xml': strToU8('<container><rootfiles><rootfile full-path="book.opf" media-type="application/oebps-package+xml"/></rootfiles></container>'),
    'book.opf': strToU8('<package><metadata><title>Installed ebook</title></metadata><manifest><item id="c1" href="c1.xhtml" media-type="application/xhtml+xml"/></manifest><spine><itemref idref="c1"/></spine></package>'),
    'c1.xhtml': strToU8('<html><body><h1>Installed EPUB chapter</h1><p>Packaged worker reads the complete tail.</p></body></html>'),
  });
  await writeFile(join(workspace, 'installed.epub'), epub);
  const ebook = await call('read', { file_path: 'installed.epub' });
  assert.equal(ebook.isError, false, JSON.stringify(ebook));
  assert.match(JSON.stringify(ebook), /Packaged worker reads the complete tail/);
  const ebookExport = await call('export', { file_path: 'installed.epub', format: 'text', output_dir: 'ebook-export' });
  assert.equal(ebookExport.isError, false, JSON.stringify(ebookExport));
  assert.match(await readFile(join(workspace, 'ebook-export/reading.txt'), 'utf8'), /complete tail/);
  const relationships = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const relationshipRoot = 'http://schemas.openxmlformats.org/package/2006/relationships';
  const parts = {
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="bmp" ContentType="image/bmp"/><Default Extension="png" ContentType="image/png"/><Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.oleObject"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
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
  const wordRead = await call('read', { file_path: 'installed.docx' });
  assert.equal(wordRead.isError, false, JSON.stringify(wordRead));
  const wordLines = wordRead.value.lines.map(line => line.text);
  assert.match(wordLines.join('\n'), /Installed Word ⊆[\s\S]*Packaged table cell/);
  const wordCached = await call('read', { file_path: wordRead.value.resourceUri });
  assert.equal(wordCached.isError, false, JSON.stringify(wordCached));
  assert.deepEqual(wordCached.value.lines, wordRead.value.lines);
  await writeDocx('word-export.docx', wordText + wordTable);
  const wordExport = await call('export', { file_path: 'word-export.docx', format: 'text', output_dir: 'word-export' });
  assert.equal(wordExport.isError, false, JSON.stringify(wordExport));
  assert.match(await readFile(wordExport.value.bundle.mainFile, 'utf8'), /Installed Word ⊆[\s\S]*Packaged table cell/);

  const nativeMath = '<w:p><m:oMath><m:f><m:num><m:r><m:t>x</m:t></m:r></m:num><m:den><m:r><m:t>y</m:t></m:r></m:den></m:f></m:oMath></w:p>'
    + String.raw`<w:p><w:fldSimple w:instr=" EQ \r(z) "/></w:p>`;
  const expectMath = text => {
    assert.match(text, /\\frac\{x\}\{y\}[\s\S]*\\sqrt\{z\}/);
  };
  await writeDocx('word-math.docx', nativeMath);
  const mathRead = await call('read', { file_path: 'word-math.docx' });
  assert.equal(mathRead.isError, false, JSON.stringify(mathRead));
  expectMath(mathRead.value.lines.map(line => line.text).join('\n'));
  await writeDocx('word-math-export.docx', nativeMath);
  const mathExport = await call('export', { file_path: 'word-math-export.docx', format: 'text', output_dir: 'word-math-export' });
  assert.equal(mathExport.isError, false, JSON.stringify(mathExport));
  expectMath(await readFile(mathExport.value.bundle.mainFile, 'utf8'));

  await writeDocx('word-ole.docx', wordText + '<w:p><w:r><w:object><o:OLEObject ProgID="Equation.3" r:id="object"/></w:object></w:r></w:p>',
    [['object', 'oleObject', 'embeddings/math.bin']], { 'word/embeddings/math.bin': Buffer.from('Equation storage fixture') });
  const expectedSetup = result => {
    assert.equal(result.isError, true, JSON.stringify(result));
    assert.equal(result.error.info.code, 'DOCUMENT_SETUP_REQUIRED');
    assert.match(result.error.message, /dsh-document-io plugin details/);
  };
  expectedSetup(await call('read', { file_path: 'word-ole.docx' }));

  const bitmap = Buffer.alloc(58);
  bitmap.write('BM'); bitmap.writeUInt32LE(58, 2); bitmap.writeUInt32LE(54, 10);
  bitmap.writeUInt32LE(40, 14); bitmap.writeInt32LE(1, 18); bitmap.writeInt32LE(1, 22);
  bitmap.writeUInt16LE(1, 26); bitmap.writeUInt16LE(24, 28); bitmap.writeUInt32LE(4, 34);
  const sharp = pluginRequire('sharp');
  const png = await sharp({ create: { width: 1, height: 1, channels: 3, background: '#a05090' } }).png().toBuffer();
  const picture = id => `<w:p><w:r><w:pict><v:shape><v:imagedata r:id="${id}"/></v:shape></w:pict></w:r></w:p>`;
  await writeDocx('word-images.docx', wordText + picture('png') + picture('bmp'),
    [['png', 'image', 'media/image.png'], ['bmp', 'image', 'media/image.bmp']], { 'word/media/image.png': png, 'word/media/image.bmp': bitmap });
  const pictureReading = await call('read', { file_path: 'word-images.docx' });
  assert.equal(pictureReading.isError, false, JSON.stringify(pictureReading));
  const pictureUri = index => `docio://word-images.docx/body/pictures/${index}/preview.png`;
  for (let round = 0; round < 2; round++) {
    const nativeImage = await call('read_image', { file_path: pictureUri(1) });
    assert.equal(nativeImage.isError, false, JSON.stringify(nativeImage));
    const image = nativeImage.content.find(block => block.type === 'image')?.attachment;
    assert.ok(image);
    const pixels = await sharp((await attachments.readImage(image)).data).removeAlpha().raw().toBuffer();
    assert.deepEqual([...pixels], [160, 80, 144]);
  }
  expectedSetup(await call('read_image', { file_path: pictureUri(2) }));
  const invalidSelection = await call('read', { file_path: 'missing.pdf', sheet: 'Sheet1', range: 'A:A' });
  assert.equal(invalidSelection.isError, true);
  assert.match(invalidSelection.error.message, /range must be one A1 cell or a closed A1/);
  const pdf = pdfDocumentBytes([['Installed PDFium text']]);
  await writeFile(join(workspace, 'installed.pdf'), pdf);
  const pdfRead = await call('read', { file_path: 'installed.pdf' });
  assert.equal(pdfRead.isError, false, JSON.stringify(pdfRead));
  assert.match(JSON.stringify(pdfRead.value), /Installed PDFium text/);
  assert.deepEqual(await readFile(join(workspace, 'installed.pdf')), pdf);

  const calibration = pdfRenderCalibration();
  await writeFile(join(workspace, 'calibration.pdf'), calibration.bytes);
  const pdfImage = await call('read', { file_path: 'calibration.pdf', view: 'image', page: 1 });
  assert.equal(pdfImage.isError, false, JSON.stringify(pdfImage));
  const attachment = pdfImage.content.find(block => block.type === 'image')?.attachment;
  assert.ok(attachment);
  const stored = await attachments.readImage(attachment);
  const pdfExport = await call('export', { file_path: 'calibration.pdf', format: 'png', pages: '1', output_dir: 'pdf-export' });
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
    const result = await call('read', { file_path: 'range-styled.xlsx', view: 'image', sheet: '预算 表', range: 'A1:D6' });
    assert.equal(result.isError, false, JSON.stringify(result));
    assert.equal(result.value.label.evidence, 'worksheet range');
    assert.equal(result.value.label.sheet, '预算 表');
    assert.equal(result.value.label.range, 'A1:D6');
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
  console.log(JSON.stringify({ publicApply: true, setupInformationWithoutEnvironment: true, toolRegistration: true, stepAdmissionStable: true, agentLifecycleDuringStep: true, textDelegation: true, ebookReadingAndExport: true, wordReadingAndExportWithoutPython: true, wordMathReadingAndExportWithoutPython: true, wordPreviewWithoutPython: true, wordOleAndBitmapRequireSetup: true, selectionContract: true, pdfImageWithoutPython: true, pdfExportWithoutPython: true, ...(rangeFixture && { worksheetRangeWithoutPython: true }) }));
} finally { toolSet?.dispose(); await ctx.fiber.dispose(); }
