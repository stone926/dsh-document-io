import { mkdir, mkdtemp, readdir, rm, readFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { dirname, extname, isAbsolute, join, relative, resolve } from 'node:path';
import { createRequire } from 'node:module';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { spawnSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { assertAuditedRuntime, auditRange, ContinuationTracker, copyDevelopmentAudit, linkIsolatedPeers, quoteQueryPath } from './audit-contracts.js';
import { imageHasVariation } from './image-pixels.js';

const sourceRoot = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const supported = new Set(['.pdf', '.docx', '.pptx', '.xlsx', '.doc', '.xls', '.ppt']);
async function listFiles(directory) {
  const result = [];
  for (const entry of await readdir(directory, { withFileTypes: true })) {
    const path = join(directory, entry.name);
    if (entry.isDirectory() && !entry.isSymbolicLink()) result.push(...await listFiles(path));
    else if (entry.isFile()) result.push({ name: entry.name, path });
  }
  return result;
}
async function removePrivate(directory, prefix) {
  const inside = relative(tmpdir(), directory);
  if (!inside || inside.startsWith('..') || isAbsolute(inside) || !dirname(directory).startsWith(resolve(tmpdir())) || !directory.split(/[\\/]/).at(-1).startsWith(prefix)) throw new Error('Refusing an unexpected cleanup target');
  await rm(directory, { recursive: true, force: true });
}
function runtimeRoot() {
  if (process.env.DSH_RUNTIME_ROOT) return resolve(process.env.DSH_RUNTIME_ROOT);
  const npmCli = process.env.npm_execpath;
  const result = npmCli ? spawnSync(process.execPath, [npmCli, 'root', '-g'], { encoding: 'utf8' })
    : process.platform === 'win32' ? spawnSync('powershell.exe', ['-NoProfile', '-NonInteractive', '-Command', '& npm.cmd root -g; exit $LASTEXITCODE'], { encoding: 'utf8' })
      : spawnSync('npm', ['root', '-g'], { encoding: 'utf8' });
  if (result.error || result.status !== 0) throw new Error('Cannot locate the installed DSH runtime');
  return join(result.stdout.trim(), '@deepseek-ai/dsh');
}
function errorCode(error) { return error?.error?.info?.code ?? error?.code ?? 'UNCLASSIFIED_ERROR'; }
function viewIdentity(value) {
  const group = value?.groups?.[0];
  const source = value?.source ?? group?.source;
  return group ? `${group.file_path}\u0000${source?.mount ?? ''}\u0000${source?.version ?? ''}` : '';
}
/** An opaque resume window starts at the next line of the same leaf, or at line 1 of a new leaf. */
function continuesWindow(previous, next) {
  if (next?.isError) return false;
  const first = next?.value?.lines?.[0];
  if (!first) return false;
  const last = previous?.value?.lines?.at(-1);
  if (!last) return first.number === 1;
  const previousGroup = previous.value.groups?.[last.group];
  const nextGroup = next.value.groups?.[first.group];
  if (previousGroup && nextGroup && previousGroup.file_path === nextGroup.file_path) return first.number === last.number + 1;
  return first.number === 1;
}
async function pdfLanguage(worker, snapshot, pageCount, config) {
  try {
    let text = '';
    for (let page = 1; page <= Math.min(2, pageCount); page++) {
      const outputDir = join(snapshot.directory, `language-page-${page}`);
      await mkdir(outputDir);
      await worker.request('pdf_text_page', { source: snapshot.file, outputDir, format: 'pdf', page,
        config: { ...config, maxArtifactBytes: 16 * 1024 ** 2 } }, { timeoutMs: 10000 });
      text += (await readFile(join(outputDir, 'reading.txt'), 'utf8')).slice(0, 20000);
    }
    if ((text.match(/[\u4e00-\u9fff]/g)?.length ?? 0) >= 20) return 'Chinese-text-present';
    if ((text.match(/[A-Za-z]/g)?.length ?? 0) >= 100) return 'English-text-present';
  } catch {}
  return 'unavailable';
}
async function run() {
  const input = process.env.DSH_DOCUMENT_SOURCE_DIR;
  if (!input) throw new Error('Set DSH_DOCUMENT_SOURCE_DIR');
  const runtime = runtimeRoot();
  const runtimeManifest = await assertAuditedRuntime(runtime, sourceRoot);
  if (process.env.DSH_DOCUMENT_MANUAL_CHILD !== '1') {
    const fixture = await mkdtemp(join(tmpdir(), 'dsh-document-manual-runtime-'));
    try {
      const requireRuntime = createRequire(join(runtime, 'package.json'));
      const modules = resolve(dirname(requireRuntime.resolve('@deepseek-ai/cordis/package.json')), '..', '..');
      const copied = join(fixture, 'plugin');
      await copyDevelopmentAudit(sourceRoot, copied, ['manual-documents.mjs', 'image-pixels.js', 'session-fixture.js']);
      await linkIsolatedPeers({ runtimeModules: modules, pluginSource: sourceRoot, target: copied });
      const result = spawnSync(process.execPath, [join(copied, 'test/manual-documents.mjs')], { stdio: 'inherit', windowsHide: true, env: { ...process.env, DSH_DOCUMENT_MANUAL_CHILD: '1', DSH_RUNTIME_ROOT: runtime } });
      process.exitCode = result.status ?? 1;
    } finally { await removePrivate(fixture, 'dsh-document-manual-runtime-'); }
    return;
  }
  const requireHost = createRequire(join(sourceRoot, 'package.json'));
  const host = async name => import(pathToFileURL(requireHost.resolve(name)).href);
  const [{ Context, Service }, { ToolRuntime }, { apply: applyNativeRegistry }, { SystemPrompt }, { LocalFileSystem }, { LocalAttachmentStore }, fsPlugin, { createScope }, { createSession }, { createToolResultMessage }, { WorkspaceServices }, { mountAdapters }, { resolveSource }, observations] = await Promise.all([
    host('@deepseek-ai/cordis'), host('@deepseek-ai/dsh-tools'), host('@deepseek-ai/dsh-tool-registry-native'), host('@deepseek-ai/dsh-system-prompt'), host('@deepseek-ai/dsh-fs-local'), host('@deepseek-ai/dsh-attachment-local'), host('@deepseek-ai/dsh-tool-fs'), host('@deepseek-ai/dsh-scope'), import('./session-fixture.js'), host('@deepseek-ai/dsh-llm'), import('../dist/workspace-services.js'), import('../dist/index.js'), import('../dist/host/source.js'), host('@deepseek-ai/dsh-fs-observation-policy'),
  ]);
  const { OfficeKit } = await host('@deepseek-ai/dsh-office-kit');
  const privateRoot = await mkdtemp(join(tmpdir(), 'dsh-document-manual-data-'));
  const ctx = new Context();
  const sampleWorksheetRanges = process.env.DSH_DOCUMENT_RANGE_SAMPLE === '1';
  const services = new WorkspaceServices({}, { getOfficeProvider: () => ctx.officeKit });
  const service = services.forWorkspace(resolve(input));
  const cases = [];
  try {
    new SystemPrompt(ctx, SystemPrompt.Config({})); new ToolRuntime(ctx); applyNativeRegistry(ctx);
    new LocalFileSystem(ctx, LocalFileSystem.Config({ cwd: resolve(input) }));
    const attachments = new LocalAttachmentStore(ctx, LocalAttachmentStore.Config({ dshHome: join(privateRoot, 'attachments') }));
    const llm = new Service(ctx, 'llm'); llm.resolveModelInfo = async () => ({ inputModalities: ['text', 'image'] });
    const agents = new Service(ctx, 'agents');
    const workingDirectory = new Service(ctx, 'workingDirectory');
    workingDirectory.ensure = async agent => agent.session.header.cwd;
    workingDirectory.get = session => session.header.cwd;
    const agent = { session: { header: { id: 'docio-manual', cwd: resolve(input) }, requestHeader: () => ({ config: { provider: 'manual-contract', model: 'declared-vision' } }) }, options: {} };
    agents.list = () => [agent];
    const presetKey = {}, preset = createScope(ctx, presetKey);
    agent.ctx = createScope(ctx, agent, { parent: presetKey }).ctx;
    fsPlugin.apply(preset.ctx, fsPlugin.Config({})); observations.apply(ctx);
    await ctx.fiber.await();
    const owner = ctx.plugin({ name: 'manual-document-adapters', apply: scoped => mountAdapters(scoped, services, {}) });
    await owner.await();
    new OfficeKit(ctx, OfficeKit.Config({ outputDirectory: join(privateRoot, 'office-output'), maxConcurrentConversions: 1,
      maxInputBytes: service.config.maxInputBytes, maxSourceBytes: service.config.maxInputBytes, maxOutputBytes: service.config.maxInputBytes }));
    await ctx.fiber.await();
    let callNumber = 0;
    const call = async (name, args) => {
      const batch = await ctx.tools.execute({
        calls: [{ type: 'tool-call', id: `manual-${++callNumber}`, name, arguments: JSON.stringify(args) }],
        agent,
        signal: new AbortController().signal,
      });
      return batch.results[0].result;
    };
    const counters = {};
    const started = performance.now();
    const entries = (await listFiles(input)).sort((a, b) => a.path < b.path ? -1 : a.path > b.path ? 1 : 0);
    const unsupportedCounts = {};
    for (const entry of entries) {
      const extension = extname(entry.name).toLowerCase();
      if (!supported.has(extension)) { unsupportedCounts[extension || 'extensionless'] = (unsupportedCounts[extension || 'extensionless'] ?? 0) + 1; continue; }
      const format = extension.slice(1); counters[format] = (counters[format] ?? 0) + 1;
      const item = { id: `${format.toUpperCase()}-${String(counters[format]).padStart(3, '0')}`, format, path: entry.path };
      cases.push(item);
      const target = await ctx.fs.resolve(item.path); const stat = await ctx.fs.stat(target); item.target = target; item.version = stat.version;
      item.metrics = { id: item.id, format, bytes: stat.size, inspect: 'pending' };
      const before = performance.now(); let snapshot;
      try {
        const { source } = await resolveSource(ctx, { agent, signal: new AbortController().signal }, item.path, service.config.maxInputBytes);
        snapshot = await service.snapshot(source, format, new AbortController().signal);
        item.sourceHash = snapshot.hash;
        const inspector = service.inspectWorker(format);
        item.info = await inspector.request('inspect', { source: snapshot.file, format, config: service.config }, { timeoutMs: 30000 });
        if (format === 'pdf') item.metrics.language = await pdfLanguage(service.pdfTextWorker, snapshot, item.info.pageCount, service.config);
        item.metrics.inspect = 'ok'; item.metrics.pages = item.info.pageCount;
        item.metrics.externalRelationshipCount = item.info.externalRelationships?.length ?? 0; item.metrics.embeddedObjects = item.info.embeddedObjects ?? false;
        item.metrics.hiddenSlideCount = item.info.hiddenSlides?.length ?? 0;
      } catch (error) { item.metrics.inspect = errorCode(error); }
      finally {
        if (snapshot) {
          const inside = relative(service.root, snapshot.directory);
          if (!inside || inside.startsWith('..') || isAbsolute(inside)) throw new Error('Unexpected snapshot cleanup target');
          await rm(snapshot.directory, { recursive: true, force: true });
        }
      }
      item.metrics.inspectMs = Math.round(performance.now() - before);
      console.log(JSON.stringify({ event: 'inspect', ...item.metrics }));
    }
    const selected = [];
    const eligiblePdf = cases.filter(item => item.format === 'pdf' && item.metrics.inspect === 'ok').sort((a, b) => a.metrics.pages - b.metrics.pages || a.metrics.bytes - b.metrics.bytes);
    for (const language of ['Chinese-text-present', 'English-text-present']) {
      const candidate = eligiblePdf.find(item => item.metrics.language === language && !selected.includes(item));
      if (candidate) selected.push(candidate);
    }
    for (const candidate of eligiblePdf) { if (selected.filter(item => item.format === 'pdf').length >= 2) break; if (!selected.includes(candidate)) selected.push(candidate); }
    for (const format of ['docx', 'pptx', 'doc', 'ppt', 'xlsx', 'xls']) {
      const options = cases.filter(item => item.format === format && item.metrics.inspect === 'ok').sort((a, b) => {
        const blockedA = Number(a.metrics.externalRelationshipCount > 0 || a.metrics.embeddedObjects); const blockedB = Number(b.metrics.externalRelationshipCount > 0 || b.metrics.embeddedObjects);
        return blockedA - blockedB || a.metrics.bytes - b.metrics.bytes;
      });
      selected.push(...options.slice(0, ['xlsx', 'xls'].includes(format) ? options.length : 1));
    }
    const overlarge = cases.find(item => item.metrics.inspect === 'DOCUMENT_TOO_LARGE');
    if (overlarge) selected.push(overlarge);
    const requestedIds = process.env.DSH_DOCUMENT_SAMPLE_IDS?.split(',').map(id => id.trim()).filter(Boolean);
    if (requestedIds?.length) {
      selected.splice(0, selected.length, ...cases.filter(item => requestedIds.includes(item.id)));
      if (selected.length !== requestedIds.length) throw new Error('Requested anonymized sample IDs are unavailable');
    }
    if (process.env.DSH_DOCUMENT_ONLY_BOUNDARIES === '1') selected.splice(0, selected.length, ...(overlarge ? [overlarge] : []));
    for (const item of selected) {
      const metric = item.metrics; metric.selected = true;
      if (process.env.DSH_DOCUMENT_IMAGE_ONLY === '1') {
        const pages = (process.env.DSH_DOCUMENT_IMAGE_PAGES || '1,2').split(',').map(Number);
        if (!pages.length || pages.some(page => !Number.isSafeInteger(page) || page < 1)) throw new Error('Image pages must be positive integers');
        metric.images = []; item.imageRefs = [];
        for (const page of pages) {
          const before = performance.now();
          const result = await call('read_image', { query: `${quoteQueryPath(item.path)} | pages ${page}` });
          const imageMetric = { page, outcome: result.isError ? errorCode(result) : 'ok', milliseconds: Math.round(performance.now() - before) };
          metric.images.push(imageMetric);
          if (!result.isError) {
            const ref = result.content.find(block => block.type === 'image')?.attachment;
            const stored = await attachments.readImage(ref);
            const hash = createHash('sha256').update(stored.data).digest('hex');
            const previous = item.imageRefs.at(-1);
            item.imageRefs.push({ page, ref, hash });
            Object.assign(imageMetric, { width: ref.width, height: ref.height, bytes: ref.bytes, nonuniformPixels: await imageHasVariation(stored.data), differentFromPreviousPage: previous ? previous.hash !== hash : null });
            const session = createSession(`manual-replay-${item.id}-${page}`);
            const event = session.append('tool/result', { turn: 1, step: 1, message: createToolResultMessage({ callId: `manual-image-${item.id}-${page}`, content: result.content, isError: false }), meta: result.meta }, { surfaceOp: 'append' });
            const restored = createSession(session.id, { events: JSON.parse(JSON.stringify([event])), header: session.header });
            imageMetric.nativeAttachmentReplay = Boolean((await attachments.readImage(restored.deriveMessages()[0].content.find(block => block.type === 'image').attachment)).data.length);
          }
          console.log(JSON.stringify({ event: 'image-check', id: item.id, ...imageMetric }));
        }
        continue;
      }
      for (const phase of ['coldRead', 'warmRead', 'continuation', 'image']) {
        if (phase !== 'coldRead' && metric.coldRead !== 'ok') break;
        if (phase === 'continuation' && !item.read.value.window?.next) { metric.continuation = 'not-needed'; continue; }
        const before = performance.now();
        const continuation = new ContinuationTracker();
        const args = phase === 'image' ? { query: `${quoteQueryPath(item.path)} | pages 1` }
          : phase === 'continuation' ? continuation.next(item.read) : { query: `${quoteQueryPath(item.path)} | lines 1-`, limit: 40 };
        let result = await call(phase === 'image' ? 'read_image' : 'read', args);
        metric[`${phase}Ms`] = Math.round(performance.now() - before); metric[phase] = result.isError ? errorCode(result) : 'ok';
        if (!result.isError) {
          metric[`${phase}OutputBytes`] = result.content.filter(block => block.type === 'text').reduce((total, block) => total + Buffer.byteLength(block.text), 0);
          if (phase === 'coldRead') { item.read = result; metric.virtualLines = result.value.totalLines; metric.part = result.value.groups?.[0]?.part; metric.stop = result.value.window.stop; }
          if (phase === 'warmRead') metric.warmViewStable = JSON.stringify(result.value.lines) === JSON.stringify(item.read.value.lines) && viewIdentity(result.value) === viewIdentity(item.read.value);
          if (phase === 'continuation') {
            metric.contiguousWindows = continuesWindow(item.read, result);
            metric.continuationWindows = 1;
            try {
              for (let next; (next = continuation.next(result));) {
                const previous = result;
                result = await call('read', next);
                metric.continuationWindows++;
                if (result.isError) { metric.continuation = errorCode(result); break; }
                metric.contiguousWindows &&= continuesWindow(previous, result);
              }
            } catch (error) { metric.continuation = error.message; }
            metric.continuationStop = result.value?.window?.stop;
            metric.continuationMs = Math.round(performance.now() - before);
          }
          if (phase === 'image') {
            const ref = result.content.find(block => block.type === 'image')?.attachment;
            metric.imageEvidenceKind = result.value.images[0].label.evidence; metric.width = ref?.width; metric.height = ref?.height; metric.imageBytes = ref?.bytes;
            const session = createSession(`manual-replay-${item.id}`);
            const event = session.append('tool/result', { turn: 1, step: 1, message: createToolResultMessage({ callId: `manual-image-${item.id}`, content: result.content, isError: false }), meta: result.meta }, { surfaceOp: 'append' });
            const restored = createSession(session.id, { events: JSON.parse(JSON.stringify([event])), header: session.header });
            const replayRef = restored.deriveMessages()[0].content.find(block => block.type === 'image')?.attachment;
            metric.nativeAttachmentReplay = Boolean(replayRef && (await attachments.readImage(replayRef)).data.length);
            metric.nonuniformPixels = await imageHasVariation((await attachments.readImage(replayRef)).data);
            item.imageRef = replayRef;
          }
        }
        console.log(JSON.stringify({ event: 'phase', id: item.id, format: item.format, phase, outcome: metric[phase], milliseconds: metric[`${phase}Ms`] }));
      }
      if (metric.image === 'ok') {
        const reread = await call('read', { query: `${quoteQueryPath(item.path)} | lines 1-`, limit: 40 });
        metric.textStableAfterImage = !reread.isError && JSON.stringify(reread.value.lines) === JSON.stringify(item.read.value.lines) && viewIdentity(reread.value) === viewIdentity(item.read.value);
      }
      if (sampleWorksheetRanges && ['xlsx', 'xls'].includes(item.format) && metric.coldRead === 'ok') {
        const rawExport = await service.exportResource({ source: (await resolveSource(ctx, { agent, signal: new AbortController().signal }, item.path, service.config.maxInputBytes)).source,
          format: item.format, exportFormat: 'json', workspace: resolve(input), signal: new AbortController().signal });
        const rawFile = rawExport.files.find(file => file.name === rawExport.main);
        const workbook = rawFile ? JSON.parse(Buffer.from(rawFile.data).toString('utf8')) : null;
        const sheet = workbook?.sheets?.find(sheet => sheet.visibility === 'visible' || sheet.state === 'visible') ?? workbook?.sheets?.[0];
        if (sheet) {
          const before = performance.now();
          const region = await call('read_image', { query: `${quoteQueryPath(item.path)} | range ${auditRange(sheet.name, 'A1:D8')}` });
          metric.rangeImage = region.isError ? errorCode(region) : 'ok'; metric.rangeImageMs = Math.round(performance.now() - before);
          if (!region.isError) {
            const ref = region.content.find(block => block.type === 'image').attachment;
            const { label } = region.value.images[0];
            metric.rangeImageEvidenceKind = label.evidence;
            metric.rangeSelection = { sheet: label.sheet, range: label.range };
            metric.rangeNonuniformPixels = await imageHasVariation((await attachments.readImage(ref)).data);
            item.rangeRef = ref;
          }
          console.log(JSON.stringify({ event: 'range-check', id: item.id, outcome: metric.rangeImage, milliseconds: metric.rangeImageMs, nonuniformPixels: metric.rangeNonuniformPixels }));
        }
      }
    }
    const safetyCases = [
      cases.find(candidate => candidate.metrics.inspect === 'ok' && candidate.metrics.embeddedObjects),
      cases.find(candidate => candidate.metrics.inspect === 'ok' && candidate.metrics.externalRelationshipCount),
    ].filter(Boolean);
    for (const item of [...new Set(safetyCases)]) {
      const before = performance.now();
      const result = await call('read_image', { query: `${quoteQueryPath(item.path)} | pages 1` });
      item.metrics.safetyProbe = result.isError ? errorCode(result) : 'unexpected-success';
      item.metrics.safetyProbeMs = Math.round(performance.now() - before);
      item.metrics.safetyProbeAttachmentCount = result.content.filter(block => block.type === 'image').length;
      console.log(JSON.stringify({ event: 'safety-probe', id: item.id, outcome: item.metrics.safetyProbe, milliseconds: item.metrics.safetyProbeMs, attachments: item.metrics.safetyProbeAttachmentCount }));
    }
    await services.close();
    for (const item of cases) {
      item.metrics.sourceUnchanged = (await ctx.fs.stat(item.target))?.version === item.version;
      if (item.sourceHash) {
        const { source } = await resolveSource(ctx, { agent, signal: new AbortController().signal }, item.path, service.config.maxInputBytes);
        const hash = createHash('sha256');
        for await (const bytes of await source.open()) hash.update(bytes);
        item.metrics.sourceHashUnchanged = hash.digest('hex') === item.sourceHash;
      }
      if (item.imageRef) item.metrics.attachmentAfterCacheCleanup = Boolean((await attachments.readImage(item.imageRef)).data.length);
      if (item.rangeRef) item.metrics.rangeAttachmentAfterCacheCleanup = Boolean((await attachments.readImage(item.rangeRef)).data.length);
      for (const image of item.imageRefs ?? []) item.metrics.images.find(metric => metric.page === image.page).attachmentAfterCacheCleanup = Boolean((await attachments.readImage(image.ref)).data.length);
    }
    const imageCases = selected.filter(item => item.imageRefs?.length);
    const crossDocumentImages = imageCases.length === 2 ? imageCases[0].imageRefs.map(image => ({ page: image.page, differentBetweenSamples: image.hash !== imageCases[1].imageRefs.find(other => other.page === image.page)?.hash })) : [];
    console.log(JSON.stringify({ event: 'report', dshVersion: runtimeManifest.version, supportedCount: cases.length, unsupportedCounts, officeInputPolicy: 'source-content', maxInputBytes: service.config.maxInputBytes, maxDocumentPages: service.config.maxDocumentPages, liveExternalModel: false, actualWebUi: false, durationMs: Math.round(performance.now() - started), crossDocumentImages, documents: cases.map(item => item.metrics) }));
  } finally {
    await services.close(); await ctx.fiber.dispose();
    await removePrivate(privateRoot, 'dsh-document-manual-data-');
  }
}
run().catch(() => { console.error('Manual document run failed; inspect local execution state without publishing source paths or document content.'); process.exitCode = 1; });
