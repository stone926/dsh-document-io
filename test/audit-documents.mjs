import { cp, mkdir, mkdtemp, readdir, readFile, writeFile, rename, rm } from 'node:fs/promises';
import { createHash, randomUUID } from 'node:crypto';
import { createRequire } from 'node:module';
import { homedir, tmpdir } from 'node:os';
import { dirname, extname, join, relative, resolve, isAbsolute } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { spawnSync } from 'node:child_process';
import { parseArgs } from 'node:util';
import { assertAuditedRuntime, ContinuationTracker, readSummary, bundleSummary, copyDevelopmentAudit, linkIsolatedPeers, auditSelection } from './audit-contracts.js';

const pluginSource = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const types = ['pdf', 'docx', 'pptx', 'xlsx', 'doc', 'xls', 'ppt'];
const { values } = parseArgs({ options: { input: { type: 'string' }, workspace: { type: 'string' }, output: { type: 'string' },
  only: { type: 'string' }, selection: { type: 'string' }, python: { type: 'string' }, 'image-pages': { type: 'string' },
  mode: { type: 'string', default: 'development' }, tarball: { type: 'string' }, home: { type: 'string' }, profile: { type: 'string' },
  resume: { type: 'boolean', default: false }, smoke: { type: 'boolean', default: false } } });
if (!values.input) throw new Error('--input is required.');
if (values.only && values.selection) throw new Error('--only and --selection are mutually exclusive.');
if (!['development', 'installed'].includes(values.mode)) throw new Error('--mode must be development or installed.');
if (values.mode === 'installed' && !values.tarball) throw new Error('--mode installed requires --tarball; release evidence must bind the consumed artifact.');
if (values.mode === 'development' && values.tarball) throw new Error('--tarball requires --mode installed.');
if (values.mode === 'installed' && (!values.home?.trim() || !values.profile?.trim())) throw new Error('--mode installed requires explicit --home and --profile for the prepared Host profile binding.');
if (values.mode === 'installed' && values.python !== undefined) throw new Error('--python is development-only; installed audits use the prepared Host profile binding.');
if (values.mode === 'development' && (values.home !== undefined || values.profile !== undefined)) throw new Error('--home and --profile require --mode installed.');
if (values.profile && (values.profile.length > 128 || /[\\/\u0000-\u001f\u007f]/.test(values.profile) || ['.', '..'].includes(values.profile))) throw new Error('--profile must be one valid Host profile directory name.');
const workspace = resolve(values.workspace ?? process.cwd());
const input = resolve(values.input);
const cacheRoot = join(workspace, '.agents', 'docio', 'cache');
const requestedHome = values.home ?? (process.env.DSH_HOME?.trim() || join(homedir(), '.dsh'));
const expandedHome = requestedHome === '~' ? homedir() : /^~[/\\]/.test(requestedHome) ? resolve(homedir(), requestedHome.slice(2)) : resolve(requestedHome);
const hostSelection = values.mode === 'installed' ? { home: expandedHome, profile: values.profile } : null;
const dataHome = join(expandedHome, 'document-io');
const defaultPython = join(dataHome, 'venv', process.platform === 'win32' ? 'Scripts/python.exe' : 'bin/python');
const python = values.python ?? process.env.DSH_DOCUMENT_PYTHON ?? defaultPython;
const output = resolve(process.env.DSH_DOCUMENT_AUDIT_OUTPUT ?? values.output ?? join(workspace, '.agents', 'docio', 'export', `corpus-audit-${randomUUID()}`));
const digest = data => createHash('sha256').update(data).digest('hex');
const tarball = values.tarball ? resolve(values.tarball) : null;

async function removeOwned(parent, path, prefix) {
  const rel = relative(resolve(parent), resolve(path));
  if (!rel || isAbsolute(rel) || rel.startsWith('..') || !rel.startsWith(prefix)) throw new Error('Unexpected audit cleanup target');
  await rm(path, { recursive: true, force: true });
}
async function enumerate(root) {
  const entries = [];
  for (const entry of await readdir(root, { withFileTypes: true })) {
    const path = join(root, entry.name);
    if (entry.isDirectory() && !entry.isSymbolicLink() && !['.agents', '.git', 'node_modules', '.venv'].includes(entry.name)) entries.push(...await enumerate(path));
    else if (entry.isFile() && types.includes(extname(entry.name).slice(1).toLowerCase())) entries.push(path);
  }
  return entries.sort();
}
async function codeFingerprint() {
  const hash = createHash('sha256');
  async function visit(directory) {
    for (const entry of (await readdir(directory, { withFileTypes: true })).sort((a, b) => a.name.localeCompare(b.name))) {
      if (entry.name.startsWith('__') && entry.isDirectory()) continue;
      const path = join(directory, entry.name);
      if (entry.isDirectory()) await visit(path);
      else if (/\.(ts|js|py)$/.test(entry.name)) { hash.update(relative(pluginSource, path)); hash.update(await readFile(path)); }
    }
  }
  await visit(join(pluginSource, 'src'));
  await visit(join(pluginSource, 'worker', 'dsh_document_worker'));
  return hash.digest('hex');
}
async function bootstrap() {
  if (values.mode === 'installed') return bootstrapInstalled();
  const npm = process.env.npm_execpath;
  const located = process.env.DSH_RUNTIME_ROOT ? null : npm ? spawnSync(process.execPath, [npm, 'root', '-g'], { encoding: 'utf8' })
    : spawnSync(process.platform === 'win32' ? 'powershell.exe' : 'npm', process.platform === 'win32' ? ['-NoProfile', '-NonInteractive', '-Command', '& npm.cmd root -g; exit $LASTEXITCODE'] : ['root', '-g'], { encoding: 'utf8', windowsHide: true });
  if (located && (located.error || located.status !== 0)) throw new Error('Cannot locate installed DSH');
  const runtime = resolve(process.env.DSH_RUNTIME_ROOT ?? join(located.stdout.trim(), '@deepseek-ai', 'dsh'));
  await assertAuditedRuntime(runtime, pluginSource);
  const require = createRequire(join(runtime, 'package.json'));
  const modules = resolve(dirname(require.resolve('@deepseek-ai/cordis/package.json')), '..', '..');
  await mkdir(cacheRoot, { recursive: true });
  const fixture = await mkdtemp(join(cacheRoot, 'audit-runtime-'));
  try {
    const copied = join(fixture, 'plugin');
    await copyDevelopmentAudit(pluginSource, copied, 'audit-documents.mjs');
    await linkIsolatedPeers({ runtimeModules: modules, pluginSource, target: copied });
    console.log(JSON.stringify({ event: 'audit-start', input, output, smoke: values.smoke, officeInputPolicy: 'source-content-1' }));
    const childArgs = ['--mode', 'development', '--input', input, '--workspace', workspace, '--output', output,
      '--python', /[/\\]/.test(python) ? resolve(python) : python,
      ...(values.only ? ['--only', values.only] : []), ...(values.selection ? ['--selection', resolve(values.selection)] : []),
      ...(values['image-pages'] ? ['--image-pages', values['image-pages']] : []),
      ...['resume', 'smoke'].filter(key => values[key]).map(key => `--${key}`)];
    const result = spawnSync(process.execPath, [join(copied, 'test', 'audit-documents.mjs'), ...childArgs], {
      cwd: workspace, stdio: 'inherit', windowsHide: true, env: { ...process.env, DSH_DOCUMENT_AUDIT_CHILD: '1', DSH_DOCUMENT_AUDIT_OUTPUT: output },
    });
    if (result.error) throw result.error;
    process.exitCode = result.status ?? 1;
  } finally { await removeOwned(cacheRoot, fixture, 'audit-runtime-'); }
}

async function bootstrapInstalled() {
  const npm = process.env.npm_execpath;
  if (!npm || !/npm-cli\.(?:js|cjs)$/.test(npm)) throw new Error('Installed audit must run through npm run test:corpus -- --mode installed --tarball <file> ...');
  const bytes = await readFile(tarball), sha256 = digest(bytes);
  const fixture = await mkdtemp(join(tmpdir(), 'docio-installed-audit-'));
  const npmRun = args => {
    const result = spawnSync(process.execPath, [npm, '--cache', join(fixture, 'npm-cache'), '--fetch-retries=0', '--fetch-timeout=20000', ...args], { cwd: fixture, encoding: 'utf8', windowsHide: true, maxBuffer: 16 * 1024 * 1024 });
    if (result.error) throw result.error;
    if (result.status !== 0) throw new Error(result.stderr || result.stdout || 'Installed audit dependency installation failed');
  };
  try {
    const candidate = join(fixture, 'candidate.tgz');
    await writeFile(candidate, bytes);
    await writeFile(join(fixture, 'package.json'), JSON.stringify({ name: 'docio-installed-audit', private: true, type: 'module' }));
    npmRun(['install', '--ignore-scripts', '--no-audit', '--no-fund', '--omit=dev', candidate]);
    const installedManifest = JSON.parse(await readFile(join(fixture, 'node_modules/dsh-document-io/package.json'), 'utf8'));
    const sourceManifest = JSON.parse(await readFile(join(pluginSource, 'package.json'), 'utf8'));
    const fixtures = ['@deepseek-ai/dsh-tool-executor-native', '@deepseek-ai/dsh-system-prompt', '@deepseek-ai/dsh-fs-local', '@deepseek-ai/dsh-attachment-local', '@deepseek-ai/dsh-fs-observation-policy', '@deepseek-ai/dsh-office-kit', '@deepseek-ai/dsh-api-workspace-files'];
    npmRun(['install', '--ignore-scripts', '--no-audit', '--no-fund', ...fixtures.map(name => {
      const version = installedManifest.peerDependencies?.[name] ?? sourceManifest.devDependencies?.[name];
      if (!version) throw new Error(`Missing audit Host fixture version: ${name}`);
      return `${name}@${version}`;
    })]);
    await mkdir(join(fixture, 'test'));
    for (const name of ['audit-documents.mjs', 'audit-contracts.js']) await cp(join(pluginSource, 'test', name), join(fixture, 'test', name));
    const childArgs = ['--mode', 'installed', '--tarball', candidate, '--input', input, '--workspace', workspace, '--output', output,
      '--home', hostSelection.home, '--profile', hostSelection.profile,
      ...(values.only ? ['--only', values.only] : []), ...(values.selection ? ['--selection', resolve(values.selection)] : []),
      ...(values['image-pages'] ? ['--image-pages', values['image-pages']] : []),
      ...['resume', 'smoke'].filter(key => values[key]).map(key => `--${key}`)];
    console.log(JSON.stringify({ event: 'audit-start', mode: 'installed', tarballSha256: sha256, hostSelection, input, output, smoke: values.smoke }));
    const result = spawnSync(process.execPath, [join(fixture, 'test', 'audit-documents.mjs'), ...childArgs], {
      cwd: workspace, stdio: 'inherit', windowsHide: true, env: { ...process.env, DSH_HOME: hostSelection.home, DSH_DOCUMENT_AUDIT_CHILD: '1', DSH_DOCUMENT_AUDIT_OUTPUT: output, DSH_DOCUMENT_AUDIT_TARBALL_SHA256: sha256, DSH_DOCUMENT_AUDIT_ORIGINAL_TARBALL: tarball },
    });
    if (result.error) throw result.error;
    if (digest(await readFile(tarball)) !== sha256 || digest(await readFile(candidate)) !== sha256) throw new Error('Audit tarball changed while being consumed.');
    process.exitCode = result.status ?? 1;
  } finally { await removeOwned(tmpdir(), fixture, 'docio-installed-audit-'); }
}

function failure(result) {
  const error = result.error ?? result;
  const message = error.message ?? String(error);
  const code = error.info?.code ?? error.code ?? 'UNCLASSIFIED_ERROR';
  const reason = error.reason ?? error.info?.reason ?? /reason: ([^;)]+)/.exec(message)?.[1] ?? null;
  const resourcePolicy = ['active-or-embedded-content', 'active-or-encrypted-content', 'external-content', 'unsafe-office-input'].includes(reason);
  const coverageBoundary = ['legacy-drawing-or-object-unsupported', 'legacy-inline-picture-unsupported'].includes(reason);
  return { status: 'failed', code, reason,
    stage: error.stage ?? /stage: ([^;)]+)/.exec(message)?.[1] ?? null,
    classification: resourcePolicy || /(?:ISOLATION|POLICY|PERMISSION|SANDBOX|DENIED)/.test(code) ? 'policy-blocked' : coverageBoundary ? 'validation-coverage-limit' : 'unreviewed' };
}

async function run() {
  const require = createRequire(import.meta.url);
  const host = name => import(pathToFileURL(require.resolve(name)).href);
  const [{ Context, Service }, { ToolRuntime }, { apply: applyNativeExecutor }, { SystemPrompt }, { LocalFileSystem }, { LocalAttachmentStore }, { createScope }, fsPlugin, observations,
    { OfficeKit }, privateApi, plugin] = await Promise.all([
    host('@deepseek-ai/cordis'), host('@deepseek-ai/dsh-tools'), host('@deepseek-ai/dsh-tool-executor-native'), host('@deepseek-ai/dsh-system-prompt'), host('@deepseek-ai/dsh-fs-local'),
    host('@deepseek-ai/dsh-attachment-local'), host('@deepseek-ai/dsh-scope'), host('@deepseek-ai/dsh-tool-fs'), host('@deepseek-ai/dsh-fs-observation-policy'),
    host('@deepseek-ai/dsh-office-kit'), values.mode === 'development' ? Promise.all([import('../dist/workspace-services.js'), import('../dist/host/index.js')]) : null,
    values.mode === 'development' ? import('../dist/index.js') : import('dsh-document-io'),
  ]);
  const { Config, apply, mountAdapters } = plugin;
  const WorkspaceServices = privateApi?.[0].WorkspaceServices, resolveSource = privateApi?.[1].resolveSource;
  await mkdir(output, { recursive: true });
  const reportFile = join(output, 'audit.json');
  const fingerprint = values.mode === 'installed' ? digest(await readFile(tarball)) : await codeFingerprint();
  if (values.mode === 'installed' && fingerprint !== process.env.DSH_DOCUMENT_AUDIT_TARBALL_SHA256) throw new Error('Installed audit candidate SHA-256 does not match the frozen artifact.');
  const report = values.resume ? JSON.parse(await readFile(reportFile, 'utf8')) : { schema: 'docio-corpus-audit-3', mode: values.mode, ...(hostSelection ? { hostSelection } : {}), input, workspace, output, documents: [], runs: [] };
  if (report.schema !== 'docio-corpus-audit-3') throw new Error('Resume requires a v5 corpus audit; use a new output directory for older reports.');
  if (report.input !== input || report.workspace !== workspace) throw new Error('Resume must use the original input/workspace');
  if ((report.mode ?? 'development') !== values.mode) throw new Error('Resume cannot mix development-module evidence with installed-package evidence.');
  if (hostSelection && (report.hostSelection?.home !== hostSelection.home || report.hostSelection?.profile !== hostSelection.profile)) throw new Error('Resume must use the original explicitly selected Host home/profile; older installed reports require a new output directory.');
  const runRecord = { codeFingerprint: fingerprint, mode: values.mode, releaseEvidence: false,
    ...(values.mode === 'installed' ? { tarballSha256: fingerprint, hostSelection } : {}), startedAt: new Date().toISOString(), smoke: values.smoke,
    boundaries: values.mode === 'installed' ? ['Public read/export tools with a simulated Host boot context and an existing profile binding; environment initialization and the GUI journey are outside this audit.', 'Public read/export tools only; private worker inspect preflight is unavailable through the package API.'] : ['Development modules are used; this run is not release evidence.'],
    officeInputPolicy: 'source-content-1', imagePages: values['image-pages'] ?? (values.smoke ? '1' : 'all'), completed: false };
  report.runs.push(runRecord);
  const save = async () => { await writeFile(reportFile + '.partial', JSON.stringify(report, null, 2)); await rename(reportFile + '.partial', reportFile); };
  const attachmentsParent = join(tmpdir(), 'docio-audit-attachments');
  await mkdir(attachmentsParent, { recursive: true });
  const attachmentRoot = await mkdtemp(join(attachmentsParent, 'corpus-'));
  const ctx = new Context();
  const config = Config({ ...(values.mode === 'development' ? { pythonPath: python } : {}), enableWorksheetRangeImages: true });
  const services = values.mode === 'development' ? new WorkspaceServices(config, { getOfficeProvider: () => ctx.officeKit }) : null;
  const service = services?.forWorkspace(workspace);
  const limits = service?.config ?? config;
  const attachmentChecks = [];
  let serial = 0;
  try {
    if (hostSelection) {
      ctx.provide('dshHomePath', () => hostSelection.home);
      const packages = new Service(ctx, 'pluginPackages');
      packages.resolution = { profilesDir: join(hostSelection.home, 'profiles'), profileDir: join(hostSelection.home, 'profiles', hostSelection.profile) };
    }
    new SystemPrompt(ctx, {}); new ToolRuntime(ctx); applyNativeExecutor(ctx);
    new LocalFileSystem(ctx, LocalFileSystem.Config({ cwd: workspace }));
    const attachments = new LocalAttachmentStore(ctx, LocalAttachmentStore.Config({ dshHome: attachmentRoot }));
    const llm = new Service(ctx, 'llm'); llm.resolveModelInfo = async () => ({ inputModalities: ['text', 'image'] });
    const agents = new Service(ctx, 'agents');
    const workingDirectory = new Service(ctx, 'workingDirectory');
    workingDirectory.ensure = async agent => agent.session.header.cwd;
    workingDirectory.get = session => session.header.cwd;
    const presetKey = {}, preset = createScope(ctx, presetKey);
    fsPlugin.apply(preset.ctx, fsPlugin.Config({})); observations.apply(ctx);
    const agent = { session: { header: { id: 'docio-corpus-audit', cwd: workspace }, requestHeader: () => ({ config: { provider: 'audit', model: 'declared-vision' } }) }, options: {} };
    agent.ctx = createScope(ctx, agent, { parent: presetKey }).ctx;
    agents.list = () => [agent];
    new OfficeKit(ctx, OfficeKit.Config({ outputDirectory: join(attachmentRoot, 'office-output'), maxConcurrentConversions: 1,
      maxInputBytes: limits.maxInputBytes, maxOutputBytes: limits.maxArtifactBytes ?? 100 * 1024 * 1024 }));
    await ctx.fiber.await();
    const owner = ctx.plugin({ name: 'docio-corpus-audit', apply: scope => values.mode === 'installed' ? apply(scope, config) : mountAdapters(scope, services, config) });
    await owner.await();
    const all = await enumerate(input), counts = {};
    const selected = values.only?.split(',');
    const selectedNames = values.selection ? JSON.parse(await readFile(resolve(values.selection), 'utf8')) : null;
    if (selectedNames && (!Array.isArray(selectedNames) || !selectedNames.length || selectedNames.some(name => typeof name !== 'string' || !name))) throw new Error('--selection must contain a nonempty JSON array of input-relative filenames.');
    if (selectedNames && selectedNames.some(name => !all.some(path => relative(input, path).split(/[\\/]/).join('/') === name.split(/[\\/]/).join('/')))) throw new Error('A selected corpus filename is missing.');
    report.corpusCount = all.length;
    report.limits = Object.fromEntries(['maxInputBytes', 'maxDocumentPages', 'maxSelectedCells', 'maxWorkbookCells', 'maxRangeCells', 'parseTimeoutMs', 'totalTimeoutMs', 'maxArtifactBytes'].map(key => [key, limits[key] ?? null]));
    for (const path of all) {
      const format = extname(path).slice(1).toLowerCase();
      counts[format] = (counts[format] ?? 0) + 1;
      const id = `${format.toUpperCase()}-${String(counts[format]).padStart(3, '0')}`;
      if (selected && !selected.includes(id)) continue;
      if (selectedNames && !selectedNames.some(name => relative(input, path).split(/[\\/]/).join('/') === name.split(/[\\/]/).join('/'))) continue;
      const before = await readFile(path);
      const sourceSha256 = digest(before);
      const selection = auditSelection({ smoke: values.smoke, imagePages: values['image-pages'], officeInputPolicy: 'source-content-1' }, format);
      const record = { id, sourceName: relative(input, path), format, bytes: before.length, sourceSha256, codeFingerprint: fingerprint, mode: values.mode,
        smoke: values.smoke, selection, operations: {}, complete: false };
      const prior = report.documents.findIndex(item => item.sourceName === record.sourceName);
      if (prior < 0) report.documents.push(record); else report.documents[prior] = record;
      await save();
      const directory = join(output, id, randomUUID().slice(0, 8));
      console.log(JSON.stringify({ event: 'document-start', id, bytes: before.length }));
      const signal = new AbortController().signal;
      let snapshot;
      try {
        if (!service) { record.inspection = { status: 'not-run', boundary: 'Installed package audit uses public tools; private worker inspection is not part of this API.' }; }
        else {
          const { source } = await resolveSource(ctx, { agent, signal }, path, service.config.maxInputBytes);
          snapshot = await service.snapshot(source, format, signal);
          const info = await service.inspectWorker(format).request('inspect', { source: snapshot.file, format, config: service.config }, { signal, timeoutMs: 30000 });
          record.inspection = { status: 'ok', ...info };
        }
      } catch (error) { record.inspection = failure(error); }
      finally { if (snapshot) await removeOwned(service.root, snapshot.directory, 'jobs'); }
      const invoke = async (key, name, args) => {
        const started = performance.now();
        const batch = await ctx.tools.execute({
          calls: [{ type: 'tool-call', id: `corpus-${++serial}`, name, arguments: JSON.stringify({ file_path: path, ...args }) }],
          agent,
          signal,
        });
        const result = batch.results[0].result;
        const operation = result.isError ? failure(result) : { status: 'ok' };
        if (operation.status === 'failed' && operation.classification === 'unreviewed') {
          const basis = [record.inspection, record.operations.read].find(prior => prior?.code === operation.code && ['policy-blocked', 'validation-coverage-limit'].includes(prior.classification));
          if (basis) { operation.classification = basis.classification; operation.policyBasis = { code: basis.code, reason: basis.reason }; }
        }
        operation.milliseconds = Math.round(performance.now() - started);
        record.operations[key] = operation;
        if (!result.isError && name === 'export') {
          operation.result = bundleSummary(result.value);
          const bundle = operation.result.bundle;
          const manifestBytes = await readFile(bundle.manifestPath);
          const manifest = JSON.parse(manifestBytes);
          if (manifest.status !== 'complete' || !Array.isArray(manifest.files)) throw new Error(`${id} invalid export manifest`);
          operation.result.manifest = { status: manifest.status, source: manifest.source, format: manifest.format,
            representation: manifest.representation, selection: manifest.selection, main: manifest.main, sha256: digest(manifestBytes) };
          bundle.files = manifest.files.map(item => ({ ...item, path: resolve(bundle.directory, item.relativePath) }));
          for (const item of bundle.files) {
            const inside = relative(bundle.directory, item.path), inOutput = relative(output, item.path);
            if (!inside || isAbsolute(inside) || inside.startsWith('..') || !inOutput || isAbsolute(inOutput) || inOutput.startsWith('..')) throw new Error(`${id} invalid export file`);
            const bytes = await readFile(item.path);
            if (bytes.length !== item.bytes || digest(bytes) !== item.sha256) throw new Error(`${id} export hash mismatch`);
            if (item.path.endsWith('.png') && !bytes.subarray(0, 8).equals(Buffer.from('89504e470d0a1a0a', 'hex'))) throw new Error(`${id} invalid PNG`);
            item.sha256 = digest(bytes);
          }
        }
        if (!result.isError && name === 'read' && result.value.kind === 'docio-image') {
          const ref = result.content.find(block => block.type === 'image')?.attachment;
          if (!ref) throw new Error(`${id} missing attachment`);
          const image = await attachments.readImage(ref);
          operation.image = { width: ref.width, height: ref.height, bytes: ref.bytes, sha256: digest(image.data) };
          operation.document = { resourceUri: result.value.resourceUri, label: result.value.label,
            source: result.value.source };
          attachmentChecks.push({ ref, sha256: operation.image.sha256 });
        }
        if (!result.isError && name === 'read' && result.value.kind === 'docio-text') {
          operation.view = readSummary(result.value);
          operation.noteCodes = result.value.notes.map(note => note.code);
        }
        await save();
        console.log(JSON.stringify({ event: 'operation', id, operation: key, status: operation.status, code: operation.code, reason: operation.reason, milliseconds: operation.milliseconds }));
        return result;
      };
      const read = await invoke('read', 'read', { limit: selection.readLimit });
      if (!read.isError && read.value?.kind === 'docio-text') {
        const replay = await invoke('read-resource-replay', 'read', { file_path: read.value.resourceUri, limit: selection.readLimit });
        record.resourceReplayIdentical = !replay.isError && JSON.stringify(replay.value) === JSON.stringify(read.value);
        if (!record.resourceReplayIdentical) throw new Error(`${id} resource replay changed the initial window`);
      }
      const continuation = new ContinuationTracker();
      let current = read, window = 0;
      try {
        for (let next; window < selection.maxContinuations && (next = continuation.next(current));) current = await invoke(`read-continuation-${++window}`, 'read', next);
        record.continuation = { windows: window, stop: current.value?.window?.stop, nextAvailable: Boolean(current.value?.window?.next),
          selectedBoundary: values.smoke && Boolean(current.value?.window?.next) ? 'smoke-window-selection' : null };
      } catch (error) { record.operations['read-continuation-boundary'] = { status: 'blocked', code: error.message, classification: 'runner-boundary' }; }
      const references = [...(read.value?.related ?? []), ...(current.value?.related ?? [])];
      const picture = references.find(ref => ref.kind === 'image' && /figures\/|assets\//.test(ref.uri ?? ''));
      const grid = references.find(ref => ref.kind === 'grid');
      const data = references.find(ref => ref.kind === 'data');
      if (picture) await invoke('read-image-resource', 'read', { file_path: picture.uri });
      if (grid) {
        await invoke('read-grid-resource', 'read', { file_path: grid.uri, limit: 80 });
        await invoke('export-grid-csv', 'export', { file_path: grid.uri, format: 'csv', output_dir: join(directory, 'grid-csv') });
      }
      if (data) await invoke('read-data-resource', 'read', { file_path: data.uri, limit: 20 });
      for (const [kind, pattern] of Object.entries({
        native: /\/pages\/\d+\/native\.txt$/,
        structure: /^docio:\/\/[^/]+\/(?:pages\/[1-9]\d*\/)?data\.json$/,
        'source-map': /\/source-map\.json$/,
        'figure-metadata': /\/figures\/[1-9]\d*\/meta\.json$/,
        'figure-image': /\/figures\/[1-9]\d*\/image\.png$/,
        'page-image': /\/(?:pages|slides)\/\d+\/image\.png$/,
      })) {
        const reference = references.find(ref => pattern.test(ref.uri ?? ''));
        if (reference) await invoke(`read-resource-${kind}`, 'read', {
          file_path: reference.uri, ...(reference.kind === 'image' ? {} : { limit: 80 }),
        });
      }
      await invoke('read-image', 'read', { view: 'image', page: 1 });
      for (const exported of ['json', 'text', 'markdown', 'html']) {
        if (Object.entries(record.operations).some(([name, operation]) => name.startsWith('read') && ['DOCUMENT_TIMEOUT', 'DOCUMENT_PROCESS_CLEANUP_FAILED'].includes(operation.code))) {
          record.operations[`export-${exported}`] = { status: 'blocked', blockedBy: 'read', classification: 'unreviewed' };
          continue;
        }
        await invoke(`export-${exported}`, 'export', { format: exported, ...(selection.exportPages ? { pages: selection.exportPages } : {}), output_dir: join(directory, exported) });
      }
      const images = await invoke('export-png', 'export', { format: 'png', pages: selection.imagePages, output_dir: join(directory, 'png') });
      const lastImagePage = !images.isError ? Math.max(0, ...images.value.bundle.files.map(item => /page-(\d+)\.png$/.exec(item.relativePath)?.[1] ?? 0).map(Number)) : 0;
      if (lastImagePage > 1) await invoke('read-image-last', 'read', { view: 'image', page: lastImagePage });
      if (!read.isError && ['xls', 'xlsx'].includes(format)) {
        const bundleResult = record.operations['export-json']?.result;
        const book = bundleResult?.manifest?.main ? join(bundleResult.bundle.directory, bundleResult.manifest.main) : null;
        const parsed = book ? JSON.parse(await readFile(book, 'utf8')) : null;
        const sheet = parsed?.sheets?.find(item => item.state === 'visible' || item.visibility === 'visible') ?? parsed?.sheets?.[0];
        if (sheet) {
          await invoke('read-selected', 'read', { sheet: sheet.name, range: 'A1:D6', limit: 40 });
          await invoke('export-selected-json', 'export', { format: 'json', sheet: sheet.name, range: 'A1:D6', output_dir: join(directory, 'selected-json') });
          await invoke('read-image-range', 'read', { view: 'image', sheet: sheet.name, range: 'A1:D6' });
        }
      }
      record.sourceUnchanged = digest(await readFile(path)) === sourceSha256;
      if (!record.sourceUnchanged) throw new Error(`${id} source changed`);
      record.complete = true;
      await save();
    }
    await owner.dispose();
    await services?.close();
    for (const { ref, sha256 } of attachmentChecks) if (digest((await attachments.readImage(ref)).data) !== sha256) throw new Error('Attachment did not survive cache cleanup');
    for (const record of report.documents) for (const operation of Object.values(record.operations)) for (const item of operation.result?.bundle?.files ?? []) {
      if (digest(await readFile(item.path)) !== item.sha256) throw new Error('Export did not survive cache cleanup');
    }
    report.validation = { sourceHashesUnchanged: report.documents.every(record => record.sourceUnchanged), exportsSurviveCacheCleanup: true, attachmentsSurviveCacheCleanup: true };
    if (values.mode === 'installed' && (digest(await readFile(tarball)) !== fingerprint || digest(await readFile(process.env.DSH_DOCUMENT_AUDIT_ORIGINAL_TARBALL)) !== fingerprint)) throw new Error('Installed audit candidate changed during document operations.');
    runRecord.completed = true; runRecord.finishedAt = new Date().toISOString();
    report.summary = { documents: report.documents.length, completeDocuments: report.documents.filter(record => record.complete).length,
      operations: report.documents.flatMap(record => Object.values(record.operations)).reduce((counts, operation) => ({ ...counts, [operation.status]: (counts[operation.status] ?? 0) + 1 }), {}) };
    runRecord.releaseEvidence = values.mode === 'installed' && report.documents.length > 0 && report.documents.every(record =>
      record.mode === 'installed' && record.codeFingerprint === fingerprint && record.complete && Object.values(record.operations).every(operation => operation.status === 'ok'));
    await save();
    console.log(JSON.stringify({ event: 'audit-complete', reportFile, ...report.summary }));
  } finally {
    await save();
    await services?.close(); await ctx.fiber.dispose();
    await removeOwned(attachmentsParent, attachmentRoot, 'corpus-');
  }
}

if (process.env.DSH_DOCUMENT_AUDIT_CHILD === '1') await run();
else await bootstrap();
