import { createHash, randomUUID } from 'node:crypto';
import { createReadStream, createWriteStream } from 'node:fs';
import { access, chmod, lstat, mkdir, readFile, readdir, realpath, rename, rm, stat, writeFile } from 'node:fs/promises';
import { delimiter, dirname, isAbsolute, join, resolve } from 'node:path';
import { request as httpsRequest, Agent as HttpsAgent } from 'node:https';
import { request as httpRequest } from 'node:http';
import { connect as tlsConnect } from 'node:tls';
import type { IncomingMessage } from 'node:http';
import { pipeline } from 'node:stream/promises';
import { Transform } from 'node:stream';
import { packagePath } from './package-root.js';
import { runSetupProcess, SetupProcessError } from './setup-process.js';

export interface SetupNetwork { proxy?: string; caFile?: string; offline?: boolean }
export type RuntimeOrigin = 'system-global' | 'desktop-bundled' | 'explicit-other' | 'docio-managed-upstream' | 'unknown';
export interface RuntimeEvidence {
  id: string; kind: 'node' | 'python' | 'uv'; role: 'plugin-host' | 'script-tool' | 'python-base' | 'python-venv' | 'package-installer';
  origin: RuntimeOrigin; owner: 'os-user' | 'desktop' | 'other-tool' | 'docio' | 'unknown';
  discoveredBy: 'explicit-config' | 'launcher-facts' | 'payload-manifest' | 'bounded-path-probe' | 'managed-download';
  executable: string; realPath: string; version: string; platform: string; architecture: string;
  executableFingerprint: string; capabilities: string[]; compatible: boolean; requiresChoice: boolean; reason?: string;
  providerRevision?: string; implementation?: string; prefix?: string; basePrefix?: string;
  baseExecutable?: string; baseFingerprint?: string; distribution?: string;
}
export interface TrustedRuntimeSource {
  executable: string; realPath: string; executableFingerprint: string; providerRevision: string;
  origin: 'desktop-bundled' | 'system-global'; discoveredBy: 'launcher-facts' | 'payload-manifest';
}
export interface RuntimeProbeOptions { explicit?: boolean; signal?: AbortSignal; evidence?: TrustedRuntimeSource; managed?: boolean }
export interface RuntimeDiscoveryOptions {
  deployment?: 'desktop' | 'web' | 'unknown'; explicitPython?: string; explicitUv?: string;
  desktopRuntimes?: { python?: TrustedRuntimeSource; uv?: TrustedRuntimeSource };
  signal?: AbortSignal; path?: string;
}
export interface RuntimeDiscovery {
  node: RuntimeEvidence; python: RuntimeEvidence[]; uv: RuntimeEvidence[];
  selectedPython?: RuntimeEvidence; selectedUv?: RuntimeEvidence;
  desktopAvailability: 'available' | 'unavailable' | 'not-applicable'; diagnostics: string[];
}
interface Policy {
  schemaVersion: number; policyVersion: string; node: { minimum: string };
  platforms: Record<string, { pythonImplementation: string; pythonMinors: string[] }>;
  python: { managedVersion: string; managedTarget: string; providerRevision: string; artifact: { url: string; sha256: string } };
  uv: {
    version: string; minimumCompatibleVersion: string;
    verifiedPythonInstallFlags: string[]; verifiedProductionFlags: string[];
    artifacts: Record<string, { url: string; sha256: string; executableSha256: string; executable: string; archive: string }>;
  };
}
export const loadSetupPolicy = async (): Promise<Policy> => JSON.parse(await readFile(packagePath('worker', 'setup-policy.json'), 'utf8'));
const canonical = (path: string) => process.platform === 'win32' ? resolve(path).toLowerCase() : resolve(path);
export function uvVersionAtLeast(actual: string, minimum: string): boolean {
  const parse = (version: string) => version.split('.').map(part => /^\d+$/.test(part) ? Number(part) : NaN);
  const left = parse(actual), right = parse(minimum);
  if (left.length !== 3 || right.length !== 3 || [...left, ...right].some(part => !Number.isSafeInteger(part))) return false;
  for (let index = 0; index < 3; index++) {
    if (left[index] !== right[index]) return left[index]! > right[index]!;
  }
  return true;
}
const checkAbort = (signal?: AbortSignal) => { if (signal?.aborted) throw new SetupProcessError('cancelled', 'Preparation was cancelled.'); };
export async function executableFingerprint(path: string, signal?: AbortSignal): Promise<string> {
  checkAbort(signal);
  const file = await stat(path);
  if (!file.isFile() || file.size > 512 * 1024 * 1024) throw new Error('Runtime executable exceeds its probe size limit.');
  const hash = createHash('sha256');
  const deadline = AbortSignal.timeout(8_000);
  for await (const data of createReadStream(path, { signal: signal ? AbortSignal.any([signal, deadline]) : deadline })) hash.update(data);
  return hash.digest('hex');
}
function identity(evidence: Omit<RuntimeEvidence, 'id'>): RuntimeEvidence {
  return { ...evidence, id: createHash('sha256').update(JSON.stringify([evidence.kind, canonical(evidence.realPath), evidence.executableFingerprint])).digest('hex') };
}
export function setupEnvironment(root?: string, { network }: { network?: SetupNetwork } = {}): NodeJS.ProcessEnv {
  const env: NodeJS.ProcessEnv = {};
  for (const key of ['SystemRoot', 'WINDIR', 'COMSPEC', 'PATH', 'PATHEXT', 'HOME', 'USERPROFILE', 'LOCALAPPDATA', 'APPDATA', 'LANG', 'LC_ALL', 'TEMP', 'TMP', 'TMPDIR']) {
    if (process.env[key] !== undefined) env[key] = process.env[key];
  }
  Object.assign(env, { PYTHONNOUSERSITE: '1', PYTHONDONTWRITEBYTECODE: '1', PYTHONUTF8: '1', PYTHONUNBUFFERED: '1', UV_NO_CONFIG: '1', UV_PYTHON_DOWNLOADS: 'never', UV_NO_PROGRESS: '1', DO_NOT_TRACK: '1' });
  if (root) Object.assign(env, { TEMP: join(root, 'tmp'), TMP: join(root, 'tmp'), TMPDIR: join(root, 'tmp'),
    UV_CACHE_DIR: join(root, 'cache', 'uv'),
    XDG_CACHE_HOME: join(root, 'cache', 'xdg'), UV_PYTHON_INSTALL_DIR: join(root, 'python'), UV_PYTHON_BIN_DIR: join(root, 'tools', 'python-bin') });
  if (network?.proxy) {
    const proxy = new URL(network.proxy);
    if (!['http:', 'https:'].includes(proxy.protocol)) throw new Error('Unsupported preparation proxy protocol.');
    env.HTTPS_PROXY = proxy.href; env.HTTP_PROXY = proxy.href;
  }
  if (network?.caFile) { if (!isAbsolute(network.caFile)) throw new Error('Certificate path must be absolute.'); env.SSL_CERT_FILE = network.caFile; }
  if (network?.offline) env.UV_OFFLINE = '1';
  return env;
}
function source(options: RuntimeProbeOptions, actual: string, fingerprint: string) {
  const evidence = options.evidence;
  if (evidence && (!evidence.providerRevision || canonical(evidence.realPath) !== canonical(actual) || evidence.executableFingerprint !== fingerprint)) throw new Error('Runtime source evidence no longer matches its executable.');
  const origin: RuntimeOrigin = options.managed ? 'docio-managed-upstream' : evidence?.origin ?? (options.explicit ? 'explicit-other' : 'unknown');
  const owner = origin === 'docio-managed-upstream' ? 'docio' : origin === 'desktop-bundled' ? 'desktop' : origin === 'system-global' ? 'os-user' : origin === 'explicit-other' ? 'other-tool' : 'unknown';
  const discoveredBy = options.managed ? 'managed-download' : evidence?.discoveredBy ?? (options.explicit ? 'explicit-config' : 'bounded-path-probe');
  return { origin, owner, discoveredBy, ...(evidence ? { providerRevision: evidence.providerRevision } : {}) } as Pick<RuntimeEvidence, 'origin' | 'owner' | 'discoveredBy' | 'providerRevision'>;
}
const PYTHON_PROBE = `import sys,os,json,platform,struct,sysconfig,importlib.util
print(json.dumps({"implementation":platform.python_implementation(),"version":platform.python_version(),"platform":sys.platform,"bits":struct.calcsize("P")*8,"freeThreaded":sysconfig.get_config_var("Py_GIL_DISABLED")==1,"machine":sysconfig.get_platform(),"executable":sys.executable,"prefix":sys.prefix,"basePrefix":sys.base_prefix,"baseExecutable":getattr(sys,"_base_executable",sys.executable),"venv":importlib.util.find_spec("venv") is not None,"conda":os.path.isdir(os.path.join(sys.prefix,"conda-meta")) or os.path.isdir(os.path.join(sys.base_prefix,"conda-meta"))}))`;
export async function probePython(executable: string, options: RuntimeProbeOptions = {}): Promise<RuntimeEvidence> {
  checkAbort(options.signal);
  if (!isAbsolute(executable)) throw new Error('Python executable must be an absolute path.');
  const actual = await realpath(executable);
  const before = await executableFingerprint(actual, options.signal);
  const provenance = source(options, actual, before);
  const result = await runSetupProcess(executable, ['-I', '-S', '-B', '-c', PYTHON_PROBE], { env: setupEnvironment(), signal: options.signal, timeoutMs: 8_000, maxOutputBytes: 16_384 });
  if (result.exitCode !== 0) throw new Error('Python interpreter probe failed.');
  const data: unknown = JSON.parse(result.stdout.trim());
  if (!data || typeof data !== 'object') throw new Error('Invalid Python probe response.');
  const p = data as Record<string, unknown>;
  for (const key of ['implementation', 'version', 'platform', 'machine', 'executable', 'prefix', 'basePrefix', 'baseExecutable']) if (typeof p[key] !== 'string') throw new Error('Invalid Python probe response.');
  if (typeof p.venv !== 'boolean' || typeof p.conda !== 'boolean' || typeof p.freeThreaded !== 'boolean' || typeof p.bits !== 'number') throw new Error('Invalid Python probe response.');
  const reportedReal = await realpath(p.executable as string);
  if (canonical(reportedReal) !== canonical(actual) || before !== await executableFingerprint(actual, options.signal)) throw new Error('Python executable identity changed during probing.');
  const baseExecutable = await realpath(p.baseExecutable as string);
  const baseFingerprint = await executableFingerprint(baseExecutable, options.signal);
  let prefix = await realpath(p.prefix as string); const basePrefix = await realpath(p.basePrefix as string);
  const venvConfig = join(dirname(executable), '..', 'pyvenv.cfg');
  const hasVenvConfig = await access(venvConfig).then(() => true, () => false);
  const existingVenv = canonical(prefix) !== canonical(basePrefix) || hasVenvConfig;
  if (hasVenvConfig) prefix = await realpath(dirname(venvConfig));
  let baseProbe: RuntimeEvidence | undefined;
  if (existingVenv) {
    if (canonical(baseExecutable) === canonical(actual)) throw new Error('Existing venv does not expose an independently verifiable base interpreter.');
    baseProbe = await probePython(baseExecutable, { explicit: options.explicit, signal: options.signal });
    if (baseProbe.role !== 'python-base' || baseProbe.version !== p.version || baseProbe.executableFingerprint !== baseFingerprint) throw new Error('Existing venv base identity could not be verified.');
  }
  const distribution = p.conda ? 'conda' : /[/\\](?:\.pyenv|pyenv|shims)[/\\]/i.test(executable) ? 'pyenv' : 'unknown';
  const policy = await loadSetupPolicy();
  const platformPolicy = policy.platforms[`${process.platform}-${process.arch}`];
  let reason: string | undefined;
  if (!platformPolicy) reason = 'Initialization is not validated for this Host platform.';
  else if (p.implementation !== platformPolicy.pythonImplementation ||
      !platformPolicy.pythonMinors.includes((p.version as string).split('.').slice(0, 2).join('.'))) {
    reason = `The worker requires ${platformPolicy.pythonImplementation} ${platformPolicy.pythonMinors.join(', ')}.`;
  }
  else if (p.platform !== process.platform || p.bits !== 64 || !/^(win-amd64|.*-x86_64|.*-x86-64)$/i.test(p.machine as string)) reason = 'Python architecture does not match the supported Host.';
  else if (p.freeThreaded) reason = 'The locked Windows wheels require the standard CPython ABI. Select a Python build with the GIL enabled.';
  else if (!p.venv) reason = 'The interpreter does not provide the standard venv module.';
  else if (distribution === 'conda' || distribution === 'pyenv') reason = 'This managed Python distribution has not been validated as a docio base.';
  else if (baseProbe && !baseProbe.compatible) reason = baseProbe.reason ?? 'Existing venv base is unsupported.';
  return identity({ kind: 'python', role: existingVenv ? 'python-venv' : 'python-base', executable: resolve(executable), realPath: actual,
    version: p.version as string, platform: p.platform as string, architecture: p.bits === 64 ? 'x64' : 'ia32', executableFingerprint: before,
    implementation: p.implementation as string, prefix, basePrefix, baseExecutable, baseFingerprint, distribution,
    ...provenance, capabilities: p.venv ? ['create-isolated-venv', 'read-only-base', ...(existingVenv ? ['venv-base-only'] : [])] : [], compatible: !reason,
    requiresChoice: provenance.origin === 'unknown', ...(reason ? { reason } : {}) });
}
export async function probeUv(executable: string, options: RuntimeProbeOptions = {}): Promise<RuntimeEvidence> {
  checkAbort(options.signal);
  if (!isAbsolute(executable)) throw new Error('uv executable must be an absolute path.');
  const actual = await realpath(executable); const fingerprint = await executableFingerprint(actual, options.signal);
  const provenance = source(options, actual, fingerprint);
  const result = await runSetupProcess(executable, ['--version'], { env: setupEnvironment(), signal: options.signal, timeoutMs: 5_000, maxOutputBytes: 4096 });
  const version = /^uv (\d+\.\d+\.\d+)(?:\s|$)/.exec(result.stdout)?.[1];
  if (result.exitCode !== 0 || !version || fingerprint !== await executableFingerprint(actual, options.signal)) throw new Error('uv identity or version probe failed.');
  const policy = await loadSetupPolicy();
  const helpOptions = { env: setupEnvironment(), signal: options.signal, timeoutMs: 5_000, maxOutputBytes: 64 * 1024 };
  const [syncHelp, pythonHelp] = await Promise.all([
    runSetupProcess(executable, ['sync', '--help'], helpOptions),
    runSetupProcess(executable, ['python', 'install', '--help'], helpOptions),
  ]);
  const syncFlags = new Set((syncHelp.stdout + syncHelp.stderr).match(/--[a-z][a-z0-9-]*/g));
  const pythonFlags = new Set((pythonHelp.stdout + pythonHelp.stderr).match(/--[a-z][a-z0-9-]*/g));
  const missingFlags = [
    ...policy.uv.verifiedProductionFlags.filter(flag => !syncFlags.has(flag)),
    ...policy.uv.verifiedPythonInstallFlags.filter(flag => !pythonFlags.has(flag)),
  ];
  if (fingerprint !== await executableFingerprint(actual, options.signal)) throw new Error('uv identity changed during its capability probe.');
  const versionCompatible = uvVersionAtLeast(version, policy.uv.minimumCompatibleVersion);
  const hostSupported = !!policy.platforms[`${process.platform}-${process.arch}`];
  const compatible = versionCompatible && syncHelp.exitCode === 0 && pythonHelp.exitCode === 0 && missingFlags.length === 0 && hostSupported;
  const reason = !hostSupported ? 'Preparation is not supported on this Host platform.'
    : !versionCompatible ? `Preparation requires uv >=${policy.uv.minimumCompatibleVersion}.`
      : syncHelp.exitCode !== 0 || pythonHelp.exitCode !== 0 ? 'uv does not expose the required setup commands.'
        : missingFlags.length ? `uv is missing required CLI flags: ${missingFlags.join(', ')}.` : undefined;
  return identity({ kind: 'uv', role: 'package-installer', executable: resolve(executable), realPath: actual, version,
    platform: process.platform, architecture: process.arch, executableFingerprint: fingerprint, ...provenance,
    capabilities: compatible ? ['private-venv', 'locked-sync', 'private-python-install', 'no-bin', 'no-registry'] : [],
    compatible, requiresChoice: provenance.origin === 'unknown', ...(reason ? { reason } : {}) });
}
async function pathCandidates(kind: 'python' | 'uv', path: string): Promise<string[]> {
  const names = kind === 'uv' ? ['uv'] : ['python3.12', 'python3', 'python'];
  const candidates: string[] = [];
  for (const directory of path.split(delimiter).filter(Boolean).slice(0, 32)) {
    if (!isAbsolute(directory) || /[/\\]WindowsApps(?:[/\\]|$)/i.test(directory)) continue;
    for (const name of names) {
      const candidate = join(directory, `${name}${process.platform === 'win32' ? '.exe' : ''}`);
      if (await stat(candidate).then(s => s.isFile(), () => false)) candidates.push(candidate);
      if (candidates.length >= 8) return candidates;
    }
  }
  return candidates;
}
export async function discoverRuntimes(options: RuntimeDiscoveryOptions = {}): Promise<RuntimeDiscovery> {
  const diagnostics: string[] = []; const policy = await loadSetupPolicy();
  const nodePath = await realpath(process.execPath); const nodeHash = await executableFingerprint(nodePath, options.signal);
  const [major = 0, minor = 0] = process.versions.node.split('.').map(Number);
  const node = identity({ kind: 'node', role: 'plugin-host', executable: process.execPath, realPath: nodePath, version: process.versions.node,
    platform: process.platform, architecture: process.arch, executableFingerprint: nodeHash,
    origin: 'unknown', owner: 'unknown', discoveredBy: 'launcher-facts', capabilities: ['plugin-host'], compatible: major > 22 || (major === 22 && minor >= 19), requiresChoice: false });
  const python: RuntimeEvidence[] = []; const uv: RuntimeEvidence[] = [];
  for (const kind of ['python', 'uv'] as const) {
    const explicit = kind === 'python' ? options.explicitPython : options.explicitUv;
    const trusted = options.deployment === 'desktop' ? options.desktopRuntimes?.[kind] : undefined;
    const probes = [...(explicit ? [{ path: explicit, explicit: true }] : []), ...(trusted ? [{ path: trusted.executable, evidence: trusted }] : []),
      ...(await pathCandidates(kind, options.path ?? process.env.PATH ?? '')).map(path => ({ path }))];
    const seen = new Set<string>();
    for (const probe of probes) {
      checkAbort(options.signal);
      try {
        const result = await (kind === 'python' ? probePython : probeUv)(probe.path, { ...probe, signal: options.signal });
        if (!seen.has(result.id)) { (kind === 'python' ? python : uv).push(result); seen.add(result.id); }
      } catch (error) { checkAbort(options.signal); diagnostics.push(`${kind} candidate could not be verified.`); }
    }
  }
  void policy;
  return { node, python, uv, selectedPython: python.find(p => p.compatible && !p.requiresChoice), selectedUv: uv.find(p => p.compatible && !p.requiresChoice),
    desktopAvailability: options.deployment === 'web' ? 'not-applicable' : [...python, ...uv].some(p => p.origin === 'desktop-bundled') ? 'available' : 'unavailable', diagnostics };
}

async function privateDirectory(path: string): Promise<void> {
  if (!isAbsolute(path)) throw new Error('Preparation storage must be absolute.');
  const parent = dirname(path);
  if (parent !== path) await privateDirectory(parent);
  const exists = await lstat(path).then(() => true, error => { if (error.code !== 'ENOENT') throw error; return false; });
  if (!exists) await mkdir(path, { mode: 0o700 }).catch(error => { if (error.code !== 'EEXIST') throw error; });
  const entry = await lstat(path);
  if (entry.isSymbolicLink() || !entry.isDirectory() || canonical(await realpath(path)) !== canonical(path)) throw new Error('Preparation storage contains a redirect or non-directory.');
}
async function prepareOwnedRoot(root: string): Promise<void> {
  await privateDirectory(root);
  for (const part of ['tools', 'tmp', 'cache', 'python']) await privateDirectory(join(root, part));
}
async function existingDirectory(path: string): Promise<boolean> {
  if (!isAbsolute(path)) throw new Error('Preparation storage must be absolute.');
  const parent = dirname(path);
  if (parent !== path && !await existingDirectory(parent)) return false;
  const entry = await lstat(path).catch(error => { if (error.code !== 'ENOENT') throw error; return undefined; });
  if (!entry) return false;
  if (entry.isSymbolicLink() || !entry.isDirectory() || canonical(await realpath(path)) !== canonical(path)) throw new Error('Preparation storage contains a redirect or non-directory.');
  return true;
}
async function regularFile(path: string): Promise<void> {
  if (!(await lstat(path)).isFile()) throw new Error('Managed runtime metadata or executable is not a regular file.');
}
export interface ManagedRuntimeInspection {
  uv?: RuntimeEvidence; python?: RuntimeEvidence; diagnostics: string[]; invalid: ('storage' | 'uv' | 'python')[];
}
export async function inspectManagedRuntimes(root: string, { signal }: { signal?: AbortSignal } = {}): Promise<ManagedRuntimeInspection> {
  checkAbort(signal);
  const result: ManagedRuntimeInspection = { diagnostics: [], invalid: [] };
  try { if (!await existingDirectory(root)) return result; }
  catch { result.invalid.push('storage'); result.diagnostics.push('Private runtime storage contains an invalid directory or redirect.'); return result; }
  const policy = await loadSetupPolicy(); const artifact = policy.uv.artifacts[`${process.platform}-${process.arch}`];
  if (artifact) {
    try {
      const directory = join(root, 'tools', `uv-${policy.uv.version}`);
      if (await existingDirectory(directory)) {
        const executable = join(directory, artifact.executable); const marker = join(directory, 'ownership.json');
        await regularFile(executable); await regularFile(marker);
        const owned = JSON.parse(await readFile(marker, 'utf8'));
        const hash = await executableFingerprint(executable, signal);
        if (owned.owner !== 'docio' || owned.archiveSha256 !== artifact.sha256 || owned.executableFingerprint !== hash || hash !== artifact.executableSha256) throw new Error('Managed uv identity changed.');
        const uv = await probeUv(executable, { managed: true, signal });
        if (!uv.compatible) throw new Error('Managed uv is incompatible.');
        result.uv = { ...uv, providerRevision: `uv:${policy.uv.version}:${artifact.sha256}` };
      }
    } catch { checkAbort(signal); result.invalid.push('uv'); result.diagnostics.push('The private uv ownership or executable identity is invalid.'); }
  }
  try {
    const install = join(root, 'python');
    if (await existingDirectory(install)) {
      const complete = join(install, `.${policy.python.managedTarget}.runtime.json`);
      const marker = join(install, '.docio-python-policy.json');
      const completeExists = await lstat(complete).then(() => true, error => { if (error.code !== 'ENOENT') throw error; return false; });
      if (completeExists) {
        await regularFile(marker); await regularFile(complete);
        const owned = JSON.parse(await readFile(complete, 'utf8'));
        const expectedPolicy = JSON.stringify({ schemaVersion: 1, owner: 'docio' });
        if (await readFile(marker, 'utf8') !== expectedPolicy || owned.owner !== 'docio' || owned.target !== policy.python.managedTarget || owned.archiveSha256 !== policy.python.artifact.sha256) throw new Error('Private Python ownership changed.');
        const directory = join(install, policy.python.managedTarget);
        if (!await existingDirectory(directory)) throw new Error('Private Python installation is missing.');
        const executable = join(directory, 'python.exe'); await regularFile(executable);
        if (await executableFingerprint(executable, signal) !== owned.executableFingerprint) throw new Error('Private Python executable changed.');
        const python = await probePython(executable, { managed: true, signal });
        if (!python.compatible || python.version !== policy.python.managedVersion || canonical(python.baseExecutable ?? '') !== canonical(executable) || canonical(python.basePrefix ?? '') !== canonical(directory)) throw new Error('Private Python source identity changed.');
        result.python = { ...python, providerRevision: `python-build-standalone:${policy.python.providerRevision}:${policy.python.artifact.sha256}` };
      }
    }
  } catch { checkAbort(signal); result.invalid.push('python'); result.diagnostics.push('The private Python ownership or executable identity is invalid.'); }
  return result;
}
function safeDownloadUrl(value: string): URL {
  const url = new URL(value);
  if (url.protocol !== 'https:' || url.username || url.password || !['github.com', 'release-assets.githubusercontent.com', 'objects.githubusercontent.com'].includes(url.hostname)) throw new Error('Tool download source is not approved.');
  return url;
}
async function responseFor(url: URL, network: SetupNetwork, signal: AbortSignal | undefined, redirects = 0): Promise<IncomingMessage> {
  checkAbort(signal);
  if (redirects > 5) throw new Error('Too many tool download redirects.');
  const ca = network.caFile ? await readFile(network.caFile) : undefined;
  const response = await new Promise<IncomingMessage>((done, reject) => {
    let request: ReturnType<typeof httpsRequest> | undefined;
    const fail = () => reject(new Error('Tool download connection failed.'));
    if (!network.proxy) {
      request = httpsRequest(url, { ca, signal, timeout: 30_000 }, done);
      request.on('timeout', () => request?.destroy()); request.on('error', fail); request.end();
    } else {
      const proxy = new URL(network.proxy);
      if (!['http:', 'https:'].includes(proxy.protocol)) { reject(new Error('Unsupported preparation proxy protocol.')); return; }
      const connect = (proxy.protocol === 'https:' ? httpsRequest : httpRequest)({ hostname: proxy.hostname, port: proxy.port || (proxy.protocol === 'https:' ? 443 : 80),
        method: 'CONNECT', path: `${url.hostname}:443`, signal, timeout: 30_000,
        headers: { Host: `${url.hostname}:443`, ...(proxy.username ? { 'Proxy-Authorization': `Basic ${Buffer.from(`${decodeURIComponent(proxy.username)}:${decodeURIComponent(proxy.password)}`).toString('base64')}` } : {}) } });
      connect.on('timeout', () => connect.destroy()); connect.on('error', fail);
      connect.on('connect', (res, socket) => {
        if (res.statusCode !== 200) { socket.destroy(); fail(); return; }
        socket.setTimeout(0);
        const agent = new HttpsAgent({ keepAlive: false });
        agent.createConnection = () => tlsConnect({ socket, servername: url.hostname, ca });
        request = httpsRequest(url, { ca, signal, timeout: 30_000, agent }, res => {
          res.once('end', () => agent.destroy()); res.once('error', () => agent.destroy()); done(res);
        });
        request.on('timeout', () => request?.destroy()); request.on('error', fail); request.end();
      }); connect.end();
    }
  });
  if (response.statusCode && response.statusCode >= 300 && response.statusCode < 400 && response.headers.location) {
    response.resume(); return responseFor(safeDownloadUrl(new URL(response.headers.location, url).href), network, signal, redirects + 1);
  }
  if (response.statusCode !== 200) { response.resume(); throw new Error('Tool download source rejected the request.'); }
  return response;
}
export interface AcquisitionOptions { signal?: AbortSignal; network?: SetupNetwork; onProgress?: (bytes: number, total?: number) => void }
function acquisitionOptions(options?: AbortSignal | AcquisitionOptions): AcquisitionOptions {
  return options && 'aborted' in options ? { signal: options } : options ?? {};
}
export async function acquireManagedUv(root: string, options?: AbortSignal | AcquisitionOptions): Promise<RuntimeEvidence> {
  const { signal: requestedSignal, network = {}, onProgress } = acquisitionOptions(options);
  const deadline = AbortSignal.timeout(120_000);
  const signal = requestedSignal ? AbortSignal.any([requestedSignal, deadline]) : deadline; checkAbort(signal);
  const policy = await loadSetupPolicy(); const artifact = policy.uv.artifacts[`${process.platform}-${process.arch}`];
  if (!artifact) throw new Error('No verified uv artifact exists for this Host platform.');
  const existing = await inspectManagedRuntimes(root, { signal });
  if (existing.invalid.includes('storage')) throw new Error('Private runtime storage contains an invalid directory or redirect.');
  if (existing.invalid.includes('uv')) throw new Error('Private uv ownership or executable identity is invalid.');
  if (existing.uv) return existing.uv;
  const destination = join(root, 'tools', `uv-${policy.uv.version}`); const target = join(destination, artifact.executable);
  if (network.offline) throw new Error('Tool download is unavailable in offline mode.');
  await prepareOwnedRoot(root);
  const staging = join(root, 'tools', `.uv-${randomUUID()}`); await privateDirectory(staging);
  const archive = join(staging, 'uv.zip');
  try {
    const response = await responseFor(safeDownloadUrl(artifact.url), network, signal);
    let bytes = 0; const totalHeader = Number(response.headers['content-length']); const total = Number.isSafeInteger(totalHeader) && totalHeader > 0 ? totalHeader : undefined;
    const meter = new Transform({ transform(chunk: Buffer, _encoding, callback) {
      bytes += chunk.length;
      if (bytes > 64 * 1024 * 1024) { callback(new Error('Tool archive exceeds its size limit.')); return; }
      try { onProgress?.(bytes, total); callback(null, chunk); } catch { callback(new Error('Tool progress observer failed.')); }
    } });
    await pipeline(response, meter, createWriteStream(archive, { flags: 'wx', mode: 0o600 }), { signal });
    if (await executableFingerprint(archive, signal) !== artifact.sha256) throw new Error('Tool archive SHA-256 verification failed.');
    const extractor = join(process.env.SystemRoot || 'C:\\Windows', 'System32', 'tar.exe');
    const extracted = await runSetupProcess(extractor, ['-xf', archive, '-C', staging, artifact.executable], { env: setupEnvironment(root), signal, timeoutMs: 30_000, maxOutputBytes: 8192 });
    if (extracted.exitCode !== 0) throw new Error('Verified uv archive extraction failed.');
    await rm(archive); await chmod(join(staging, artifact.executable), 0o700);
    const probe = await probeUv(join(staging, artifact.executable), { managed: true, signal });
    if (!probe.compatible || probe.version !== policy.uv.version || probe.executableFingerprint !== artifact.executableSha256) throw new Error('Downloaded uv did not pass validation.');
    await writeFile(join(staging, 'ownership.json'), JSON.stringify({ owner: 'docio', archiveSha256: artifact.sha256, executableFingerprint: probe.executableFingerprint }), { flag: 'wx', mode: 0o600 });
    checkAbort(signal); await rename(staging, destination);
    return { ...await probeUv(target, { managed: true, signal }), providerRevision: `uv:${policy.uv.version}:${artifact.sha256}` };
  } finally { await rm(staging, { force: true, recursive: true }); }
}
export async function acquireManagedPython(uv: RuntimeEvidence, root: string, options?: AbortSignal | AcquisitionOptions): Promise<RuntimeEvidence> {
  const { signal, network = {} } = acquisitionOptions(options); checkAbort(signal);
  const policy = await loadSetupPolicy();
  if (!policy.platforms[`${process.platform}-${process.arch}`]) throw new Error('Private Python acquisition is unsupported on this Host.');
  const existing = await inspectManagedRuntimes(root, { signal });
  if (existing.invalid.includes('storage')) throw new Error('Private runtime storage contains an invalid directory or redirect.');
  if (existing.invalid.includes('python')) throw new Error('Private Python ownership or executable identity is invalid.');
  if (existing.python) return existing.python;
  if (network.offline) throw new Error('Python download is unavailable in offline mode.');
  const currentUv = await probeUv(uv.executable, { signal });
  if (currentUv.id !== uv.id || !currentUv.compatible) throw new Error('Selected uv identity changed.');
  await prepareOwnedRoot(root);
  const install = join(root, 'python');
  const marker = join(install, '.docio-python-policy.json');
  const expected = JSON.stringify({ schemaVersion: 1, owner: 'docio' });
  const markerStat = await lstat(marker).catch(error => { if (error.code !== 'ENOENT') throw error; return undefined; });
  if (markerStat && !markerStat.isFile()) throw new Error('Private Python ownership marker must be a regular file.');
  const existingMarker = markerStat ? await readFile(marker, 'utf8') : undefined;
  if (existingMarker !== undefined && existingMarker !== expected) throw new Error('Private Python storage ownership does not match the approved policy.');
  if (existingMarker === undefined) {
    const entries = await readdir(install);
    if (entries.length) throw new Error('Private Python storage has unowned contents.');
    await writeFile(marker, expected, { flag: 'wx', mode: 0o600 });
  }
  const preparing = join(install, `.${policy.python.managedTarget}.preparing.json`);
  const preparingIdentity = JSON.stringify({ schemaVersion: 1, owner: 'docio', target: policy.python.managedTarget, archiveSha256: policy.python.artifact.sha256 });
  const preparingStat = await lstat(preparing).catch(error => { if (error.code !== 'ENOENT') throw error; return undefined; });
  if (preparingStat) {
    if (!preparingStat.isFile() || await readFile(preparing, 'utf8') !== preparingIdentity) throw new Error('Private Python candidate ownership does not match its artifact.');
  } else await writeFile(preparing, preparingIdentity, { flag: 'wx', mode: 0o600 });
  const targetDirectory = join(install, policy.python.managedTarget);
  if (await access(targetDirectory).then(() => true, () => false)) await privateDirectory(targetDirectory);
  const result = await runSetupProcess(uv.executable, ['python', 'install', policy.python.managedTarget, '--install-dir', install,
    '--no-bin', '--no-registry', '--cache-dir', join(root, 'cache', 'uv'), '--no-config'],
  { env: { ...setupEnvironment(root, { network }), UV_PYTHON_DOWNLOADS: 'manual' }, signal, timeoutMs: 15 * 60_000, maxOutputBytes: 1024 * 1024 });
  if (result.exitCode !== 0) throw new Error('Private Python acquisition failed.');
  const executable = join(install, policy.python.managedTarget, 'python.exe');
  const probe = await probePython(executable, { managed: true, signal });
  if (!probe.compatible || probe.version !== policy.python.managedVersion) throw new Error('Downloaded Python did not pass validation.');
  checkAbort(signal);
  const complete = join(install, `.${policy.python.managedTarget}.runtime.json`);
  await writeFile(complete, JSON.stringify({ owner: 'docio', target: policy.python.managedTarget, archiveSha256: policy.python.artifact.sha256, executableFingerprint: probe.executableFingerprint }), { flag: 'wx', mode: 0o600 });
  return { ...probe, providerRevision: `python-build-standalone:${policy.python.providerRevision}:${policy.python.artifact.sha256}` };
}
