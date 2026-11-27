import { homedir } from 'node:os';
import { join, resolve, isAbsolute } from 'node:path';
import { randomUUID } from 'node:crypto';
import { readFile, writeFile, rm, stat } from 'node:fs/promises';
import { packagePath } from './package-root.js';
import { resolveUserPath } from './paths.js';
import { WORKER_PROTOCOL_VERSION, WorkerSupervisor } from './worker-supervisor.js';
import { acquireManagedPython, acquireManagedUv, discoverRuntimes, probePython, probeUv, setupEnvironment, executableFingerprint, inspectManagedRuntimes } from './setup-runtime.js';
import type { RuntimeEvidence, RuntimeDiscovery, RuntimeDiscoveryOptions, RuntimeProbeOptions } from './setup-runtime.js';
import { runSetupProcess } from './setup-process.js';
import { SetupStorage, SetupError, setupHash, isRecord, processAlive, checkSignal, delay } from './setup-storage.js';
import type { BoundEnvironment, SetupCapability, SetupInspection, SetupJob, SetupManagerOptions, SetupPlan, SetupSelection, RuntimeSelection, CapabilityStatus } from './setup-types.js';

type Verification = Pick<BoundEnvironment, 'capabilities' | 'distributions'>;
interface SavedJob extends SetupJob { pid: number; token: string }
interface Binding { schemaVersion: 1; profile: string; generation: string; manifestHash: string }
interface HealthRecord { manifestHash: string; checkedAt: string; capabilities: BoundEnvironment['capabilities'] }
interface Owner { schemaVersion: 1; token: string; identity: string; state: 'preparing' | 'ready'; pid: number }
const terminal = new Set(['succeeded', 'failed', 'cancelled', 'interrupted']);
const WORKER_INPUTS = ['uv.lock', 'pyproject.toml', 'setup-policy.json'];

async function fileIdentity(path: string): Promise<string> {
  try {
    const info = await stat(path, { bigint: true });
    return `${info.ino}:${info.size}:${info.mtimeNs}:${info.ctimeNs}`;
  } catch (error) {
    if (isRecord(error) && error.code === 'ENOENT') return 'absent';
    throw error;
  }
}
const fileIdentities = (paths: readonly string[]) => Promise.all(paths.map(fileIdentity));
const sameIdentities = (a: readonly string[], b: readonly string[]) => a.length === b.length && a.every((value, index) => value === b[index]);
interface VerifiedBinding { binding: BoundEnvironment; paths: string[]; identities: string[] }
const capabilities = (reason: string): Record<SetupCapability, CapabilityStatus> => ({ word: { ready: false, reason } });
function capabilityFailure(status: Verification['capabilities']): string | undefined {
  if (status.word?.ready !== true) return 'Python capability verification failed for binary Word documents.';
}
const now = () => new Date().toISOString();
const uuid = (value: string) => /^[a-f0-9-]{36}$/.test(value);
const baseIdentity = (value: RuntimeEvidence) => [value.realPath, value.version, value.architecture, value.implementation, value.executableFingerprint, value.baseExecutable, value.baseFingerprint];

export interface SetupBackend {
  discover(options: RuntimeDiscoveryOptions): Promise<RuntimeDiscovery>;
  python(path: string, options?: RuntimeProbeOptions): Promise<RuntimeEvidence>;
  uv(path: string, options?: RuntimeProbeOptions): Promise<RuntimeEvidence>;
  acquireUv: typeof acquireManagedUv;
  acquirePython: typeof acquireManagedPython;
  run: typeof runSetupProcess;
  verify?(python: string, venv: string, project: string, signal?: AbortSignal): Promise<Verification>;
}
const defaultBackend: SetupBackend = { discover: discoverRuntimes, python: probePython, uv: probeUv, acquireUv: acquireManagedUv, acquirePython: acquireManagedPython, run: runSetupProcess };

export class SetupManager {
  readonly storage: SetupStorage;
  readonly profile?: string;
  private readonly tasks = new Map<string, { promise: Promise<void>; controller: AbortController }>();
  private readonly accepting = new Set<Promise<unknown>>();
  private readonly verifications = new Set<Promise<unknown>>();
  private readonly lifetime = new AbortController();
  private closed = false;
  private verified?: VerifiedBinding;
  private verifying?: Promise<BoundEnvironment>;
  constructor(readonly options: SetupManagerOptions = {}, private readonly backend: SetupBackend = defaultBackend) {
    const home = resolveUserPath(options.home ?? process.env.DSH_HOME?.trim() ?? join(homedir(), '.dsh'));
    this.storage = new SetupStorage(home);
    if (options.profile !== undefined) {
      if (!options.profile || options.profile.length > 128 || /[\\/\u0000-\u001f\u007f]/.test(options.profile) || ['.', '..'].includes(options.profile)) throw new SetupError('SETUP_PROFILE_REQUIRED', 'Select a valid Host profile.');
      this.profile = options.profile;
    }
  }
  private scope(): string {
    if (!this.profile) throw new SetupError('SETUP_PROFILE_REQUIRED', 'Select the Host profile before preparing its environment.');
    return setupHash(this.profile);
  }
  private ensureOpen(): void { if (this.closed) throw new SetupError('SETUP_CLOSED', 'The preparation service has stopped.'); }
  private async inputs() {
    const [lock, project, policy] = await Promise.all(WORKER_INPUTS.map(name => readFile(packagePath('worker', name))));
    return { lock: lock!, project: project!, lockHash: setupHash(lock!), projectHash: setupHash(project!), policyHash: setupHash(policy!) };
  }
  private discovery(): Promise<RuntimeDiscovery> {
    return this.backend.discover({ deployment: this.options.deployment, explicitPython: this.options.pythonSource, explicitUv: this.options.uvPath, signal: this.lifetime.signal });
  }
  private async manifest(generation: string): Promise<BoundEnvironment> {
    if (!uuid(generation)) throw new SetupError('SETUP_BINDING_INVALID', 'Environment binding is invalid.');
    const owner = await this.storage.read<Owner>(`environments/${generation}/owner.json`);
    const manifest = await this.storage.read<BoundEnvironment>(`environments/${generation}/manifest.json`);
    if (owner?.state !== 'ready' || !manifest || manifest.schemaVersion !== 1 || manifest.generation !== generation || manifest.identity !== owner.identity) throw new SetupError('SETUP_BINDING_INVALID', 'Environment ownership or verification record is unavailable.');
    const expected = await this.storage.path(`environments/${generation}/venv/${process.platform === 'win32' ? 'Scripts/python.exe' : 'bin/python'}`);
    if (manifest.pythonExecutable !== expected) throw new SetupError('SETUP_BINDING_INVALID', 'Worker executable is outside its owned generation.');
    await this.storage.path(`environments/${generation}/project/uv.lock`);
    if (setupHash(await readFile(await this.storage.path(`environments/${generation}/project/uv.lock`))) !== manifest.lockHash ||
        setupHash(await readFile(await this.storage.path(`environments/${generation}/project/pyproject.toml`))) !== manifest.projectHash) throw new SetupError('SETUP_REPAIR_REQUIRED', 'The private environment project inputs changed. Prepare a new generation.');
    const config = (await readFile(await this.storage.path(`environments/${generation}/venv/pyvenv.cfg`), 'utf8')).replaceAll(' ', '').toLowerCase();
    if (!config.includes('include-system-site-packages=false')) throw new SetupError('SETUP_ISOLATION_INVALID', 'The private environment no longer has isolated site packages.');
    const health = await this.storage.read<HealthRecord>(`setup-state/health/${generation}.json`);
    if (health && health.manifestHash === setupHash(await readFile(await this.storage.path(`environments/${generation}/manifest.json`)))) {
      if (!isRecord(health.capabilities?.word) || typeof health.capabilities.word.ready !== 'boolean') throw new SetupError('SETUP_BINDING_INVALID', 'Capability verification state is invalid.');
      return { ...manifest, capabilities: health.capabilities };
    }
    return manifest;
  }
  async resolveBinding(): Promise<BoundEnvironment> {
    this.ensureOpen();
    if (this.options.legacyPythonPath) throw new SetupError('SETUP_LEGACY_CONFIGURATION', 'Remove the legacy pythonPath setting and select a base interpreter in Document environment settings.');
    const verified = this.verified;
    if (verified) {
      const unchanged = sameIdentities(await fileIdentities(verified.paths), verified.identities);
      this.ensureOpen();
      if (this.verified === verified) {
        if (unchanged) return structuredClone(verified.binding);
        this.verified = undefined;
      }
    }
    this.verifying ??= this.verifyBinding().finally(() => { this.verifying = undefined; });
    return structuredClone(await this.verifying);
  }
  private async verifyBinding(retry = true): Promise<BoundEnvironment> {
    this.ensureOpen();
    const signal = this.lifetime.signal;
    const stored = (name: string) => join(this.storage.root, ...name.split('/'));
    const paths = [stored(`bindings/${this.scope()}.json`)];
    const before = await fileIdentities(paths);
    const watch = async (added: string[]) => { paths.push(...added); before.push(...await fileIdentities(added)); };
    const binding = await this.storage.read<Binding>(`bindings/${this.scope()}.json`);
    if (!binding || binding.schemaVersion !== 1 || binding.profile !== this.profile) throw new SetupError('SETUP_REQUIRED', 'Prepare the document environment in the plugin details.');
    if (!uuid(binding.generation)) throw new SetupError('SETUP_BINDING_INVALID', 'Environment binding is invalid.');
    const environment = `environments/${binding.generation}`;
    await watch([`${environment}/owner.json`, `${environment}/manifest.json`, `${environment}/project/uv.lock`, `${environment}/project/pyproject.toml`,
      `${environment}/venv/pyvenv.cfg`, `setup-state/health/${binding.generation}.json`].map(stored));
    await watch(WORKER_INPUTS.map(name => packagePath('worker', name)));
    const manifest = await this.manifest(binding.generation);
    await watch([manifest.base.executable, manifest.pythonExecutable, ...(this.options.pythonSource ? [resolveUserPath(this.options.pythonSource)] : [])]);
    const raw = await readFile(await this.storage.path(`environments/${binding.generation}/manifest.json`));
    if (binding.manifestHash !== setupHash(raw)) throw new SetupError('SETUP_BINDING_INVALID', 'The environment verification record changed.');
    const inputs = await this.inputs();
    if (manifest.lockHash !== inputs.lockHash || manifest.projectHash !== inputs.projectHash || manifest.policyHash !== inputs.policyHash || manifest.workerProtocol !== WORKER_PROTOCOL_VERSION) throw new SetupError('SETUP_REPAIR_REQUIRED', 'The installed code requires environment verification or repair.');
    const base = await this.backend.python(manifest.base.executable, { explicit: true, managed: manifest.base.origin === 'docio-managed-upstream', signal });
    if (!base.compatible || JSON.stringify(baseIdentity(base)) !== JSON.stringify(baseIdentity(manifest.base))) throw new SetupError('SETUP_SOURCE_CHANGED', 'The selected base interpreter changed or was removed. Select and prepare a compatible base.');
    if (this.options.pythonSource) {
      const selected = await this.backend.python(resolveUserPath(this.options.pythonSource), { explicit: true, signal });
      if (JSON.stringify(baseIdentity(selected)) !== JSON.stringify(baseIdentity(manifest.base))) throw new SetupError('SETUP_SELECTION_CHANGED', 'The requested Python source differs from the bound environment. Prepare the new selection.');
    }
    if (manifest.venvFingerprint && await executableFingerprint(manifest.pythonExecutable) !== manifest.venvFingerprint) throw new SetupError('SETUP_REPAIR_REQUIRED', 'The private interpreter changed. Prepare a new environment.');
    const after = await fileIdentities(paths);
    this.ensureOpen();
    if (!sameIdentities(before, after)) {
      if (retry) return this.verifyBinding(false);
      throw new SetupError('SETUP_BINDING_CHANGED', 'The profile environment changed during verification. Check the active environment in the plugin details.', true);
    }
    this.verified = { binding: manifest, paths, identities: after };
    return manifest;
  }
  async inspect(): Promise<SetupInspection> {
    this.ensureOpen();
    const discovery = await this.discovery();
    const result: SetupInspection = {
      profile: this.profile ?? '(unselected)',
      host: { deployment: this.options.deployment ?? 'unknown', node: discovery.node, desktopAvailability: discovery.desktopAvailability },
      candidates: { python: discovery.python, uv: discovery.uv },
      environment: { state: this.profile ? 'missing' : 'needs-choice' },
      capabilities: capabilities('Prepare an isolated document environment.'), diagnostics: [...discovery.diagnostics],
    };
    try {
      const binding = await this.resolveBinding();
      result.binding = binding; result.capabilities = binding.capabilities;
      const reason = capabilityFailure(binding.capabilities);
      result.environment = reason ? { state: 'repair-required', generation: binding.generation, reason } : { state: 'ready', generation: binding.generation };
    } catch (error) {
      const known = error instanceof SetupError;
      result.environment = { state: !this.profile ? 'needs-choice' : known && error.code === 'SETUP_REQUIRED' ? 'missing' : 'repair-required', reason: known ? error.message : 'The selected interpreter or private environment is unavailable.' };
      result.diagnostics.push(result.environment.reason!);
    }
    const job = this.profile ? await this.status() : null;
    if (job) { result.lastJob = job; if (!terminal.has(job.phase)) result.environment.state = 'preparing'; }
    return result;
  }
  private async selection(kind: 'python' | 'uv', selection: RuntimeSelection, discovery: RuntimeDiscovery): Promise<RuntimeEvidence | null> {
    if (!isRecord(selection) || Object.keys(selection).some(key => !['kind', 'id', 'path'].includes(key))) throw new SetupError('SETUP_SELECTION_INVALID', 'Choose a runtime source.');
    if (selection.kind === 'managed' && Object.keys(selection).length === 1) {
      const managed = await inspectManagedRuntimes(this.storage.root, { signal: this.lifetime.signal });
      if (managed.invalid.includes('storage') || managed.invalid.includes(kind)) throw new SetupError('SETUP_STORAGE_UNSAFE', 'An existing managed runtime failed its ownership or identity check.');
      return managed[kind] ?? null;
    }
    const probe = kind === 'python' ? this.backend.python : this.backend.uv;
    let evidence: RuntimeEvidence;
    if (selection.kind === 'explicit' && typeof selection.path === 'string' && isAbsolute(selection.path) && selection.path.length <= 4096 && !/[\u0000-\u001f]/.test(selection.path) && Object.keys(selection).length === 2) {
      evidence = await probe(selection.path, { explicit: true });
    } else if (selection.kind === 'candidate' && typeof selection.id === 'string' && Object.keys(selection).length === 2) {
      const candidate = discovery[kind].find(value => value.id === selection.id);
      if (!candidate) throw new SetupError('SETUP_SELECTION_STALE', 'The selected runtime candidate is no longer available. Inspect again.');
      evidence = await probe(candidate.executable, { explicit: true });
      if (evidence.id !== candidate.id) throw new SetupError('SETUP_SOURCE_CHANGED', 'The selected runtime changed during inspection.');
    } else throw new SetupError('SETUP_SELECTION_INVALID', 'Choose a candidate, explicit path, or managed runtime.');
    if (!evidence.compatible) throw new SetupError('SETUP_RUNTIME_UNSUPPORTED', evidence.reason ?? 'This runtime is outside the tested support matrix.');
    return evidence;
  }
  async plan(selection: SetupSelection): Promise<SetupPlan> {
    this.ensureOpen(); this.scope();
    if (!isRecord(selection) || Object.keys(selection).length !== 2 || !('python' in selection) || !('uv' in selection)) throw new SetupError('SETUP_SELECTION_INVALID', 'Supply Python and uv source selections.');
    if (this.options.legacyPythonPath) throw new SetupError('SETUP_LEGACY_CONFIGURATION', 'Remove the legacy pythonPath setting before selecting the new isolated environment.');
    const discovery = await this.discovery();
    if (!discovery.node.compatible) throw new SetupError('SETUP_HOST_UNSUPPORTED', 'The executing Host runtime is outside the supported version range.');
    const python = await this.selection('python', selection.python, discovery);
    const uv = await this.selection('uv', selection.uv, discovery);
    if (this.options.pythonSource) {
      const intended = await this.backend.python(resolveUserPath(this.options.pythonSource), { explicit: true });
      if (!python || JSON.stringify(baseIdentity(intended)) !== JSON.stringify(baseIdentity(python))) throw new SetupError('SETUP_SELECTION_CHANGED', 'The chosen source differs from runtime.pythonSource. Update that explicit setting before preparing another source.');
    }
    const inputs = await this.inputs();
    const actions: SetupPlan['actions'] = [];
    if (!uv) actions.push({ kind: 'download-uv', description: 'Download the pinned, SHA-256 verified uv tool from its original upstream into docio storage.' });
    if (!python) actions.push({ kind: 'download-python', description: 'Download the pinned Python runtime into docio storage without shell, PATH, or registry changes.' });
    actions.push({ kind: 'create-environment', description: 'Create a versioned private venv; existing interpreters and environments remain read-only.' },
      { kind: 'install-dependencies', description: 'Install the locked production Python wheels from the URLs in uv.lock.' },
      { kind: 'verify', description: 'Verify the isolated dependencies and original DOC text extraction before binding this profile.' });
    const plan: SetupPlan = { id: randomUUID(), profile: this.profile!, createdAt: now(), expiresAt: new Date(Date.now() + 30 * 60_000).toISOString(), selection: structuredClone(selection), python, uv, actions,
      writes: [this.storage.root], sources: { pythonPackages: 'The pinned package URLs in worker/uv.lock (PyPI).', tools: 'Pinned official Astral uv and Python build-standalone releases.' }, downloadBytes: null,
      lockHash: inputs.lockHash, projectHash: inputs.projectHash, policyHash: inputs.policyHash };
    if (python) {
      const identity = this.environmentIdentity(python, inputs);
      if (await this.findEnvironment(identity)) plan.actions = [...actions.filter(action => action.kind.startsWith('download')), { kind: 'reuse', description: 'Reverify and reuse the existing compatible private environment.' }, actions.at(-1)!];
    }
    await this.storage.write(`setup-state/plans/${plan.id}.json`, plan);
    return plan;
  }
  private environmentIdentity(base: RuntimeEvidence, inputs: { lockHash: string; projectHash: string; policyHash: string }): string {
    return setupHash(JSON.stringify({ base: baseIdentity(base), lock: inputs.lockHash, project: inputs.projectHash, policy: inputs.policyHash, protocol: WORKER_PROTOCOL_VERSION }));
  }
  private async findEnvironment(identity: string): Promise<BoundEnvironment | null> {
    for (const generation of await this.storage.list('environments')) {
      if (!uuid(generation)) continue;
      const record = await this.storage.read<BoundEnvironment>(`environments/${generation}/manifest.json`).catch(() => null);
      if (record?.identity === identity) {
        try {
          const candidate = await this.manifest(generation);
          if (!capabilityFailure(candidate.capabilities)) return candidate;
        } catch {}
      }
    }
    return null;
  }
  async start(request: { requestId: string; planId: string }): Promise<SetupJob> {
    const operation = this.acceptStart(request);
    this.accepting.add(operation);
    try { return await operation; } finally { this.accepting.delete(operation); }
  }
  private async acceptStart(request: { requestId: string; planId: string }): Promise<SetupJob> {
    this.ensureOpen(); const scope = this.scope();
    if (!isRecord(request) || Object.keys(request).length !== 2 || typeof request.requestId !== 'string' || !/^[A-Za-z0-9_.:-]{1,160}$/.test(request.requestId) || typeof request.planId !== 'string' || !uuid(request.planId)) throw new SetupError('SETUP_REQUEST_INVALID', 'Supply an idempotent request identity and a current plan.');
    const release = await this.storage.lock(`profile-${scope}`, this.lifetime.signal);
    let acceptedJob: SavedJob | undefined;
    try {
      this.ensureOpen();
      const requestFile = `setup-state/requests/${scope}-${setupHash(request.requestId)}.json`;
      const previous = await this.storage.read<{ jobId: string; planId: string }>(requestFile);
      if (previous) {
        if (previous.planId !== request.planId) throw new SetupError('SETUP_REQUEST_CONFLICT', 'This request identity already refers to another plan.');
        const job = await this.status(previous.jobId);
        if (!job) throw new SetupError('SETUP_JOB_MISSING', 'The requested preparation record is unavailable.');
        return job;
      }
      const latest = await this.status();
      if (latest && !terminal.has(latest.phase)) throw new SetupError('SETUP_BUSY', 'This profile already has a preparation job.', true);
      const plan = await this.storage.read<SetupPlan>(`setup-state/plans/${request.planId}.json`);
      const inputs = await this.inputs();
      if (!plan || plan.profile !== this.profile || Date.parse(plan.expiresAt) <= Date.now() || plan.lockHash !== inputs.lockHash || plan.projectHash !== inputs.projectHash || plan.policyHash !== inputs.policyHash) throw new SetupError('SETUP_PLAN_STALE', 'The plan expired or its inputs changed. Inspect and create a new plan.');
      const job: SavedJob = { id: randomUUID(), profile: this.profile!, requestId: request.requestId, planId: plan.id, phase: 'planned', createdAt: now(), updatedAt: now(), pid: process.pid, token: randomUUID() };
      acceptedJob = job;
      await this.storage.write(`setup-state/jobs/${job.id}.json`, job);
      await this.storage.write(requestFile, { jobId: job.id, planId: plan.id });
      await this.storage.write(`setup-state/latest/${scope}.json`, { jobId: job.id });
      this.ensureOpen();
      const controller = new AbortController();
      const task = this.execute(job, plan, controller).finally(() => this.tasks.delete(job.id));
      this.tasks.set(job.id, { promise: task, controller });
      void task.catch(() => {});
      return this.publicJob(job);
    } catch (error) {
      if (acceptedJob && this.closed) await this.update(acceptedJob, 'interrupted');
      throw error;
    } finally { await release(); }
  }
  private publicJob(job: SavedJob): SetupJob { const { pid: _pid, token: _token, ...rest } = job; return rest; }
  async status(jobId?: string): Promise<SetupJob | null> {
    if (!this.profile) return null;
    if (!jobId) jobId = (await this.storage.read<{ jobId: string }>(`setup-state/latest/${this.scope()}.json`))?.jobId;
    if (!jobId) return null;
    if (!uuid(jobId)) throw new SetupError('SETUP_JOB_MISSING', 'Invalid preparation job identity.');
    const job = await this.storage.read<SavedJob>(`setup-state/jobs/${jobId}.json`);
    if (!job || job.profile !== this.profile) throw new SetupError('SETUP_JOB_MISSING', 'The preparation job does not belong to this profile.');
    if (!terminal.has(job.phase) && !processAlive(job.pid)) return { ...this.publicJob(job), phase: 'interrupted', error: { code: 'SETUP_INTERRUPTED', message: 'The Host stopped before preparation completed. Create a new plan to retry.', retryable: true } };
    return this.publicJob(job);
  }
  private async update(job: SavedJob, phase: SetupJob['phase']): Promise<void> {
    job.phase = phase; job.updatedAt = now();
    await this.storage.write(`setup-state/jobs/${job.id}.json`, job);
  }
  async cancel(jobId: string): Promise<SetupJob> {
    const job = await this.status(jobId);
    if (!job) throw new SetupError('SETUP_JOB_MISSING', 'The preparation job is unavailable.');
    if (terminal.has(job.phase)) return job;
    if (job.phase !== 'committing') await this.storage.write(`setup-state/cancel/${jobId}.json`, { requestedAt: now() });
    for (;;) {
      const result = await this.status(jobId);
      if (!result) throw new SetupError('SETUP_JOB_MISSING', 'The preparation job is unavailable.');
      if (terminal.has(result.phase)) return result;
      await delay(100);
    }
  }
  private async validateRuntime(original: RuntimeEvidence, kind: 'python' | 'uv', signal: AbortSignal): Promise<void> {
    const current = await (kind === 'python' ? this.backend.python : this.backend.uv)(original.executable, { explicit: true, managed: original.origin === 'docio-managed-upstream', signal });
    if (!current.compatible || JSON.stringify(baseIdentity(current)) !== JSON.stringify(baseIdentity(original))) throw new SetupError('SETUP_SOURCE_CHANGED', 'A selected runtime changed after the plan was approved. Create a new plan.');
  }
  private async verifyGeneration(manifest: Pick<BoundEnvironment, 'pythonExecutable' | 'generation'>, signal?: AbortSignal): Promise<Verification> {
    const venv = await this.storage.path(`environments/${manifest.generation}/venv`);
    const project = await this.storage.path(`environments/${manifest.generation}/project`);
    if (this.backend.verify) return this.backend.verify(manifest.pythonExecutable, venv, project, signal);
    const temporaryName = `tmp/verify-${randomUUID()}`;
    const temporary = await this.storage.directory(temporaryName);
    const source = join(temporary, 'binary-word.doc');
    let worker: WorkerSupervisor | undefined;
    try {
      const result = await this.backend.run(manifest.pythonExecutable, ['-I', '-B', packagePath('worker', 'verify-environment.py'), venv, project, source], {
        cwd: project, env: setupEnvironment(this.storage.root), signal, timeoutMs: 120_000, maxOutputBytes: 1024 * 1024,
      });
      if (result.exitCode !== 0) throw new SetupError('SETUP_VERIFICATION_FAILED', 'The private environment failed dependency or isolation verification. Retry preparation with a supported base interpreter.');
      const data: unknown = JSON.parse(result.stdout);
      if (!isRecord(data) || !isRecord(data.capabilities) || !Array.isArray(data.distributions) ||
          !isRecord(data.capabilities.word) || typeof data.capabilities.word.ready !== 'boolean') {
        throw new SetupError('SETUP_VERIFICATION_FAILED', 'The environment verifier returned invalid evidence.');
      }
      const verified = data as unknown as Verification;
      if (verified.capabilities.word.ready) {
        worker = new WorkerSupervisor({ root: temporary, pythonPath: manifest.pythonExecutable });
        try {
          const outputDir = join(temporary, 'output');
          const parsed = await worker.request('word_binary', { source, outputDir, format: 'doc' }, { signal, timeoutMs: 90_000 });
          const graph: unknown = JSON.parse(await readFile(join(outputDir, 'word-graph.json'), 'utf8'));
          const sourceSha256 = setupHash(await readFile(source));
          if (parsed.format !== 'doc' || !isRecord(graph) || !isRecord(graph.source) ||
              graph.source.originalSha256 !== sourceSha256 || !Array.isArray(graph.representations) ||
              !graph.representations.some(value => isRecord(value) && value.text === 'docio isolated binary Word')) {
            throw new Error('Synthetic DOC text or source binding is missing.');
          }
        } catch {
          checkSignal(signal);
          verified.capabilities.word = { ready: false, reason: 'Original DOC text extraction could not be verified.' };
        }
      }
      return verified;
    } finally {
      await worker?.dispose();
      await this.storage.path(temporaryName);
      await rm(temporary, { recursive: true, force: true });
    }
  }
  private async recordHealth(manifest: BoundEnvironment, verified: Verification): Promise<void> {
    const raw = await readFile(await this.storage.path(`environments/${manifest.generation}/manifest.json`));
    await this.storage.write(`setup-state/health/${manifest.generation}.json`, { manifestHash: setupHash(raw), checkedAt: now(), capabilities: verified.capabilities } satisfies HealthRecord);
  }
  private async hasOtherClaims(identity: string, jobId: string): Promise<boolean> {
    for (const name of await this.storage.list(`setup-state/claims/${identity}`)) {
      if (name === `${jobId}.json` || !/^[a-f0-9-]{36}\.json$/.test(name)) continue;
      const claim = await this.storage.read<{ pid: number }>(`setup-state/claims/${identity}/${name}`);
      if (claim && processAlive(claim.pid)) return true;
    }
    return false;
  }
  private async execute(job: SavedJob, plan: SetupPlan, controller: AbortController): Promise<void> {
    let generation: string | undefined, identity: string | undefined, release: (() => Promise<void>) | undefined;
    let committedEnvironment = false, cancelling = false, checking = false;
    const signal = controller.signal;
    const monitor = setInterval(() => {
      if (checking || job.phase === 'committing' || terminal.has(job.phase)) return;
      checking = true;
      void (async () => {
        if (await this.storage.read(`setup-state/cancel/${job.id}.json`)) {
          if (job.phase === 'committing' || terminal.has(job.phase)) return;
          if (!cancelling) { cancelling = true; await this.update(job, 'cancelling'); }
          if (identity) await this.storage.remove(`setup-state/claims/${identity}/${job.id}.json`);
          if (!identity || !release || !await this.hasOtherClaims(identity, job.id)) controller.abort();
        }
      })().catch(() => controller.abort()).finally(() => { checking = false; });
    }, 100);
    try {
      for (const dir of ['tmp', 'cache/uv', 'cache/xdg']) await this.storage.directory(dir);
      let uv = plan.uv, python = plan.python;
      if (uv) await this.validateRuntime(uv, 'uv', signal);
      if (python) await this.validateRuntime(python, 'python', signal);
      if (!uv || !python) {
        await this.update(job, 'acquiring-tool');
        const unlockTools = await this.storage.lock('managed-runtimes', signal);
        try {
          uv ??= await this.backend.acquireUv(this.storage.root, { signal, network: this.options.network });
          python ??= await this.backend.acquirePython(uv, this.storage.root, { signal, network: this.options.network });
        } finally { await unlockTools(); }
      }
      checkSignal(signal);
      const inputs = await this.inputs();
      if (inputs.lockHash !== plan.lockHash || inputs.projectHash !== plan.projectHash || inputs.policyHash !== plan.policyHash) throw new SetupError('SETUP_PLAN_STALE', 'Preparation inputs changed after approval; create a new plan.');
      identity = this.environmentIdentity(python, inputs);
      await this.storage.write(`setup-state/claims/${identity}/${job.id}.json`, { pid: process.pid, profile: this.profile });
      release = await this.storage.lock(`environment-${identity}`, signal);
      let manifest = await this.findEnvironment(identity);
      if (manifest) {
        generation = manifest.generation; committedEnvironment = true;
        await this.update(job, 'verifying');
        let verified: Verification;
        try { verified = await this.verifyGeneration(manifest, signal); }
        catch (error) {
          if (!signal.aborted) await this.recordHealth(manifest, { capabilities: capabilities('Environment verification could not complete.'), distributions: manifest.distributions });
          throw error;
        }
        await this.recordHealth(manifest, verified);
        const reason = capabilityFailure(verified.capabilities);
        if (reason) throw new SetupError('SETUP_VERIFICATION_FAILED', `${reason} Create a repair plan for a new generation.`, true);
        await this.validateRuntime(python, 'python', signal);
      } else {
        generation = randomUUID(); job.generation = generation;
        const directory = await this.storage.directory(`environments/${generation}`);
        await this.storage.write(`environments/${generation}/owner.json`, { schemaVersion: 1, token: job.token, identity, state: 'preparing', pid: process.pid } satisfies Owner);
        const project = await this.storage.directory(`environments/${generation}/project`);
        await writeFile(join(project, 'pyproject.toml'), inputs.project, { flag: 'wx' });
        await writeFile(join(project, 'uv.lock'), inputs.lock, { flag: 'wx' });
        const venv = join(directory, 'venv');
        const env = { ...setupEnvironment(this.storage.root, { network: this.options.network }), UV_PROJECT_ENVIRONMENT: venv };
        await this.update(job, 'creating-environment');
        const created = await this.backend.run(uv.executable, ['venv', '--python', python.baseExecutable ?? python.realPath, '--no-python-downloads', '--no-config', venv], { cwd: project, env, signal, timeoutMs: 120_000 });
        if (created.exitCode !== 0) throw new SetupError('SETUP_VENV_FAILED', 'Could not create an isolated environment from the selected base.', true);
        await this.storage.path(`environments/${generation}/venv/pyvenv.cfg`);
        const isolation = (await readFile(join(venv, 'pyvenv.cfg'), 'utf8')).replaceAll(' ', '').toLowerCase();
        if (!isolation.includes('include-system-site-packages=false')) throw new SetupError('SETUP_ISOLATION_INVALID', 'The created environment inherits external site packages.');
        const currentOwner = await this.storage.read<Owner>(`environments/${generation}/owner.json`);
        if (currentOwner?.token !== job.token || currentOwner.state !== 'preparing') throw new SetupError('SETUP_STORAGE_UNSAFE', 'Candidate ownership changed before dependency installation.');
        await this.update(job, 'installing-dependencies');
        const installed = await this.backend.run(uv.executable, ['sync', '--project', project, '--locked', '--no-default-groups', '--no-install-project', '--no-editable', '--python', python.baseExecutable ?? python.realPath, '--no-python-downloads', '--no-config', '--link-mode', 'copy', '--no-build'], { cwd: project, env, signal, timeoutMs: 30 * 60_000, maxOutputBytes: 2 * 1024 * 1024 });
        if (installed.exitCode !== 0) throw new SetupError('SETUP_DEPENDENCY_INSTALL_FAILED', 'Locked dependency installation failed. Check the approved source, network, disk space and supported platform; the previous environment is retained.', true);
        const pythonExecutable = join(venv, process.platform === 'win32' ? 'Scripts/python.exe' : 'bin/python');
        await this.update(job, 'verifying');
        const verified = await this.verifyGeneration({ generation, pythonExecutable }, signal);
        const reason = capabilityFailure(verified.capabilities);
        if (reason) throw new SetupError('SETUP_VERIFICATION_FAILED', reason, true);
        await this.validateRuntime(python, 'python', signal);
        manifest = { schemaVersion: 1, generation, identity, pythonExecutable, base: python, installer: uv,
          lockHash: inputs.lockHash, projectHash: inputs.projectHash, policyHash: inputs.policyHash, workerProtocol: WORKER_PROTOCOL_VERSION,
          venvFingerprint: await executableFingerprint(pythonExecutable), createdAt: now(), ...verified };
        checkSignal(signal);
        await this.storage.write(`environments/${generation}/manifest.json`, manifest);
        await this.storage.write(`environments/${generation}/owner.json`, { ...currentOwner, state: 'ready' });
        committedEnvironment = true;
      }
      job.generation = manifest.generation;
      if (await this.storage.read(`setup-state/cancel/${job.id}.json`)) cancelling = true;
      if (cancelling) { await this.update(job, 'cancelled'); return; }
      checkSignal(signal);
      const finalInputs = await this.inputs();
      if (finalInputs.lockHash !== plan.lockHash || finalInputs.projectHash !== plan.projectHash || finalInputs.policyHash !== plan.policyHash) throw new SetupError('SETUP_PLAN_STALE', 'Preparation inputs changed before binding; create a new plan.');
      if (await this.storage.read(`setup-state/cancel/${job.id}.json`)) { await this.update(job, 'cancelled'); return; }
      checkSignal(signal);
      await this.update(job, 'committing');
      const raw = await readFile(await this.storage.path(`environments/${manifest.generation}/manifest.json`));
      await this.storage.write(`bindings/${this.scope()}.json`, { schemaVersion: 1, profile: this.profile!, generation: manifest.generation, manifestHash: setupHash(raw) } satisfies Binding);
      await this.update(job, 'succeeded');
    } catch (error) {
      const cancelled = cancelling || signal.aborted;
      job.error = { code: this.closed ? 'SETUP_INTERRUPTED' : cancelled ? 'SETUP_CANCELLED' : error instanceof SetupError ? error.code : 'SETUP_PREPARATION_FAILED',
        message: this.closed ? 'The Host stopped before preparation completed. Inspect and retry explicitly.' : cancelled ? 'Preparation was cancelled; the previous profile binding is retained.' : error instanceof SetupError ? error.message : 'Preparation failed. Check the selected runtimes and available resources.', retryable: true,
        ...(isRecord(error) && typeof error.code === 'string' && /^[A-Za-z0-9_-]{1,64}$/.test(error.code) ? { diagnostic: error.code } : {}) };
      if (generation && !committedEnvironment) {
        try { await this.storage.removeGeneration(generation, job.token); }
        catch { job.error = { code: 'SETUP_CLEANUP_REQUIRED', message: 'Preparation stopped but its candidate could not be safely removed. It is not bound; inspect private storage before retrying.', retryable: false }; }
      }
      await this.update(job, this.closed ? 'interrupted' : cancelled ? 'cancelled' : 'failed');
    } finally {
      clearInterval(monitor);
      if (identity) await this.storage.remove(`setup-state/claims/${identity}/${job.id}.json`);
      await release?.();
    }
  }
  async verify(): Promise<SetupInspection> {
    this.ensureOpen();
    const operation = this.verifyCurrent();
    this.verifications.add(operation);
    try { return await operation; } finally { this.verifications.delete(operation); }
  }
  private async verifyCurrent(): Promise<SetupInspection> {
    const binding = await this.resolveBinding();
    let result: Verification;
    try { result = await this.verifyGeneration(binding, this.lifetime.signal); }
    catch (error) {
      if (!this.lifetime.signal.aborted) await this.recordHealth(binding, { capabilities: capabilities('Environment verification could not complete.'), distributions: binding.distributions });
      throw error;
    }
    await this.recordHealth(binding, result);
    return this.inspect();
  }
  async close(): Promise<void> {
    if (this.closed) return;
    this.closed = true;
    this.lifetime.abort();
    for (const task of this.tasks.values()) task.controller.abort();
    await Promise.allSettled([...this.accepting]);
    await Promise.allSettled([this.verifying, ...this.verifications]);
    await Promise.allSettled([...this.tasks.values()].map(task => task.promise));
  }
}
