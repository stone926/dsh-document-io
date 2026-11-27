import { randomUUID } from 'node:crypto';
import { parseArgs } from 'node:util';
import { setTimeout as delay } from 'node:timers/promises';
import type { DoctorEnvironment } from './doctor.js';
import { isSetupError } from './setup-storage.js';
import type { BoundEnvironment, SetupInspection, SetupJob, SetupManagerOptions, SetupPlan, SetupSelection } from './setup-types.js';

export interface CliManager {
  inspect(): Promise<SetupInspection>;
  plan(selection: SetupSelection): Promise<SetupPlan>;
  start(request: { requestId: string; planId: string }): Promise<SetupJob>;
  status(jobId?: string): Promise<SetupJob | null>;
  cancel(jobId: string): Promise<unknown>;
  resolveBinding(): Promise<BoundEnvironment>;
  close(): Promise<void>;
}
export interface CliDependencies {
  createManager(options: SetupManagerOptions): CliManager;
  runDoctor(environment: DoctorEnvironment): Promise<void>;
  version(): Promise<string>;
  output(text: string): void;
  error(text: string): void;
}
class UsageError extends Error {}
const terminal = new Set(['succeeded', 'cancelled', 'failed', 'interrupted']);

export function cliUsage(command?: string): string {
  if (command === 'doctor') return `Usage: docio doctor [--profile NAME] [--home PATH] [options]

Checks Node readers and PDF page rendering directly. Original DOC checks use the selected DSH profile's verified Python environment.
Office conversion, recalculation and rendering require the target DSH Host's Office service.
  --help, -h             Show help without inspecting the environment
  --version              Show package version`;
  return `Usage: docio status [--profile NAME] [--home PATH] [--advanced]
       docio setup --profile NAME (--python PATH | --download-python)
         (--uv PATH | --download-uv) [--yes] [--home PATH] [--proxy URL] [--offline]
       docio doctor [--profile NAME] [--home PATH] [options]

status only inspects local state. With no runtime choices, setup lists candidates.
setup prints a plan by default; --yes confirms execution of that plan.
--download-python and --download-uv explicitly permit the corresponding private
upstream downloads, which only start with --yes.
--profile is the exact DSH profile directory name, shared with the GUI binding.
--home is the DSH_HOME root (default: DSH_HOME or ~/.dsh).
--advanced includes local paths; proxy credentials are always omitted.
CLI Node is this process; the DSH Host may use a different runtime.
--help, -h shows help; --version shows the installed package version.`;
}

function cleanText(value: string): string {
  return value.replace(/https?:\/\/[^\s"<>]+/g, raw => {
    try { const url = new URL(raw); url.username = ''; url.password = ''; url.search = ''; url.hash = ''; return url.toString(); }
    catch { return '[redacted URL]'; }
  });
}
function presentation(value: unknown, advanced: boolean, key = ''): unknown {
  if (key === 'message' && !advanced) return '(see error code)';
  if (key === 'diagnostics' && !advanced && Array.isArray(value)) return value.length ? [`${value.length} diagnostics; use --advanced for details`] : [];
  if (!advanced && /(?:path|executable|prefix|fingerprint|location)$|^(?:cwd|writes)$/i.test(key)) return '(use --advanced for local details)';
  if (typeof value === 'string') return cleanText(value);
  if (Array.isArray(value)) return value.map(item => presentation(item, advanced));
  if (value && typeof value === 'object') return Object.fromEntries(Object.entries(value).map(([name, item]) => [name, presentation(item, advanced, name)]));
  return value;
}

export async function runCli(args: string[], dependencies: CliDependencies): Promise<number> {
  let manager: CliManager | undefined;
  let job: SetupJob | undefined;
  let interrupted = false;
  let cancellation: Promise<unknown> | undefined;
  const cancel = () => {
    interrupted = true;
    if (job && !terminal.has(job.phase) && !cancellation) {
      cancellation = manager!.cancel(job.id);
      void cancellation.catch(() => undefined);
    }
  };
  try {
    const command = args[0];
    if (command === '--version') { dependencies.output(await dependencies.version()); return 0; }
    if (!command || command === '--help' || command === '-h') { dependencies.output(cliUsage()); return 0; }
    if (!['setup', 'status', 'doctor'].includes(command)) throw new UsageError('Unknown command. Choose setup, status or doctor.');
    const commandArgs = args.slice(1);
    if (commandArgs.includes('--help') || commandArgs.includes('-h')) { dependencies.output(cliUsage(command)); return 0; }
    if (commandArgs.includes('--version')) { dependencies.output(await dependencies.version()); return 0; }
    const common = { profile: { type: 'string' as const }, home: { type: 'string' as const }, advanced: { type: 'boolean' as const, default: false } };
    let values: Record<string, string | boolean | undefined>;
    try {
      values = parseArgs({ args: commandArgs, strict: true, allowPositionals: false, options: {
        ...common,
        ...(command === 'setup' ? {
          python: { type: 'string' as const }, uv: { type: 'string' as const },
          'download-python': { type: 'boolean' as const }, 'download-uv': { type: 'boolean' as const },
          yes: { type: 'boolean' as const }, proxy: { type: 'string' as const }, offline: { type: 'boolean' as const },
        } : {}),
      } }).values;
    } catch { throw new UsageError('Invalid options. Use --help for the command syntax.'); }
    const string = (key: string): string | undefined => typeof values[key] === 'string' ? values[key] as string : undefined;
    const profile = string('profile');
    const home = string('home');
    if (profile !== undefined && (!profile.trim() || profile !== profile.trim() || /[\\/]/.test(profile) || profile === '.' || profile === '..')) throw new UsageError('--profile must be one exact DSH profile directory name.');
    if (home !== undefined && !home.trim()) throw new UsageError('--home must name the DSH home root.');
    if (command === 'setup') {
      if (!profile) throw new UsageError('SETUP_PROFILE_REQUIRED: setup requires --profile NAME.');
      if (values.python && values['download-python']) throw new UsageError('Choose either --python or --download-python.');
      if (values.uv && values['download-uv']) throw new UsageError('Choose either --uv or --download-uv.');
      if (string('python') === '' || string('uv') === '') throw new UsageError('Runtime paths must not be empty.');
      if (values.proxy) {
        try { if (!['http:', 'https:'].includes(new URL(string('proxy')!).protocol)) throw new Error(); }
        catch { throw new UsageError('--proxy must be an HTTP or HTTPS URL.'); }
      }
    }
    manager = dependencies.createManager({ home, profile, ...(command === 'setup' ? { network: { proxy: string('proxy'), offline: values.offline === true } } : {}) });
    const emit = (value: unknown) => dependencies.output(JSON.stringify(presentation(value, values.advanced === true), null, 2));
    if (command === 'status') { emit(await manager.inspect()); return 0; }
    if (command === 'doctor') {
      const environment: DoctorEnvironment = await manager.resolveBinding().then(binding => ({ binding }), error => ({
        setupFailure: {
          code: isSetupError(error) ? error.code : 'SETUP_COMMAND_FAILED',
          message: profile ? 'Run docio status --profile NAME for local diagnostics, then prepare or repair its private Python environment in the plugin details.'
            : 'Select a DSH profile with docio doctor --profile NAME to check its private Python environment.',
        },
      }));
      await dependencies.runDoctor(environment);
      if (!environment.binding) return 1;
      return typeof process.exitCode === 'number' ? process.exitCode : 0;
    }
    if ((!values.python && !values['download-python']) || (!values.uv && !values['download-uv'])) {
      emit(await manager.inspect());
      dependencies.error('Choose Python with --python PATH or --download-python and uv with --uv PATH or --download-uv. Candidates are not selected automatically.');
      return 2;
    }
    const selection: SetupSelection = {
      python: values['download-python'] ? { kind: 'managed' } : { kind: 'explicit', path: string('python')! },
      uv: values['download-uv'] ? { kind: 'managed' } : { kind: 'explicit', path: string('uv')! },
    };
    const plan = await manager.plan(selection);
    emit({ plan, execution: values.yes ? 'confirmed' : 'not-started; add --yes to execute' });
    if (!values.yes) return 0;
    process.on('SIGINT', cancel);
    job = await manager.start({ requestId: randomUUID(), planId: plan.id });
    if (interrupted) cancel();
    emit({ job });
    let lastPhase = job.phase;
    while (!terminal.has(job.phase)) {
      await delay(200);
      const current = await manager.status(job.id);
      if (!current) throw new Error('SETUP_JOB_MISSING');
      job = current;
      if (job.phase !== lastPhase || job.progress) { emit({ job }); lastPhase = job.phase; }
    }
    if (cancellation) await cancellation;
    return interrupted ? 130 : job.phase === 'succeeded' ? 0 : 1;
  } catch (error) {
    if (error instanceof UsageError) { dependencies.error(error.message); return 2; }
    const code = error && typeof error === 'object' && 'code' in error && typeof error.code === 'string' && /^[A-Z0-9_]+$/.test(error.code) ? error.code : 'SETUP_COMMAND_FAILED';
    dependencies.error(`${code}: command failed. Use docio status for local diagnostics.`);
    return 1;
  } finally {
    process.removeListener('SIGINT', cancel);
    if (cancellation) await cancellation.catch(() => undefined);
    await manager?.close();
  }
}
