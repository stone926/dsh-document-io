import { cp, mkdir, readdir, readFile, symlink } from 'node:fs/promises';
import { dirname, join } from 'node:path';

export async function assertAuditedRuntime(runtime, pluginSource) {
  const [host, plugin] = await Promise.all([runtime, pluginSource].map(async directory =>
    JSON.parse(await readFile(join(directory, 'package.json'), 'utf8'))));
  const expected = plugin.peerDependencies['@deepseek-ai/dsh-tools'];
  if (host.version !== expected) throw new Error(`Audit requires the reviewed DSH ${expected} runtime; found ${host.version}.`);
  return host;
}

export async function copyDevelopmentAudit(source, target, entries) {
  const required = ['package.json', 'dist', 'src', 'test/audit-contracts.js', ...entries.map(name => `test/${name}`)];
  for (const name of required) {
    await cp(join(source, name), join(target, name), { recursive: true });
  }
}

export async function linkIsolatedPeers({ runtimeModules, pluginSource, target }) {
  const modules = new Map();
  for (const entry of await readdir(runtimeModules, { withFileTypes: true })) {
    if (entry.name.startsWith('.')) continue;
    if (entry.name.startsWith('@')) {
      for (const name of await readdir(join(runtimeModules, entry.name))) modules.set(`${entry.name}/${name}`, join(runtimeModules, entry.name, name));
    } else modules.set(entry.name, join(runtimeModules, entry.name));
  }
  const manifest = JSON.parse(await readFile(join(pluginSource, 'package.json'), 'utf8'));
  const lock = Object.keys(manifest.dependencies ?? {}).length ? JSON.parse(await readFile(join(pluginSource, 'package-lock.json'), 'utf8')) : {};
  for (const [name, version] of Object.entries(manifest.dependencies ?? {})) {
    const installed = join(pluginSource, 'node_modules', name);
    const current = JSON.parse(await readFile(join(installed, 'package.json'), 'utf8'));
    const locked = lock.packages?.[`node_modules/${name}`]?.version;
    if (lock.packages?.['']?.dependencies?.[name] !== version || !locked || current.version !== locked) throw new Error(`Audit requires lock-resolved ${name}@${locked ?? version}; found ${current.version}.`);
    modules.set(name, installed);
  }
  for (const [name, directory] of modules) {
    const destination = join(target, 'node_modules', name);
    await mkdir(dirname(destination), { recursive: true });
    await symlink(directory, destination, process.platform === 'win32' ? 'junction' : 'dir');
  }
}

export function auditSelection({ smoke = false, imagePages } = {}, format) {
  return { readLimit: smoke ? 80 : 40, maxContinuations: smoke ? 1 : 512,
    imagePages: imagePages ?? (smoke ? '1' : '1-'),
    exportPages: smoke && format === 'pdf' ? '1' : undefined, officeInputPolicy: 'source-content' };
}
export function readSummary(value) {
  return { resourceUri: value.resourceUri, part: value.part, facts: value.facts,
    sourceVersion: value.source?.version,
    offset: value.offset, totalLines: value.totalLines, lineCount: value.lines?.length ?? 0,
    stop: value.window?.stop, next: value.window?.next ?? null };
}

export function auditRange(sheet, area) {
  return "'" + sheet.replaceAll("'", "''") + "'!" + area;
}

export class ContinuationTracker {
  constructor({ maxWindows = 512, maxNoProgress = 2 } = {}) {
    this.maxWindows = maxWindows;
    this.maxNoProgress = maxNoProgress;
    this.windows = 0;
    this.positions = new Map();
    this.stalled = 0;
  }
  next(result) {
    if (result.isError) return null;
    const value = result.value, next = value?.window?.next;
    if (!next) return null;
    const version = value.source?.version;
    const root = value.source?.versionRoot ?? `${value.root}/versions/${version}`;
    const start = Number.parseInt(next.lines, 10);
    if (typeof next.file_path !== 'string' || !next.file_path.startsWith('docio://') ||
        !Number.isSafeInteger(version) || version < 1 || !root.endsWith('/versions/' + version) ||
        next.file_path !== root + '/' + value.route || !Number.isSafeInteger(start) || start < 1 || next.lines !== start + '-' ||
        (next.limit !== undefined && (!Number.isSafeInteger(next.limit) || next.limit < 1)) ||
        next.find !== value.find || next.view !== (value.mode === 'outline' ? 'outline' : undefined) ||
        Object.keys(next).some(key => !['file_path', 'lines', 'limit', 'find', 'view'].includes(key))) {
      throw new Error('AUDIT_INVALID_CONTINUATION');
    }
    if (++this.windows > this.maxWindows) throw new Error('AUDIT_WINDOW_BUDGET');
    const position = value.lines?.at(-1)?.number ?? (value.offset ?? start) - 1;
    const prior = this.positions.get(next.file_path) ?? 0;
    this.stalled = position > prior ? 0 : this.stalled + 1;
    this.positions.set(next.file_path, Math.max(position, prior));
    if (this.stalled >= this.maxNoProgress) throw new Error('AUDIT_NO_PROGRESS');
    return structuredClone(next);
  }
}

export function bundleSummary(value) {
  if (value?.kind !== 'docio-export' || value.status !== 'complete' || !value.bundle?.directory || !value.bundle.manifestPath || !Array.isArray(value.bundle.files)) {
    throw new Error('AUDIT_INVALID_BUNDLE');
  }
  return { format: value.format, representation: value.representation, selection: value.selection, source: value.source,
    bundle: structuredClone(value.bundle), coverage: value.coverage,
    notes: (value.notes ?? []).map(note => ({ code: note.code, severity: note.severity })) };
}
