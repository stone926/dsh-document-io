import { cp, mkdir, readdir, readFile, symlink } from 'node:fs/promises';
import { basename, dirname, join, resolve } from 'node:path';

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

/** Quote a literal path or URI as a single query word; quoted wildcard characters stay literal. */
export function quoteQueryPath(path) {
  return "'" + String(path).replaceAll("'", "''") + "'";
}

export function readSummary(value) {
  const group = value.groups?.[0] ?? {};
  return { resourceUri: group.file_path, part: group.part, facts: group.facts,
    sourceVersion: value.source?.version ?? group.source?.version,
    offset: value.lines?.[0]?.number ?? 0, totalLines: value.totalLines, lineCount: value.lines?.length ?? 0,
    stop: value.window?.stop, next: value.window?.next ?? null };
}

export function auditRange(sheet, area) {
  return "'" + sheet.replaceAll("'", "''") + "'!" + area;
}

function sourceIdentity(source) {
  return `${source.mount}@${source.version ?? ''}`;
}

export class ContinuationTracker {
  constructor({ maxWindows = 512, maxNoProgress = 2 } = {}) {
    this.maxWindows = maxWindows;
    this.maxNoProgress = maxNoProgress;
    this.windows = 0;
    this.positions = new Map();
    this.addresses = new Map();
    this.mounts = new Map();
    this.stalled = 0;
  }
  #observeMount(source) {
    const identity = sourceIdentity(source);
    const known = this.mounts.get(source.mount);
    if (known !== undefined && known !== identity) throw new Error('AUDIT_INVALID_CONTINUATION');
    this.mounts.set(source.mount, identity);
    return identity;
  }
  next(result) {
    if (result.isError) return null;
    const value = result.value, next = value?.window?.next;
    if (!next) return null;
    // The public cursor is the opaque `resume` object; the host revalidates
    // query, workspace, session, source identity and version on every resume.
    if (value?.kind !== 'docio-view' || !Array.isArray(value.groups) || !value.groups.length || !Array.isArray(value.lines)
        || typeof next !== 'object' || next === null || Array.isArray(next)
        || Object.keys(next).length !== 1 || typeof next.resume !== 'string' || next.resume.trim().length === 0) {
      throw new Error('AUDIT_INVALID_CONTINUATION');
    }
    const identities = new Set();
    for (const group of value.groups) {
      if (typeof group.file_path !== 'string' || !group.file_path) throw new Error('AUDIT_INVALID_CONTINUATION');
      if (!group.source) continue;
      const identity = this.#observeMount(group.source);
      const known = this.addresses.get(group.file_path);
      if (known !== undefined && known !== identity) throw new Error('AUDIT_INVALID_CONTINUATION');
      this.addresses.set(group.file_path, identity);
      identities.add(identity);
    }
    if (value.source) {
      const identity = this.#observeMount(value.source);
      if (identities.size && !identities.has(identity)) throw new Error('AUDIT_INVALID_CONTINUATION');
    }
    if (++this.windows > this.maxWindows) throw new Error('AUDIT_WINDOW_BUDGET');
    let progressed = false;
    for (let index = 0; index < value.groups.length; index++) {
      const address = value.groups[index].file_path;
      let position = 0;
      for (const line of value.lines) {
        if (line.group === index && Number.isSafeInteger(line.number) && line.number > position) position = line.number;
      }
      const prior = this.positions.get(address) ?? 0;
      if (position > prior) progressed = true;
      this.positions.set(address, Math.max(position, prior));
    }
    this.stalled = progressed ? 0 : this.stalled + 1;
    if (this.stalled >= this.maxNoProgress) throw new Error('AUDIT_NO_PROGRESS');
    return structuredClone(next);
  }
}

export function bundleSummary(value) {
  if (value?.kind !== 'docio-export' || value.status !== 'complete') throw new Error('AUDIT_INVALID_BUNDLE');
  const summary = { format: value.format, representation: value.representation, selection: value.selection, source: value.source,
    delivery: value.delivery, coverage: value.coverage,
    notes: (value.notes ?? []).map(note => ({ code: note.code, severity: note.severity })) };
  if (value.delivery === 'file') {
    const file = value.file;
    if (typeof file?.path !== 'string' || !file.path || !Number.isSafeInteger(file.bytes) || typeof file.sha256 !== 'string') {
      throw new Error('AUDIT_INVALID_BUNDLE');
    }
    return { ...summary, bundle: { directory: dirname(file.path),
      files: [{ relativePath: basename(file.path), bytes: file.bytes, sha256: file.sha256, path: file.path }] } };
  }
  if (value.delivery === 'directory') {
    const directory = value.directory;
    if (typeof directory?.path !== 'string' || !directory.path || !Array.isArray(directory.files) || !directory.files.length
        || directory.files.some(item => typeof item?.relativePath !== 'string' || !item.relativePath
          || !Number.isSafeInteger(item.bytes) || typeof item.sha256 !== 'string')
        || (directory.mainFilePath !== undefined && typeof directory.mainFilePath !== 'string')) {
      throw new Error('AUDIT_INVALID_BUNDLE');
    }
    return { ...summary, bundle: { directory: directory.path,
      ...(directory.mainFilePath ? { mainFilePath: directory.mainFilePath } : {}),
      files: directory.files.map(item => ({ ...item, path: resolve(directory.path, item.relativePath) })) } };
  }
  if (value.delivery === 'batch') {
    const batch = value.batch;
    if (typeof batch?.directory !== 'string' || !batch.directory || typeof batch.manifestPath !== 'string' || !batch.manifestPath
        || !Number.isSafeInteger(batch.count) || batch.count < 1 || !Array.isArray(batch.tasks) || batch.tasks.length !== batch.count) {
      throw new Error('AUDIT_INVALID_BUNDLE');
    }
    return { ...summary, bundle: structuredClone(batch) };
  }
  throw new Error('AUDIT_INVALID_BUNDLE');
}
