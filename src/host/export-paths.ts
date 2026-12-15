import { mkdir, rmdir } from 'node:fs/promises';
import { isAbsolute, join, parse, relative, resolve, sep } from 'node:path';
import { symbols, type Context } from '@deepseek-ai/cordis';
import { FsError, type FsErrorCode } from '@deepseek-ai/dsh-fs';
import { escapeLine } from '../presentation/escape.js';

export const fsError = (code: FsErrorCode, message: string) => new FsError(message, code);

function relativeWithin(root: string, path: string): string | undefined {
  const rel = relative(root, path);
  return rel === '..' || rel.startsWith(`..${sep}`) || isAbsolute(rel) ? undefined : rel;
}

export function assertWithin(root: string, child: string, message: string): void {
  if (relativeWithin(root, child) === undefined) throw fsError('FS_SANDBOX_DENIED', message);
}

async function detectLocalProvider(ctx: Context): Promise<boolean> {
  const provider = (ctx.fs as Context['fs'] & { [key: symbol]: unknown })[symbols.original] ?? ctx.fs;
  try {
    const { LocalFileSystem } = await import('@deepseek-ai/dsh-fs-local');
    return provider instanceof LocalFileSystem;
  } catch {
    return false;
  }
}

interface PathCheck {
  allowMissing?: boolean;
  allowMissingParents?: boolean;
  finalType?: 'file' | 'directory';
}

async function assertNoSymlinkComponents(
  ctx: Context,
  absolutePath: string,
  cwd: string,
  { allowMissing = true, allowMissingParents = allowMissing, finalType }: PathCheck = {},
) {
  if (typeof ctx.fs.lstat !== 'function') return undefined;
  const full = resolve(absolutePath);
  const root = parse(full).root;
  const pieces = relative(root, full).split(sep).filter(Boolean);
  let current = root;
  for (let i = 0; i < pieces.length; i++) {
    current = join(current, pieces[i]!);
    const leaf = i === pieces.length - 1;
    const info = await ctx.fs.lstat(current, { cwd }, undefined);
    if (!info) {
      if (!(leaf ? allowMissing : allowMissingParents)) {
        throw fsError('FS_NOT_FOUND', `Export path does not exist: ${escapeLine(current)}`);
      }
      continue;
    }
    if (info.type === 'symlink') {
      throw fsError('FS_NOT_REGULAR_FILE', `Export path contains a symbolic link: ${escapeLine(current)}`);
    }
    if (!leaf && info.type !== 'directory') {
      throw fsError('FS_NOT_REGULAR_FILE', `Export parent is not a directory: ${escapeLine(current)}`);
    }
    if (leaf && finalType && info.type !== finalType) {
      throw fsError('FS_NOT_REGULAR_FILE', `Export target is not a ${finalType}: ${escapeLine(current)}`);
    }
    if (leaf) return info;
  }
  return undefined;
}

// A local DSH root may be reached through an OS alias (e.g. /var on macOS).
// Bind that root once. Never realpath the requested suffix before checking it for links.
export async function bindExportPaths(ctx: Context, cwd: string, root: string, signal?: AbortSignal) {
  const isLocal = await detectLocalProvider(ctx);
  const physicalRoot = isLocal ? ctx.fs.processPath(await ctx.fs.resolve(root, { cwd, signal })) : undefined;

  function physicalPath(path: string): string {
    if (!physicalRoot) return path;
    const suffix = relativeWithin(root, path);
    return suffix === undefined ? path : join(physicalRoot, suffix);
  }

  function check(path: string, options?: PathCheck) {
    return assertNoSymlinkComponents(ctx, physicalPath(path), cwd, options);
  }

  function overlap(first: string, second: string): boolean {
    const a = physicalPath(first);
    const b = physicalPath(second);
    return relativeWithin(a, b) !== undefined || relativeWithin(b, a) !== undefined;
  }

  async function target(path: string) {
    const resolved = await ctx.fs.resolve(path, { cwd, signal });
    if (isLocal && relative(physicalPath(path), ctx.fs.processPath(resolved)) !== '') {
      throw fsError('FS_SANDBOX_DENIED', `Export path was redirected: ${escapeLine(path)}`);
    }
    return resolved;
  }

  async function makeDirectory(path: string, { exclusive = false } = {}) {
    signal?.throwIfAborted();
    const existing = await check(path, { finalType: exclusive ? undefined : 'directory' });
    const directory = await target(path);
    const processPath = ctx.fs.processPath(directory);
    if (!exclusive && existing?.type === 'directory') return processPath;
    if (exclusive && await ctx.fs.stat(directory, signal)) {
      throw fsError('FS_NOT_OBSERVED', `Export directory already exists: ${escapeLine(directory.displayPath)}`);
    }
    await mkdir(processPath, { recursive: !exclusive });
    try {
      await check(path, { allowMissing: false, finalType: 'directory' });
    } catch (error) {
      if (exclusive) await rmdir(processPath).catch(() => {});
      throw error;
    }
    return processPath;
  }

  return { isLocal, check, overlap, target, makeDirectory };
}

export type ExportPaths = Awaited<ReturnType<typeof bindExportPaths>>;
