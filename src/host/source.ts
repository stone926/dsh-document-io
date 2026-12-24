import type { Context } from '@deepseek-ai/cordis';
import type { ToolExecution, ToolRunContext } from '@deepseek-ai/dsh-tools';
import type { FsTarget } from '@deepseek-ai/dsh-fs';
import { FsError } from '@deepseek-ai/dsh-fs';
import type {} from '@deepseek-ai/dsh-agent';
import type { AdapterCaps } from '../config.js';
import { DEFAULT_CONFIG, DEFAULT_RESOURCE_NAMESPACE } from '../config.js';
import type { Source } from '../service-types.js';
import type { SourceDto } from '../resource-types.js';
import type { WorkspaceServices } from '../workspace-services.js';
import { workspacePaths } from '../paths.js';
import { parseResourceUri, resourceUri, VERSION_HISTORY_ROUTE } from '../resource-uri.js';
import { escapeLine } from '../presentation/escape.js';
import { HostDocumentError } from './errors.js';
import { validatePath } from './request.js';

export { DOCUMENT_EXTENSIONS, documentFormat } from '../document-formats.js';
export const IMAGE_EXTENSIONS: ReadonlySet<string> = new Set(['.png', '.jpg', '.jpeg', '.webp', '.gif']);

const DOCIO_URI = /^docio:\/\/([^/]+)\/(.+)$/;
const READ_CHUNK_BYTES = 4 * 1024 * 1024;

type HostSource = Source & { version: string | undefined; size: number | undefined };

export interface ResolvedSource {
  target: FsTarget;
  source: HostSource;
}

export type ResolvedResource = Awaited<ReturnType<WorkspaceServices['resolveResource']>> & { uri?: string };

export interface ResolvedReadSource extends ResolvedSource {
  resource?: ResolvedResource;
}

export interface Deadline {
  exec: ToolRunContext;
  signal: AbortSignal;
  stage(value: string): void;
  close(): void;
  error(error: unknown): unknown;
}

export function isDocioPath(path: unknown): path is string {
  return typeof path === 'string' && path.startsWith('docio://');
}

export function looksLikeDocioPath(path: unknown): boolean {
  return typeof path === 'string' && /^docio:/i.test(path);
}

function sessionNamespace(exec: ToolExecution): string {
  const value = exec.agent?.session?.header?.id;
  return typeof value === 'string' ? value : String(value ?? 'host-session');
}

function resolveOutputOwner(ctx: Context, exec: ToolExecution): string {
  const fallback = sessionNamespace(exec);
  const agent = exec.agent;
  if (!agent) return fallback;
  const subagents = (ctx.get as ((name: string) => unknown) | undefined)?.('subagents') as
    | { rootOf?: (target: unknown) => { session?: { id?: unknown; header?: { id?: unknown } } } | undefined }
    | undefined;
  if (typeof subagents?.rootOf !== 'function') return fallback;
  try {
    const root = subagents.rootOf(agent);
    const rootId = root?.session?.id ?? root?.session?.header?.id;
    return typeof rootId === 'string' && rootId.length > 0 ? rootId : fallback;
  } catch (error) {
    const code = typeof error === 'object' && error !== null && 'code' in error
      ? (error as { code?: unknown }).code
      : undefined;
    if (code === 'UNAUTHORIZED') return fallback;
    throw error;
  }
}

export async function resolveWorkingDirectory(
  ctx: Context,
  exec: Pick<ToolExecution, 'agent'> & { signal?: AbortSignal },
): Promise<string | undefined> {
  const agent = exec.agent;
  if (!agent) return undefined;
  const workingDirectory = (ctx.get as ((name: string) => unknown) | undefined)?.('workingDirectory') as
    | { ensure?(agent: unknown, signal?: AbortSignal): Promise<string | undefined>; get?(session: unknown): string | undefined }
    | undefined;
  if (typeof workingDirectory?.ensure === 'function') {
    const dir = await workingDirectory.ensure(agent, exec.signal);
    if (typeof dir === 'string' && dir.length > 0) return dir;
  }
  if (typeof workingDirectory?.get === 'function' && agent.session) {
    const dir = workingDirectory.get(agent.session);
    if (typeof dir === 'string' && dir.length > 0) return dir;
  }
  const cwd = agent.session?.header?.cwd;
  return typeof cwd === 'string' && cwd.length > 0 ? cwd : undefined;
}

export async function requireWorkingDirectory(
  ctx: Context,
  exec: Pick<ToolExecution, 'agent'> & { signal?: AbortSignal },
): Promise<string> {
  const workspace = await resolveWorkingDirectory(ctx, exec);
  workspacePaths(workspace as string);
  return workspace!;
}

export function deadline(exec: ToolRunContext, timeoutMs: number = DEFAULT_CONFIG.totalTimeoutMs): Deadline {
  const controller = new AbortController();
  const signal = exec.signal ? AbortSignal.any([exec.signal, controller.signal]) : controller.signal;
  let stage = 'authorize';
  const expire = (): void => {
    controller.abort(new HostDocumentError('DOCUMENT_TIMEOUT', 'Document tool total deadline exceeded', {
      stage,
      reason: 'timeout',
      retryable: true,
    }));
  };
  const timer = setTimeout(expire, timeoutMs);
  timer.unref?.();
  return {
    exec: { ...exec, signal },
    signal,
    stage: (value: string): void => {
      stage = value;
    },
    close: (): void => clearTimeout(timer),
    error: (error: unknown): unknown => {
      if (controller.signal.aborted) {
        return controller.signal.reason;
      }
      if (exec.signal?.aborted) {
        return new FsError('Document operation cancelled.', 'FS_ABORTED', { cause: error });
      }
      return error;
    },
  };
}

export async function assertSourceVersion(source: Source, signal?: AbortSignal): Promise<void> {
  signal?.throwIfAborted();
  const current = await source.stat(signal);
  const changed = !current
    || source.version === undefined
    || current.version !== source.version
    || (source.size !== undefined && current.size !== source.size);
  if (changed) {
    throw new HostDocumentError(
      'DOCUMENT_SOURCE_CHANGED',
      'Source changed before the document result was published; read it again',
      { stage: 'inspect', reason: 'source-changed', retryable: true },
    );
  }
  signal?.throwIfAborted();
}

export function assertResourceVersion(path: string, source: SourceDto): void {
  if (!isDocioPath(path)) return;
  const { mount, version } = parseResourceUri(path);
  if (version !== undefined && (source.mount !== mount || source.version !== version
    || source.versionRoot !== resourceUri(mount, '', version))) {
    throw new HostDocumentError('DOCUMENT_WORKER_PROTOCOL', 'The result did not match the requested document version.');
  }
}

function executionWorld(ctx: Context, resourceNamespace: string | undefined): string {
  const provider = ctx.fs as unknown as { config?: { resourceNamespace?: string } };
  return provider.config?.resourceNamespace ?? resourceNamespace ?? DEFAULT_RESOURCE_NAMESPACE;
}

export async function resolveSource(
  ctx: Context,
  exec: ToolRunContext,
  path: string,
  maxBytes: number,
  resourceNamespace?: string,
): Promise<ResolvedSource> {
  validatePath(path);
  const cwd = await resolveWorkingDirectory(ctx, exec);
  const target = await ctx.fs.resolve(path, { cwd, signal: exec.signal });
  const info = await ctx.fs.stat(target, exec.signal);
  if (!info) {
    ctx.emit('fs/observed', target, { kind: 'absent' }, exec);
    throw new FsError(`cannot read "${escapeLine(target.displayPath)}": not found`, 'FS_NOT_FOUND');
  }
  if (info.type !== 'file') {
    throw new FsError(
      `cannot read "${escapeLine(target.displayPath)}": not a regular file`,
      'FS_NOT_REGULAR_FILE',
    );
  }
  if ((info.size ?? 0) > maxBytes) {
    throw new HostDocumentError('DOCUMENT_TOO_LARGE', `Document exceeds the ${maxBytes}-byte input limit`);
  }
  return {
    target,
    source: {
      identity: target.targetKey,
      path: target.displayPath,
      version: info.version,
      size: info.size,
      scope: sessionNamespace(exec),
      outputOwner: resolveOutputOwner(ctx, exec),
      world: executionWorld(ctx, resourceNamespace),
      authorizeContent: async (signal?: AbortSignal) => {
        const activeSignal = signal ?? exec.signal;
        activeSignal?.throwIfAborted();
        await ctx.fs.readByteRange(target, { offset: 0, length: 1 }, activeSignal);
        const current = await ctx.fs.stat(target, activeSignal);
        if (!current || current.type !== 'file' || current.version !== info.version
          || (info.size !== undefined && current.size !== info.size)) {
          throw new HostDocumentError(
            'DOCUMENT_SOURCE_CHANGED',
            'Source changed before its content could be read; read it again',
            { stage: 'authorize', reason: 'source-changed', retryable: true },
          );
        }
      },
      stat: async (signal?: AbortSignal) => {
        const current = await ctx.fs.stat(target, signal ?? exec.signal);
        return current && { version: current.version, size: current.size, kind: current.type };
      },
      open: async function* (signal?: AbortSignal, providerMaxBytes = maxBytes) {
        const activeSignal = signal ?? exec.signal;
        if (!Number.isSafeInteger(providerMaxBytes) || providerMaxBytes < 1) {
          throw new TypeError('source byte limit must be a positive safe integer');
        }
        const byteLimit = Math.min(maxBytes, providerMaxBytes);
        let offset = 0;
        while (true) {
          activeSignal?.throwIfAborted();
          const length = Math.min(READ_CHUNK_BYTES, byteLimit - offset + 1);
          const bytes = await ctx.fs.readByteRange(target, { offset, length }, activeSignal);
          if (!bytes.length) {
            break;
          }
          offset += bytes.length;
          if (offset > byteLimit) {
            throw new HostDocumentError('DOCUMENT_TOO_LARGE', `Document exceeds the ${byteLimit}-byte input limit`, {
              stage: 'inspect',
              reason: 'input-too-large',
            });
          }
          yield bytes;
          if (bytes.length < length && offset === info.size) break;
        }
      },
    },
  };
}

export async function resolveReadSource(
  ctx: Context,
  exec: ToolRunContext,
  path: string,
  caps: AdapterCaps,
  service: WorkspaceServices,
): Promise<ResolvedReadSource> {
  if (!isDocioPath(path)) {
    return resolveSource(ctx, exec, path, caps.maxInputBytes);
  }
  let normalizedUri: string;
  try {
    normalizedUri = parseResourceUri(path, { maxEmbeddedDepth: caps.maxEmbeddedDepth }).canonicalUri;
  } catch (error) {
    const detail = error instanceof Error && error.message
      ? error.message
      : 'file_path is not a valid absolute docio resource URI';
    throw new HostDocumentError('INVALID_ARGS', detail);
  }
  if (typeof service.resolveResource !== 'function') {
    throw new HostDocumentError(
      'DOCUMENT_RESOURCE_UNAVAILABLE',
      'Document resource references are not available in this build',
    );
  }
  const resource = await service.resolveResource({
    uri: normalizedUri,
    workspace: await requireWorkingDirectory(ctx, exec),
    sessionId: sessionNamespace(exec),
    signal: exec.signal,
  });
  if (!resource || typeof resource.sourcePath !== 'string') {
    throw new HostDocumentError('DOCUMENT_RESOURCE_UNAVAILABLE', 'Document resource could not be resolved');
  }
  const resolved = await resolveSource(ctx, exec, resource.sourcePath, caps.maxInputBytes);
  if (resolved.target.targetKey !== resource.sourceIdentity) {
    throw new HostDocumentError(
      'DOCUMENT_RESOURCE_UNAVAILABLE',
      'Document resource source identity no longer matches',
    );
  }
  if (resource.world !== undefined && resolved.source.world !== resource.world) {
    throw new HostDocumentError(
      'DOCUMENT_RESOURCE_UNAVAILABLE',
      'Document resource execution world no longer matches',
    );
  }
  if (resource.route === VERSION_HISTORY_ROUTE) {
    await resolved.source.authorizeContent?.(exec.signal);
  }
  return { ...resolved, resource: { ...resource, uri: normalizedUri } };
}
