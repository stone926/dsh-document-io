import type { Context } from '@deepseek-ai/cordis';
import type { ToolRunContext } from '@deepseek-ai/dsh-tools';
import { FsError } from '@deepseek-ai/dsh-fs';
import type {} from '@deepseek-ai/dsh-working-directory';
import { setImmediate } from 'node:timers/promises';
import type { AdapterCaps } from '../config.js';
import { DocumentError } from '../errors.js';
import { escapeLine } from '../line-escape.js';
import type { FileLeaf, ViewResources } from '../view/resources.js';
import type { ReadingLine } from '../read-window-types.js';
import type { ViewPlan } from '../view/plan.js';

interface StreamState { total: number; counting: boolean }

// Chunk boundaries do not define lines. Once the window fills, finish decoding
// and counting without copying the rest of the file or creating a row per line.
async function* decodeLines(chunks: AsyncIterable<string> | Iterable<string>, maxChars: number,
  state: StreamState, signal: AbortSignal): AsyncGenerator<ReadingLine> {
  let text = '', overflow = false, tail = false;
  function append(chunk: string, start: number, end: number) {
    if (start === end) return;
    tail = true;
    if (state.counting) return;
    const room = maxChars + 1 - text.length;
    if (end - start > room) overflow = true;
    if (room > 0) text += chunk.slice(start, Math.min(end, start + room));
  }
  function take(): ReadingLine {
    const line = !overflow && text.endsWith('\r') ? text.slice(0, -1) : text;
    text = '';
    overflow = tail = false;
    return { number: ++state.total, text: line };
  }
  for await (const chunk of chunks) {
    signal.throwIfAborted();
    let start = 0;
    for (;;) {
      const end = chunk.indexOf('\n', start);
      if (end < 0) break;
      if (state.counting) {
        state.total++;
        tail = false;
      } else {
        append(chunk, start, end);
        yield take();
      }
      if (state.total % 4096 === 0) await setImmediate(undefined, { signal });
      start = end + 1;
    }
    append(chunk, start, chunk.length);
  }
  if (tail) {
    if (state.counting) state.total++;
    else yield take();
  }
}

export async function withTextResource<T>(ctx: Context, exec: ToolRunContext, path: string, plan: ViewPlan,
  caps: AdapterCaps, work: (resources: ViewResources) => Promise<T>): Promise<T> {
  const { signal } = exec;
  // The working-directory owner is optional at runtime: read it through the service
  // registry so a host without that row falls back to the Session's project directory
  // instead of failing every plain-text read.
  const workingDirectory = (ctx.get as ((name: string) => unknown) | undefined)?.('workingDirectory') as
    { ensure(agent: unknown, signal: AbortSignal): Promise<string> } | undefined;
  const cwd = exec.agent === undefined ? undefined
    : workingDirectory === undefined ? exec.agent.session.header.cwd
    : await workingDirectory.ensure(exec.agent, signal);
  const target = await ctx.fs.resolve(path, { cwd, signal });
  const info = await ctx.fs.stat(target, signal);
  const name = escapeLine(target.displayPath);
  if (!info) {
    ctx.emit('fs/observed', target, { kind: 'absent' }, exec);
    throw new FsError('cannot read "' + name + '": not found', 'FS_NOT_FOUND');
  }
  if (info.type !== 'file') throw new FsError('cannot read "' + name + '": not a regular file', 'FS_NOT_REGULAR_FILE');
  const file = ctx.fs.processPath(target);
  const small = info.size !== undefined && info.size <= caps.readMaxBytes;
  const state = { total: 0, counting: false };
  const search = plan.operation.kind === 'literal' || plan.operation.kind === 'regex';
  // Open lazily so a stale query can be rejected before requesting provider content.
  async function* stream() {
    const chunks = small
      ? [await ctx.fs.readText(target, signal)] : await ctx.fs.streamText(target, signal);
    yield* decodeLines(chunks, search ? caps.maxViewBytes : caps.readMaxLineLength, state, signal);
  }
  const iterator = stream();
  const leaf: FileLeaf = {
    index: 1, kind: 'file', path: file, previewLength: caps.readMaxLineLength, maxSearchBytes: caps.maxViewBytes,
    get totalLines() { return state.total; },
    stream: (async function* () {
      for (;;) {
        const next = await iterator.next();
        if (next.done) return;
        yield next.value;
      }
    })(),
    async finish() {
      state.counting = true;
      await iterator.next();
    },
  };
  try {
    const result = await work({
      path: file, replayPath: file, identity: JSON.stringify([target.targetKey, info.version]),
      async *open() { yield leaf; },
    });
    signal.throwIfAborted();
    const current = await ctx.fs.stat(target, signal);
    if (!current || current.type !== 'file' || current.version !== info.version || current.size !== info.size) {
      throw new DocumentError('DOCUMENT_SOURCE_CHANGED', 'Text file changed while it was being read. Read it again.');
    }
    signal.throwIfAborted();
    ctx.emit('fs/observed', target, { kind: 'present', version: info.version }, exec);
    return result;
  } finally {
    await iterator.return(undefined);
  }
}
