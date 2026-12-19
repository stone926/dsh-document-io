import { addressedDigest } from '../addressed-files.js';
import { randomUUID } from 'node:crypto';
import { renameSync, rmSync } from 'node:fs';
import { join } from 'node:path';
import { writeDigestFile } from '../digest-file.js';
import { DocumentError } from '../errors.js';
import type { WorkerResult } from '../worker-types.js';
import { WORD_GRAPH_FILE, writeWordGraphStore } from '../word/word-graph-store.js';
import type { WordGraph } from '../word/word-types.js';

function* jsonTokens(value: Record<string, unknown>): Generator<string> {
  let first = true;
  yield '{';
  for (const [key, item] of Object.entries(value)) {
    if (item === undefined) continue;
    yield (first ? '' : ',') + JSON.stringify(key) + ':';
    first = false;
    if (Array.isArray(item)) {
      yield '[';
      for (let index = 0; index < item.length; index++) yield (index ? ',' : '') + (JSON.stringify(item[index]) ?? 'null');
      yield ']';
    } else if (item && typeof item === 'object' && (key === 'inventory' || key === 'legacy' || key === 'fieldEvidence')) {
      yield* jsonTokens(item as Record<string, unknown>);
    } else {
      yield JSON.stringify(item);
    }
  }
  yield '}';
}

export function writeDocJson(output: string, filename: string, value: Record<string, unknown>, maxBytes: number, tooLarge: () => never) {
  const target = join(output, filename), temporary = target + '.' + randomUUID() + '.partial';
  try {
    const result = writeDigestFile(temporary, maxBytes, tooLarge, destination => {
      for (const token of jsonTokens(value)) destination.write(token);
    });
    renameSync(temporary, target);
    return { path: filename, ...result };
  } finally {
    rmSync(temporary, { force: true });
  }
}

export class DocArtifactBudgetError extends DocumentError {
  constructor(message: string) { super('DOCUMENT_TOO_LARGE', message); }
}

export function publishDocBinaryGraph(directory: string, limit: number, graph: WordGraph, parts: ReadonlyMap<string, Buffer>): WorkerResult {
  const graphFile = { path: WORD_GRAPH_FILE, ...writeWordGraphStore(graph, join(directory, WORD_GRAPH_FILE), limit) };
  const files = [graphFile];
  const exceeded = (): never => { throw new DocArtifactBudgetError('Word source assets exceed their artifact budget.'); };
  let remaining = limit - graphFile.bytes;
  for (const [name, bytes] of parts) {
    if (bytes.length > remaining) exceeded();
    const entry = writeDigestFile(join(directory, name), remaining, exceeded, file => file.write(bytes));
    if (entry.sha256 !== addressedDigest(name)) throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Word media identity mismatch.');
    remaining -= entry.bytes;
    files.push({ path: name, ...entry });
  }
  const manifest = 'manifest.json';
  writeDocJson(directory, manifest, { files }, limit,
    () => { throw new DocArtifactBudgetError('Word artifact manifest exceeds its byte budget.'); });
  return { format: 'doc', artifacts: { manifest },
    warnings: [], processing: 'complete', pageCount: null };
}
