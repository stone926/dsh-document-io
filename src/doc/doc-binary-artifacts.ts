import { randomUUID } from 'node:crypto';
import { renameSync, rmSync } from 'node:fs';
import { join } from 'node:path';
import { writeDigestFile } from '../digest-file.js';
import { DocumentError } from '../errors.js';
import type { WorkerResult } from '../worker-types.js';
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

export function publishDocBinaryGraph(directory: string, limit: number, graph: WordGraph): WorkerResult {
  const graphFile = writeDocJson(directory, 'word-graph.json', graph, limit,
    () => { throw new DocArtifactBudgetError('Word graph exceeds its artifact budget.'); });
  const manifest = 'manifest.json';
  writeDocJson(directory, manifest, { schemaVersion: 'word-manifest-v1', files: [graphFile] }, limit,
    () => { throw new DocArtifactBudgetError('Word artifact manifest exceeds its byte budget.'); });
  return { format: 'doc', serializerVersion: 'word-projector-v1', artifacts: { manifest },
    warnings: [], processing: 'complete', pageCount: null };
}
