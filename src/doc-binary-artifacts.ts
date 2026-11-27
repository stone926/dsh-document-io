import { createHash, randomUUID } from 'node:crypto';
import { lstatSync, mkdirSync, readFileSync, renameSync, rmSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { writeDigestFile } from './digest-file.js';
import { DocumentError } from './errors.js';
import type { WorkerResult } from './worker-types.js';
import type { WordGraph } from './word-types.js';

interface FileEvidence { path: string; bytes: number; sha256: string }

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

export class DocBinaryArtifacts {
  private readonly assets = new Map<string, FileEvidence>();
  private used = 0;

  constructor(private readonly directory: string, private readonly limit: number) {}

  addPng(data: Buffer, width: number, height: number, provenance: Record<string, unknown>) {
    const sha256 = createHash('sha256').update(data).digest('hex');
    const path = `word-assets/${sha256}.png`;
    let file = this.assets.get(path);
    if (!file) {
      if (this.used + data.length > this.limit) {
        throw new DocArtifactBudgetError('Word artifacts exceed their total byte budget.');
      }
      const assetDirectory = join(this.directory, 'word-assets');
      mkdirSync(assetDirectory, { recursive: true, mode: 0o700 });
      if (!lstatSync(assetDirectory).isDirectory()) throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Word asset directory is invalid.');
      const target = join(this.directory, path);
      try {
        writeFileSync(target, data, { flag: 'wx', mode: 0o600 });
      } catch (error) {
        if ((error as NodeJS.ErrnoException).code !== 'EEXIST') throw error;
        const existing = lstatSync(target);
        if (!existing.isFile() || existing.size !== data.length || !readFileSync(target).equals(data)) {
          throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Existing Word asset differs from its content identity.');
        }
      }
      file = { path, bytes: data.length, sha256 };
      this.assets.set(path, file);
      this.used += data.length;
    }
    return { ...file, mediaType: 'image/png', width, height, ...provenance };
  }

  publish(graph: WordGraph): WorkerResult {
    const file = writeDocJson(this.directory, 'word-graph.json', graph, this.limit - this.used,
      () => { throw new DocArtifactBudgetError('Word graph and asset files exceed their total artifact budget.'); });
    const files = [...this.assets.values()].sort((left, right) => left.path.localeCompare(right.path));
    files.push(file);
    const manifest = 'manifest.json';
    writeDocJson(this.directory, manifest, { schemaVersion: 'word-manifest-v1', files }, this.limit,
      () => { throw new DocArtifactBudgetError('Word artifact manifest exceeds its byte budget.'); });
    return { format: 'doc', serializerVersion: 'word-projector-v1', artifacts: { manifest },
      warnings: [], processing: 'complete', pageCount: null };
  }
}
