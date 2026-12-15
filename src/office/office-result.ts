import { randomUUID } from 'node:crypto';
import { writeFile, rm } from 'node:fs/promises';
import { dirname, join } from 'node:path';
import { readArtifact } from '../cache.js';
import { DocumentError } from '../errors.js';
import type { WorkerResult } from '../worker-types.js';

const metadataBytes = 8 * 1024 * 1024;
const artifactName = /^office-result-[a-f0-9-]{36}\.json$/;

export async function packOfficeResult(result: WorkerResult, source: string): Promise<WorkerResult> {
  const json = JSON.stringify(result);
  const size = Buffer.byteLength(json);
  if (size <= 60 * 1024) return result;
  if (size > metadataBytes) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Office parser metadata exceeds its byte budget.');
  const metadataFile = 'office-result-' + randomUUID() + '.json';
  await writeFile(join(dirname(source), metadataFile), json, { flag: 'wx', mode: 0o600 });
  return { metadataFile };
}

export async function unpackOfficeResult(result: WorkerResult, source?: string): Promise<WorkerResult> {
  if (!Object.hasOwn(result, 'metadataFile')) return result;
  const name = result.metadataFile;
  const invalid = () => new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Office worker returned invalid metadata.');
  if (!source || typeof name !== 'string' || !artifactName.test(name)) throw invalid();
  const directory = dirname(source);
  const bytes = await readArtifact(directory, name, metadataBytes);
  try {
    const data: unknown = JSON.parse(new TextDecoder('utf-8', { fatal: true }).decode(bytes));
    if (!data || typeof data !== 'object' || Array.isArray(data) || Object.hasOwn(data, 'metadataFile')) throw invalid();
    return data as WorkerResult;
  } catch { throw invalid(); }
  finally { await rm(join(directory, name), { force: true }); }
}
