import { readArtifactRange } from '../cache.js';
import { aborted, DocumentError } from '../errors.js';
import { numberedLineBytes } from '../reading-facts.js';
import { hash, journalDigest } from '../resource-registry.js';
import type { ResourceRegistry } from '../resource-registry.js';
import type { ResourceState } from '../resource-types.js';

const chunkBytes = 128 * 1024;

export interface PdfReadingChunk {
  offset: number; length: number; startLine: number; count: number; sha256: string;
}

export interface PdfReadingWindow { offset: number; limit: number; maxBytes: number }

const mismatch = () => new DocumentError('DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH', 'Stored PDF reading does not match its line index.');
export const splitPdfReading = (bytes: Buffer) => bytes.toString('utf8').replace(/\n$/, '').split('\n');

export function pdfReadingChunks(bytes: Buffer, totalLines: number) {
  const chunks: PdfReadingChunk[] = [];
  let offset = 0, startLine = 1, count = 0;
  for (let end = bytes.indexOf(10); end >= 0; end = bytes.indexOf(10, end + 1)) {
    count++;
    if (end + 1 < bytes.length && end + 1 - offset < chunkBytes) continue;
    const length = end + 1 - offset;
    chunks.push({ offset, length, startLine, count, sha256: hash(bytes.subarray(offset, offset + length)) });
    offset += length;
    startLine += count;
    count = 0;
  }
  if (offset !== bytes.length || startLine !== totalLines + 1) throw mismatch();
  return chunks;
}

export function pdfReadingDigest(bytes: Buffer, chunks: readonly PdfReadingChunk[]) {
  return journalDigest(function* () {
    for (const { offset, length } of chunks) yield* splitPdfReading(bytes.subarray(offset, offset + length));
  }());
}

export async function loadPdfReading(registry: ResourceRegistry, state: ResourceState, artifact: string, startLine: number, endLine: number,
  chunks: readonly PdfReadingChunk[] | undefined, window?: PdfReadingWindow, signal?: AbortSignal) {
  const offset = window?.offset ?? 1;
  const start = startLine + offset - 1, end = Math.min(endLine, start + (window?.limit ?? endLine) - 1);
  if (start > end) return [];
  if (!chunks?.length || chunks.length === 1 || !window && startLine === 1 && endLine === chunks.at(-1)!.startLine + chunks.at(-1)!.count - 1) {
    return splitPdfReading(await registry.bytes(state, artifact)).slice(start - 1, end);
  }
  const directory = await registry.directory(state.mount);
  const lines: string[] = [];
  let used = 0;
  for (const chunk of chunks) {
    if (chunk.startLine + chunk.count <= start) continue;
    if (chunk.startLine > end) break;
    const bytes = await readArtifactRange(directory, artifact, chunk.offset, chunk.length, registry.maxBytes, signal);
    if (hash(bytes) !== chunk.sha256) throw mismatch();
    const text = splitPdfReading(bytes);
    if (text.length !== chunk.count) throw mismatch();
    const first = Math.max(start - chunk.startLine, 0);
    const last = Math.min(end - chunk.startLine, text.length - 1);
    if (chunk.startLine + first !== start + lines.length) throw mismatch();
    for (let index = first; index <= last; index++) {
      const line = text[index]!;
      if (window) {
        used += numberedLineBytes({ number: offset + lines.length, text: line });
        if (lines.length && used > window.maxBytes) return lines;
      }
      lines.push(line);
      if (window && used >= window.maxBytes) return lines;
    }
  }
  aborted(signal);
  if (lines.length !== end - start + 1) throw mismatch();
  return lines;
}
