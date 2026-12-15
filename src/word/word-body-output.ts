import { createHash } from 'node:crypto';
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { DocumentError } from '../errors.js';
import { ArtifactPackWriter } from '../artifact-packs.js';
import type { ImageResource } from '../resource-types.js';
import { LineChunkEncoder, type StoredLines } from '../stored-lines.js';
import { projectDocxBody, type DocxBodyOptions, type WordBodySummary } from './word-body.js';
import { LARGE_WORD_PART_BYTES, type WordPackage } from './word-package.js';
import type { WordBodyRequest, WordBodyResult } from './word-reader-types.js';

export interface WordBodyManifest {
  schema: 'word-body-lines-v1';
  sourceHash: string;
  key: string;
  textBytes: number;
  index: StoredLines;
  summary: WordBodySummary;
  previews?: Record<string, ImageResource>;
}

export async function writeWordBody(pkg: WordPackage, request: WordBodyRequest, options: DocxBodyOptions): Promise<WordBodyResult | null> {
  if (pkg.partMap.get(pkg.main)!.bytes < LARGE_WORD_PART_BYTES) return null;
  const encoder = new LineChunkEncoder(options.limits.maxArtifactBytes);
  const index: StoredLines = { skip: 0, total: 0, chunks: [] };
  let textBytes = 0;
  let previewBytes = 0;
  const previews = new Map<string, ImageResource>();
  const packs = new ArtifactPackWriter(request.outputDir, 'wordlines', options.limits.maxArtifactBytes);
  function save({ bytes, count }: { bytes: Buffer; count: number }) {
    index.chunks.push({ count, range: packs.append(bytes) });
    index.total += count;
  }
  try {
    const summary = await projectDocxBody(pkg, request.reading, options, lines => {
      for (const line of lines) {
        textBytes += Buffer.byteLength(line) + 1;
        const block = encoder.append(line);
        if (block) save(block);
      }
    }, (route, asset) => {
      if (previewBytes > options.limits.maxArtifactBytes) return;
      previewBytes += Buffer.byteLength(JSON.stringify([route, asset]));
      if (previewBytes <= options.limits.maxArtifactBytes) previews.set(route, asset);
    });
    if (!summary) return null;
    const last = encoder.flush();
    if (last) save(last);
    const chunks = packs.finish();
    if (index.total !== summary.totalLines) throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Word body line index is incomplete.');
    const manifest: WordBodyManifest = { schema: 'word-body-lines-v1', sourceHash: request.source.sha256, key: request.key, index, textBytes, summary };
    let json = JSON.stringify(manifest);
    if (previews.size && Buffer.byteLength(json) + previewBytes <= options.limits.maxArtifactBytes) {
      const withPreviews = JSON.stringify({ ...manifest, previews: Object.fromEntries(previews) });
      if (Buffer.byteLength(withPreviews) <= options.limits.maxArtifactBytes) json = withPreviews;
    }
    const bytes = Buffer.from(json), file = 'body-index.json';
    if (bytes.length > options.limits.maxArtifactBytes) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Word body index exceeds the artifact limit.');
    writeFileSync(join(request.outputDir, file), bytes, { flag: 'wx', mode: 0o600 });
    return { manifest: { file, sha256: createHash('sha256').update(bytes).digest('hex'), bytes: bytes.length }, chunks };
  } finally {
    packs.close();
  }
}
