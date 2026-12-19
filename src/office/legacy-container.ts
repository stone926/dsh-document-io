import { createHash } from 'node:crypto';
import { mkdirSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { CfbFile, hasCfbSignature, openCfb } from '../cfb/cfb-file.js';
import { cfbError, CfbSource } from '../cfb/cfb-source.js';
import type { CfbDocumentFormat } from '../cfb/cfb-directory.js';
import { writeDigestFile, type DigestFile } from '../digest-file.js';
import { DocumentError, sizeBudgetError } from '../errors.js';
import type { DocumentConfig } from '../service-types.js';
import type { WorkerResult } from '../worker-types.js';

// Only the stricter padding proof admits an unaligned stream. Byte ranges
// still refer to the immutable original, including the last partial sector.
export function openOfficeCompound(bytes: Buffer, config: DocumentConfig) {
  return openCfb(bytes, { mode: bytes.length % 512 ? 'padding' : 'streams',
    maxInputBytes: config.maxInputBytes, maxEntries: config.maxArchiveEntries,
    maxStreamBytes: config.maxInputBytes, maxTotalStreamBytes: config.maxInputBytes });
}

function withSource<T>(file: string, maximum: number, fn: (source: CfbSource) => T): T {
  const source = new CfbSource(file, 'padding', maximum, false);
  try {
    return fn(source);
  } finally {
    source.close();
  }
}

export function digestCfbSource(source: CfbSource, copy?: DigestFile): string {
  const hash = createHash('sha256');
  for (let offset = 0; offset < source.size;) {
    const data = source.read(offset, Math.min(source.size - offset, 1 << 16));
    hash.update(data);
    copy?.write(data);
    offset += data.length;
  }
  return hash.digest('hex');
}

export function digestLegacyFile(file: string, maximum: number): string {
  return withSource(file, maximum, digestCfbSource);
}

export function prepareLegacyContainer(source: string, format: CfbDocumentFormat, outputDir: string | undefined,
  config: DocumentConfig): WorkerResult {
  const { maxInputBytes } = config;
  return withSource(source, maxInputBytes, (input): WorkerResult => {
    const { size } = input;
    const header = input.read(0, Math.min(size, 512));
    if (header.length !== 512 || !hasCfbSignature(header)) cfbError('Legacy container header is unavailable or invalid.', 'padding');
    const shift = header.readUInt16LE(30);
    if (shift !== 9 && shift !== 12) cfbError('CFB sector size is invalid.', 'padding');
    if (size % (1 << shift) === 0) {
      const sourceSha256 = digestCfbSource(input);
      return { format, modified: false, paddingBytes: 0, sourceSha256, preparedSha256: sourceSha256, artifacts: {} };
    }
    const file = new CfbFile(input, { mode: 'padding', maxEntries: config.maxArchiveEntries,
      maxStreamBytes: maxInputBytes, maxTotalStreamBytes: maxInputBytes });
    const paddingBytes = file.tailPaddingBytes;
    const exceedsPreparationLimit = () => {
      throw sizeBudgetError('Prepared document exceeds the input byte limit.', size + paddingBytes, maxInputBytes);
    };
    if (size + paddingBytes > maxInputBytes) exceedsPreparationLimit();
    if (!outputDir) throw new DocumentError('DOCUMENT_INVALID_ARGUMENT', 'A prepared artifact directory is required.');
    const name = `prepared.${format}`;
    const target = join(outputDir, name);
    if (resolve(source) === resolve(target)) {
      throw new DocumentError('DOCUMENT_INVALID_ARGUMENT', 'Prepared artifact must be separate from its source.');
    }
    mkdirSync(outputDir, { recursive: true, mode: 0o700 });
    let sourceSha256: string | undefined;
    const prepared = writeDigestFile(target, maxInputBytes, exceedsPreparationLimit, output => {
      sourceSha256 = digestCfbSource(input, output);
      output.write(Buffer.alloc(paddingBytes));
    });
    return { format, modified: true, paddingBytes, sourceSha256, preparedSha256: prepared.sha256, artifacts: { source: name } };
  });
}
