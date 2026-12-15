import { createHash } from 'node:crypto';
import type { ImageMediaType } from '@deepseek-ai/dsh-attachment';
import { readArtifact, readArtifactRange } from '../cache.js';
import { decodeEbookZipMember } from './ebook-archive.js';
import { aborted, DocumentError } from '../errors.js';
import type { DocumentConfig } from '../service-types.js';

export type EbookImageSourceRange = { offset: number; length: number } & (
  { kind: 'epub'; method: 0 | 8; size: number; crc: number } |
  { kind: 'mobi' }
);

export type EbookImageOriginal = { sha256: string } & (
  { range: EbookImageSourceRange; artifact?: never } |
  { artifact: string; range?: never }
);
export type EbookImageInputs = EbookImageOriginal & { mediaType?: ImageMediaType; dependencies: ({ reference: string } & EbookImageOriginal)[] };

export function ebookImageRangeSize(range: EbookImageSourceRange, maxInputBytes: number, format: string): number | undefined {
  if (!range || !Number.isSafeInteger(range.offset) || range.offset < 0 || !Number.isSafeInteger(range.length)
    || range.length < 1 || range.length > maxInputBytes - range.offset) return undefined;
  if (range.kind === 'mobi' && (format === 'mobi' || format === 'azw3')) return range.length;
  if (range.kind !== 'epub' || format !== 'epub' || !Number.isSafeInteger(range.size) || range.size < 1
    || !Number.isSafeInteger(range.crc) || range.crc < 0 || range.crc > 0xffffffff) return undefined;
  if (range.method === 8 || range.method === 0 && range.length === range.size) return range.size;
  return undefined;
}

const mismatch = () => new DocumentError('DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH', 'Electronic book image source bytes do not match their registered evidence.');

async function readOriginal(directory: string, input: EbookImageOriginal, format: string, maxInputBytes: number, maxImageBytes: number, signal?: AbortSignal) {
  aborted(signal);
  const { range, artifact, sha256 } = input;
  if (typeof sha256 !== 'string' || !/^[a-f0-9]{64}$/.test(sha256)) throw mismatch();
  try {
    let image: Buffer;
    if (range !== undefined) {
      const size = ebookImageRangeSize(range, maxInputBytes, format);
      if (size === undefined || artifact !== undefined) throw mismatch();
      if (size > maxImageBytes) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Electronic book image input exceeds its byte budget.');
      const record = await readArtifactRange(directory, 'source.bin', range.offset, range.length, maxInputBytes, signal);
      image = range.kind === 'epub' ? decodeEbookZipMember(record, range, maxImageBytes) : record;
    } else {
      if (artifact !== `${sha256}.bin` && artifact !== `${sha256}.png`) throw mismatch();
      image = await readArtifact(directory, artifact, maxImageBytes);
    }
    aborted(signal);
    if (createHash('sha256').update(image).digest('hex') !== sha256) throw mismatch();
    return image;
  } catch (error) {
    if (['DOCUMENT_CORRUPT', 'DOCUMENT_WORKER_PROTOCOL', 'ENOENT'].includes((error as { code?: string }).code ?? '')) throw mismatch();
    throw error;
  }
}

export async function readEbookImageInputs(
  directory: string, source: EbookImageInputs, format: string, config: DocumentConfig, signal?: AbortSignal,
) {
  let remaining = config.maxArtifactBytes;
  const read = async (input: EbookImageOriginal) => {
    const bytes = await readOriginal(directory, input, format, config.maxInputBytes, Math.min(config.maxImageBytes, remaining), signal);
    remaining -= bytes.length;
    return bytes;
  };
  const original = await read(source), dependencies: Record<string, Buffer> = Object.create(null);
  for (const dependency of source.dependencies) dependencies[dependency.reference] = await read(dependency);
  aborted(signal);
  return { original, dependencies };
}
