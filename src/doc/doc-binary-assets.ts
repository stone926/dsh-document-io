import { DEFAULT_CONFIG } from '../config.js';
import { addressedDigestName, addressedName } from '../addressed-files.js';
import { DocumentError, memoryFailure } from '../errors.js';
import { detectEmbeddedDocumentPayload, isStandaloneBiffChart } from '../office/embedded-document-payload.js';
import { wordEmbeddedDocument } from '../word/word-embedded-info.js';
import type { WordEmbeddedDocumentInfo } from '../word/word-types.js';
import type { DocBinaryConfig, OriginalDocSource } from './doc-binary-source.js';

export class BinaryAssets {
  private readonly docs = new Map<string, WordEmbeddedDocumentInfo | null>();
  private remaining: number;
  private readonly limits;

  constructor(private readonly source: OriginalDocSource, private readonly parts: Map<string, Buffer>,
    config: DocBinaryConfig, private readonly depth: number) {
    this.limits = { ...DEFAULT_CONFIG, ...config };
    this.remaining = this.limits.maxArtifactBytes;
  }

  save(data: Buffer, digest?: string) {
    const part = digest ? addressedDigestName(digest, 'bin') : addressedName(data, 'bin');
    if (!this.parts.has(part)) {
      if (data.length > this.remaining) return;
      this.parts.set(part, data);
      this.remaining -= data.length;
    }
    return part;
  }

  async document(path: string) {
    if (this.depth >= this.limits.maxEmbeddedDepth) return;
    const known = this.docs.get(path);
    if (known !== undefined) return known ?? undefined;
    this.docs.set(path, null);
    const { file } = this.source;
    const keys = ['WordDocument', 'Workbook', 'Book', 'PowerPoint Document', 'Package', '\x01Ole10Native'];
    const contents = file.stream(path + '/Contents');
    const pdf = contents && contents.read(0, Math.min(contents.size, 5)).toString('latin1') === '%PDF-';
    if (!pdf && !keys.some(name => file.stream(path + '/' + name))) return;
    try {
      const bytes = file.storageBytes(path, Math.min(this.remaining, this.limits.maxInputBytes));
      if (!bytes) return;
      const detected = await detectEmbeddedDocumentPayload(bytes, this.limits);
      if (!detected || isStandaloneBiffChart(detected) || !detected.format) return;
      const info = wordEmbeddedDocument(path, detected);
      if (!info || !this.save(detected.data, info.sha256)) return;
      if (detected.data === bytes) info.wrapper = 'cfb-substorage';
      this.docs.set(path, info);
      return info;
    } catch (error) {
      const exhausted = memoryFailure(error);
      if (exhausted) throw exhausted;
      if (!(error instanceof DocumentError) || error.code === 'FS_ABORTED') throw error;
    }
  }
}
