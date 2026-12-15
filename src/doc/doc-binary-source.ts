import { CFB_HEADER_BYTES } from '../cfb/cfb-allocation.js';
import { CfbFile, hasCfbSignature } from '../cfb/cfb-file.js';
import { CfbSource } from '../cfb/cfb-source.js';
import { DEFAULT_CONFIG } from '../config.js';
import type { DocBookmarkConfig } from './doc-bookmark-types.js';
import { DocumentError, memoryFailure } from '../errors.js';
import { digestCfbSource } from '../office/legacy-container.js';
import type { DocumentConfig } from '../service-types.js';

export type DocBinaryConfig = Partial<DocumentConfig> & DocBookmarkConfig;

export const DOC_ARTIFACT_LIMIT = DEFAULT_CONFIG.maxArtifactBytes;

export interface OriginalDocSource {
  file: CfbFile;
  sha256: string;
  document: Buffer;
  table: Buffer;
  tableName: '0Table' | '1Table';
  encrypted: boolean;
}

export function openOriginalDoc(path: string, config: DocBinaryConfig): OriginalDocSource {
  const input = new CfbSource(path, 'streams', config.maxInputBytes ?? DEFAULT_CONFIG.maxInputBytes, false);
  try {
    if (!hasCfbSignature(input.read(0, Math.min(8, input.size)))) {
      throw new DocumentError('DOCUMENT_TYPE_MISMATCH',
        'The .doc source is not a binary Word CFB container. Verify its actual format. A ZIP/OOXML source belongs to DOCX.');
    }
    const limits = { maxEntries: config.maxArchiveEntries ?? DEFAULT_CONFIG.maxArchiveEntries, maxTotalStreamBytes: config.maxUncompressedBytes ?? DEFAULT_CONFIG.maxUncompressedBytes };
    let file: CfbFile;
    try {
      try { file = new CfbFile(input, limits); }
      catch (error) {
        if (!(error instanceof DocumentError) || error.reason !== 'legacy-container-alignment-invalid' || input.size % CFB_HEADER_BYTES === 0) throw error;
        file = new CfbFile(input, { ...limits, mode: 'padding' });
      }
    } catch (error) {
      if (!(error instanceof DocumentError) || error.code !== 'DOCUMENT_CORRUPT') throw error;
      throw new DocumentError('DOCUMENT_CORRUPT', 'Original DOC container metadata is invalid. Binary source inventory could not be completed.',
        { stage: 'inspect', reason: 'original-doc-inventory-invalid' });
    }
    const stream = file.stream('WordDocument');
    if (!stream) throw new DocumentError('DOCUMENT_TYPE_MISMATCH', 'CFB does not contain a Word document stream.');
    const document = stream.read(0, stream.size);
    const flags = document.length >= 12 ? document.readUInt16LE(10) : 0;
    const tableName = flags & 0x0200 ? '1Table' : '0Table';
    const encrypted = Boolean(flags & (0x0100 | 0x8000) || file.entry('EncryptedPackage'));
    const tableStream = encrypted ? undefined : file.stream(tableName);
    const table = tableStream ? tableStream.read(0, tableStream.size) : Buffer.alloc(0);
    return { file, sha256: digestCfbSource(input), document, table, tableName, encrypted };
  } catch (error) {
    input.close();
    throw memoryFailure(error) ?? error;
  }
}
