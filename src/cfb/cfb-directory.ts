import type { DocumentConfig } from '../service-types.js';
import { DocumentError } from '../errors.js';
import { openCfb, type CfbFile } from './cfb-file.js';

export { hasCfbSignature } from './cfb-file.js';
export type CfbDocumentFormat = 'doc' | 'xls' | 'ppt';

const MAIN_STREAMS: readonly [CfbDocumentFormat, readonly string[]][] = [
  ['doc', ['WordDocument']],
  ['xls', ['Workbook', 'Book']],
  ['ppt', ['PowerPoint Document']],
];
const ENCRYPTION_STREAMS = ['EncryptedPackage', 'EncryptionInfo'];

export function identifyCfbDocument(file: CfbFile, inspect = false): CfbDocumentFormat {
  const formats = MAIN_STREAMS.filter(([, streams]) => streams.some(name => file.entry(name))).map(([format]) => format);
  if ((inspect || !formats.length) && ENCRYPTION_STREAMS.some(name => file.entry(name))) {
    throw new DocumentError('DOCUMENT_ENCRYPTED', 'Office package requires decryption before reading.',
      { stage: 'inspect', reason: 'encrypted', backend: 'legacy-container' });
  }
  if (formats.length !== 1) {
    throw new DocumentError('DOCUMENT_TYPE_MISMATCH', 'Content does not identify one supported document format.',
      { stage: 'inspect', reason: 'type-mismatch', backend: 'legacy-container' });
  }
  return formats[0]!;
}

export function detectCfbDocument(source: Buffer | string, config: Pick<DocumentConfig, 'maxArchiveEntries'> & Partial<Pick<DocumentConfig, 'maxInputBytes'>>): CfbDocumentFormat {
  const file = openCfb(source, { mode: 'directory', maxEntries: config.maxArchiveEntries, maxInputBytes: config.maxInputBytes ?? (Buffer.isBuffer(source) ? source.length : undefined) });
  try {
    return identifyCfbDocument(file);
  } finally {
    file.close();
  }
}
