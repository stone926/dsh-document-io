import { createHash } from 'node:crypto';
import { chooseEmbeddedSemanticName, type DetectedEmbeddedPayload } from '../office/embedded-document-payload.js';
import type { WordEmbeddedDocumentInfo } from './word-types.js';

export function wordEmbeddedDocument(part: string, detected: DetectedEmbeddedPayload,
  hostTitle?: string): WordEmbeddedDocumentInfo | undefined {
  const { format, originalFilename, documentTitle, sheetNames, wrapper } = detected;
  if (!format) return;
  const sha256 = createHash('sha256').update(detected.data).digest('hex');
  const semanticName = chooseEmbeddedSemanticName({ format, digest: sha256, originalFilename, documentTitle, hostTitle, sheetNames });
  return { format, part, sha256, bytes: detected.data.length,
    ...(wrapper && { wrapper }), ...(originalFilename && { originalFilename }), ...(documentTitle && { documentTitle }),
    ...(hostTitle && { hostTitle }), ...(sheetNames?.length && { sheetNames }), semanticName };
}
