import { createHash } from 'node:crypto';
import { chooseEmbeddedSemanticName, type DetectedEmbeddedPayload } from '../office/embedded-document-payload.js';
import type { WordBoundEmbeddedDocument, WordEmbeddedDocumentInfo } from './word-types.js';

export function unnamedWordDrawing(doc: WordEmbeddedDocumentInfo) {
  return doc.format === 'doc' && !doc.originalFilename && !doc.documentTitle && !doc.hostTitle;
}

// Keep every source occurrence in the binding map and report. The reader
// needs only one entry for a repeated, verified graphic with the same URI.
export function wordEmbeddedEntries(bindings?: ReadonlyMap<string, WordBoundEmbeddedDocument>) {
  type Entry = { item: WordBoundEmbeddedDocument; count: number };
  const rows: Entry[] = [], symbols = new Map<string, Entry>();
  if (!bindings) return rows;
  for (const item of bindings.values()) {
    const key = item.drawingSign && JSON.stringify([item.uri, item.drawingSign.part, item.drawingSign.symbol]);
    const row = key && symbols.get(key);
    if (row) { row.count++; continue; }
    const entry = { item, count: 1 };
    if (key) symbols.set(key, entry);
    rows.push(entry);
  }
  return rows;
}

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
