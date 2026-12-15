import { createHash } from 'node:crypto';
import { mkdir, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { detectEmbeddedDocumentPayload, isStandaloneBiffChart } from '../office/embedded-document-payload.js';
import { EMBEDDED_OFFICE_DIRECTORY, EMBEDDED_OFFICE_MANIFEST, EMBEDDED_OFFICE_SCHEMA,
  embeddedOfficeFilenameKey, isEmbeddedOfficeFilename, type EmbeddedOfficePlacement } from '../office/embedded-office-artifacts.js';
import { DocumentError } from '../errors.js';
import type { PDFRawStream } from './pdf-native-declaration-library.js';
import { decodedDeclarationStream, preservePdfSourceFailure } from './pdf-native-declaration-objects.js';
import { openPdfDeclarationSource } from './pdf-native-declaration-source.js';
import { readPdfiumSource } from './pdfium-engine-document.js';
import { attachmentText, textAttachmentFile, textAttachmentName, type PdfTextAttachment } from './pdf-native-text-attachment.js';
import type { DocumentConfig } from '../service-types.js';

const digest = (bytes: Uint8Array) => createHash('sha256').update(bytes).digest('hex');
const tooLarge = () => new DocumentError('DOCUMENT_TOO_LARGE', 'Embedded PDF files exceed the document extraction budget.');

export async function extractPdfAttachments(source: string, output: string, config: DocumentConfig) {
  const bytes = await readPdfiumSource(source, config.maxInputBytes, { stage: 'pdf-text' });
  const declaration = await openPdfDeclarationSource(bytes);
  if (!declaration) throw new DocumentError('DOCUMENT_PARSE_FAILED', 'Cannot resolve PDF attachment sources.');
  const streams: PDFRawStream[] = [];
  const attachments = declaration.structure(config, streams)?.attachments ?? [];
  if (attachments.length > config.maxArchiveEntries) throw tooLarge();
  const documents: EmbeddedOfficePlacement[] = [];
  const textFiles: PdfTextAttachment[] = [];
  let textBudget = config.maxArtifactBytes;
  const names = new Map<string, number>();
  const saved = new Set<string>();
  let remaining = config.maxArtifactBytes, storedBytes = 0;
  let expanded = config.maxUncompressedBytes;
  async function save(file: string, data: Uint8Array) {
    if (saved.has(file)) return;
    if (remaining < data.length) throw tooLarge();
    if (!saved.size) await mkdir(join(output, EMBEDDED_OFFICE_DIRECTORY), { mode: 0o700 });
    await writeFile(join(output, file), data, { flag: 'wx', mode: 0o600 });
    saved.add(file);
    remaining -= data.length;
    storedBytes += data.length;
  }
  for (const [i, stream] of streams.entries()) {
    const { name, page } = attachments[i]!;
    let original: Buffer, detected;
    const limit = Math.min(config.maxInputBytes, remaining, expanded);
    if (limit < 1) throw tooLarge();
    try {
      original = Buffer.from(decodedDeclarationStream(stream, limit));
      expanded -= original.length;
      detected = await detectEmbeddedDocumentPayload(original, config);
    } catch (error) {
      preservePdfSourceFailure(error);
      if ((error as NodeJS.ErrnoException).code === 'ERR_BUFFER_TOO_LARGE') throw tooLarge();
      continue;
    }
    if (!detected && original.length <= textBudget && textAttachmentName(name) && attachmentText(name, original) !== undefined) {
      const textFile = { ordinal: i + 1, bytes: original.length, sha256: digest(original) };
      await save(textAttachmentFile(textFile), original);
      textBudget -= original.length;
      textFiles.push(textFile);
      remaining -= Buffer.byteLength(JSON.stringify(textFile)) + 1;
    }
    if (!detected || isStandaloneBiffChart(detected) || !detected.format) continue;
    const { format, data, documentTitle, sheetNames } = detected;
    const sha256 = digest(data);
    const file = EMBEDDED_OFFICE_DIRECTORY + '/' + sha256 + '.' + format;
    const sourceId = 'pdf-attachment-' + (i + 1);
    const originalFilename = isEmbeddedOfficeFilename(name) && name.toLowerCase().endsWith('.' + format) ? name : undefined;
    if (originalFilename) {
      const key = embeddedOfficeFilenameKey(originalFilename);
      names.set(key, (names.get(key) ?? 0) + 1);
    }
    const placement: EmbeddedOfficePlacement = {
      page: page ?? 1, sourceId, relationshipId: sourceId, relatedPart: sourceId,
      sourceObject: page ? 'page ' + page : 'catalog', originalFilename,
      format, bytes: data.length, sha256, packageBytes: original.length, packageSha256: digest(original),
      documentTitle, sheetNames, file,
    };
    await save(file, data);
    documents.push(placement);
    remaining -= Buffer.byteLength(JSON.stringify(placement)) + 1;
    if (remaining < 0) throw tooLarge();
  }
  for (const placement of documents) {
    if (placement.originalFilename && names.get(embeddedOfficeFilenameKey(placement.originalFilename)) === 1) {
      placement.uniqueOriginalFilename = true;
    }
  }
  const manifest = Buffer.from(JSON.stringify({ schema: EMBEDDED_OFFICE_SCHEMA, documents, textFiles }));
  if (manifest.length > config.maxArtifactBytes - storedBytes) throw tooLarge();
  await writeFile(join(output, EMBEDDED_OFFICE_MANIFEST), manifest, { flag: 'wx', mode: 0o600 });
  return { format: 'pdf', pageCount: declaration.pageCount, sourceSha256: digest(bytes),
    artifacts: { embeddedDocuments: EMBEDDED_OFFICE_MANIFEST } };
}
