import { mkdir } from 'node:fs/promises';
import { join } from 'node:path';
import { DocArtifactBudgetError, publishDocBinaryGraph, writeDocJson } from './doc-binary-artifacts.js';
import { scanBinaryDoc } from './doc-binary-graph.js';
import { inventoryOriginalDoc, type OriginalDocInventory } from './doc-binary-inventory.js';
import { DocBinaryTextError, readDocPieces } from './doc-binary-pieces.js';
import { DOC_ARTIFACT_LIMIT, openOriginalDoc, type DocBinaryConfig, type OriginalDocSource } from './doc-binary-source.js';
import { prepareDocBookmarks } from './doc-bookmarks.js';
import { DocumentError, memoryFailure } from '../errors.js';
import type { WorkerResult } from '../worker-types.js';
import { currentRecoveryMode } from '../recovery-policy.js';

const MAX_RETAINED_INVENTORY_BYTES = 1024 * 1024;
type FieldEntries = OriginalDocInventory['fieldEvidence']['entries'];
let recentFields: { sourceSha256: string; config: string; entries: FieldEntries } | undefined;

function parsedPieces(original: OriginalDocSource, config: DocBinaryConfig) {
  if (original.encrypted) return new DocumentError('DOCUMENT_ENCRYPTED', 'Encrypted DOC fields cannot be interpreted as plaintext.');
  try {
    return readDocPieces(original.document, original.table, config);
  } catch (error) {
    if (!(error instanceof DocBinaryTextError || error instanceof DocumentError)) throw error;
    return error;
  }
}

async function prepareSource(source: string, output: string, config: DocBinaryConfig, limit: number,
  entries: FieldEntries, sourceSha256: string): Promise<WorkerResult> {
  const filename = 'prepared.doc', preparation = 'preparation.json';
  const value = await prepareDocBookmarks(source, join(output, filename), entries, config, sourceSha256);
  writeDocJson(output, preparation, { ...value }, limit,
    () => { throw new DocArtifactBudgetError('Original DOC bookmark preparation exceeds its artifact budget.'); });
  return { artifacts: { preparation, ...(value.changed && { source: filename }) }, modified: value.changed,
    sourceSha256: value.originalSha256 ?? undefined,
    ...(value.changed && value.preparedSha256 && { preparedSha256: value.preparedSha256 }) };
}

export async function docBinaryOperation(operation: 'word_binary' | 'word_legacy' | 'word_prepare_doc', source: string,
  output: string, config: DocBinaryConfig, failure?: Record<string, unknown>, originalDocSha256?: string): Promise<WorkerResult> {
  const previous = recentFields;
  recentFields = undefined;
  const limit = config.maxArtifactBytes ?? DOC_ARTIFACT_LIMIT;
  let original: OriginalDocSource | undefined;
  const policy = JSON.stringify([config, currentRecoveryMode()]);
  try {
    if (operation === 'word_prepare_doc' && previous && previous.sourceSha256 === originalDocSha256 && previous.config === policy) {
      await mkdir(output, { recursive: true, mode: 0o700 });
      return await prepareSource(source, output, config, limit, previous.entries, previous.sourceSha256);
    }
    original = openOriginalDoc(source, config);
    const pieces = parsedPieces(original, config), legacy = inventoryOriginalDoc(original, pieces, config);
    await mkdir(output, { recursive: true, mode: 0o700 });
    if (operation === 'word_legacy') {
      const inventory = 'legacy.json';
      const artifact = writeDocJson(output, inventory, legacy, limit,
        () => { throw new DocArtifactBudgetError('Original DOC inventory exceeds its artifact budget.'); });
      if (artifact.bytes <= MAX_RETAINED_INVENTORY_BYTES) {
        recentFields = { sourceSha256: legacy.originalSha256, config: policy, entries: legacy.fieldEvidence.entries };
      }
      return { artifacts: { inventory }, sourceSha256: legacy.originalSha256 };
    }
    if (operation === 'word_prepare_doc') {
      return await prepareSource(source, output, config, limit, legacy.fieldEvidence.entries, legacy.originalSha256);
    }
    const parts = new Map<string, Buffer>();
    const graph = await scanBinaryDoc(original, pieces, legacy, config, parts);
    return publishDocBinaryGraph(output, limit, graph, parts);
  } catch (error) {
    throw memoryFailure(error) ?? error;
  } finally { original?.file.close(); }
}
