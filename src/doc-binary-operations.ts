import { mkdir } from 'node:fs/promises';
import { join } from 'node:path';
import { DocArtifactBudgetError, DocBinaryArtifacts, writeDocJson } from './doc-binary-artifacts.js';
import { scanBinaryDoc } from './doc-binary-graph.js';
import { inventoryOriginalDoc } from './doc-binary-inventory.js';
import { DocBinaryTextError, readDocPieces } from './doc-binary-pieces.js';
import { DOC_ARTIFACT_LIMIT, openOriginalDoc, type DocBinaryConfig, type OriginalDocSource } from './doc-binary-source.js';
import { prepareDocBookmarks } from './doc-bookmarks.js';
import { DocumentError, memoryFailure } from './errors.js';
import type { WorkerResult } from './worker-types.js';

function parsedPieces(original: OriginalDocSource, config: DocBinaryConfig) {
  if (original.encrypted) return new DocumentError('DOCUMENT_ENCRYPTED', 'Encrypted DOC fields cannot be interpreted as plaintext.');
  try {
    return readDocPieces(original.document, original.table, config);
  } catch (error) {
    if (!(error instanceof DocBinaryTextError || error instanceof DocumentError)) throw error;
    return error;
  }
}

export async function docBinaryOperation(operation: 'word_binary' | 'word_legacy' | 'word_prepare_doc', source: string,
  output: string, config: DocBinaryConfig, failure?: Record<string, unknown>): Promise<WorkerResult> {
  const original = openOriginalDoc(source, config), limit = config.maxArtifactBytes ?? DOC_ARTIFACT_LIMIT;
  try {
    const pieces = parsedPieces(original, config), legacy = inventoryOriginalDoc(original, pieces, config);
    await mkdir(output, { recursive: true, mode: 0o700 });
    if (operation === 'word_legacy') {
      const inventory = 'legacy.json';
      writeDocJson(output, inventory, legacy, limit,
        () => { throw new DocArtifactBudgetError('Original DOC inventory exceeds its artifact budget.'); });
      return { artifacts: { inventory }, sourceSha256: legacy.originalSha256 };
    }
    if (operation === 'word_prepare_doc') {
      const filename = 'prepared.doc', preparation = 'preparation.json';
      const value = await prepareDocBookmarks(source, join(output, filename), legacy.fieldEvidence.entries, config, legacy.originalSha256);
      writeDocJson(output, preparation, { ...value }, limit,
        () => { throw new DocArtifactBudgetError('Original DOC bookmark preparation exceeds its artifact budget.'); });
      return { artifacts: { preparation, ...(value.changed && { source: filename }) }, modified: value.changed,
        sourceSha256: value.originalSha256 ?? undefined,
        ...(value.changed && value.preparedSha256 && { preparedSha256: value.preparedSha256 }) };
    }
    const artifacts = new DocBinaryArtifacts(output, limit);
    const graph = await scanBinaryDoc(original, pieces, legacy, artifacts, config, failure);
    return artifacts.publish(graph);
  } catch (error) {
    throw memoryFailure(error) ?? error;
  } finally { original.file.close(); }
}
