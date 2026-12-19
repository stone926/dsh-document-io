import { DocBinaryTextError, type DocTextPieces } from './doc-binary-pieces.js';
import { anchorOriginalDocSymbols } from './doc-binary-symbol-anchors.js';
import type { DocBinaryConfig, OriginalDocSource } from './doc-binary-source.js';
import { readDocFields } from './doc-fields.js';
import type { DocFieldEntry, DocFieldResult } from './doc-fields-types.js';
import { inventoryDocObjects } from './doc-object-pool.js';
import { applyDocFieldVisibility } from './doc-styles.js';
import { DocumentError, memoryFailure } from '../errors.js';

type FieldEvidence = DocFieldResult | {
  entries: DocFieldEntry[];
  issues: { code: string; message: string }[];
  currentViewVisibility: 'unknown';
  currentViewAdmission: 'not-established';
};

// Keep the complete instruction, style proof, equation and picture bytes
// once, in the field inventory addressed by this occurrence.
export function docFieldLink(field: DocFieldEntry) {
  const { sourceId, route, storagePath, storageRoute, fieldType, story, beginCp, endCp, currentViewAdmission } = field;
  return { sourceId, route, storagePath, storageRoute, fieldType, story, beginCp, endCp, currentViewAdmission };
}

export function bindOriginalFields(source: OriginalDocSource, inventory: ReturnType<typeof inventoryDocObjects>,
  fields: DocFieldEntry[], first = 0) {
  if (!fields.length) return;
  const { sha256, file } = source;
  const byStorage = new Map(inventory.objects.map(record => [record.locator.storage, record]));
  for (const [index, field] of fields.entries()) {
    const locator = field.locator;
    Object.assign(field, { sourceId: `binary-field-${field.beginCp}`, route: `binary/fields/${first + index + 1}`, originalSha256: sha256 });
    if (locator) locator.sourceSha256 = sha256;
    const sourceView = {
      originalSha256: sha256, sourceField: locator, currentViewAdmission: field.currentViewAdmission,
      liveUsage: 'source-field-occurrence', normalizedCorrespondence: 'unknown',
    };
    if (field.sourceKind === 'eq-instruction' && field.equation) {
      Object.assign(field.equation.provenance, sourceView, { mapping: 'source-field-structural-binding' });
    }
    if (field.sourceKind === 'cached-picture' && field.picture) Object.assign(field.picture.provenance, sourceView);
    const storagePath = field.storagePath, stored = field.mappingStatus === 'mapped' && storagePath && byStorage.get(storagePath);
    if (!stored) continue;
    field.storageRoute = stored.route;
    const native = file.entry(storagePath + '/Equation Native');
    const equation = native?.type === 'stream' && stored.embeddedMath.find(math => math.path === storagePath + '/' + native.name);
    if (equation) {
      field.equation = {
        ...equation, scope: 'original-field-evidence', provenance: { ...equation.provenance, ...sourceView,
          sourceKind: 'original-doc-field', mapping: 'source-field-structural-binding' },
      };
    }
  }
}

export function inventoryOriginalDoc(source: OriginalDocSource, parsed: DocTextPieces | DocBinaryTextError | DocumentError,
  config: DocBinaryConfig) {
  const { sha256, document, table, file } = source;
  const inventory = inventoryDocObjects(source, config);
  let fieldEvidence: FieldEvidence;
  try {
    if (source.encrypted) throw new DocumentError('DOCUMENT_ENCRYPTED', 'Encrypted DOC fields cannot be interpreted as plaintext.');
    if (parsed instanceof Error) throw parsed;
    fieldEvidence = readDocFields(file, document, table, parsed, config, { decodeEquations: false });
    for (const issue of applyDocFieldVisibility(document, table, parsed, fieldEvidence.entries, config)) fieldEvidence.issues.push(issue);
    bindOriginalFields(source, inventory, fieldEvidence.entries);
  } catch (error) {
    const exhausted = memoryFailure(error);
    if (exhausted) throw exhausted;
    if (!(error instanceof DocumentError || error instanceof DocBinaryTextError)) throw error;
    fieldEvidence = {
      entries: [], issues: [{ code: error instanceof DocumentError ? error.code : 'DOC_FIELD_INVENTORY_UNAVAILABLE',
        message: error.message.slice(0, 500) }], currentViewVisibility: 'unknown', currentViewAdmission: 'not-established',
    };
  }
  const symbolParagraphs = parsed instanceof Error ? [] : anchorOriginalDocSymbols(source, parsed, config);
  return { scope: 'original binary', ...inventory, coverage: 'partial', warnings: file.warnings, fieldEvidence,
    ...(symbolParagraphs.length && { symbolParagraphs }),
    liveObjectCount: null, mapping: 'unknown', originalSha256: sha256 };
}

export type OriginalDocInventory = ReturnType<typeof inventoryOriginalDoc>;
