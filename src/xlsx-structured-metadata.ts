import { DEFAULT_CONFIG, positiveConfigValue } from './config.js';
import { DocumentError } from './errors.js';
import type {
  WorksheetObject,
  WorksheetPivotFieldSummary,
  WorksheetPivotFilterSummary,
  WorksheetPivotTableInfo,
  WorksheetTableInfo,
} from './grid-types.js';
import { plainAttr, readXmlTree, XmlBudget, type XmlNode } from './word-xml.js';
import { workbookFailures, type WorkbookBudget } from './xlsx-budget.js';
import { readRelationships, relationshipKind, type XlsxRelationship } from './xlsx-opc.js';
import type { XlsxZip } from './xlsx-zip.js';

function childByLocal(node: XmlNode | undefined, local: string): XmlNode | undefined {
  return node?.children.find(c => c.local === local);
}

function childrenByLocal(node: XmlNode | undefined, local: string): XmlNode[] {
  return node?.children.filter(c => c.local === local) ?? [];
}

function optAttr(node: XmlNode | undefined, name: string): string | undefined {
  return node ? plainAttr(node, name) : undefined;
}

function intAttr(node: XmlNode | undefined, name: string): number | undefined {
  const raw = optAttr(node, name)?.trim();
  if (raw === undefined || !/^[+-]?\d+$/u.test(raw)) return undefined;
  const n = Number(raw);
  return Number.isSafeInteger(n) ? n : undefined;
}

async function readPartTree(archive: XlsxZip, part: string, budget: WorkbookBudget): Promise<XmlNode | undefined> {
  const xmlLimit = Math.min(budget.remaining('xmlBytes'), 4 * 1024 * 1024);
  const xmlBudget = new XmlBudget(workbookFailures, Math.min(budget.remaining('xmlNodes'), 200_000), budget.maxDepth, budget.maxTextChars);
  try {
    const root = await readXmlTree(archive.read(part, xmlLimit), xmlBudget);
    budget.add('xmlNodes', xmlBudget.nodes);
    return root;
  } catch (error) {
    if (error instanceof DocumentError && error.code === 'DOCUMENT_CORRUPT') return undefined;
    throw error;
  }
}

export async function readWorksheetTables(
  archive: XlsxZip,
  relationships: ReadonlyMap<string, XlsxRelationship>,
  objects: readonly WorksheetObject[],
  budget: WorkbookBudget,
  maxRules?: number,
): Promise<WorksheetTableInfo[]> {
  const limit = positiveConfigValue(maxRules, DEFAULT_CONFIG.maxWorksheetRules);
  const tables: WorksheetTableInfo[] = [];

  for (const obj of objects) {
    if (obj.type !== 'tablePart' || !obj.relationship) continue;
    if (tables.length >= limit) break;
    const rel = relationships.get(obj.relationship);
    if (!rel || rel.external || !rel.part) continue;
    const part = archive.physicalName(rel.part);
    if (!part) continue;
    const root = await readPartTree(archive, part, budget);
    if (!root || root.local !== 'table') continue;

    const ref = plainAttr(root, 'ref')?.trim();
    if (!ref) continue;
    const displayName = (plainAttr(root, 'displayName') ?? plainAttr(root, 'name') ?? '').trim();
    const name = (plainAttr(root, 'name') ?? displayName).trim();
    if (!displayName && !name) continue;
    const headerRowCount = intAttr(root, 'headerRowCount') ?? 1;
    const totalsRowCount = intAttr(root, 'totalsRowCount') ?? 0;
    const columnsNode = childByLocal(root, 'tableColumns');
    const columns: string[] = [];
    for (const col of childrenByLocal(columnsNode, 'tableColumn')) {
      const colName = plainAttr(col, 'name')?.trim();
      if (colName) columns.push(colName);
      if (columns.length >= 256) break;
    }
    const info: WorksheetTableInfo = {
      name: name || displayName,
      displayName: displayName || name,
      ref,
      headerRowCount: Math.max(0, headerRowCount),
      totalsRowCount: Math.max(0, totalsRowCount),
      columns,
      part,
    };
    tables.push(info);
    obj.coverage = 'table-metadata';
  }
  return tables;
}

interface CacheFieldData {
  name: string;
  sharedItems: string[];
}

interface PivotCacheSummary {
  sourceRange?: string;
  sourceSheet?: string;
  fields: CacheFieldData[];
}

function sharedItemValue(node: XmlNode): string {
  if (node.local === 'm') return '(blank)';
  const v = plainAttr(node, 'v');
  if (v !== undefined) {
    if (node.local === 'b') return v === '1' || v === 'true' ? 'TRUE' : 'FALSE';
    return v;
  }
  return '';
}

async function readPivotCacheDefinition(
  archive: XlsxZip,
  pivotPart: string,
  budget: WorkbookBudget,
  signal?: AbortSignal,
): Promise<PivotCacheSummary | undefined> {
  const rels = await readRelationships(archive, pivotPart, budget, signal).catch(error => {
    if (error instanceof DocumentError && error.code === 'DOCUMENT_CORRUPT') return undefined;
    throw error;
  });
  if (!rels) return undefined;
  let cachePart: string | undefined;
  for (const rel of rels.values()) {
    if (!rel.external && rel.part && relationshipKind(rel) === 'pivotCacheDefinition') {
      cachePart = archive.physicalName(rel.part);
      break;
    }
  }
  if (!cachePart) return undefined;
  const root = await readPartTree(archive, cachePart, budget);
  if (!root || root.local !== 'pivotCacheDefinition') return undefined;

  const cacheSource = childByLocal(root, 'cacheSource');
  const wsSource = childByLocal(cacheSource, 'worksheetSource');
  const sourceRange = optAttr(wsSource, 'ref')?.trim() || optAttr(wsSource, 'name')?.trim() || undefined;
  const sourceSheet = optAttr(wsSource, 'sheet')?.trim() || undefined;

  const fields: CacheFieldData[] = [];
  const cacheFieldsNode = childByLocal(root, 'cacheFields');
  for (const fieldNode of childrenByLocal(cacheFieldsNode, 'cacheField')) {
    const name = plainAttr(fieldNode, 'name')?.trim() ?? `Field ${fields.length + 1}`;
    const sharedNode = childByLocal(fieldNode, 'sharedItems');
    const sharedItems: string[] = [];
    if (sharedNode) {
      for (const item of sharedNode.children) {
        sharedItems.push(sharedItemValue(item));
        if (sharedItems.length >= 2048) break;
      }
    }
    fields.push({ name, sharedItems });
    if (fields.length >= 512) break;
  }
  return {
    ...(sourceRange ? { sourceRange } : {}),
    ...(sourceSheet ? { sourceSheet } : {}),
    fields,
  };
}

export async function readWorksheetPivotTables(
  archive: XlsxZip,
  relationships: ReadonlyMap<string, XlsxRelationship>,
  objects: readonly WorksheetObject[],
  budget: WorkbookBudget,
  maxRules?: number,
  signal?: AbortSignal,
): Promise<WorksheetPivotTableInfo[]> {
  const limit = positiveConfigValue(maxRules, DEFAULT_CONFIG.maxWorksheetRules);
  const pivots: WorksheetPivotTableInfo[] = [];

  for (const obj of objects) {
    if (obj.type !== 'pivotTablePart' || !obj.relationship) continue;
    if (pivots.length >= limit) break;
    const rel = relationships.get(obj.relationship);
    if (!rel || rel.external || !rel.part) continue;
    const part = archive.physicalName(rel.part);
    if (!part) continue;
    const root = await readPartTree(archive, part, budget);
    if (!root || root.local !== 'pivotTableDefinition') continue;

    const name = (plainAttr(root, 'name') ?? '').trim() || `PivotTable ${pivots.length + 1}`;
    const ref = optAttr(childByLocal(root, 'location'), 'ref')?.trim() || undefined;
    const cache = await readPivotCacheDefinition(archive, part, budget, signal);
    const cacheFields = cache?.fields ?? [];
    const fieldNameAt = (idx: number): string | undefined => {
      if (idx < 0 || idx >= cacheFields.length) return undefined;
      return cacheFields[idx]!.name;
    };

    const pivotFieldNodes = childrenByLocal(childByLocal(root, 'pivotFields'), 'pivotField');
    const hiddenByField = new Map<number, { selected: string[]; excluded: string[] }>();
    for (let fIdx = 0; fIdx < pivotFieldNodes.length; fIdx++) {
      const pf = pivotFieldNodes[fIdx]!;
      const itemsNode = childByLocal(pf, 'items');
      if (!itemsNode) continue;
      const shared = cacheFields[fIdx]?.sharedItems ?? [];
      const selected: string[] = [];
      const excluded: string[] = [];
      for (const item of childrenByLocal(itemsNode, 'item')) {
        const x = intAttr(item, 'x');
        if (x === undefined || x < 0 || x >= shared.length) continue;
        const val = shared[x]!;
        const hidden = plainAttr(item, 'h') === '1' || plainAttr(item, 'h') === 'true';
        if (hidden) excluded.push(val);
        else selected.push(val);
      }
      if (excluded.length > 0) {
        hiddenByField.set(fIdx, { selected, excluded });
      }
    }

    const rowFields: string[] = [];
    for (const f of childrenByLocal(childByLocal(root, 'rowFields'), 'field')) {
      const idx = intAttr(f, 'x');
      if (idx !== undefined && idx >= 0) {
        const label = fieldNameAt(idx);
        if (label) rowFields.push(label);
      }
    }

    const colFields: string[] = [];
    for (const f of childrenByLocal(childByLocal(root, 'colFields'), 'field')) {
      const idx = intAttr(f, 'x');
      if (idx !== undefined && idx >= 0) {
        const label = fieldNameAt(idx);
        if (label) colFields.push(label);
      }
    }

    const dataFields: WorksheetPivotFieldSummary[] = [];
    for (const df of childrenByLocal(childByLocal(root, 'dataFields'), 'dataField')) {
      const fld = intAttr(df, 'fld');
      const dfName = plainAttr(df, 'name')?.trim() || (fld !== undefined ? fieldNameAt(fld) : undefined);
      if (!dfName) continue;
      const subtotal = plainAttr(df, 'subtotal')?.trim() || 'sum';
      dataFields.push({ name: dfName, subtotal });
    }

    const pageFilters: WorksheetPivotFilterSummary[] = [];
    const filterFieldSeen = new Set<number>();
    for (const pf of childrenByLocal(childByLocal(root, 'pageFields'), 'pageField')) {
      const fld = intAttr(pf, 'fld');
      if (fld === undefined || fld < 0) continue;
      filterFieldSeen.add(fld);
      const fieldName = plainAttr(pf, 'name')?.trim() || fieldNameAt(fld) || `Field ${fld + 1}`;
      const itemIdx = intAttr(pf, 'item');
      const shared = cacheFields[fld]?.sharedItems ?? [];
      if (itemIdx !== undefined && itemIdx >= 0 && itemIdx < shared.length) {
        pageFilters.push({ field: fieldName, selected: [shared[itemIdx]!] });
      } else {
        const hiddenInfo = hiddenByField.get(fld);
        if (hiddenInfo) {
          pageFilters.push({
            field: fieldName,
            ...(hiddenInfo.selected.length ? { selected: hiddenInfo.selected.slice(0, 16) } : {}),
            ...(hiddenInfo.excluded.length ? { excluded: hiddenInfo.excluded.slice(0, 16) } : {}),
            multipleSelected: true,
          });
        }
      }
    }
    // Also surface active row/col pivot field filters where items were explicitly hidden
    for (const [fIdx, hiddenInfo] of hiddenByField) {
      if (filterFieldSeen.has(fIdx)) continue;
      const fieldName = fieldNameAt(fIdx);
      if (!fieldName) continue;
      pageFilters.push({
        field: fieldName,
        ...(hiddenInfo.selected.length ? { selected: hiddenInfo.selected.slice(0, 16) } : {}),
        ...(hiddenInfo.excluded.length ? { excluded: hiddenInfo.excluded.slice(0, 16) } : {}),
      });
    }

    pivots.push({
      name,
      ...(ref ? { ref } : {}),
      ...(cache?.sourceRange ? { sourceRange: cache.sourceRange } : {}),
      ...(cache?.sourceSheet ? { sourceSheet: cache.sourceSheet } : {}),
      ...(rowFields.length ? { rowFields } : {}),
      ...(colFields.length ? { colFields } : {}),
      ...(dataFields.length ? { dataFields } : {}),
      ...(pageFilters.length ? { pageFilters } : {}),
      part,
    });
    obj.coverage = 'pivot-metadata';
  }
  return pivots;
}
