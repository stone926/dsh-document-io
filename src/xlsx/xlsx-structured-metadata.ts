import { positiveConfigValue } from '../config.js';
import { DocumentError } from '../errors.js';
import type {
  WorksheetObject,
  WorksheetPivotField,
  WorksheetPivotFieldSummary,
  WorksheetPivotFilterSummary,
  WorksheetPivotTableInfo,
  WorksheetTableInfo,
} from '../grid-types.js';
import { plainAttr, readXmlTree, XmlBudget, type XmlNode } from '../word/word-xml.js';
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

export async function readPartTree(archive: XlsxZip, part: string, budget: WorkbookBudget, nodeLimit = 200_000): Promise<XmlNode | undefined> {
  const xmlLimit = Math.min(budget.remaining('xmlBytes'), 4 * 1024 * 1024);
  const xmlBudget = new XmlBudget(workbookFailures, Math.min(budget.remaining('xmlNodes'), nodeLimit), budget.maxDepth, budget.maxTextChars);
  try {
    const root = await readXmlTree(archive.read(part, xmlLimit), xmlBudget);
    return root;
  } catch (error) {
    if (error instanceof DocumentError && error.code === 'DOCUMENT_CORRUPT') return undefined;
    throw error;
  } finally {
    budget.add('xmlNodes', xmlBudget.nodes);
    budget.add('xmlBytes', archive.size(part) ?? 0);
  }
}

export async function readWorksheetTables(
  archive: XlsxZip,
  relationships: ReadonlyMap<string, XlsxRelationship>,
  objects: readonly WorksheetObject[],
  budget: WorkbookBudget,
  maxRules?: number,
): Promise<WorksheetTableInfo[]> {
  const limit = positiveConfigValue(maxRules, Number.MAX_SAFE_INTEGER);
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

type PivotCacheSummary = Pick<WorksheetPivotTableInfo,
  'sourceRange' | 'sourceSheet' | 'sourceType' | 'connection' | 'cachePart' | 'freshness' | 'declaredFields'> & {
  fields: WorksheetPivotField[];
};

function flag(node: XmlNode | undefined, name: string): boolean | undefined {
  const value = optAttr(node, name);
  return value === '1' || value === 'true' ? true : value === '0' || value === 'false' ? false : undefined;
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

  const cacheFields = childByLocal(root, 'cacheFields');
  const fields = childrenByLocal(cacheFields, 'cacheField').map((field, i) => {
    const shared = childByLocal(field, 'sharedItems');
    return {
      name: plainAttr(field, 'name')?.trim() || 'Field ' + (i + 1), formula: plainAttr(field, 'formula'),
      declaredCount: intAttr(shared, 'count'), sharedItems: (shared?.children ?? []).map(sharedItemValue),
    };
  });
  return {
    cachePart, sourceRange, sourceSheet, sourceType: optAttr(cacheSource, 'type'), connection: optAttr(cacheSource, 'connectionId'),
    declaredFields: intAttr(cacheFields, 'count'), fields,
    freshness: { invalid: flag(root, 'invalid'), refreshOnLoad: flag(root, 'refreshOnLoad'),
      refreshedDate: plainAttr(root, 'refreshedDate'), recordCount: intAttr(root, 'recordCount') },
  };
}

// The page field refers to a field item. The item's x addresses the cache.
// Keep both indices, even for ambiguous producers or a partial list.
function filterSummary(field: WorksheetPivotField, index: number, page?: XmlNode): WorksheetPivotFilterSummary | undefined {
  const { sharedItems, items = [] } = field;
  const item = intAttr(page, 'item');
  const summary: WorksheetPivotFilterSummary = { field: optAttr(page, 'name')?.trim() || field.name,
    fieldIndex: index, item, status: 'unspecified' };
  const selected: string[] = [], excluded: string[] = [];
  const hidden = new Set<number>();
  let incomplete = (field.declaredCount !== undefined && field.declaredCount !== sharedItems.length)
    || (field.itemCount !== undefined && field.itemCount !== items.length);
  for (const entry of items) {
    if (entry.type && entry.type !== 'data') continue;
    const x = entry.sharedIndex;
    if (x === undefined || sharedItems[x] === undefined) { incomplete = true; continue; }
    if (entry.hidden) hidden.add(x);
    (entry.hidden ? excluded : selected).push(entry.caption || sharedItems[x]!);
  }
  if (incomplete) summary.incomplete = true;
  if (excluded.length) {
    summary.excluded = excluded.slice(0, 16);
    summary.excludedCount = excluded.length;
  }
  if (item !== undefined) {
    const entry = items[item];
    const x = entry?.sharedIndex;
    summary.sharedIndex = x;
    const candidate = x === undefined ? undefined : sharedItems[x];
    if (!entry || x === undefined || candidate === undefined || (entry.type && entry.type !== 'data')) {
      summary.status = 'unresolved';
    } else if (hidden.has(x) || (x !== item && sharedItems[item] !== undefined && sharedItems[item] !== candidate)) {
      summary.status = 'conflict';
      summary.candidate = candidate;
    } else if (incomplete) summary.status = 'unresolved';
    else {
      summary.selected = [entry.caption || candidate];
      summary.status = 'selected';
    }
  } else if (optAttr(page, 'item') !== undefined) summary.status = 'unresolved';
  else if (excluded.length) {
    summary.selected = selected.slice(0, 16);
    summary.selectedCount = selected.length;
    summary.multipleSelected = selected.length > 1;
    summary.status = incomplete ? 'unresolved' : 'filtered';
  } else if (!page && !incomplete) return;
  else if (incomplete) summary.status = 'unresolved';
  return summary;
}

export async function readWorksheetPivotTables(
  archive: XlsxZip,
  relationships: ReadonlyMap<string, XlsxRelationship>,
  objects: readonly WorksheetObject[],
  budget: WorkbookBudget,
  maxRules?: number,
  signal?: AbortSignal,
): Promise<WorksheetPivotTableInfo[]> {
  const limit = positiveConfigValue(maxRules, Number.MAX_SAFE_INTEGER);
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
    for (const [i, node] of pivotFieldNodes.entries()) {
      const field = cacheFields[i] ??= { name: plainAttr(node, 'name') || 'Field ' + (i + 1), sharedItems: [] };
      const items = childByLocal(node, 'items');
      field.itemCount = intAttr(items, 'count');
      field.multiple = flag(node, 'multipleItemSelectionAllowed');
      field.sort = plainAttr(node, 'sortType');
      if (items) field.items = childrenByLocal(items, 'item').map(item => ({
        sharedIndex: intAttr(item, 'x'), caption: plainAttr(item, 'n'), type: plainAttr(item, 't'), hidden: flag(item, 'h'),
      }));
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
      dataFields.push({ name: dfName, subtotal, fieldIndex: fld, source: fld === undefined ? undefined : fieldNameAt(fld),
        showDataAs: plainAttr(df, 'showDataAs'), baseField: intAttr(df, 'baseField'), baseItem: intAttr(df, 'baseItem') });
    }

    const pageFilters: WorksheetPivotFilterSummary[] = [];
    const pages = new Map<number, XmlNode>();
    for (const page of childrenByLocal(childByLocal(root, 'pageFields'), 'pageField')) {
      const fld = intAttr(page, 'fld');
      if (fld === undefined || fld < 0 || !cacheFields[fld] || pages.has(fld)) {
        pageFilters.push({ field: fieldNameAt(fld ?? -1) ?? 'Field ?', fieldIndex: fld ?? -1, status: 'unresolved' });
      } else pages.set(fld, page);
    }
    for (const [i, field] of cacheFields.entries()) {
      const summary = filterSummary(field, i, pages.get(i));
      if (summary) pageFilters.push(summary);
    }
    const filters = childrenByLocal(childByLocal(root, 'filters'), 'filter').map(node => {
      const settings: Record<string, string> = {};
      for (const key of ['fld', 'type', 'id', 'iMeasureFld', 'stringValue1', 'stringValue2', 'name']) {
        const value = plainAttr(node, key);
        if (value !== undefined) settings[key] = value;
      }
      return settings;
    });
    pivots.push({
      ...cache, name, ref, fields: cacheFields, cacheId: plainAttr(root, 'cacheId'),
      totals: { row: flag(root, 'rowGrandTotals'), column: flag(root, 'colGrandTotals') },
      ...(filters.length && { filters }),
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
