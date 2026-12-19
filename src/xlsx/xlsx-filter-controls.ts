import type { WorksheetFilterControl, WorksheetIR, WorksheetPivotTableInfo } from '../grid-types.js';
import { plainAttr, type XmlNode } from '../word/word-xml.js';
import { readPartTree } from './xlsx-structured-metadata.js';
import type { WorkbookBudget } from './xlsx-budget.js';
import type { XlsxRelationship } from './xlsx-opc.js';
import type { XlsxZip } from './xlsx-zip.js';

type Relations = ReadonlyMap<string, XlsxRelationship>;
type Sheet = { record: WorksheetIR & { sheetId?: string }; relationships: Relations };
const slicer = 'http://schemas.microsoft.com/office/2007/relationships/slicer';
const timeline = 'http://schemas.microsoft.com/office/2010/relationships/Timeline';
const child = (node: XmlNode | undefined, local: string) => node?.children.find(n => n.local === local && n.ns === node.ns);
const key = (id: string, name: string) => JSON.stringify([id, name]);

function cacheSelection(root: XmlNode, pivot: WorksheetPivotTableInfo, control: WorksheetFilterControl) {
  if (control.kind === 'timeline') {
    const selection = child(child(root, 'state'), 'selection');
    if (selection) control.window = { start: plainAttr(selection, 'startDate'), end: plainAttr(selection, 'endDate') };
    return;
  }
  const tabular = child(child(root, 'data'), 'tabular');
  const items = child(tabular, 'items');
  if (!items || !control.source) return;
  const fields = pivot.fields?.filter(field => field.name === control.source);
  const values = fields?.length === 1 ? fields[0]!.sharedItems : undefined;
  control.selected = items.children.flatMap(node => {
    if (node.local !== 'i' || node.ns !== items.ns || !['1', 'true'].includes(plainAttr(node, 's') ?? '')) return [];
    const x = plainAttr(node, 'x');
    if (!x || !/^\d+$/u.test(x) || !Number.isSafeInteger(Number(x))) return [];
    const index = Number(x);
    return [{ index, value: values?.[index] }];
  });
}

// A control may be on another sheet. Only the cache's exact (sheetId,
// pivotTable name) links attach a filter to a selected result area.
export async function readFilterControls(archive: XlsxZip, budget: WorkbookBudget, workbook: Relations,
  cacheIds: ReadonlySet<string>, sheets: Sheet[]) {
  const targets = new Map<string, WorksheetPivotTableInfo | null>();
  const linked = new Set<string>();
  for (const { record } of sheets) {
    if (!record.sheetId) continue;
    for (const pivot of record.pivotTables ?? []) {
      const id = key(record.sheetId, pivot.name);
      targets.set(id, targets.has(id) ? null : pivot);
    }
  }
  if (targets.size) for (const id of cacheIds) {
    const rel = workbook.get(id);
    if (!rel?.part || rel.external || !archive.has(rel.part)) continue;
    const kind = rel.type === slicer + 'Cache' ? 'slicer' : rel.type === timeline + 'Cache' ? 'timeline' : undefined;
    if (!kind) continue;
    const root = await readPartTree(archive, rel.part, budget);
    if (!root || root.local !== kind + 'CacheDefinition') continue;
    const name = plainAttr(root, 'name');
    if (!name) continue;
    const group = child(root, 'pivotTables');
    const seen = new Set<WorksheetPivotTableInfo>();
    for (const node of group?.children ?? []) {
      if (node.local !== 'pivotTable' || node.ns !== group?.ns) continue;
      const pivot = targets.get(key(plainAttr(node, 'tabId') ?? '', plainAttr(node, 'name') ?? ''));
      if (!pivot || seen.has(pivot)) continue;
      seen.add(pivot);
      const control: WorksheetFilterControl = { name, kind, cache: name, part: rel.part, source: plainAttr(root, 'sourceName') };
      cacheSelection(root, pivot, control);
      budget.add('artifactBytes', Buffer.byteLength(JSON.stringify(control)));
      (pivot.controls ??= []).push(control);
      linked.add(key(kind, name));
    }
  }
  for (const { record, relationships } of sheets) {
    for (const rel of relationships.values()) {
      const kind = rel.type === slicer ? 'slicer' : rel.type === timeline ? 'timeline' : undefined;
      if (!kind || rel.external || !rel.part || !archive.has(rel.part)) continue;
      const root = await readPartTree(archive, rel.part, budget);
      if (root?.local !== kind + 's') continue;
      for (const node of root.children) {
        if (node.local !== kind || node.ns !== root.ns) continue;
        const cache = plainAttr(node, 'cache');
        if (cache && linked.has(key(kind, cache))) continue;
        const name = plainAttr(node, 'caption') ?? plainAttr(node, 'name') ?? cache ?? '?';
        (record.controls ??= []).push({ name, cache, kind, part: rel.part });
      }
    }
  }
}
