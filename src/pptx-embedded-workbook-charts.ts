import { DocumentError, isSourceFailure, memoryFailure } from './errors.js';
import { pptxFailures } from './pptx-package.js';
import { readPptxXmlFragment, type PptxXmlFragment } from './pptx-xml-fragments.js';
import { A, C, R, child, children, get, isNamespace, qattr } from './pptx-xml.js';
import type { DocumentConfig } from './service-types.js';
import { readXmlTree, XmlBudget, type XmlNode } from './word-xml.js';
import { WorkbookBudget } from './xlsx-budget.js';
import { readRelationships, relationshipKind, type XlsxRelationship } from './xlsx-opc.js';
import { isSpreadsheetNamespace } from './xlsx-xml.js';
import type { XlsxZip } from './xlsx-zip.js';

const MAX_CHART_SHEETS = 8;
const MAX_CHARTS = 16;
const MAX_XML_BYTES = 2 * 1024 ** 2;
const DRAWING_NAMESPACES = new Set(['http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing',
  'http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing']);
const ANCHORS = new Set(['absoluteAnchor', 'oneCellAnchor', 'twoCellAnchor']);

export interface EmbeddedWorkbookChart { fragment: PptxXmlFragment; part: string; sheet: string; }
export interface EmbeddedWorkbookCharts { charts: EmbeddedWorkbookChart[]; unavailable: number; }

function optionalSource(error: unknown): boolean {
  const exhausted = memoryFailure(error);
  if (exhausted) throw exhausted;
  return error instanceof DocumentError && isSourceFailure(error.code, error.reason);
}

function workbookChildren(node: XmlNode | undefined, local: string): XmlNode[] {
  return node?.children.filter(child => child.local === local && isSpreadsheetNamespace(child.ns)) ?? [];
}

function chartIds(drawing: XmlNode): (string | undefined)[] {
  if (drawing.local !== 'wsDr' || !DRAWING_NAMESPACES.has(drawing.ns)) return [];
  const charts = [];
  for (const anchor of drawing.children) {
    if (anchor.ns !== drawing.ns || !ANCHORS.has(anchor.local)) continue;
    for (const frame of anchor.children) {
      if (frame.ns !== drawing.ns || frame.local !== 'graphicFrame') continue;
      const data = child(child(frame, A, 'graphic'), A, 'graphicData');
      const linked = data && isNamespace(get(data, 'uri'), C) ? children(data, C, 'chart') : [];
      if (linked.length) charts.push(linked.length === 1 ? qattr(linked[0], R, 'id') : undefined);
    }
  }
  return charts;
}

export async function readEmbeddedWorkbookCharts(archive: XlsxZip, main: string, config: DocumentConfig, reserve: (bytes: number) => boolean,
  signal?: AbortSignal): Promise<EmbeddedWorkbookCharts | undefined> {
  const limits = { ...config, maxXmlBytes: Math.min(config.maxXmlBytes ?? Infinity, MAX_XML_BYTES) };
  const budget = new WorkbookBudget(limits, signal, true);
  const relationships = (part: string) => readRelationships(archive, part, budget, signal);
  const result: EmbeddedWorkbookCharts = { charts: [], unavailable: 0 };

  function target(relation: XlsxRelationship | undefined, type: string): string | undefined {
    if (relation?.part && !relation.external && !relation.target.includes('#') && relationshipKind(relation) === type) {
      return archive.physicalName(relation.part);
    }
  }

  function bytes(part: string): Buffer | undefined {
    const size = archive.size(part);
    if (!size || size > budget.remaining('xmlBytes') || !reserve(size)) return;
    budget.add('xmlBytes', size);
    return archive.readSync(part, size);
  }

  async function xml(part: string): Promise<XmlNode | undefined> {
    const content = bytes(part);
    if (!content) return;
    const chunks = async function* () { yield content; };
    const counters = new XmlBudget(pptxFailures, budget.remaining('xmlNodes'), budget.maxDepth, budget.maxTextChars);
    try { return await readXmlTree(chunks(), counters); }
    finally { budget.add('xmlNodes', Math.min(counters.nodes, counters.maxNodes)); }
  }

  let sheetLinks: Map<string, XlsxRelationship>;
  try { sheetLinks = await relationships(main); }
  catch (error) {
    if (!optionalSource(error)) throw error;
    return;
  }
  if (![...sheetLinks.values()].some(relation => relationshipKind(relation) === 'chartsheet')) return;

  async function charts(sheet: XmlNode, sheetPart: string): Promise<void> {
    const root = await xml(sheetPart);
    const drawings = root?.local === 'chartsheet' && isSpreadsheetNamespace(root.ns) ? workbookChildren(root, 'drawing') : [];
    const drawingPart = drawings.length === 1
      ? target((await relationships(sheetPart)).get(qattr(drawings[0], R, 'id') ?? ''), 'drawing') : undefined;
    const drawing = drawingPart && await xml(drawingPart);
    if (!drawing || !drawingPart) { result.unavailable++; return; }
    const ids = chartIds(drawing);
    const chartLinks = await relationships(drawingPart);
    if (!ids.length) { result.unavailable++; return; }
    for (const id of ids) {
      const part = id && target(chartLinks.get(id), 'chart');
      const content = part && result.charts.length < MAX_CHARTS && bytes(part);
      const fragment = content && await readPptxXmlFragment(content, limits);
      if (part && fragment && fragment.kind === 'chart') {
        result.charts.push({ part, fragment, sheet: get(sheet, 'name') ?? '' });
      } else result.unavailable++;
    }
  }

  try {
    const root = await xml(main);
    const lists = workbookChildren(root, 'sheets');
    if (lists.length !== 1) { result.unavailable++; return result; }
    const candidates = workbookChildren(lists[0], 'sheet').flatMap(sheet => {
      const relation = sheetLinks.get(qattr(sheet, R, 'id') ?? '');
      return relation && relationshipKind(relation) === 'chartsheet' ? [{ sheet, relation }] : [];
    });
    result.unavailable += Math.max(0, candidates.length - MAX_CHART_SHEETS);
    for (const { sheet, relation } of candidates.slice(0, MAX_CHART_SHEETS)) {
      const part = target(relation, 'chartsheet');
      if (!part) { result.unavailable++; continue; }
      try { await charts(sheet, part); }
      catch (error) {
        if (!optionalSource(error)) throw error;
        result.unavailable++;
      }
    }
  } catch (error) {
    if (!optionalSource(error)) throw error;
    result.unavailable++;
  }
  return result.charts.length || result.unavailable ? result : undefined;
}
