import { relationshipPart } from '../opc-paths.js';
import { countKind, relationshipEvidence } from '../office/object-coverage.js';
import { endpoint } from '../office/shape-graph.js';
import { DocumentError } from '../errors.js';
import { columnName, worksheetDrawingInRange } from '../grid.js';
import type { Rectangle, WorksheetDrawingAnchor, WorksheetDrawingChart, WorksheetDrawingDiagram, WorksheetDrawingPicture, WorksheetDrawingText, WorksheetObject } from '../grid-types.js';
import { collectOoxmlChartFormulas, ooxmlChartData, ooxmlChartTitle, type OoxmlChartOptions } from '../office/ooxml-charts.js';
import { diagramCompanion, enrichOoxmlDiagramWithDrawing, ooxmlDiagramOutline, type OoxmlDiagramOptions } from '../office/ooxml-diagrams.js';
import { readPartTree } from './xlsx-structured-metadata.js';
import { xlsxCorrupt, xlsxTooLarge, type WorkbookBudget } from './xlsx-budget.js';
import { readOfficeXml, readRelationships, relationshipKind, type XlsxRelationship } from './xlsx-opc.js';
import { attr, type XlsxXmlTag } from './xlsx-xml.js';
import type { XlsxZip } from './xlsx-zip.js';

const SHEET_DRAWING = new Set([
  'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing',
  'http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing',
]);
const DRAWINGML = new Set([
  'http://schemas.openxmlformats.org/drawingml/2006/main',
  'http://purl.oclc.org/ooxml/drawingml/main',
]);
const CHARTML = new Set([
  'http://schemas.openxmlformats.org/drawingml/2006/chart',
  'http://purl.oclc.org/ooxml/drawingml/chart',
  'http://schemas.microsoft.com/office/drawing/2014/chartex',
]);
const DIAGRAMML = new Set([
  'http://schemas.openxmlformats.org/drawingml/2006/diagram',
  'http://purl.oclc.org/ooxml/drawingml/diagram',
]);
const MARKUP_COMPAT = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const SUPPORTED_MC_NAMESPACES = new Set([...SHEET_DRAWING, ...DRAWINGML, ...CHARTML, ...DIAGRAMML]);
const VML_IMAGE_SOURCE_ATTRS = new Set(['id', 'relid', 'src', 'href', 'pict']);

function hasVmlImageSource(tag: XlsxXmlTag): boolean {
  return Object.values(tag.attributes).some(item =>
    VML_IMAGE_SOURCE_ATTRS.has(item.local.toLowerCase()) && item.value.trim().length > 0);
}
const ANCHORS = new Map<string, WorksheetDrawingText['anchor']>([
  ['absoluteAnchor', 'absolute'], ['oneCellAnchor', 'one-cell'], ['twoCellAnchor', 'two-cell'],
]);
const ANCHOR_METADATA = new Set(['from', 'to', 'pos', 'ext', 'clientData']);
const GROUP_METADATA = new Set(['nvGrpSpPr', 'grpSpPr']);
const VML = 'urn:schemas-microsoft-com:vml';
const EXCEL_VML = 'urn:schemas-microsoft-com:office:excel';
const COORDINATE_LIMITS = { col: 16384, row: 1048576 };

type Coordinate = Partial<Record<'col' | 'row' | 'colOff' | 'rowOff', number>>;
interface Anchor {
  kind: WorksheetDrawingText['anchor'];
  from: Coordinate;
  to: Coordinate;
  position?: { x: number; y: number };
  extent?: { width: number; height: number };
}
interface Shape {
  depth: number;
  record: WorksheetDrawingText;
  selected: boolean;
  hasText: boolean;
  textBox: boolean;
  paragraph?: { parts: string[]; chars: number };
  textDepth?: number;
  nodes: number;
  bytes: number;
}

function drawingCoordinate(value: string | undefined): number {
  return value && /^[+-]?\d+$/u.test(value.trim()) ? Number(value) : NaN;
}

function anchorRange(anchor: Anchor): string | undefined {
  const { from, to, kind } = anchor;
  if (!from.col || !from.row || kind === 'absolute') return;
  const address = `${columnName(from.col)}${from.row}`;
  if (kind === 'one-cell') return address;
  if (!to.col || !to.row || from.col > to.col || from.row > to.row) return;
  const lastCol = to.colOff === 0 && to.col > from.col ? to.col - 1 : to.col;
  const lastRow = to.rowOff === 0 && to.row > from.row ? to.row - 1 : to.row;
  if (lastCol === from.col && lastRow === from.row) return address;
  return `${address}:${columnName(lastCol)}${lastRow}`;
}

// A one-cell anchor supplies an origin and a physical size. Use nominal
// 64 x 20 px cells at 96 DPI plus a cell of margin only for the preview hint.
// Selection and source coordinates continue to use the actual anchor.
export function drawingAnchor(anchor: Anchor): WorksheetDrawingAnchor {
  const result: WorksheetDrawingAnchor = { anchor: anchor.kind, range: anchorRange(anchor),
    sourceAnchor: { from: anchor.from, to: anchor.to,
      ...(anchor.position && { position: anchor.position }), ...(anchor.extent && { extent: anchor.extent }) } };
  const { from, extent } = anchor;
  if (anchor.kind !== 'one-cell' || !extent || !result.range || !from.row || !from.col) return result;
  const x = from.colOff ?? 0, y = from.rowOff ?? 0;
  if (x < 0 || y < 0) return result;
  const emuPerPixel = 9525;
  const col = from.col + Math.ceil((extent.width + x) / (64 * emuPerPixel));
  const row = from.row + Math.ceil((extent.height + y) / (20 * emuPerPixel));
  if (col <= COORDINATE_LIMITS.col && row <= COORDINATE_LIMITS.row) {
    result.previewRange = result.range + ':' + columnName(col) + row;
  }
  return result;
}

interface Picture {
  depth: number;
  record: WorksheetDrawingPicture;
  selected: boolean;
  embedId?: string;
}

interface GraphicChart {
  depth: number;
  record: WorksheetDrawingChart;
  selected: boolean;
  chartId?: string;
  diagramId?: string;
}

export interface WorksheetDrawingOptions {
  figures?: import('./xlsx-rich-images.js').WorksheetFigures;
  chart?: OoxmlChartOptions;
  diagram?: OoxmlDiagramOptions;
}

async function readDrawing(archive: XlsxZip, part: string, range: Rectangle | undefined, budget: WorkbookBudget,
  signal?: AbortSignal, drawingOptions?: WorksheetDrawingOptions) {
  const stack: XlsxXmlTag[] = [], textShapes: WorksheetDrawingText[] = [], pictures: Picture[] = [], charts: GraphicChart[] = [];
  const diagrams: GraphicChart[] = [];
  const groups: { depth: number; hidden: boolean; id?: number }[] = [];
  const nsStack: Record<string, string>[] = [];
  const mcFrames: { depth: number; chosen: boolean; activeBranchDepth?: number }[] = [];
  let rawDepth = 0, skipDepth: number | undefined;
  const used = new Set<string>(), kinds: Record<string, number> = {};
  const ranges: (string | null)[] = [];
  let outsideSelection = 0, hidden = 0;
  let namespace = '', anchor: Anchor | undefined, shape: Shape | undefined, picture: Picture | undefined, graphicChart: GraphicChart | undefined;
  let interpreted = false, pictureAnchors = false, partial = false, hasChildren = false;
  let artifactBytes = 0;
  let coordinate: { target: Coordinate; axis: keyof Coordinate; text: string } | undefined;
  const isSheetDrawing = (tag: XlsxXmlTag | undefined, name: string) => tag?.uri === namespace && tag.local === name;
  const isDrawing = (tag: XlsxXmlTag | undefined, name: string) => !!tag && DRAWINGML.has(tag.uri) && tag.local === name;
  const isChart = (tag: XlsxXmlTag | undefined, name: string) => !!tag && CHARTML.has(tag.uri) && tag.local === name;
  const isDiagram = (tag: XlsxXmlTag | undefined, name: string) => !!tag && DIAGRAMML.has(tag.uri) && tag.local === name;
  const enabled = (tag: XlsxXmlTag, name: string) => ['1', 'true'].includes(attr(tag, name) ?? '');
  const appendText = (value: string) => {
    const paragraph = shape!.paragraph!;
    paragraph.chars += value.length;
    if (paragraph.chars > budget.maxTextChars) xlsxTooLarge('Worksheet drawing paragraph exceeds its text budget.');
    shape!.bytes += Buffer.byteLength(JSON.stringify(value)) - 2;
    if (shape!.bytes + artifactBytes > budget.remaining('artifactBytes')) xlsxTooLarge('Worksheet drawing text exceeds its artifact budget.');
    paragraph.parts.push(value);
  };
  await readOfficeXml(archive, part, budget, {
    open(tag) {
      rawDepth++;
      const inherited = nsStack.at(-1);
      const currentNs = Object.keys(tag.ns).length ? { ...inherited, ...tag.ns } : (inherited ?? {});
      nsStack.push(currentNs);
      if (skipDepth !== undefined) return;
      if (tag.uri === MARKUP_COMPAT) {
        if (tag.local === 'AlternateContent') {
          mcFrames.push({ depth: rawDepth, chosen: false });
          return;
        }
        const frame = mcFrames.at(-1);
        if (frame && rawDepth === frame.depth + 1 && (tag.local === 'Choice' || tag.local === 'Fallback')) {
          if (tag.local === 'Choice') {
            const requires = (attr(tag, 'Requires') ?? '').trim().split(/\s+/).filter(Boolean);
            const supported = requires.length > 0 && requires.every(prefix => {
              const uri = currentNs[prefix];
              return !!uri && SUPPORTED_MC_NAMESPACES.has(uri);
            });
            if (!frame.chosen && supported) {
              frame.chosen = true;
              frame.activeBranchDepth = rawDepth;
            } else skipDepth = rawDepth;
          } else if (!frame.chosen) {
            frame.chosen = true;
            frame.activeBranchDepth = rawDepth;
          } else skipDepth = rawDepth;
          return;
        }
      }
      const parent = stack.at(-1);
      const depth = stack.push(tag);
      for (const field of Object.values(tag.attributes)) {
        if (field.uri.endsWith('/relationships') && field.value) used.add(field.value);
      }
      if (depth === 1) {
        if (tag.local !== 'wsDr' || !SHEET_DRAWING.has(tag.uri)) xlsxCorrupt('Worksheet drawing part has an invalid root element.');
        namespace = tag.uri;
      } else if (depth === 2) {
        hasChildren = true;
        const kind = tag.uri === namespace ? ANCHORS.get(tag.local) : undefined;
        if (kind) {
          budget.add('objects');
          anchor = { kind, from: {}, to: {} };
        } else partial = true;
      } else if (anchor && !shape && !picture && !graphicChart) {
        if (depth === 3 && anchor.kind === 'absolute' && isSheetDrawing(tag, 'pos')) {
          const x = drawingCoordinate(attr(tag, 'x')), y = drawingCoordinate(attr(tag, 'y'));
          if (Number.isSafeInteger(x) && Number.isSafeInteger(y)) anchor.position = { x, y };
          else partial = true;
        }
        if (depth === 3 && anchor.kind !== 'two-cell' && isSheetDrawing(tag, 'ext')) {
          const width = drawingCoordinate(attr(tag, 'cx')), height = drawingCoordinate(attr(tag, 'cy'));
          if (Number.isSafeInteger(width) && Number.isSafeInteger(height) && width > 0 && height > 0) {
            anchor.extent = { width, height };
          }
        }
        if (coordinate && depth > 4) coordinate = undefined;
        if (depth === 4 && tag.uri === namespace && (tag.local === 'row' || tag.local === 'col' || tag.local === 'rowOff' || tag.local === 'colOff')) {
          const target = isSheetDrawing(parent, 'from') ? anchor.from : isSheetDrawing(parent, 'to') ? anchor.to : undefined;
          if (target) coordinate = { target, axis: tag.local, text: '' };
        }
        const anchorChild = depth === 3;
        const group = groups.at(-1);
        if (group && depth === group.depth + 2 && isSheetDrawing(parent, 'nvGrpSpPr') && isSheetDrawing(tag, 'cNvPr')) {
          group.hidden ||= enabled(tag, 'hidden');
          group.id = endpoint(attr(tag, 'id'), undefined)?.id;
        }
        const shapePosition = anchorChild || group?.depth === depth - 1;
        if (!shapePosition) return;
        if (tag.uri === namespace && ['sp', 'pic', 'grpSp', 'cxnSp', 'graphicFrame', 'contentPart'].includes(tag.local)) {
          ranges.push(anchorRange(anchor) ?? null);
          countKind(kinds, tag.local);
          if (!worksheetDrawingInRange(drawingAnchor(anchor), range)) outsideSelection++;
        }
        if (isSheetDrawing(tag, 'sp') || isSheetDrawing(tag, 'cxnSp')) {
          budget.add('objects');
          const record: WorksheetDrawingText = { ...drawingAnchor(anchor), sourceOrder: ranges.length, paragraphs: [] };
          if (group?.hidden) record.hidden = true;
          if (group?.id) record.group = group.id;
          if (tag.local === 'cxnSp') record.connector = { sourceObject: part, group: group?.id };
          shape = { depth, record, selected: worksheetDrawingInRange(record, range), hasText: false, textBox: false, nodes: 1, bytes: 0 };
        } else if (isSheetDrawing(tag, 'pic')) {
          budget.add('objects');
          const record: WorksheetDrawingPicture = { ...drawingAnchor(anchor), sourceOrder: ranges.length };
          if (group?.hidden) record.hidden = true;
          picture = { depth, record, selected: worksheetDrawingInRange(record, range) };
        } else if (isSheetDrawing(tag, 'graphicFrame')) {
          budget.add('objects');
          const record: WorksheetDrawingChart = { ...drawingAnchor(anchor), sourceOrder: ranges.length };
          if (group?.hidden) record.hidden = true;
          graphicChart = { depth, record, selected: worksheetDrawingInRange(record, range) };
        } else if (isSheetDrawing(tag, 'grpSp')) {
          budget.add('objects');
          groups.push({ depth, hidden: group?.hidden ?? false });
        } else if (tag.uri !== namespace || !(anchorChild ? ANCHOR_METADATA : GROUP_METADATA).has(tag.local)) partial = true;
      } else if (graphicChart) {
        const offset = depth - graphicChart.depth;
        if (offset === 2 && isSheetDrawing(parent, 'nvGraphicFramePr') && isSheetDrawing(tag, 'cNvPr')) {
          if (graphicChart.selected) {
            const name = attr(tag, 'name')?.trim();
            if (name) graphicChart.record.name = name;
          }
          if (enabled(tag, 'hidden')) graphicChart.record.hidden = true;
        } else if (isChart(tag, 'chart')) {
          const relId = Object.values(tag.attributes).find(item =>
            item.local === 'id' && item.uri.endsWith('/relationships'))?.value;
          if (relId) graphicChart.chartId = relId;
        } else if (isDiagram(tag, 'relIds')) {
          const relId = Object.values(tag.attributes).find(item =>
            item.local === 'dm' && item.uri.endsWith('/relationships'))?.value;
          if (relId) graphicChart.diagramId = relId;
        }
      } else if (picture) {
        const offset = depth - picture.depth;
        if (offset === 2 && isSheetDrawing(parent, 'nvPicPr') && isSheetDrawing(tag, 'cNvPr')) {
          if (picture.selected) {
            const name = attr(tag, 'name')?.trim();
            const descr = attr(tag, 'descr')?.trim();
            if (name) picture.record.name = name;
            const title = attr(tag, 'title')?.trim();
            if (title) picture.record.title = title;
            if (descr) picture.record.description = descr;
          }
          if (enabled(tag, 'hidden')) picture.record.hidden = true;
        } else if (isDrawing(tag, 'blip')) {
          const relId = Object.values(tag.attributes).find(item =>
            (item.local === 'embed' || item.local === 'link') && item.uri.endsWith('/relationships'))?.value;
          if (relId) picture.embedId = relId;
        }
      } else if (shape) {
        if (shape.selected && ++shape.nodes > budget.maxObjects) xlsxTooLarge('Worksheet drawing shape exceeds its per-record object budget.');
        const offset = depth - shape.depth;
        const connector = shape.record.connector;
        if (connector && offset === 3 && isSheetDrawing(parent, 'cNvCxnSpPr')) {
          const point = endpoint(attr(tag, 'id'), attr(tag, 'idx'));
          if (isDrawing(tag, 'stCxn')) connector.start = point;
          if (isDrawing(tag, 'endCxn')) connector.end = point;
        } else if (connector && offset === 3 && isDrawing(parent, 'ln')) {
          if (isDrawing(tag, 'headEnd')) connector.head = attr(tag, 'type');
          if (isDrawing(tag, 'tailEnd')) connector.tail = attr(tag, 'type');
          if (isDrawing(tag, 'prstDash')) connector.dash = attr(tag, 'val');
        } else if (offset === 2 && isSheetDrawing(parent, connector ? 'nvCxnSpPr' : 'nvSpPr') && isSheetDrawing(tag, 'cNvPr')) {
          if (shape.selected) {
            shape.record.name = attr(tag, 'name');
            const id = endpoint(attr(tag, 'id'), undefined)?.id;
            if (id) shape.record.shapeId = id;
            if (id && connector) connector.sourceObject = 'shape-' + id;
          }
          if (enabled(tag, 'hidden')) shape.record.hidden = true;
        } else if (offset === 2 && isSheetDrawing(parent, 'nvSpPr') && isSheetDrawing(tag, 'cNvSpPr')) {
          shape.textBox = enabled(tag, 'txBox');
        } else if (isDrawing(tag, 'blipFill') || (offset === 2 && isSheetDrawing(parent, 'spPr')
          && (isDrawing(tag, 'custGeom') || (isDrawing(tag, 'prstGeom') && !(shape.textBox && attr(tag, 'prst') === 'rect'))))) {
          partial = true;
          if (isDrawing(tag, 'prstGeom')) shape.record.geometry = attr(tag, 'prst');
        } else if (offset === 2 && isSheetDrawing(parent, 'txBody') && isDrawing(tag, 'p')) {
          shape.paragraph = { parts: [], chars: 0 };
          if (shape.selected) shape.bytes += 3;
        } else if (shape.selected && shape.paragraph && offset === 3 && isDrawing(tag, 'br')) appendText('\n');
        else if (shape.paragraph && offset === 4 && isDrawing(tag, 't') && (isDrawing(parent, 'r') || isDrawing(parent, 'fld'))) {
          shape.textDepth = depth;
        }
      }
    },
    text(value) {
      if (skipDepth !== undefined) return;
      const frame = mcFrames.at(-1);
      if (frame && (rawDepth === frame.depth || rawDepth === frame.activeBranchDepth)) return;
      if (shape?.textDepth === stack.length && value) {
        if (!shape.hasText && value.trim()) shape.hasText = true;
        if (shape.selected) appendText(value);
      }
      else if (coordinate && stack.length === 4) coordinate.text += value;
    },
    close() {
      const closingRaw = rawDepth--;
      nsStack.pop();
      if (skipDepth !== undefined) {
        if (closingRaw === skipDepth) skipDepth = undefined;
        return;
      }
      const frame = mcFrames.at(-1);
      if (frame) {
        if (closingRaw === frame.activeBranchDepth) {
          frame.activeBranchDepth = undefined;
          return;
        }
        if (closingRaw === frame.depth) {
          mcFrames.pop();
          if (!frame.chosen) partial = true;
          return;
        }
      }
      const depth = stack.length;
      if (depth === graphicChart?.depth && graphicChart.record.hidden || depth === picture?.depth && picture.record.hidden
        || depth === shape?.depth && shape.record.hidden || depth === groups.at(-1)?.depth && groups.at(-1)?.hidden) hidden++;
      if (graphicChart && depth === graphicChart.depth) {
        if (graphicChart.chartId) {
          charts.push(graphicChart);
        } else if (graphicChart.diagramId) {
          diagrams.push(graphicChart);
        } else {
          partial = true;
        }
        graphicChart = undefined;
      } else if (picture && depth === picture.depth) {
        if (picture.embedId && (picture.record.range || picture.record.anchor === 'absolute')) pictureAnchors = true;
        else partial = true;
        if (picture.selected) {
          artifactBytes += Buffer.byteLength(JSON.stringify(picture.record)) + 1;
          if (artifactBytes > budget.remaining('artifactBytes')) xlsxTooLarge('Worksheet drawing metadata exceeds its artifact budget.');
        }
        pictures.push(picture);
        picture = undefined;
      } else if (shape && depth === shape.depth) {
        if (shape.hasText) interpreted = true;
        else partial = true;
        if (shape.selected && (shape.hasText || shape.record.shapeId || shape.record.connector)) {
          artifactBytes += Buffer.byteLength(JSON.stringify(shape.record)) + 1;
          if (artifactBytes > budget.remaining('artifactBytes')) xlsxTooLarge('Worksheet drawing text exceeds its artifact budget.');
          textShapes.push(shape.record);
        }
        shape = undefined;
      } else if (shape?.paragraph && depth === shape.depth + 2) {
        if (shape.selected) shape.record.paragraphs.push(shape.paragraph.parts.join(''));
        shape.paragraph = undefined;
      } else if (shape?.textDepth === depth) shape.textDepth = undefined;
      else if (coordinate && depth === 4) {
        const value = drawingCoordinate(coordinate.text);
        const { axis, target } = coordinate;
        if (axis === 'colOff' || axis === 'rowOff') {
          if (Number.isSafeInteger(value)) target[axis] = value;
        } else if (value >= 0 && value < COORDINATE_LIMITS[axis]) target[axis] = value + 1;
        coordinate = undefined;
      } else if (depth === 2) anchor = undefined;
      if (groups.at(-1)?.depth === depth) groups.pop();
      stack.pop();
    },
  }, signal);
  const needsRels = used.size > 0 || archive.has(relationshipPart(part));
  const drawingRels = needsRels
    ? await readRelationships(archive, part, budget, signal).catch(error => {
      if (error instanceof DocumentError && error.code === 'DOCUMENT_CORRUPT') return undefined;
      throw error;
    })
    : undefined;
  const pictureRecords: WorksheetDrawingPicture[] = [];
  for (const item of pictures) {
    if (item.embedId && drawingRels) {
      const rel = drawingRels.get(item.embedId);
      if (rel?.part && relationshipKind(rel) === 'image') {
        drawingOptions?.figures?.number(rel.part);
        if (!item.selected) continue;
        item.record.target = rel.part;
        artifactBytes += Buffer.byteLength(JSON.stringify(rel.part)) + 12;
        if (artifactBytes > budget.remaining('artifactBytes')) xlsxTooLarge('Worksheet drawing metadata exceeds its artifact budget.');
      }
    }
    if (item.selected) pictureRecords.push(item.record);
  }
  const chartRecords: WorksheetDrawingChart[] = [];
  let chartInterpreted = false;
  for (const item of charts) {
    if (!item.selected) continue;
    const rel = item.chartId && drawingRels ? drawingRels.get(item.chartId) : undefined;
    const chartPart = rel?.part && (relationshipKind(rel) === 'chart' || rel.type.endsWith('/chartEx'))
      ? archive.physicalName(rel.part) : undefined;
    if (!chartPart) {
      partial = true;
      continue;
    }
    item.record.target = chartPart;
    let extracted = false;
    try {
      const root = await readPartTree(archive, chartPart, budget, 100_000);
      if (!root) xlsxCorrupt('Invalid worksheet drawing XML.');
      const title = ooxmlChartTitle(root, undefined, drawingOptions?.chart?.resolveFormula);
      if (title) item.record.title = title;
      const data = ooxmlChartData(root, drawingOptions?.chart);
      if (data) {
        item.record.columns = data.columns;
        item.record.rows = data.rows;
        item.record.chartTypes = data.chartTypes;
        if (data.grouping) item.record.grouping = data.grouping;
        if (data.analysis) item.record.analysis = data.analysis;
        if (data.axes?.length) item.record.axes = data.axes;
        if (data.valueSource) item.record.valueSource = data.valueSource;
        if (data.formulas?.length) item.record.formulas = data.formulas;
        extracted = true;
      } else {
        const formulas = collectOoxmlChartFormulas(root);
        if (formulas.length) item.record.formulas = formulas;
      }
    } catch (error) {
      if (!(error instanceof DocumentError) || error.code !== 'DOCUMENT_CORRUPT') throw error;
    }
    if (extracted) chartInterpreted = true;
    else partial = true;
    artifactBytes += Buffer.byteLength(JSON.stringify(item.record)) + 1;
    if (artifactBytes > budget.remaining('artifactBytes')) xlsxTooLarge('Worksheet chart data exceeds its artifact budget.');
    chartRecords.push(item.record);
  }
  const diagramRecords: WorksheetDrawingDiagram[] = [];
  let diagramInterpreted = false;
  for (const item of diagrams) {
    if (!item.selected) continue;
    const rel = item.diagramId && drawingRels ? drawingRels.get(item.diagramId) : undefined;
    const diagramPart = rel?.part && relationshipKind(rel) === 'diagramData'
      ? archive.physicalName(rel.part) : undefined;
    if (!diagramPart) {
      partial = true;
      continue;
    }
    const diagRecord: WorksheetDrawingDiagram = { ...item.record, target: diagramPart };
    let extracted = false;
    try {
      const root = await readPartTree(archive, diagramPart, budget, 100_000);
      if (!root) xlsxCorrupt('Invalid worksheet diagram XML.');
      let outline = ooxmlDiagramOutline(root, undefined, drawingOptions?.diagram);
      let companionDrawingPart: string | undefined;
      try {
        const related = diagramCompanion(root, await readRelationships(archive, diagramPart, budget, signal), drawingRels);
        if (related?.part) companionDrawingPart = archive.physicalName(related.part);
      } catch (error) {
        if (!(error instanceof DocumentError) || error.code !== 'DOCUMENT_CORRUPT') throw error;
        partial = true;
      }
      if (companionDrawingPart) {
        const drawingRoot = await readPartTree(archive, companionDrawingPart, budget, 100_000);
        if (!drawingRoot) partial = true;
        else outline = enrichOoxmlDiagramWithDrawing(outline, drawingRoot, undefined, drawingOptions?.diagram) ?? outline;
      }
      if (outline.points.length) {
        Object.assign(diagRecord, outline);
        extracted = true;
      }
    } catch (error) {
      if (!(error instanceof DocumentError) || error.code !== 'DOCUMENT_CORRUPT') throw error;
    }
    if (extracted) diagramInterpreted = true;
    else partial = true;
    artifactBytes += Buffer.byteLength(JSON.stringify(diagRecord)) + 1;
    if (artifactBytes > budget.remaining('artifactBytes')) xlsxTooLarge('Worksheet diagram data exceeds its artifact budget.');
    diagramRecords.push(diagRecord);
  }
  const inventory = { kinds, ranges, hidden, outsideSelection,
    relationships: relationshipEvidence(drawingRels?.values() ?? [], used, path => archive.has(path)) };
  artifactBytes += Buffer.byteLength(JSON.stringify(inventory));
  const empty = !hasChildren && !partial && !interpreted && !chartInterpreted && !diagramInterpreted && !pictureAnchors;
  return {
    empty,
    interpreted: interpreted || diagramInterpreted || textShapes.some(item => !!item.connector),
    chartInterpreted,
    pictureAnchors,
    partial,
    artifactBytes,
    drawing: {
      part, inventory,
      textShapes,
      ...(pictureRecords.length ? { pictures: pictureRecords } : {}),
      ...(chartRecords.length ? { charts: chartRecords } : {}),
      ...(diagramRecords.length ? { diagrams: diagramRecords } : {}),
    },
  };
}

export async function readWorksheetDrawingText(archive: XlsxZip, relationships: ReadonlyMap<string, XlsxRelationship>,
  objects: readonly WorksheetObject[], range: Rectangle | undefined, budget: WorkbookBudget, signal?: AbortSignal,
  drawingOptions?: WorksheetDrawingOptions): Promise<void> {
  for (const object of objects) {
    if (object.type !== 'drawing' || !object.relationship) continue;
    const relation = relationships.get(object.relationship);
    if (!relation?.part || relationshipKind(relation) !== 'drawing') continue;
    const part = archive.physicalName(relation.part);
    if (!part) continue;
    try {
      const { empty, interpreted, chartInterpreted, pictureAnchors, partial, artifactBytes, drawing } = await readDrawing(
        archive, part, range, budget, signal, drawingOptions,
      );
      if (empty) object.coverage = 'empty';
      else if (chartInterpreted || drawing.charts?.length) {
        object.coverage = partial ? 'partial-drawing' : interpreted || pictureAnchors ? 'drawing-content' : 'chart-data';
      } else if (pictureAnchors) {
        object.coverage = partial ? 'partial-drawing' : interpreted ? 'shape-text-and-picture-anchors' : 'picture-anchors';
      } else {
        object.coverage = interpreted ? (partial ? 'partial-shape-text' : 'shape-text') : 'not-interpreted';
      }
      object.drawing = drawing;
      budget.add('artifactBytes', artifactBytes + Buffer.byteLength(part) + 64);
    } catch (error) {
      if (!(error instanceof DocumentError) || error.code !== 'DOCUMENT_CORRUPT') throw error;
    }
  }
}

export async function verifyLegacyCommentDrawings(
  archive: XlsxZip,
  relationships: ReadonlyMap<string, XlsxRelationship>,
  objects: readonly WorksheetObject[],
  commentAddresses: ReadonlySet<string>,
  range: Rectangle | undefined,
  budget: WorkbookBudget,
  signal?: AbortSignal,
): Promise<void> {
  if (!commentAddresses.size && !range) return;
  for (const object of objects) {
    if (object.type !== 'legacyDrawing' || !object.relationship) continue;
    const relation = relationships.get(object.relationship);
    if (!relation?.part) continue;
    if (relationshipKind(relation) !== 'vmlDrawing') continue;
    const part = archive.physicalName(relation.part);
    if (!part) continue;
    try {
      let shapeCount = 0;
      let valid = true;
      let inShape = false;
      let shapeIsNote = false;
      let shapeRow: number | undefined;
      let shapeCol: number | undefined;
      let capture: 'row' | 'col' | undefined;
      let captureText = '';
      const stack: XlsxXmlTag[] = [];
      await readOfficeXml(archive, part, budget, {
        open(tag) {
          const parent = stack.at(-1);
          stack.push(tag);
          if (stack.length === 2 && tag.uri === VML && !['shape', 'shapetype'].includes(tag.local)) valid = false;
          if (tag.uri === VML && tag.local === 'shape') {
            if (inShape) valid = false;
            shapeCount++;
            inShape = true;
            shapeIsNote = false;
            shapeRow = undefined;
            shapeCol = undefined;
          } else if (inShape && tag.uri === VML && (tag.local === 'image' || tag.local === 'imagedata' && hasVmlImageSource(tag))) {
            valid = false;
          } else if (inShape && parent?.uri === VML && parent.local === 'shape' && tag.uri === EXCEL_VML && tag.local === 'ClientData') {
            if (!shapeIsNote && attr(tag, 'ObjectType') === 'Note') shapeIsNote = true;
            else valid = false;
          } else if (inShape && shapeIsNote && parent?.uri === EXCEL_VML && parent.local === 'ClientData'
            && tag.uri === EXCEL_VML && (tag.local === 'Row' || tag.local === 'Column')) {
            capture = tag.local === 'Row' ? 'row' : 'col';
            captureText = '';
          }
        },
        text(value) {
          if (capture) captureText += value;
        },
        close() {
          const tag = stack.pop();
          if (capture && tag?.uri === EXCEL_VML && (tag.local === 'Row' || tag.local === 'Column')) {
            const parsed = /^\d+$/.test(captureText.trim()) ? Number(captureText.trim()) : NaN;
            if (capture === 'row' && shapeRow === undefined && Number.isSafeInteger(parsed)) shapeRow = parsed;
            else if (capture === 'col' && shapeCol === undefined && Number.isSafeInteger(parsed)) shapeCol = parsed;
            else valid = false;
            capture = undefined;
            captureText = '';
          } else if (tag?.uri === VML && tag.local === 'shape' && inShape) {
            if (!shapeIsNote) valid = false;
            else if (shapeRow !== undefined && shapeCol !== undefined && shapeRow >= 0 && shapeCol >= 0 && shapeCol < COORDINATE_LIMITS.col && shapeRow < COORDINATE_LIMITS.row) {
              const row1 = shapeRow + 1, col1 = shapeCol + 1;
              const inRange = !range || (row1 >= range.firstRow && row1 <= range.lastRow && col1 >= range.firstCol && col1 <= range.lastCol);
              if (inRange && !commentAddresses.has(`${columnName(col1)}${row1}`)) valid = false;
            } else {
              valid = false;
            }
            inShape = false;
          }
        },
      }, signal);
      if (valid && shapeCount > 0) object.coverage = 'interpreted-via-comments';
    } catch (error) {
      if (!(error instanceof DocumentError) || error.code !== 'DOCUMENT_CORRUPT') throw error;
    }
  }
}
