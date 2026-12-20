import type { SlideProse, TableCell, TableIR } from '../grid-types.js';
import type { PptxFragmentContainer } from './pptx-xml-fragments.js';
import type { XmlNode } from '../word/word-xml.js';
import type { PptxBox, PptxOverlayShape, PptxTableLayers } from './pptx-layout-types.js';

export type { PptxBox, PptxDiagramConnection, PptxOverlayShape } from './pptx-layout-types.js';

export type PptxTransformMatrix = readonly [number, number, number, number, number, number];

export interface PptxShapeTransform {
  matrix: PptxTransformMatrix;
  width: number;
  height: number;
  rotation: number;
}

export interface PptxShapeNode {
  element: XmlNode;
  shapeId: number;
  box: PptxBox | null;
  gridTrusted: boolean;
  isGroup: boolean;
  children: PptxShapeNode[];
  transform?: PptxShapeTransform;
  hidden?: true;
  inheritedHidden?: true;
  shapeName?: string;
}

export interface PptxBounds {
  l: number;
  t: number;
  r: number;
  b: number;
  coord_origin: 'TOPLEFT';
}

export interface PptxProvenance {
  formulaLine?: string[];
  page_no: number;
  bbox?: PptxBounds;
  [key: string]: unknown;
}

export interface PptxXmlFragmentEvidence {
  part: string; nodePath: number[]; relationshipId?: string; sha256?: string; container?: PptxFragmentContainer; chartSheet?: string;
}

export function pptxProvenance(page: number, box?: PptxBox | null): PptxProvenance {
  return { page_no: page, ...(box && { bbox: { l: box[0], t: box[1], r: box[2], b: box[3], coord_origin: 'TOPLEFT' } }) };
}

export type PptxHiddenReason = 'shape-hidden' | 'group-hidden' | 'occluded';

export interface PptxText {
  self_ref: string;
  label: 'title' | 'paragraph' | 'list_item' | 'text' | 'comment' | 'object_marker';
  content_layer: 'body' | 'notes' | 'furniture' | 'hidden';
  text: string;
  prov: PptxProvenance[];
  sourceObject?: string;
  /** The visible shape owning a payload with a separate source location. */
  placedShape?: string;
  generated?: boolean;
  slideDetail?: import('../grid-types.js').SlideDetail;
  diagramMembers?: number[];
  diagram?: 'connections' | 'connection-note' | 'outline';
  visualDetail?: true;
  previewText?: true;
  marker?: string;
  depth?: number;
  furniture?: Record<string, unknown>;
  author?: string;
  created?: string;
  formulaColumnRows?: string[];
  prose?: SlideProse;
  xmlFragment?: PptxXmlFragmentEvidence;
  occluded?: true;
  partlyOccluded?: true;
  hiddenReason?: PptxHiddenReason;
  shapeName?: string;
  readingText?: string;
  accentColors?: (string | undefined)[];
  highlights?: import('../office/office-highlights.js').TextHighlight[];
  alignedColumns?: import('../grid-types.js').AlignedColumns;
  positionedOverText?: string;
  media?: Omit<import('../office/object-caption.js').CaptionedMedia, 'unavailable'> & {
    name?: string;
    target?: string;
    previewPicture?: string;
    sourcePart?: string;
    unavailable?: import('../image/media-containers.js').MediaPart['unavailable'];
  };
}

export interface PptxPicture {
  previewName?: import('../office/object-caption.js').PreviewName;
  previewLabels?: { part: string; lines: string[]; textOffsets: number[]; strokeOffsets?: number[] };
  self_ref: string;
  label: 'picture';
  content_layer: 'body' | 'hidden';
  prov: PptxProvenance[];
  sourceObject: string;
  sourceOrdinal?: number;
  description?: string;
  title?: string;
  plainPlacement?: true;
  sourceImage?: Record<string, unknown>;
  modelPreview?: string;
  ink?: import('./pptx-layout-types.js').SlideInk;
  inkLayer?: import('./pptx-layout-types.js').InkLayer;
  equationPreview?: 'complete' | 'partial' | 'text';
  hiddenReason?: PptxHiddenReason;
  shapeName?: string;
}

export interface PptxTableCell extends TableCell {
  row_span: number;
  col_span: number;
  start_row_offset_idx: number;
  end_row_offset_idx: number;
  start_col_offset_idx: number;
  end_col_offset_idx: number;
  rawText: string;
  column_header: boolean;
  row_header: boolean;
  row_section: boolean;
  fillable?: boolean;
  textSource?: string;
  textSources?: string[];
  formulaRow?: number;
}

export interface PptxTable extends TableIR, PptxTableLayers {
  self_ref?: string;
  label: 'table';
  content_layer: 'body';
  prov: PptxProvenance[];
  data: { num_rows: number; num_cols: number; table_cells: PptxTableCell[] };
  sourceObject: string;
  sourceOrdinal?: number;
  relatedPart?: string;
  xmlFragment?: PptxXmlFragmentEvidence;
  embeddedWord?: { relationshipId?: string; sourceObject: string; fragment?: true; partial?: true };
  columnWidths?: number[];
  rowHeights?: number[];
  geometryTrusted?: boolean;
  labelSources?: string[];
  formulaSources?: string[];
  labelCells?: number;
  firstRowStyle?: true;
}

export interface PptxLayoutBrace {
  kind: 'brace' | 'bracket';
  shapeId: number;
  box: PptxBox;
  openRight: boolean;
  tip: number;
}

export interface PptxPage {
  layoutBraces?: PptxLayoutBrace[];
  outlines?: import('./pptx-layout-types.js').SlideOutline[];
  media?: import('../image/media-containers.js').MediaPart[];
  links?: string[];
  page_no: number;
  size?: { width: number; height: number };
  sourcePart: string;
  sourceSlide: number;
  hidden?: true;
  diagramShapes?: PptxOverlayShape[];
  inventory?: import('../office/object-coverage.js').SlideInventory;
  timing?: import('./pptx-timing.js').SlideTiming;
  shapeGraph?: import('../office/shape-graph.js').ShapeGraph;
}

export interface PptxSection {
  name: string;
  slides: number[];
}

export interface PptxStructure {
  pages: Record<string, PptxPage>;
  sections?: PptxSection[];
  texts: PptxText[];
  tables: PptxTable[];
  pictures: PptxPicture[];
}

export type PptxItem = PptxText | PptxTable | PptxPicture;
