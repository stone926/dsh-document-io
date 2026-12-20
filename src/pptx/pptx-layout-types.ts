export type PptxBox = import('../office/office-reading-order.js').OfficeBox;

export interface SlideInk {
  part: string;
  relationship: string;
  traces: number;
  transform?: ReturnType<typeof import('../office/ink.js').inkTransform>;
  maskPen?: string;
}
export interface InkLayer {
  traces: number;
  members: number[]; // slide-local source picture ordinals, in paint order
  background?: number;
}
export interface InkPlacement {
  box: PptxBox;
  pictureIndex: number;
  maskPen?: string;
}

export interface SlideOutline {
  id: number;
  box: PptxBox;
  geometry: string;
  name: string;
  over?: { id: number; position: string; figure?: number };
  around?: number[];
  /** The picture's own stroke belongs to its placement, even when the
   * visible picture represents an embedded formula. */
  pictureFrame?: true;
}

export interface PptxOverlayShape {
  sourceObject: string;
  bounds: PptxBox;
  geometry: string;
  outline?: import('../office/outline-reading.js').OutlineLabel;
  startShape?: number;
  endShape?: number;
  headArrow?: true;
  tailArrow?: true;
  flipH?: true;
  flipV?: true;
  rotation?: number;
}

export type PptxDiagramConnection = import('../office/shape-graph.js').ShapeEdge;

export interface PptxTableLayers {
  alternatePicture?: string;
  overlappingTables?: { ordinal: number; sourceObject: string; position: 'above' | 'below' }[];
}
