export type PptxBox = import('../office/office-reading-order.js').OfficeBox;

export interface PptxOverlayShape {
  sourceObject: string;
  bounds: PptxBox;
  geometry: string;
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
  visualOverlays?: PptxOverlayShape[];
  overlappingTables?: { ordinal: number; sourceObject: string; position: 'above' | 'below' }[];
}
