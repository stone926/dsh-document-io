export type PptxBox = readonly [left: number, top: number, right: number, bottom: number];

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

export interface PptxDiagramConnection {
  sourceObject: string;
  fromShape: number;
  toShape: number;
  from: string;
  to: string;
  relation: '->' | '<-' | '<->' | '--';
  label?: string;
  inferred?: true;
}

export interface PptxTableLayers {
  visualOverlays?: PptxOverlayShape[];
  overlappingTables?: { ordinal: number; sourceObject: string; position: 'above' | 'below' }[];
}
