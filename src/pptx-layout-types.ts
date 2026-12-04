export type PptxBox = readonly [left: number, top: number, right: number, bottom: number];

export interface PptxOverlayShape {
  sourceObject: string;
  bounds: PptxBox;
  geometry: string;
  startShape?: number;
  endShape?: number;
}

export interface PptxTableLayers {
  visualOverlays?: PptxOverlayShape[];
  overlappingTables?: { ordinal: number; sourceObject: string; position: 'above' | 'below' }[];
}
