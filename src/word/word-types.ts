import type { LineBlock, GridOptions } from '../grid-types.js';
import type { PublishedResource, ResourceAlert, ResourceReference, TextResource } from '../resource-types.js';
import type { StaticImageBackend } from '../office/office-static-image.js';
import type { OfficeImageCrop } from '../office/office-image-crop.js';
import type { ImageMediaType } from '../image/image-delivery.js';
import type { DocDiagram } from '../doc/doc-drawing-geometry.js';

export interface VectorLayout extends DocDiagram { partial?: true }

export interface WordObject {
  sourceId: string; kind: string; storyId: string; parentId: string | null; route: string;
  locator: Record<string, unknown>; childIds: string[]; attributes: Record<string, unknown>;
  representationIds: string[]; issueIds: string[]; [key: string]: unknown;
}
export interface WordStory {
  id: string; route: string; kind: string; rootIds: string[];
  attributes?: Record<string, unknown>; [key: string]: unknown;
}
export interface WordRepresentation {
  id: string; ownerId?: string; sourceId?: string; role?: string; kind?: string;
  execution?: string; status?: string; admission: string; correctness?: string;
  text?: string; latex?: string; artifactRef?: string; issueIds?: string[];
  artifact?: Record<string, unknown>; [key: string]: unknown;
}
export interface WordIssue {
  id: string; sourceId?: string; ownerId?: string; code: string; severity?: string;
  message: string; knownLoss?: boolean; [key: string]: unknown;
}
export interface WordGraph {
  media?: import('../image/media-containers.js').MediaPart[];
  objects: WordObject[]; stories: WordStory[];
  representations: WordRepresentation[]; issues: WordIssue[];
  source?: Record<string, unknown>; inventory?: unknown; coverage?: Record<string, unknown>;
  [key: string]: unknown;
}
export interface WordMetadataHead {
  source?: Record<string, unknown>; normalization?: unknown;
  stories: readonly { rootIds: readonly unknown[]; [key: string]: unknown }[];
}
export interface WordSourceSpan {
  sourceId: string; locator: Record<string, unknown>; route: string;
  startLine: number; endLine: number; startChar?: number; endChar?: number;
  precision: 'unicode-scalar' | 'block'; generated?: boolean;
}
export type WordEvidenceRoute = 'meta/ir.json' | 'meta/source-map.json';

export interface WordSourceMap {
  projection: string; characterUnit: 'unicode-scalar';
  spans: WordSourceSpan[];
  sources: { sourceId: string; route: string; locator: Record<string, unknown>; disposition: string;
    semantics?: { styleId?: string; headingLevel?: number; listLevel?: number; numbering?: Record<string, unknown> } }[];
  generated: { startLine: number; endLine: number; reason: string }[];
}
export interface WordEmbeddedDocumentInfo {
  format: import('../office/embedded-office-artifacts.js').EmbeddedOfficeFormat;
  part: string;
  sha256: string;
  bytes: number;
  wrapper?: string;
  originalFilename?: string;
  documentTitle?: string;
  hostTitle?: string;
  sheetNames?: string[];
  semanticName: string;
}

export interface WordBoundEmbeddedDocument extends WordEmbeddedDocumentInfo {
  drawingSign?: { symbol: string; part: string };
  uri: string;
  ordinal: number;
  previewRoute?: string;
}

export interface WordProjectionOptions {
  uri: (route: string) => string;
  lineWidth?: number; maxLines?: number; maxOutputBytes?: number; maxObjects?: number;
  maxTableRowBytes?: number;
  review?: boolean; grid?: GridOptions;
  resources?: [string, PublishedResource][];
  sourceXml?: ReadonlyMap<string, string>;
  embeddedDocuments?: ReadonlyMap<string, WordBoundEmbeddedDocument>;
}
export interface WordPictureTransform {
  crop?: OfficeImageCrop;
  fillRect?: OfficeImageCrop;
}
export interface WordPreviewPlan extends WordPictureTransform {
  part?: string;
  field?: string;
  backend: StaticImageBackend;
  bytes: number; sha256: string;
  originalMediaType?: ImageMediaType;
}
export interface WordProjection extends TextResource {
  blocks: LineBlock[]; references: ResourceReference[]; alerts: ResourceAlert[];
  resources: [string, PublishedResource][]; sourceMap: WordSourceMap;
  coverage: Record<string, unknown>; materializeOwnerIds: string[];
  raw: WordGraph; html: string; markdown: string;
}
export interface WordPortableProjection {
  text: string; html: string; markdown: string; raw: WordGraph;
  references: ResourceReference[]; alerts: ResourceAlert[]; sourceMap: WordSourceMap;
}
