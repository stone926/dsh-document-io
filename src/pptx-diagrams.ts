import { ooxmlDiagramOutline, ooxmlDiagramRelationship, type OoxmlDiagramPoint } from './ooxml-diagrams.js';
import { paragraphText } from './pptx-text.js';
import type { XmlNode } from './word-xml.js';

export function diagramRelationship(frame: XmlNode): string | undefined {
  return ooxmlDiagramRelationship(frame);
}

export function diagramOutline(root: XmlNode): { points: OoxmlDiagramPoint[]; truncated: boolean } {
  return ooxmlDiagramOutline(root, paragraph => paragraphText(paragraph));
}
