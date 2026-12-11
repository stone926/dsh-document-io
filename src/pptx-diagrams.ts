import { ooxmlDiagramOutline, ooxmlDiagramRelationship, type OoxmlDiagramOptions, type OoxmlDiagramOutline } from './ooxml-diagrams.js';
import { paragraphText } from './pptx-text.js';
import type { XmlNode } from './word-xml.js';

export function diagramRelationship(frame: XmlNode): string | undefined {
  return ooxmlDiagramRelationship(frame);
}

export function diagramOutline(root: XmlNode, options?: OoxmlDiagramOptions): OoxmlDiagramOutline {
  return ooxmlDiagramOutline(root, paragraph => paragraphText(paragraph), options);
}
