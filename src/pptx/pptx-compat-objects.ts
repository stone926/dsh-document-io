import { drawingCoordinate, groupTransform } from './pptx-geometry.js';
import { pptxRelationshipKind, type PptxPackage } from './pptx-package.js';
import { isEquationProgram, type BoundPptxXmlFragment, type OleMathResult } from './pptx-ole-math.js';
import { A, MC, P, R, child, children, descendants, get, isNamespace, isXml, qattr, xmlInteger } from './pptx-xml.js';
import { appendNode, attached, cloneNode, createNode, replaceNode, xmlText } from './pptx-compat-tree.js';
import { XmlNode } from '../word/word-xml.js';
import type { XlsxRelationship } from '../xlsx/xlsx-opc.js';

const OBJECT_MARKER_URI = 'urn:dsh-document-io:generated-object-marker';
const GROUP_PROPERTIES = new Set(['nvGrpSpPr', 'grpSpPr', 'extLst']);

export type PreviewAvailability = (relationshipId: string) => Promise<boolean>;
export type OleDisposition = 'preview-picture' | 'fallback-picture' | 'decoded-text' | 'empty-equation' | 'xml-fragment' | 'text-marker' | 'not-shown-marker';
export interface OleEntry {
  ordinal: number; frame: XmlNode; data: XmlNode; program: string; wrapped: boolean;
  object?: XmlNode; replacement?: XmlNode; disposition?: OleDisposition; previewRelationshipId?: string;
  math?: OleMathResult;
}
export interface PptxEmbeddedBinding {
  sourceId: string;
  relationshipId: string;
  program: string;
  equation: boolean;
  icon?: true;
  formulaFragment?: BoundPptxXmlFragment;
}

export function embeddedOleTarget(pkg: PptxPackage, relationship: XlsxRelationship | undefined): string | undefined {
  const kind = relationship && pptxRelationshipKind(relationship);
  if ((kind === 'package' || kind === 'oleObject') && !relationship!.target.includes('#')) return pkg.target(relationship);
}

export async function fallbackImagesAvailable(branch: XmlNode, available: PreviewAvailability): Promise<boolean> {
  let found = false;
  for (const image of descendants(branch, A, 'blip')) {
    found = true;
    const id = qattr(image, R, 'embed');
    if (!id || !await available(id)) return false;
  }
  return found;
}

function soleGroupWrapper(frame: XmlNode): { groups: XmlNode[]; alternate?: XmlNode; fallback?: XmlNode } {
  const groups: XmlNode[] = [];
  let outer = frame;
  for (let parent = outer.parent; isXml(parent, P, 'grpSp'); parent = outer.parent) {
    const content = parent.children.filter(node => !isNamespace(node.ns, P) || !GROUP_PROPERTIES.has(node.local));
    if (content.length !== 1 || content[0] !== outer) break;
    groups.push(parent);
    outer = parent;
  }
  const choice = outer.parent, alternate = choice?.parent;
  return isXml(alternate, MC, 'AlternateContent') && alternate.parent && child(alternate, MC, 'Choice') === choice
    && choice!.children.length === 1 ? { groups, alternate, fallback: child(alternate, MC, 'Fallback') } : { groups };
}

function pictureRelationship(picture: XmlNode): string | undefined {
  return qattr(child(child(picture, P, 'blipFill'), A, 'blip'), R, 'embed');
}

function previewPicture(node: XmlNode): XmlNode | undefined {
  for (const picture of descendants(node, P, 'pic')) {
    if (pictureRelationship(picture) && child(child(picture, P, 'nvPicPr'), P, 'cNvPr')) return picture;
  }
  return undefined;
}

function embeddedPreview(entry: OleEntry): XmlNode | undefined {
  const { object, data } = entry;
  if (!object) return previewPicture(data);
  const own = previewPicture(object);
  if (own) return own;
  const relationshipId = qattr(object, R, 'id');
  if (!relationshipId) return;
  for (let branch = object.parent; branch && branch !== data; branch = branch.parent) {
    if (!isXml(branch, MC, 'Choice') || !isXml(branch.parent, MC, 'AlternateContent')) continue;
    const fallback = child(branch.parent, MC, 'Fallback');
    const alternate = fallback && selectedOleObject(fallback);
    if (alternate && qattr(alternate, R, 'id') === relationshipId && oleDisplayMode(alternate) === oleDisplayMode(object)) {
      const picture = previewPicture(alternate);
      if (picture) return picture;
    }
  }
}

function withAttributes(source: XmlNode, parent: XmlNode, attrs: Record<string, string>): XmlNode {
  const values = source.attrs.slice();
  for (const [key, value] of Object.entries(attrs)) {
    let at = 0;
    while (at < values.length && values[at] !== key) at += 2;
    values[at] = key;
    values[at + 1] = value;
  }
  const result = new XmlNode(source.ns, source.local, source.qname, values, source.declared, source.scope, parent, source.index);
  result.text = source.text;
  result.tail = source.tail;
  result.children = source.children.map(child => cloneNode(child, result));
  return result;
}

function roundEven(value: number): number {
  const low = Math.floor(value);
  return value - low === 0.5 && low % 2 === 0 ? low : Math.round(value);
}

function mappedTransform(source: XmlNode | undefined, parent: XmlNode, groups: readonly XmlNode[] = []): XmlNode | undefined {
  if (!source) return undefined;
  const offset = child(source, A, 'off'), extent = child(source, A, 'ext');
  let x = drawingCoordinate(get(offset, 'x')), y = drawingCoordinate(get(offset, 'y'));
  let width = xmlInteger(get(extent, 'cx')), height = xmlInteger(get(extent, 'cy'));
  if (x === undefined || y === undefined || width === undefined || height === undefined || width < 0 || height < 0) return undefined;
  for (const group of groups) {
    const mapping = groupTransform(group);
    if (!mapping) return undefined;
    const [sx, sy, tx, ty] = mapping;
    x = tx + sx * x;
    y = ty + sy * y;
    width *= sx;
    height *= sy;
  }
  if (![x, y, width, height].every(Number.isFinite)) return undefined;
  const transform = createNode(parent, A, 'xfrm');
  const node = new XmlNode(transform.ns, transform.local, transform.qname, source.attrs, transform.declared, transform.scope, parent, 0);
  node.text = source.text;
  node.children = source.children.map(child => {
    if (groups.length && child === offset) return withAttributes(child, node, { x: String(roundEven(x!)), y: String(roundEven(y!)) });
    if (groups.length && child === extent) return withAttributes(child, node, { cx: String(roundEven(width!)), cy: String(roundEven(height!)) });
    return cloneNode(child, node);
  });
  return node;
}

function frameIdentity(frame: XmlNode): Record<string, string> {
  const source = child(child(frame, P, 'nvGraphicFramePr'), P, 'cNvPr');
  return { id: get(source, 'id') ?? '0', name: get(source, 'name') ?? '' };
}

function pictureReplacement(frame: XmlNode, preview: XmlNode, container: XmlNode, groups: readonly XmlNode[] = []): XmlNode {
  const picture = cloneNode(preview, frame.parent);
  const nv = child(picture, P, 'nvPicPr')!, identity = child(nv, P, 'cNvPr')!;
  replaceNode(identity, [withAttributes(identity, nv, frameIdentity(frame))], true);
  const properties = child(picture, P, 'spPr') ?? appendNode(picture, P, 'spPr');
  const own = child(properties, A, 'xfrm');
  let transform = mappedTransform(child(frame, P, 'xfrm'), properties, groups);
  if (!transform) {
    const enclosing: XmlNode[] = [];
    for (let parent = preview.parent; parent && parent !== container; parent = parent.parent) {
      if (isXml(parent, P, 'grpSp')) enclosing.push(parent);
    }
    if (enclosing.length) transform = mappedTransform(own, properties, enclosing);
  }
  if (transform) properties.children = [transform, ...properties.children.filter(child => child !== own)];
  return picture;
}

function markerShape(frame: XmlNode, text: string): XmlNode {
  const shape = createNode(frame.parent!, P, 'sp', {}, frame.index);
  const nonvisual = appendNode(shape, P, 'nvSpPr');
  appendNode(nonvisual, P, 'cNvPr', frameIdentity(frame));
  appendNode(nonvisual, P, 'cNvSpPr', { txBox: '1' });
  const extensions = appendNode(appendNode(nonvisual, P, 'nvPr'), P, 'extLst');
  appendNode(extensions, P, 'ext', { uri: OBJECT_MARKER_URI });
  const properties = appendNode(shape, P, 'spPr');
  const transform = mappedTransform(child(frame, P, 'xfrm'), properties);
  if (transform) properties.children = [transform];
  appendNode(appendNode(properties, A, 'prstGeom', { prst: 'rect' }), A, 'avLst');
  const body = appendNode(shape, P, 'txBody');
  appendNode(body, A, 'bodyPr');
  appendNode(body, A, 'lstStyle');
  const paragraph = appendNode(body, A, 'p');
  appendNode(appendNode(paragraph, A, 'pPr'), A, 'buNone');
  appendNode(appendNode(paragraph, A, 'r'), A, 't').text = text;
  return shape;
}

export function isObjectMarker(shape: XmlNode): boolean {
  const extensions = child(child(child(shape, P, 'nvSpPr'), P, 'nvPr'), P, 'extLst');
  if (extensions) for (const extension of descendants(extensions, P, 'ext')) {
    if (get(extension, 'uri') === OBJECT_MARKER_URI) return true;
  }
  return false;
}

export function oleFrames(root: XmlNode): { ordinal: number; frame: XmlNode; data: XmlNode }[] {
  const frames = [];
  for (const frame of descendants(root, P, 'graphicFrame')) {
    const data = child(child(frame, A, 'graphic'), A, 'graphicData');
    if (data && !descendants(data, P, 'oleObj').next().done) frames.push({ ordinal: frames.length, frame, data });
  }
  return frames;
}

function selectedOleObject(data: XmlNode): XmlNode | undefined {
  for (let branch: XmlNode | undefined = data; branch?.children.length === 1;) {
    const node: XmlNode = branch.children[0]!;
    if (isXml(node, P, 'oleObj')) return node;
    if (!isXml(node, MC, 'AlternateContent')) return;
    branch = child(node, MC, 'Choice') ?? child(node, MC, 'Fallback');
  }
}

export function oleDisplayMode(object: XmlNode | undefined): 'icon' | 'link' | undefined {
  const icon = get(object, 'showAsIcon')?.trim();
  if (icon !== undefined && icon !== 'false' && icon !== '0') return 'icon';
  if (child(object, P, 'link')) return 'link';
}

export function embeddedOleRelationship(object: XmlNode | undefined): string | undefined {
  if (!child(object, P, 'link') && children(object, P, 'embed').length === 1) return qattr(object, R, 'id');
}

export function wordOleRelationship(data: XmlNode): string | undefined {
  const object = selectedOleObject(data);
  const program = get(object, 'progId')?.toLowerCase();
  if ((program === 'word.document.12' || program === 'word.documentmacroenabled.12') && !oleDisplayMode(object)) {
    return embeddedOleRelationship(object);
  }
}

export function textlessOleObjects(frames: ReturnType<typeof oleFrames>, root: XmlNode): OleEntry[] {
  const found: OleEntry[] = [];
  for (const entry of frames) {
    if (!attached(entry.frame, root) || xmlText(entry.frame).trim()) continue;
    const objects = [...descendants(entry.data, P, 'oleObj')];
    if (!objects.length) continue;
    const object = selectedOleObject(entry.data);
    const program = (object ? get(object, 'progId') : objects.map(node => get(node, 'progId')).find(Boolean)) ?? '';
    let wrapped = false;
    for (let parent = entry.frame.parent; parent; parent = parent.parent) {
      if (isNamespace(parent.ns, MC) && (parent.local === 'Choice' || parent.local === 'Fallback')) { wrapped = true; break; }
    }
    found.push({ ...entry, object, program, wrapped });
  }
  return found;
}

function replaceObject(entry: OleEntry, target: XmlNode, replacement: XmlNode, disposition: OleDisposition): number {
  let removed = 0;
  for (const _ of descendants(target, MC, 'AlternateContent')) removed++;
  if (!replaceNode(target, [replacement], true)) return 0;
  entry.replacement = replacement;
  entry.disposition = disposition;
  if (isXml(replacement, P, 'pic')) entry.previewRelationshipId = pictureRelationship(replacement);
  return removed;
}

export async function replaceOlePictures(objects: OleEntry[], root: XmlNode, available: PreviewAvailability): Promise<number> {
  let removed = 0;
  for (const entry of objects) {
    if (!attached(entry.frame, root)) continue;
    const preview = embeddedPreview(entry);
    if (preview && await fallbackImagesAvailable(preview, available)) {
      removed += replaceObject(entry, entry.frame, pictureReplacement(entry.frame, preview, entry.data), 'preview-picture');
      continue;
    }
    const { groups, alternate, fallback } = soleGroupWrapper(entry.frame);
    if (!alternate || !fallback || xmlText(fallback).trim()) continue;
    const image = previewPicture(fallback);
    if (image && await fallbackImagesAvailable(image, available)) {
      removed += replaceObject(entry, alternate, pictureReplacement(entry.frame, image, fallback, groups), 'fallback-picture');
    }
  }
  return removed;
}

export function markOleObjects(objects: OleEntry[], root: XmlNode): number {
  let removed = 0;
  for (const entry of objects) {
    if (entry.replacement || !attached(entry.frame, root)) continue;
    if (entry.math?.text) {
      entry.disposition = 'decoded-text';
    } else if (entry.math?.status === 'empty') {
      entry.disposition = 'empty-equation';
    } else if (entry.math?.formulaFragment) {
      entry.disposition = 'xml-fragment';
    } else if (!oleDisplayMode(entry.object) && (entry.math?.equation || isEquationProgram(entry.program))) {
      removed += replaceObject(entry, entry.frame, markerShape(entry.frame, '[equation object not decoded]'), 'text-marker');
    } else if (entry.wrapped) {
      removed += replaceObject(entry, entry.frame, markerShape(entry.frame, '[embedded object not shown]'), 'not-shown-marker');
    }
  }
  return removed;
}
