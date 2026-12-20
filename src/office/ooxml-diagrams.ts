import { DEFAULT_CONFIG, positiveConfigValue } from '../config.js';
import { A, DGM, R, child, descendants, get, qattr, xmlInteger } from '../pptx/pptx-xml.js';
import type { XmlNode } from '../word/word-xml.js';

export type OoxmlDiagramLayoutKind = 'process' | 'cycle' | 'radial' | 'hierarchy' | 'matrix' | 'relationship' | 'pyramid' | 'list';

export interface OoxmlDiagramOptions {
  maxNodes?: number;
  maxConnections?: number;
  maxDepth?: number;
}

export interface OoxmlDiagramPoint {
  depth: number;
  text: string;
  ordinal: number;
  id?: string;
  parentId?: string;
  sibTransition?: string;
  parentTransition?: string;
  childOrder?: number;
  assistant?: true;
  hasImage?: true;
}

export interface OoxmlDiagramOutline {
  points: OoxmlDiagramPoint[];
  truncated: boolean;
  layoutKind?: OoxmlDiagramLayoutKind;
  uncertainOrder?: true;
  source?: 'data' | 'drawing-fallback';
  embeddedImageCount?: number;
}

interface PointSource {
  node: XmlNode;
  ordinal: number;
}

interface Connection {
  target: string;
  order?: number;
  sibTransId?: string;
  parTransId?: string;
}

function plainParagraphText(paragraph: XmlNode): string {
  const parts: string[] = [];
  for (const node of descendants(paragraph, A, 't')) {
    if (node.text) parts.push(node.text);
  }
  return parts.join('');
}

function classifyDiagramLayout(layoutId: string | undefined): OoxmlDiagramLayoutKind | undefined {
  if (!layoutId) return undefined;
  const tail = layoutId.split('/').at(-1)?.toLowerCase() ?? layoutId.toLowerCase();
  if (/radial/u.test(tail)) return 'radial';
  if (/cycle/u.test(tail)) return 'cycle';
  if (/hierarchy|orgchart|tree|^org/u.test(tail)) return 'hierarchy';
  if (/gear|venn|balance|target|relationship|converging|diverging|equation|opposing/u.test(tail)) return 'relationship';
  if (/list/u.test(tail)) return 'list';
  if (/process|arrow|chevron|timeline|flow|bending|step/u.test(tail)) return 'process';
  if (/matrix|grid/u.test(tail)) return 'matrix';
  if (/pyramid|funnel/u.test(tail)) return 'pyramid';
  if (/block|bullet|picture/u.test(tail)) return 'list';
  return undefined;
}

function detectDiagramLayoutKind(root: XmlNode): OoxmlDiagramLayoutKind | undefined {
  for (const point of descendants(root, DGM, 'pt')) {
    if (get(point, 'type') !== 'doc') continue;
    const prSet = child(point, DGM, 'prSet');
    const kind = classifyDiagramLayout(get(prSet, 'loTypeId'));
    if (kind) return kind;
  }
  return undefined;
}

export function ooxmlDiagramRelationship(frame: XmlNode): string | undefined {
  const reference = descendants(frame, DGM, 'relIds').next().value;
  return qattr(reference, R, 'dm');
}

interface DiagramLink { type: string; external: boolean; part?: string }

// Relationship IDs are local to their owner. A data part can own its companion,
// or name one on the containing story/slide. A sibling diagram is never a match.
export function diagramCompanion<T extends DiagramLink>(root: XmlNode, data: ReadonlyMap<string, T> | undefined,
  owner: ReadonlyMap<string, T> | undefined): T | undefined {
  let reference: string | undefined;
  for (const node of descendants(root)) {
    if (node.local !== 'dataModelExt') continue;
    const id = get(node, 'relId') ?? qattr(node, R, 'id');
    if (!id) continue;
    if (reference && reference !== id) return;
    reference = id;
  }
  const candidates = reference ? [data?.get(reference), owner?.get(reference)] : data?.values() ?? [];
  let selected: T | undefined;
  for (const link of candidates) {
    if (!link || !link.type.endsWith('/diagramDrawing')) continue;
    if (link.external || !link.part || selected && selected.part !== link.part) return;
    selected = link;
  }
  return selected;
}

function ooxmlDiagramDrawingFallback(
  drawingRoot: XmlNode,
  formatParagraph: (paragraph: XmlNode) => string = plainParagraphText,
  options: OoxmlDiagramOptions = {},
): { points: OoxmlDiagramPoint[]; truncated: boolean; imageModelIds: Set<string>; embeddedImageCount: number } {
  const maxPoints = positiveConfigValue(options.maxNodes, Number.MAX_SAFE_INTEGER);
  const points: OoxmlDiagramPoint[] = [];
  const imageModelIds = new Set<string>();
  const seenImages = new Set<string>();
  let ordinal = 0;
  let truncated = false;

  for (const node of descendants(drawingRoot)) {
    if (node.local !== 'sp') continue;
    const modelId = get(node, 'modelId');
    let hasImage = false;
    for (const blip of descendants(node, A, 'blip')) {
      const embed = qattr(blip, R, 'embed') ?? qattr(blip, R, 'link');
      if (embed) {
        hasImage = true;
        seenImages.add(embed);
        if (modelId) imageModelIds.add(modelId);
      }
    }
    const text = Array.from(descendants(node, A, 'p'), paragraph => formatParagraph(paragraph).trim())
      .filter(Boolean)
      .join(' ');
    if (!text) continue;
    if (++ordinal > maxPoints) {
      truncated = true;
      break;
    }
    points.push({
      depth: 1,
      text,
      ordinal,
      ...(modelId ? { id: modelId } : {}),
      ...(hasImage ? { hasImage: true as const } : {}),
    });
  }
  // Also count standalone blips outside sp (e.g., pic elements in drawing*.xml)
  for (const blip of descendants(drawingRoot, A, 'blip')) {
    const embed = qattr(blip, R, 'embed') ?? qattr(blip, R, 'link');
    if (embed) seenImages.add(embed);
  }
  return { points, truncated, imageModelIds, embeddedImageCount: seenImages.size };
}

export function enrichOoxmlDiagramWithDrawing(
  outline: OoxmlDiagramOutline | undefined,
  drawingRoot: XmlNode | undefined,
  formatParagraph: (paragraph: XmlNode) => string = plainParagraphText,
  options: OoxmlDiagramOptions = {},
): OoxmlDiagramOutline | undefined {
  if (!drawingRoot) return outline;
  const fallback = ooxmlDiagramDrawingFallback(drawingRoot, formatParagraph, options);
  if (!outline || outline.points.length === 0) {
    if (!fallback.points.length && fallback.embeddedImageCount === 0) return outline;
    return {
      points: fallback.points,
      truncated: Boolean(outline?.truncated || fallback.truncated),
      ...(outline?.layoutKind ? { layoutKind: outline.layoutKind } : {}),
      source: 'drawing-fallback',
      ...(fallback.embeddedImageCount > 0 ? { embeddedImageCount: fallback.embeddedImageCount } : {}),
    };
  }
  const mergedImageCount = Math.max(outline.embeddedImageCount ?? 0, fallback.embeddedImageCount);
  if (fallback.imageModelIds.size > 0) {
    for (const point of outline.points) {
      if (point.id && fallback.imageModelIds.has(point.id)) point.hasImage = true;
    }
  }
  return {
    ...outline,
    ...(mergedImageCount > 0 ? { embeddedImageCount: mergedImageCount } : {}),
  };
}

export function ooxmlDiagramOutline(
  root: XmlNode,
  formatParagraph: (paragraph: XmlNode) => string = plainParagraphText,
  options: OoxmlDiagramOptions = {},
): OoxmlDiagramOutline {
  const maxPoints = positiveConfigValue(options.maxNodes, Number.MAX_SAFE_INTEGER);
  const maxConnections = positiveConfigValue(options.maxConnections, Number.MAX_SAFE_INTEGER);
  const maxDepth = positiveConfigValue(options.maxDepth, DEFAULT_CONFIG.maxNestingDepth);

  const layoutKind = detectDiagramLayoutKind(root);
  let uncertainOrder = false;
  const points = new Map<string, PointSource>();
  let ordinal = 0, truncated = false;
  for (const point of descendants(root, DGM, 'pt')) {
    if (++ordinal > maxPoints) { truncated = true; break; }
    const id = get(point, 'modelId');
    if (id && !points.has(id)) points.set(id, { node: point, ordinal });
    else uncertainOrder = true;
  }
  const childrenMap = new Map<string, Connection[]>(), hasParent = new Set<string>();
  let connectionCount = 0;
  for (const connection of descendants(root, DGM, 'cxn')) {
    if ((get(connection, 'type') ?? 'parOf') !== 'parOf') continue;
    const source = get(connection, 'srcId'), target = get(connection, 'destId');
    if (!source || !target || !points.has(source) || !points.has(target)) {
      uncertainOrder = true;
      continue;
    }
    if (source === target || hasParent.has(target)) uncertainOrder = true;
    let links = childrenMap.get(source);
    if (!links) childrenMap.set(source, links = []);
    if (++connectionCount > maxConnections) { truncated = true; break; }
    const sibTransId = get(connection, 'sibTransId');
    const parTransId = get(connection, 'parTransId');
    links.push({
      order: xmlInteger(get(connection, 'srcOrd')),
      target,
      ...(sibTransId ? { sibTransId } : {}),
      ...(parTransId ? { parTransId } : {}),
    });
    hasParent.add(target);
  }
  for (const links of childrenMap.values()) {
    links.sort((a, b) => (a.order ?? 0) - (b.order ?? 0));
    if (links.length > 1 && links.some((link, i) => link.order === undefined || link.order < 0 ||
      i > 0 && link.order === links[i - 1]!.order)) uncertainOrder = true;
  }

  const pointText = (point: XmlNode) =>
    Array.from(descendants(point, A, 'p'), paragraph => formatParagraph(paragraph).trim()).filter(Boolean).join(' ');

  const textOfId = (id: string | undefined): string => {
    if (!id) return '';
    const src = points.get(id);
    return src ? pointText(src.node) : '';
  };

  const outline: OoxmlDiagramPoint[] = [], visited = new Set<string>();
  const visit = (rootId: string): void => {
    const pending: { id: string; depth: number; parentVisibleId?: string; sibTransition?: string; parentTransition?: string; childOrder?: number }[] = [
      { id: rootId, depth: 1 },
    ];
    while (pending.length) {
      const next = pending.pop()!;
      if (visited.has(next.id)) { uncertainOrder = true; continue; }
      visited.add(next.id);
      const point = points.get(next.id)!;
      const type = get(point.node, 'type') ?? 'node';
      const text = type === 'node' || type === 'asst' ? pointText(point.node) : '';
      let currentParentId = next.parentVisibleId;
      if (text) {
        outline.push({
          depth: next.depth,
          text,
          ordinal: point.ordinal,
          id: next.id,
          ...(next.parentVisibleId ? { parentId: next.parentVisibleId } : {}),
          ...(type === 'asst' && { assistant: true as const }),
          ...(next.childOrder !== undefined && { childOrder: next.childOrder }),
          ...(next.parentTransition && { parentTransition: next.parentTransition }),
          ...(next.sibTransition ? { sibTransition: next.sibTransition } : {}),
        });
        currentParentId = next.id;
      }
      const childDepth = text ? Math.min(next.depth + 1, maxDepth) : next.depth;
      const links = childrenMap.get(next.id) ?? [];
      for (let index = links.length - 1; index >= 0; index--) {
        const link = links[index]!;
        const transText = textOfId(link.sibTransId), parentTransition = textOfId(link.parTransId);
        pending.push({
          id: link.target,
          depth: childDepth,
          parentVisibleId: currentParentId,
          childOrder: link.order,
          ...(parentTransition && { parentTransition }),
          ...(transText ? { sibTransition: transText } : {}),
        });
      }
    }
  };
  for (const id of points.keys()) if (!hasParent.has(id)) visit(id);
  for (const id of points.keys()) if (!visited.has(id)) {
    uncertainOrder = true;
    visit(id);
  }
  if (layoutKind === 'process' || layoutKind === 'cycle') {
    const roots = outline.filter(item => !item.parentId);
    // A declared layout alone cannot put detached points in sequence.
    if (roots.length > 1 && roots.some(item => item.childOrder === undefined)) uncertainOrder = true;
  }
  const dataBlips = new Set<string>();
  const dataImageModelIds = new Set<string>();
  for (const [id, src] of points) {
    for (const blip of descendants(src.node, A, 'blip')) {
      const embed = qattr(blip, R, 'embed') ?? qattr(blip, R, 'link');
      if (embed) {
        dataBlips.add(embed);
        dataImageModelIds.add(id);
      }
    }
  }
  for (const point of outline) {
    if (point.id && dataImageModelIds.has(point.id)) point.hasImage = true;
  }
  return {
    points: outline,
    truncated,
    ...(layoutKind ? { layoutKind } : {}),
    ...(uncertainOrder && { uncertainOrder: true }),
    source: 'data',
    ...(dataBlips.size > 0 ? { embeddedImageCount: dataBlips.size } : {}),
  };
}

export function diagramPointText(point: OoxmlDiagramPoint): string {
  const tags = [point.assistant && 'assistant', point.parentTransition && 'parent: ' + point.parentTransition,
    point.sibTransition].filter(Boolean);
  return (tags.length ? '[' + tags.join(' · ') + '] ' : '') + point.text + (point.hasImage ? ' [image]' : '');
}
