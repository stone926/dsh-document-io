import { originalPptSymbolFont, originalPptTextBytes, type PptBounds, type PptFontEvidence, type PptSlideTextEvidence,
  type PptTextBodyEvidence } from './legacy-ppt-text.js';
import type { PptTextRunEvidence } from './legacy-ppt-text-style.js';
import { shapeTree } from './pptx-geometry.js';
import { shapeNonvisual, shapeTreeElement } from './pptx-placeholders.js';
import { A, P, child, children, get, isNamespace, isXml, xmlInteger } from './pptx-xml.js';
import type { OriginalPptOleName, OriginalPptOlePlacement } from './legacy-ppt-ole.js';
import { hasPua, isPuaCode } from '../font/symbol-maps.js';
import type { XmlNode } from '../word/word-xml.js';

export interface OriginalPptSymbol {
  font: PptFontEvidence;
  run: PptTextRunEvidence;
  code: number;
  evidence: Record<string, unknown>;
}
export interface OriginalPptSlide {
  slide: PptSlideTextEvidence;
  fonts: readonly PptFontEvidence[];
  ole?: readonly OriginalPptOlePlacement[];
  oleNames?: ReadonlyMap<string, OriginalPptOleName>;
}

interface TextSegment { node: XmlNode; start: number; end: number }
interface TargetBody { text: string; segments: TextSegment[]; id: number; bounds?: PptBounds }
type Correspondence = 'round-trip-shape-id' | 'client-anchor';
interface Match { body: PptTextBodyEvidence; basis: Correspondence }
const MAX_GEOMETRY_CANDIDATES = 32;
export const MIN_PPT_SLIDE_PAIRING_TEXT = 12;

export function pptAnchorToEmu(anchor: PptBounds): PptBounds {
  const scale = 914400 / 576;
  return [anchor[0] * scale, anchor[1] * scale, anchor[2] * scale, anchor[3] * scale];
}

export function samePptAnchor(original: PptBounds, converted: PptBounds, edges = 4): boolean {
  const emu = pptAnchorToEmu(original);
  return emu.every((value, index) => index >= edges || Math.abs(value - converted[index]!) <= 720);
}

function* shapes(parent: XmlNode, top = true): Generator<{ node: XmlNode; top: boolean }> {
  for (const node of parent.children) {
    if (!isNamespace(node.ns, P)) continue;
    yield { node, top };
    if (node.local === 'grpSp') yield* shapes(node, false);
  }
}

function boundsOf(shape: XmlNode): PptBounds | undefined {
  const transform = child(child(shape, P, 'spPr'), A, 'xfrm');
  if (!transform || ['rot', 'flipH', 'flipV'].some(key => !['0', 'false'].includes(get(transform, key) ?? '0'))) return;
  const off = child(transform, A, 'off'), ext = child(transform, A, 'ext');
  const x = xmlInteger(get(off, 'x')), y = xmlInteger(get(off, 'y'));
  const cx = xmlInteger(get(ext, 'cx')), cy = xmlInteger(get(ext, 'cy'));
  if (x === undefined || y === undefined || cx === undefined || cy === undefined || cx < 1 || cy < 1) return;
  return [x, y, x + cx, y + cy];
}

function textBody(shape: XmlNode, id: number, maxTextLength: number, bounds?: PptBounds): TargetBody | undefined {
  if (!isXml(shape, P, 'sp')) return;
  const body = child(shape, P, 'txBody');
  if (!body) return;
  let length = 0;
  const parts: string[] = [], segments: TextSegment[] = [];
  for (const [index, paragraph] of children(body, A, 'p').entries()) {
    if (index) { parts.push('\r'); length++; }
    for (const node of paragraph.children) {
      if (isXml(node, A, 'br')) { parts.push('\v'); length++; continue; }
      if (isXml(node, A, 'pPr') || isXml(node, A, 'endParaRPr')) continue;
      if (!isXml(node, A, 'r')) return;
      const text = children(node, A, 't');
      if (text.length !== 1 || text[0]!.children.length || /[\r\n\v]/u.test(text[0]!.text)) return;
      const value = text[0]!;
      if (value.text.length > maxTextLength - length) return;
      parts.push(value.text);
      segments.push({ node: value, start: length, end: length + value.text.length });
      length += value.text.length;
    }
  }
  if (length <= maxTextLength) return { text: parts.join(''), segments, id, bounds };
}

function locateBodies(root: XmlNode, potential: readonly PptTextBodyEvidence[], edges = 4): Map<TargetBody, Match | null> {
  const result = new Map<TargetBody, Match | null>();
  const tree = shapeTreeElement(root);
  if (!tree) return result;
  if (!potential.length) return result;
  const texts = new Set(potential.map(body => body.text));
  const maxTextLength = Math.max(...potential.map(body => body.text.length));
  const ids = new Map<number, TargetBody | null>();
  const geometry = new Map<string, TargetBody[]>();
  for (const { node, top } of shapes(tree)) {
    const id = xmlInteger(get(child(shapeNonvisual(node), P, 'cNvPr'), 'id'));
    if (id === undefined || id < 1) continue;
    const bounds = top ? boundsOf(node) : undefined;
    const target = textBody(node, id, maxTextLength, bounds);
    const relevant = target && texts.has(target.text);
    ids.set(id, ids.has(id) || !relevant ? null : target);
    if (relevant && bounds) {
      const candidates = geometry.get(target.text) ?? [];
      if (candidates.length <= MAX_GEOMETRY_CANDIDATES) candidates.push(target);
      geometry.set(target.text, candidates);
    }
  }
  for (const body of potential) {
    if (!body.shape) continue;
    const matches = new Map<TargetBody, Correspondence>();
    const roundTrip = ids.get(body.shape.roundTripId ?? 0);
    if (roundTrip?.text === body.text) matches.set(roundTrip, 'round-trip-shape-id');
    const anchor = body.shape.anchor;
    const candidates = geometry.get(body.text) ?? [];
    if (anchor && candidates.length <= MAX_GEOMETRY_CANDIDATES) {
      for (const target of candidates) {
        if (ids.get(target.id) !== target || !samePptAnchor(anchor.bounds, target.bounds!, edges)) continue;
        if (!matches.has(target)) matches.set(target, 'client-anchor');
      }
    }
    for (const [target, basis] of matches) result.set(target, matches.size !== 1 || result.has(target) ? null : { body, basis });
  }
  return result;
}

function samePptTextBand(original: PptBounds, converted: PptBounds): boolean {
  const emu = pptAnchorToEmu(original);
  return Math.abs(emu[1] - converted[1]) <= 720
    && converted[0] < emu[2] && converted[2] > emu[0];
}

export function matchOriginalPptSlide(
  root: XmlNode, source: PptSlideTextEvidence, minTextLength = MIN_PPT_SLIDE_PAIRING_TEXT,
): { normalizedShapeId: number; originalTextRecord: PptTextBodyEvidence['record'] } | undefined {
  const bodies = source.bodies.filter(body => (body.shape?.anchor || body.shape?.roundTripId) && body.text.trim().length >= minTextLength);
  for (const [target, match] of locateBodies(root, bodies, 3)) {
    if (match) return { normalizedShapeId: target.id, originalTextRecord: match.body.record };
  }
  const anchored = bodies.filter(body => body.shape?.anchor);
  if (!anchored.length) return;
  const tree = shapeTreeElement(root);
  if (!tree) return;
  const texts = new Set(anchored.map(body => body.text));
  const maxTextLength = Math.max(...anchored.map(body => body.text.length));
  const byText = new Map<string, TargetBody[]>();
  const visit = (nodes: ReturnType<typeof shapeTree>) => {
    for (const item of nodes) {
      if (item.isGroup) {
        visit(item.children);
        continue;
      }
      if (!item.box || item.shapeId < 1) continue;
      const target = textBody(item.element, item.shapeId, maxTextLength, item.box);
      if (!target || !texts.has(target.text)) continue;
      const list = byText.get(target.text) ?? [];
      list.push(target);
      byText.set(target.text, list);
    }
  };
  visit(shapeTree(tree));
  for (const body of anchored) {
    const candidates = (byText.get(body.text) ?? []).filter(target => samePptTextBand(body.shape!.anchor!.bounds, target.bounds!));
    if (candidates.length === 1) return { normalizedShapeId: candidates[0]!.id, originalTextRecord: body.record };
  }
}

export function matchOriginalPptText(
  root: XmlNode, source: PptSlideTextEvidence, fonts: readonly PptFontEvidence[],
): ReadonlyMap<XmlNode, ReadonlyMap<number, OriginalPptSymbol>> {
  const result = new Map<XmlNode, Map<number, OriginalPptSymbol>>();
  const byIndex = new Map(fonts.map(font => [font.index, font]));
  for (const [target, match] of locateBodies(root, source.bodies.filter(body => hasPua(body.text)))) {
    const body = match?.body;
    if (!match || !body?.runs?.length) continue;
    let segmentIndex = 0;
    for (const run of body.runs) {
      const font = originalPptSymbolFont(run, byIndex);
      if (!font) continue;
      for (let sourceIndex = run.start; sourceIndex < run.end;) {
        const code = body.text.codePointAt(sourceIndex)!, width = code > 0xffff ? 2 : 1;
        const offset = sourceIndex;
        sourceIndex += width;
        if (sourceIndex > run.end || !isPuaCode(code)) continue;
        while (target.segments[segmentIndex] && target.segments[segmentIndex]!.end <= offset) segmentIndex++;
        const segment = target.segments[segmentIndex];
        if (!segment || offset < segment.start || sourceIndex > segment.end) continue;
        let symbols = result.get(segment.node);
        if (!symbols) result.set(segment.node, symbols = new Map());
        symbols.set(offset - segment.start, {
          code, font, run,
          evidence: {
            kind: 'binary-ppt-text-run', slide: source.order, slideId: source.slideId, persistId: source.persistId,
            shape: body.shape, normalizedShapeId: target.id, correspondence: match.basis,
            storage: body.storage, record: body.record, style: body.style,
            sourceIndex: offset, sourceBytes: originalPptTextBytes(body, offset, sourceIndex),
            run, fontIndex: font.index, charset: font.charset, fontRecord: font.record,
          },
        });
      }
    }
  }
  return result;
}
