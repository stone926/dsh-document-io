import { withoutAccountedTail } from '../office/office-math-gaps.js';
import type { OriginalPptOlePlacement } from './legacy-ppt-ole.js';
import type { OleMathResult } from './pptx-ole-math.js';
import { pptAnchorToEmu, samePptAnchor } from './pptx-ppt-source-text.js';
import { isParagraphFormula, paragraphText } from './pptx-text.js';
import type { PptxBox, PptxShapeNode } from './pptx-types.js';
import { A, P, child, children, isXml } from './pptx-xml.js';
import type { XmlNode } from '../word/word-xml.js';

export function originalPptOleEvidence(placement: OriginalPptOlePlacement): Record<string, unknown> {
  const { data, ...source } = placement;
  return { ...source, ...(data && { bytes: data.length }) };
}

export function originalPptOleMathText(math: OleMathResult): { text?: string; verifiedEquation: boolean } {
  const decoder = math.evidence.decoder as { provenance?: { equationContentAccounted?: boolean } } | undefined;
  const accounted = decoder?.provenance?.equationContentAccounted === true;
  const source = accounted && math.text ? withoutAccountedTail(math.text) : math.text;
  const trimmed = source?.trim();
  // A final TeX control space must not turn into an escape of the closing $.
  const text = trimmed?.endsWith('\\') ? source : trimmed;
  return { text, verifiedEquation: math.status === 'decoded' || accounted };
}

interface PositionedOle { placement: OriginalPptOlePlacement; bounds?: PptxBox; target?: PptxShapeNode; issue?: string }

export function similarPptxObjectBounds(first: PptxBox, second: PptxBox): boolean {
  const w = Math.max(0, Math.min(first[2], second[2]) - Math.max(first[0], second[0]));
  const h = Math.max(0, Math.min(first[3], second[3]) - Math.max(first[1], second[1]));
  const area = (box: PptxBox) => (box[2] - box[0]) * (box[3] - box[1]);
  return w * h > 0 && 3 * w * h >= area(first) + area(second);
}

export function* leafPptxShapes(shapes: readonly PptxShapeNode[]): Generator<PptxShapeNode> {
  for (const shape of shapes) {
    if (shape.isGroup) yield* leafPptxShapes(shape.children);
    else yield shape;
  }
}

export function positionOriginalPptOle(
  shapes: readonly PptxShapeNode[], placements: readonly OriginalPptOlePlacement[],
): PositionedOle[] {
  const leaves = Array.from(leafPptxShapes(shapes));
  const targets = new Map<PptxShapeNode, number>();
  const results = placements.map((placement): PositionedOle => {
    const anchor = placement.bounds;
    if (!anchor) return { placement, issue: 'source-position-unavailable' };
    const bounds = pptAnchorToEmu(anchor);
    const candidates = leaves.filter(shape => shape.gridTrusted && shape.box && samePptAnchor(anchor, shape.box));
    if (candidates.length > 1) return { placement, bounds, issue: 'ambiguous-normalized-position' };
    const target = candidates[0];
    if (target) targets.set(target, (targets.get(target) ?? 0) + 1);
    return { placement, bounds, target };
  });
  return results.map(result => result.target && targets.get(result.target) !== 1
    ? { placement: result.placement, bounds: result.bounds, issue: 'ambiguous-source-position' } : result);
}

export function standalonePptxEquation(target: PptxShapeNode): { text: string; empty: boolean; run: XmlNode } | undefined {
  const paragraphs = children(child(target.element, P, 'txBody'), A, 'p');
  const visible = paragraphs.filter(paragraph => paragraphText(paragraph, '\n').trim());
  if (visible.length !== 1) return;
  const runs = visible[0]!.children.filter(run => isXml(run, A, 'r') || isXml(run, A, 'fld') || isXml(run, A, 'br'));
  const equation = runs.filter(isParagraphFormula);
  if (equation.length !== 1 || runs.some(run => run !== equation[0] && child(run, A, 't')?.text.trim())) return;
  const run = equation[0]!, text = child(run, A, 't')?.text;
  if (text?.startsWith('$') && text.endsWith('$')) return { text: text.slice(1, -1), empty: false, run };
  if (/^\[equation unavailable(?:: source (?:empty|unresolved))?\]$/u.test(text ?? '')) return { text: text!, empty: true, run };
}
