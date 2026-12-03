import { OmmlSourceError, renderOmml } from './office-math-omml.js';
import { A, A14, C, DGM, M, MC, P, R, child, children, descendants, get, isNamespace, isXml } from './pptx-xml.js';
import { appendNode, attached, cloneNode, createNode, replaceNode, xmlText } from './pptx-compat-tree.js';
import { fallbackImagesAvailable, markOleObjects, oleFrames, replaceOlePictures, textlessOleObjects, wordOleRelationship } from './pptx-compat-objects.js';
import type { OleEntry, PreviewAvailability } from './pptx-compat-objects.js';
import { projectSymbols } from './pptx-compat-symbols.js';
import type { CompatibilityAlert, CompatibilityAudit } from './pptx-compat-symbols.js';
import { markParagraphFormula } from './pptx-text.js';
import type { XmlNode } from './word-xml.js';

export { isObjectMarker } from './pptx-compat-objects.js';

const SUPPORTED_CHOICES = [MC, A, A14, C, DGM, M, P, R];
const EMPTY_ELEMENTS = new Set(['oMath', 'oMathPara', 'oMathParaPr', 'r', 'rPr', 't', 'sty', 'scr', 'nor', 'lit', 'aln', 'brk']);
const EMPTY_MATH_MARKER = '[equation unavailable: source empty]';

function emptyMathSource(math: XmlNode): boolean {
  for (const node of descendants(math)) {
    if (node.text.trim() || !(isXml(node, A14, 'm') || isNamespace(node.ns, M) && EMPTY_ELEMENTS.has(node.local))) return false;
  }
  return true;
}

function pruneChoices(root: XmlNode): void {
  for (const alternate of [...descendants(root, MC, 'AlternateContent')]) {
    let selected = false;
    for (const choice of children(alternate, MC, 'Choice')) {
      const requires = (get(choice, 'Requires') ?? '').trim().split(/\s+/).filter(Boolean);
      if (!selected && requires.length && requires.every(prefix => SUPPORTED_CHOICES.some(ns => isNamespace(choice.scope.get(prefix), ns)))) {
        selected = true;
      } else replaceNode(choice, []);
    }
  }
}

function hasReadableVisualShape(branch: XmlNode): boolean {
  for (const node of descendants(branch, P)) {
    if (node.local === 'graphicFrame' && descendants(node, P, 'oleObj').next().done) return true;
    if (node.local !== 'pic') continue;
    let nested = false;
    for (let parent = node.parent; parent; parent = parent.parent) {
      if (isXml(parent, P, 'graphicFrame')) { nested = true; break; }
    }
    if (!nested) return true;
  }
  return false;
}

function imageFillPictures(branch: XmlNode): number {
  let converted = 0;
  for (const shape of [...descendants(branch, P, 'sp')]) {
    const properties = child(shape, P, 'spPr'), fill = child(properties, A, 'blipFill');
    if (!properties || !fill || !child(fill, A, 'blip') || !shape.parent) continue;
    if ([...descendants(shape, A, 't')].some(node => node.text.trim())) continue;
    const originalNv = child(shape, P, 'nvSpPr');
    if (!originalNv) continue;
    const picture = createNode(shape.parent, P, 'pic', {}, shape.index);
    const nv = appendNode(picture, P, 'nvPicPr');
    for (const name of ['cNvPr', 'cNvPicPr', 'nvPr']) {
      const original = child(originalNv, P, name);
      if (original) nv.children = [...nv.children, cloneNode(original, nv)];
      else appendNode(nv, P, name);
    }
    const image = appendNode(picture, P, 'blipFill');
    image.children = fill.children.map(node => cloneNode(node, image));
    picture.children.push(cloneNode(properties, picture, node => node !== fill));
    if (replaceNode(shape, [picture])) converted++;
  }
  return converted;
}

function mathRun(math: XmlNode, text: string, properties?: XmlNode): boolean {
  const parent = math.parent;
  if (!parent) return false;
  const run = createNode(parent, A, 'r', {}, math.index);
  if (properties) run.children = [cloneNode(properties, run)];
  appendNode(run, A, 't').text = text;
  markParagraphFormula(run);
  return replaceNode(math, [run]);
}

function mathLatex(math: XmlNode): { text: string; complete: boolean } | undefined {
  const node = child(math, M, 'oMath') ?? child(math, M, 'oMathPara');
  if (!node) return undefined;
  try {
    const converted = renderOmml(cloneNode(node, node.parent, child => isNamespace(child.ns, M)));
    const text = converted.text.replace(/^(?:\\ |\s)+|(?:\\ |\s)+$/g, '');
    return text ? { text: `$${text}$`, complete: converted.diagnostics.length === 0 } : undefined;
  } catch (error) {
    if (!(error instanceof RangeError || error instanceof OmmlSourceError)) throw error;
    return undefined;
  }
}

interface EquationObjectsAlert extends CompatibilityAlert { sourceIds: string[]; objectCount: number }

export class PptxCompatibility {
  readonly audit: CompatibilityAudit = {};
  alternateCount = 0;
  mathCount = 0;
  mathPartial = 0;

  orderedAudit(parts: readonly string[]): CompatibilityAudit {
    const order = new Map(parts.map((part, index) => [part, index]));
    const byPart = (left: Record<string, unknown>, right: Record<string, unknown>) =>
      (order.get(String(left.part)) ?? Infinity) - (order.get(String(right.part)) ?? Infinity);
    const { alerts, mappings, unmapped, oleObjects } = this.audit;
    return { ...(alerts && { alerts: [...alerts].sort(byPart) }), ...(mappings && { mappings: [...mappings].sort(byPart) }),
      ...(unmapped && { unmapped: [...unmapped].sort(byPart) }), ...(oleObjects && { oleObjects: [...oleObjects].sort(byPart) }) };
  }

  async normalize(root: XmlNode, part: string, slideNumber?: number, imageAvailable: PreviewAvailability = async () => false): Promise<ReadonlyMap<XmlNode, string>> {
    const priorBranches = this.alternateCount;
    const context = { format: 'pptx', part, ...(slideNumber !== undefined && { slide: slideNumber }) };
    const frames = oleFrames(root);
    pruneChoices(root);
    const objects = textlessOleObjects(frames, root);
    this.alternateCount += await replaceOlePictures(objects, root, imageAvailable);

    for (const alternate of [...descendants(root, MC, 'AlternateContent')]) {
      if (!attached(alternate, root) || !alternate.parent) continue;
      let branch = child(alternate, MC, 'Choice');
      const fallback = child(alternate, MC, 'Fallback');
      if (branch) {
        const math = [...descendants(branch, A14, 'm')];
        const visual = hasReadableVisualShape(branch);
        if (math.length && math.every(emptyMathSource) && !visual && !xmlText(branch).trim()
          && fallback && !descendants(fallback, A, 'blipFill').next().done) {
          const imageCount = await fallbackImagesAvailable(fallback, imageAvailable) ? imageFillPictures(fallback) : 0;
          const sourceId = `${part}:alternate:${this.alternateCount - priorBranches}`;
          if (imageCount) {
            branch = fallback;
            this.mathCount += math.length;
            this.alert({ code: 'MATH_SOURCE_EMPTY', severity: 'warning', ...context, sourceId,
              fallback: 'embedded-image', imageCount,
              message: 'Office Math source is empty; its existing image fallback is retained for visual reading.' });
          } else {
            for (const node of math) if (isXml(node.parent, A, 'p') && mathRun(node, EMPTY_MATH_MARKER)) this.mathCount++;
            this.alert({ code: 'MATH_SOURCE_EMPTY', severity: 'warning', ...context, sourceId,
              fallback: 'image-part-empty-or-unavailable', origin: 'generated-diagnostic',
              message: 'Office Math source and its image fallback are empty or unavailable; a visible equation marker retains the source position.' });
          }
        }
        if (fallback && !visual && !xmlText(branch).trim() && xmlText(fallback).trim()) branch = fallback;
      } else branch = fallback;
      if (replaceNode(alternate, branch?.children ?? [])) this.alternateCount++;
    }

    this.alternateCount += markOleObjects(objects, root);
    this.recordObjects(objects, root, context);
    projectSymbols(root, part, this.audit, slideNumber);
    this.convertMath(root, context);
    const replacements = new Map(objects.map(entry => [entry.frame, entry.replacement]));
    const embeddedWords = new Map<XmlNode, string>();
    for (const { frame, data } of frames) {
      const anchor = replacements.get(frame) ?? frame;
      if (!attached(anchor, root)) continue;
      const relationship = wordOleRelationship(data);
      if (relationship) embeddedWords.set(anchor, relationship);
    }
    return embeddedWords;
  }

  private alert(entry: CompatibilityAlert): void {
    (this.audit.alerts ??= []).push(entry);
  }

  private recordObjects(objects: OleEntry[], root: XmlNode, context: { format: string; part: string; slide?: number }): void {
    let equation: EquationObjectsAlert | undefined;
    for (const entry of objects) {
      if (!entry.replacement || !attached(entry.replacement, root)) continue;
      const sourceId = `${context.part}:oleObject:${entry.ordinal}`;
      (this.audit.oleObjects ??= []).push({ part: context.part, sourceId, progId: entry.program, disposition: entry.disposition,
        ...(context.slide !== undefined && { slide: context.slide }) });
      if (entry.disposition !== 'text-marker') continue;
      if (!equation) {
        equation = { code: 'MATH_OBJECT_NOT_DECODED', severity: 'warning', ...context,
          origin: 'generated-diagnostic', sourceIds: [], objectCount: 0,
          message: 'Embedded equation objects have no decoded text and no usable preview picture; visible markers retain their positions.' };
        this.alert(equation);
      }
      equation.sourceIds.push(sourceId);
      equation.objectCount++;
    }
  }

  private convertMath(root: XmlNode, context: { format: string; part: string; slide?: number }): void {
    for (const [index, math] of [...descendants(root, A14, 'm')].entries()) {
      const sourceId = `${context.part}:math:${index}`;
      if (emptyMathSource(math)) {
        if (mathRun(math, EMPTY_MATH_MARKER)) {
          this.mathCount++;
          this.alert({ code: 'MATH_SOURCE_EMPTY', severity: 'warning', ...context, sourceId,
            origin: 'generated-diagnostic', reason: 'source-has-no-equation-content',
            message: 'Office Math source contains no equation content; a visible equation marker retains the source position.' });
        }
        continue;
      }
      const converted = mathLatex(math);
      let text = converted?.text ?? [...descendants(math, M, 't')].map(node => node.text).join('');
      if (!converted?.complete || text.includes('\\text{[OMML')) {
        this.mathPartial++;
        this.alert({ code: 'MATH_SOURCE_UNRESOLVED', severity: 'warning', ...context, sourceId,
          message: 'Office Math source could only be partially represented in the reading.' });
        if (!text.trim()) text = '[equation unavailable: source unresolved]';
      }
      const parent = math.parent;
      if (!text || !isXml(parent, A, 'p')) continue;
      const position = parent.children.indexOf(math), previous = position > 0 ? xmlText(parent.children[position - 1]!) : '';
      const prefix = previous && !/[ \n]$/.test(previous) ? ' ' : '';
      if (mathRun(math, prefix + text, descendants(math, A, 'rPr').next().value)) this.mathCount++;
    }
  }
}
