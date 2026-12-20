import type { OmmlConversion, OmmlDiagnostic } from '../office/office-math-omml.js';
import { A, A14, C, DGM, M, MC, P, P14, R, child, children, descendants, get, isNamespace, isXml, qattr } from './pptx-xml.js';
import { appendNode, attached, cloneNode, createNode, replaceNode, xmlText } from './pptx-compat-tree.js';
import { embeddedOleRelationship, fallbackImagesAvailable, markOleObjects, oleDisplayMode, oleFrames, replaceOlePictures,
  textlessOleObjects, wordOleRelationship } from './pptx-compat-objects.js';
import type { OleEntry, PptxEmbeddedBinding, PreviewAvailability } from './pptx-compat-objects.js';
import { projectSymbols } from './pptx-compat-symbols.js';
import type { CompatibilityAlert, CompatibilityAudit } from './pptx-compat-symbols.js';
import { pptxMathFallbackText, pptxMathLatex, renderPptxMath } from './pptx-compat-math.js';
import type { OriginalPptSymbol } from './pptx-ppt-source-text.js';
import { PptxSymbolAudit } from './pptx-symbol-audit.js';
import { DrawingTextStyles } from './pptx-text-styles.js';
import { isEquationProgram, type OleMathReader } from './pptx-ole-math.js';
import { recordMathAlignment } from './pptx-aligned-columns.js';
import { matchingTableFallback } from './pptx-table-fallback.js';
import { matchingParagraphFallback, type ParagraphFallback } from './pptx-paragraph-order.js';
import { shapeTreeElement } from './pptx-placeholders.js';
import { markParagraphFormula } from './pptx-text.js';
import type { XmlNode } from '../word/word-xml.js';

export { isObjectMarker } from './pptx-compat-objects.js';

const SUPPORTED_CHOICES = [MC, A, A14, C, DGM, M, P, R];
const EMPTY_ELEMENTS = new Set(['oMath', 'oMathPara', 'oMathParaPr', 'r', 'rPr', 't', 'sty', 'scr', 'nor', 'lit', 'aln', 'brk']);
const EMPTY_MATH_MARKER = '[equation unavailable: source empty]';
const normalizedMathSourceIds = new WeakMap<XmlNode, string>();

// A formatting-only math run can carry an explicit nonbreaking
// space in an otherwise blank paragraph. Missing equation slots and
// structurally empty objects still go through the diagnostic path.
function blankMathSpace(math: XmlNode) {
  const paragraph = math.parent;
  if (!isXml(paragraph, A, 'p') || math.children.length !== 1) return false;
  const equation = child(math, M, 'oMath');
  if (equation?.children.length !== 1) return false;
  const run = child(equation, M, 'r');
  if (!run || run.children.some(n => !isXml(n, A, 'rPr') && !isXml(n, M, 'rPr') && !isXml(n, M, 't'))) return false;
  const [text, second] = children(run, M, 't');
  return !!text && !second && !text.children.length && text.text.includes('\u00a0') && /^[ \u00a0]+$/u.test(text.text) && !xmlText(paragraph).trim();
}

function emptyMathSource(math: XmlNode): boolean {
  for (const node of descendants(math)) {
    if (node.text.trim() || node !== math && node.tail.trim()
      || !(isXml(node, A14, 'm') || isNamespace(node.ns, M) && EMPTY_ELEMENTS.has(node.local))) return false;
  }
  return true;
}

const MODEL3D = 'http://schemas.microsoft.com/office/drawing/2017/model3d';

type PreviewSource = { model?: string; ink?: XmlNode };

// Both alternate branches must describe the same shape. Keep the
// content reference before removing the unsupported branch.
function previewSource(alternate: XmlNode, previews: WeakMap<XmlNode, PreviewSource>) {
  const choices = children(alternate, MC, 'Choice');
  const fallback = child(alternate, MC, 'Fallback');
  if (choices.length !== 1 || choices[0]!.children.length !== 1 || fallback?.children.length !== 1) return;
  const picture = child(fallback, P, 'pic');
  const id = get(child(child(picture, P, 'nvPicPr'), P, 'cNvPr'), 'id');
  if (!picture || !id) return;
  const ink = child(choices[0], P, 'contentPart');
  if (ink && id === get(child(child(ink, P14, 'nvContentPartPr'), P14, 'cNvPr'), 'id')) {
    previews.set(picture, { ink });
    return;
  }
  const frame = child(choices[0], P, 'graphicFrame');
  if (!frame || id !== get(child(child(frame, P, 'nvGraphicFramePr'), P, 'cNvPr'), 'id')) return;
  const data = child(child(frame, A, 'graphic'), A, 'graphicData');
  const part = qattr(child(data, MODEL3D, 'model3d'), R, 'embed');
  if (get(data, 'uri') === MODEL3D && part) previews.set(picture, { model: part });
}

function pruneChoices(root: XmlNode, previews: WeakMap<XmlNode, PreviewSource>): void {
  for (const alternate of [...descendants(root, MC, 'AlternateContent')]) {
    previewSource(alternate, previews);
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

function imageFillPictures(branch: XmlNode, sourceId: string): number {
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
    if (replaceNode(shape, [picture])) {
      normalizedMathSourceIds.set(picture, sourceId);
      converted++;
    }
  }
  return converted;
}

function mathRun(math: XmlNode, text: string, sourceId: string, properties?: XmlNode, columnRows?: string[]): boolean {
  const parent = math.parent;
  if (!parent) return false;
  const run = createNode(parent, A, 'r', {}, math.index);
  if (properties) run.children = [cloneNode(properties, run)];
  appendNode(run, A, 't').text = text;
  markParagraphFormula(run, columnRows);
  if (text.includes('\\quad')) recordMathAlignment(run, text, xmlText(math));
  normalizedMathSourceIds.set(run, sourceId);
  return replaceNode(math, [run]);
}

interface EquationObjectsAlert extends CompatibilityAlert { sourceIds: string[]; objectCount: number }
interface MathSource { format: string; part: string; slide?: number; sourceId: string }
type CompatibilityContext = Omit<MathSource, 'sourceId'>;
interface MathDiagnosticRecord extends MathSource { diagnostics: OmmlDiagnostic[] }
interface PptxCompatibilityAudit extends CompatibilityAudit { mathDiagnostics?: MathDiagnosticRecord[] }

export class PptxCompatibility {
  readonly audit: PptxCompatibilityAudit = {};
  private readonly equationObjects = new WeakMap<XmlNode, { sourceId: string; text: string; complete: boolean }>();
  private readonly embeddedObjects = new WeakMap<XmlNode, PptxEmbeddedBinding>();
  private readonly previews = new WeakMap<XmlNode, PreviewSource>();
  private readonly tableFallbacks = new WeakMap<XmlNode, XmlNode>();
  private readonly paragraphFallbacks = new WeakMap<XmlNode, ParagraphFallback>();
  private readonly recoveredEquationSources = new Set<string>();
  alternateCount = 0;
  mathCount = 0;
  mathPartial = 0;

  orderedAudit(parts: readonly string[]): PptxCompatibilityAudit {
    const order = new Map(parts.map((part, index) => [part, index]));
    const byPart = (left: { part?: unknown }, right: { part?: unknown }) =>
      (order.get(String(left.part)) ?? Infinity) - (order.get(String(right.part)) ?? Infinity);
    const { alerts, mappings, unmapped, oleObjects, mathDiagnostics } = this.audit;
    return { ...(alerts && { alerts: [...alerts].sort(byPart) }), ...(mappings && { mappings: [...mappings].sort(byPart) }),
      ...(unmapped && { unmapped: [...unmapped].sort(byPart) }), ...(oleObjects && { oleObjects: [...oleObjects].sort(byPart) }),
      ...(mathDiagnostics && { mathDiagnostics: [...mathDiagnostics].sort(byPart) }) };
  }

  mathObject(anchor: XmlNode) { return this.equationObjects.get(anchor); }
  originalEquation(anchor: XmlNode, sourceId: string, text: string, complete: boolean, normalizedRun?: XmlNode): void {
    const previous = this.equationObjects.get(anchor)?.sourceId
      ?? normalizedMathSourceIds.get(normalizedRun ?? anchor) ?? this.embeddedObjects.get(anchor)?.sourceId;
    if (previous) this.recoveredEquationSources.add(previous);
    this.equationObjects.set(anchor, { sourceId, text, complete });
  }
  readingAlerts(): CompatibilityAlert[] {
    return (this.audit.alerts ?? []).flatMap(alert => {
      if (!['MATH_SOURCE_EMPTY', 'MATH_SOURCE_UNRESOLVED', 'MATH_OBJECT_NOT_DECODED', 'MATH_OBJECT_PARTIAL'].includes(alert.code)) return [alert];
      if (Array.isArray(alert.sourceIds)) {
        const remaining = alert.sourceIds.filter(id => !this.recoveredEquationSources.has(id));
        return remaining.length ? [{ ...alert, sourceId: remaining[0], sourceIds: remaining, objectCount: remaining.length }] : [];
      }
      return typeof alert.sourceId === 'string' && this.recoveredEquationSources.has(alert.sourceId) ? [] : [alert];
    });
  }
  embeddedObject(anchor: XmlNode) { return this.embeddedObjects.get(anchor); }
  modelPreview(shape: XmlNode) { return this.previews.get(shape)?.model; }
  inkSource(shape: XmlNode) { return this.previews.get(shape)?.ink; }
  tableFallback(shape: XmlNode) { return this.tableFallbacks.get(shape); }
  paragraphFallback(shape: XmlNode) { return this.paragraphFallbacks.get(shape); }

  private async selectObjectBranches(root: XmlNode, context: CompatibilityContext, imageAvailable: PreviewAvailability, inventory = false) {
    const priorBranches = this.alternateCount;
    const { part } = context;
    const frames = oleFrames(root);
    pruneChoices(root, this.previews);
    const objects = textlessOleObjects(frames, root);
    this.alternateCount += await replaceOlePictures(inventory ? objects.filter(entry => entry.wrapped) : objects, root, imageAvailable);

    for (const alternate of [...descendants(root, MC, 'AlternateContent')]) {
      if (!attached(alternate, root) || !alternate.parent) continue;
      let branch = child(alternate, MC, 'Choice');
      const fallback = child(alternate, MC, 'Fallback');
      if (branch) {
        const math = [...descendants(branch, A14, 'm')];
        const visual = hasReadableVisualShape(branch);
        if (math.length && math.every(emptyMathSource) && !visual && !xmlText(branch).trim()
          && fallback && !descendants(fallback, A, 'blipFill').next().done) {
          const sourceId = `${part}:alternate:${this.alternateCount - priorBranches}`;
          const imageCount = await fallbackImagesAvailable(fallback, imageAvailable) ? imageFillPictures(fallback, sourceId) : 0;
          if (imageCount) {
            branch = fallback;
            this.mathCount += math.length;
            this.alert({ code: 'MATH_SOURCE_EMPTY', severity: 'warning', ...context, sourceId,
              fallback: 'embedded-image', imageCount,
              message: 'Office Math source is empty; its existing image fallback is retained for visual reading.' });
          } else {
            for (const node of math) if (isXml(node.parent, A, 'p') && mathRun(node, EMPTY_MATH_MARKER, sourceId)) this.mathCount++;
            this.alert({ code: 'MATH_SOURCE_EMPTY', severity: 'warning', ...context, sourceId,
              fallback: 'image-part-empty-or-unavailable', origin: 'generated-diagnostic',
              message: 'Office Math source and its image fallback are empty or unavailable; a visible equation marker retains the source position.' });
          }
        }
        if (fallback && !visual && !xmlText(branch).trim() && xmlText(fallback).trim()) branch = fallback;
        if (fallback && fallback !== branch && !inventory) {
          const grid = math.length && matchingTableFallback(branch, fallback);
          if (grid) this.tableFallbacks.set(grid.shape, grid.preview);
          const match = matchingParagraphFallback(branch, fallback);
          if (match) {
            const { shape, ...evidence } = match;
            this.paragraphFallbacks.set(shape, evidence);
          }
        }
      } else branch = fallback;
      if (replaceNode(alternate, branch?.children ?? [])) this.alternateCount++;
    }
    return { frames, objects };
  }

  async liveOleBindings(root: XmlNode, part: string, imageAvailable: PreviewAvailability): Promise<PptxEmbeddedBinding[]> {
    const { objects } = await this.selectObjectBranches(root, { format: 'pptx', part }, imageAvailable, true);
    const tree = shapeTreeElement(root);
    if (!tree) return [];
    const bindings: PptxEmbeddedBinding[] = [];
    for (const entry of objects) {
      const anchor = entry.replacement ?? entry.frame;
      let parent = anchor.parent;
      while (isXml(parent, P, 'grpSp')) parent = parent.parent;
      const relationshipId = embeddedOleRelationship(entry.object);
      if (parent === tree && relationshipId) bindings.push({ sourceId: `${part}:oleObject:${entry.ordinal}`, relationshipId,
        program: entry.program, equation: isEquationProgram(entry.program) });
    }
    return bindings;
  }

  async normalize(root: XmlNode, part: string, slideNumber?: number, imageAvailable: PreviewAvailability = async () => false,
    readOleMath?: OleMathReader, styles = new DrawingTextStyles(part),
    originalSymbols?: (selected: XmlNode) => ReadonlyMap<XmlNode, ReadonlyMap<number, OriginalPptSymbol>>): Promise<ReadonlyMap<XmlNode, string>> {
    const context = { format: 'pptx', part, ...(slideNumber !== undefined && { slide: slideNumber }) };
    const { frames, objects } = await this.selectObjectBranches(root, context, imageAvailable);
    if (readOleMath) for (const entry of objects) {
      const relationshipId = embeddedOleRelationship(entry.object);
      const anchor = entry.replacement ?? entry.frame;
      if (relationshipId && !oleDisplayMode(entry.object) && attached(anchor, root)) {
        entry.math = await readOleMath({ program: entry.program, relationshipId });
      }
    }
    this.alternateCount += markOleObjects(objects, root);
    this.recordObjects(objects, root, context);
    projectSymbols(root, part, this.audit, slideNumber, styles, originalSymbols?.(root));
    this.convertMath(root, context, styles);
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

  recordMathFragment(converted: OmmlConversion | undefined, part: string, slide: number, sourceId: string): void {
    const source = { format: 'pptx', part, slide, sourceId };
    const symbols = new PptxSymbolAudit(this.audit);
    if (converted) this.recordMathEvidence(converted, source, symbols);
    symbols.finish();
    if (!pptxMathLatex(converted) || converted?.sourceCoverage === 'partial') this.unresolvedMath(source);
    this.mathCount++;
  }

  private recordMathEvidence(converted: OmmlConversion, source: MathSource, symbols: PptxSymbolAudit): void {
    symbols.record('mappings', source, converted.provenance.symbolMappings);
    symbols.record('unmapped', source, converted.provenance.symbolUnmapped);
    if (converted.diagnostics.length) (this.audit.mathDiagnostics ??= []).push({ ...source, diagnostics: converted.diagnostics });
  }

  private unresolvedMath(source: MathSource): void {
    this.mathPartial++;
    this.alert({ code: 'MATH_SOURCE_UNRESOLVED', severity: 'warning', ...source,
      message: 'Office Math source could only be partially represented in the reading.' });
  }

  private recordObjects(objects: OleEntry[], root: XmlNode, context: { format: string; part: string; slide?: number }): void {
    const alerts = new Map<string, EquationObjectsAlert>();
    for (const entry of objects) {
      const anchor = entry.replacement ?? entry.frame;
      const mode = oleDisplayMode(entry.object);
      if (!attached(anchor, root)) continue;
      const sourceId = `${context.part}:oleObject:${entry.ordinal}`;
      const embedded = embeddedOleRelationship(entry.object);
      if (embedded) this.embeddedObjects.set(anchor, { sourceId, relationshipId: embedded, program: entry.program, ...(mode === 'icon' && { icon: true }),
        equation: entry.math?.equation === true || isEquationProgram(entry.program), formulaFragment: entry.math?.formulaFragment });
      if (!entry.disposition && !entry.math && !mode) continue;
      const relationshipId = qattr(entry.object, R, 'id');
      const shapeId = get(child(child(entry.frame, P, 'nvGraphicFramePr'), P, 'cNvPr'), 'id');
      if (entry.math?.text) this.equationObjects.set(anchor, { sourceId, text: entry.math.text, complete: entry.math.status === 'decoded' });
      (this.audit.oleObjects ??= []).push({ part: context.part, sourceId, progId: entry.program, disposition: entry.disposition,
        ...(shapeId && { shapeId }), ...(mode && { displayMode: mode }), ...(relationshipId && { relationshipId }),
        ...(entry.previewRelationshipId && { previewRelationshipId: entry.previewRelationshipId }),
        ...(entry.math && { math: { status: entry.math.status, ...entry.math.evidence } }),
        ...(context.slide !== undefined && { slide: context.slide }) });
      const partial = entry.math?.status === 'partial';
      if (!partial && entry.disposition !== 'text-marker' && !(entry.math?.equation && entry.math.status === 'unavailable')) continue;
      const code = partial ? 'MATH_OBJECT_PARTIAL' : 'MATH_OBJECT_NOT_DECODED';
      let alert = alerts.get(code);
      if (!alert) {
        alert = { code, severity: 'warning', ...context, sourceIds: [], objectCount: 0,
          ...(partial ? {} : { origin: 'generated-diagnostic' }),
          message: partial ? 'Embedded equation objects contain partially decoded math. Saved previews provide additional visual evidence.'
            : 'Embedded equation objects have no decoded text. Available previews or visible markers retain their positions.' };
        alerts.set(code, alert);
        this.alert(alert);
      }
      alert.sourceIds.push(sourceId);
      alert.objectCount++;
    }
  }

  private convertMath(root: XmlNode, context: { format: string; part: string; slide?: number },
    styles: DrawingTextStyles): void {
    const symbols = new PptxSymbolAudit(this.audit);
    for (const [index, math] of [...descendants(root, A14, 'm')].entries()) {
      const sourceId = `${context.part}:math:${index}`;
      if (blankMathSpace(math)) {
        if (mathRun(math, ' ', sourceId)) this.mathCount++;
        continue;
      }
      const empty = emptyMathSource(math), converted = empty ? undefined : renderPptxMath(math, styles);
      if (empty || converted?.diagnostics.length === 1 && converted.diagnostics[0]?.code === 'MATH_SOURCE_EMPTY') {
        if (mathRun(math, EMPTY_MATH_MARKER, sourceId)) {
          this.mathCount++;
          this.alert({ code: 'MATH_SOURCE_EMPTY', severity: 'warning', ...context, sourceId,
            origin: 'generated-diagnostic', reason: 'source-has-no-equation-content',
            message: 'Office Math source contains no equation content; a visible equation marker retains the source position.' });
        }
        continue;
      }
      if (converted) this.recordMathEvidence(converted, { ...context, sourceId }, symbols);
      const latex = pptxMathLatex(converted);
      let text = latex ? `$${latex}$` : pptxMathFallbackText(math);
      if (!latex || converted?.sourceCoverage === 'partial') {
        this.unresolvedMath({ ...context, sourceId });
        if (!text.trim()) text = '[equation unavailable: source unresolved]';
      }
      const parent = math.parent;
      if (!text || !isXml(parent, A, 'p')) continue;
      const position = parent.children.indexOf(math), previous = position > 0 ? xmlText(parent.children[position - 1]!) : '';
      const prefix = previous && !/[ \n]$/.test(previous) ? ' ' : '';
      if (mathRun(math, prefix + text, sourceId, descendants(math, A, 'rPr').next().value, converted?.columnRows)) this.mathCount++;
    }
    symbols.finish();
  }
}
