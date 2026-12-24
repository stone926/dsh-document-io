import { ACCENTS, DELIMITERS, GROUP_CHARACTERS, GROUP_STACK_CHARACTERS } from './office-math-marks.js';
import { ommlGap } from './office-math-gaps.js';
import { escapeLatexText, isUnsupportedLatexScalar, naryCommand, latexText, MATH_FUNCTIONS, mathFence, normalizeLatex, rootIndex, scriptBase, wrapMathFont } from './office-math-latex.js';
import type { LatexReadability, MathFontCommand } from './office-math-latex.js';
import { hasDuplicateWordFillChoice, isSupportedWordFill, isWordFillChild, isWordOmmlMetadata, isWordRunTextFill, OMML_BOOLEAN_PROPERTIES, OMML_LAYOUT_PROPERTIES, OMML_NAMESPACES, OMML_PROPERTIES, OMML_PROPERTY_VALUES, OMML_SLOTS, OMML_WORD_PROPERTIES, wordFillAttributes } from './office-math-omml-properties.js';
import { isPuaCode, symbolMarker, UNKNOWN_SYMBOL } from '../font/symbol-maps.js';
import type { SymbolEvidence } from '../font/symbol-maps.js';
import { properties as wordProperties, resolveCharacterFont } from '../word/word-context.js';
import type { WordContext, WordStyle } from '../word/word-context.js';
import { decodeWordFontSymbol, wordFontFace } from '../word/word-fonts.js';
import { WORD_NAMESPACES } from '../word/word-package.js';
import { hasNonspace } from '../word/word-text-space.js';
import { attrLocal, clarkName, readXmlTree, serializeXmlFragment, XML_NAMESPACE, XmlBudget, xmlFragmentExceedsByteLimit } from '../word/word-xml.js';
import type { XmlNode } from '../word/word-xml.js';

export { OMML_NAMESPACES, OMML_PROPERTIES, OMML_SLOTS, OMML_WORD_PROPERTIES } from './office-math-omml-properties.js';

export const OMML_MAX_DEPTH = 128;
const MAX_SOURCE_BYTES = 1_000_000;

const BOOLEAN_VALUES = new Set(['0', '1', 'true', 'false', 'on', 'off']);
const ENABLED_VALUES = new Set(['1', 'true', 'on']);
const CHARACTER_PROPERTIES = new Set(['chr', 'begChr', 'endChr', 'sepChr']);
const CONTAINERS = new Set('oMath oMathPara e num den sub sup deg lim fName'.split(' '));
const NESTED_PROPERTIES = new Set(['ctrlPr', 'mcs', 'mc', 'mcPr']);
const RUN_CONTAINER_CHILDREN = new Set(['r', 'argPr', 'ctrlPr']);
const WORD_FONT_ATTRIBUTES = new Set(['ascii', 'asciiTheme', 'hAnsi', 'hAnsiTheme', 'eastAsia', 'eastAsiaTheme', 'cs', 'cstheme', 'hint']);
const RUN_SCRIPT = new Map<string, MathFontCommand>(Object.entries({
  script: 'mathcal', fraktur: 'mathfrak', 'double-struck': 'mathbb', 'sans-serif': 'mathsf', monospace: 'mathtt',
}));
const MATH_STYLE_FACE = new Map([['b', 'embedBold'], ['i', 'embedItalic'], ['bi', 'embedBoldItalic'], ['p', 'embedRegular']]);
const PHANTOM_DIMENSIONS = ['zeroAsc', 'zeroDesc', 'zeroWid'];

export class OmmlSourceError extends Error {
  override name = 'OmmlSourceError';
}

export interface OmmlDiagnostic extends Record<string, unknown> {
  code: string;
  path: number[];
  element: string;
  message: string;
  sourceXml: string;
  marker?: string;
}

interface OmmlAppearance {
  sourceXml: string;
  paths: number[][];
  scope: string;
}

interface OmmlSymbolEvidence extends SymbolEvidence {
  path: number[];
  sourceSlot?: string;
  scalarIndex: number;
  sourceCodepoint: string;
  fontResolution: Record<string, unknown>;
}

export interface OmmlRunContext {
  isRunProperties(node: XmlNode): boolean;
  isAppearance(node: XmlNode): boolean;
  resolveFont(run: XmlNode, code: number): Record<string, unknown> | undefined;
  decodeFont?(font: Record<string, unknown>, code: string): [string | undefined, SymbolEvidence];
}

export interface WordOmmlEmbeddedMath {
  latex: string;
  provenance?: Record<string, unknown>;
}

interface WordOmmlContext {
  context: WordContext;
  paragraphStyle: WordStyle;
  resolveEmbeddedMath?(objectNode: XmlNode): WordOmmlEmbeddedMath | undefined;
}

export interface OmmlConversion {
  text: string;
  columnRows?: string[];
  diagnostics: OmmlDiagnostic[];
  limitations: string[];
  sourceCoverage: 'accounted' | 'partial';
  provenance: {
    backend: 'omml-latex';
    readability: LatexReadability;
    scope: string;
    latexRequirements: string[];
    typographyAndPlacement: string;
    symbolMappings: (OmmlSymbolEvidence & { decoded: string })[];
    symbolUnmapped: (OmmlSymbolEvidence & { marker: string })[];
    wordRunAppearance: OmmlAppearance[];
    layoutNotes: string[];
    limitations: string[];
  };
}

function sourceInvalid(message: string): never {
  throw new OmmlSourceError(message);
}

function sourceBudgetExceeded(): never {
  throw new OmmlSourceError('Source OMML exceeds the byte budget.');
}

export async function parseOmml(sourceXml: string): Promise<XmlNode> {
  if (typeof sourceXml !== 'string') return sourceInvalid('Source OMML must be XML text.');
  if (Buffer.byteLength(sourceXml) > MAX_SOURCE_BYTES) return sourceBudgetExceeded();
  async function* bytes() { yield Buffer.from(sourceXml); }
  return readXmlTree(bytes(), new XmlBudget({ corrupt: sourceInvalid, tooLarge: sourceInvalid },
    MAX_SOURCE_BYTES, OMML_MAX_DEPTH + 1, MAX_SOURCE_BYTES));
}

export async function convertOmml(sourceXml: string): Promise<OmmlConversion> {
  return renderOmml(await parseOmml(sourceXml));
}

function validateSource(root: XmlNode): void {
  if (xmlFragmentExceedsByteLimit(root, MAX_SOURCE_BYTES, false)) sourceBudgetExceeded();
  if (!OMML_NAMESPACES.has(root.ns) || root.local !== 'oMath' && root.local !== 'oMathPara') {
    throw new RangeError('Source root is not an OMML equation');
  }
  function visit(node: XmlNode, depth: number): void {
    if (depth > OMML_MAX_DEPTH) throw new RangeError('OMML nesting exceeds the conversion budget');
    for (const child of node.children) visit(child, depth + 1);
  }
  visit(root, 0);
}

function children(node: XmlNode, local: string): XmlNode[] {
  return node.children.filter(child => child.local === local && OMML_NAMESPACES.has(child.ns));
}

function hasOnlyRunPropertiesAndText(node: XmlNode, context?: OmmlRunContext): boolean {
  return node.children.every(child => OMML_NAMESPACES.has(child.ns) && (child.local === 't' || child.local === 'rPr')
    || WORD_NAMESPACES.has(child.ns) && (child.local === 'rPr' || isWordOmmlMetadata(child)) || context?.isRunProperties(child));
}

function attributes(node: XmlNode): [ns: string, name: string, value: string][] {
  const result: [string, string, string][] = [];
  for (let index = 0; index < node.attrs.length; index += 2) {
    const qname = node.attrs[index]!, colon = qname.indexOf(':');
    const ns = colon < 0 ? '' : node.scope.get(qname.slice(0, colon)) ?? (qname.startsWith('xml:') ? XML_NAMESPACE : '');
    result.push([ns, attrLocal(qname), node.attrs[index + 1]!]);
  }
  return result;
}

function attributeRecord(node: XmlNode): Record<string, string> {
  return Object.fromEntries(attributes(node).map(([ns, name, value]) => [ns ? `{${ns}}${name}` : name, value]));
}

function property(node: XmlNode, key: string, fallback: string): string {
  for (const child of node.children) {
    if (!OMML_NAMESPACES.has(child.ns) || !OMML_PROPERTIES.has(child.local)) continue;
    const valueNode = children(child, key)[0];
    if (!valueNode) continue;
    const value = attributes(valueNode).find(([ns, name]) => OMML_NAMESPACES.has(ns) && name === 'val')?.[2];
    if (value !== undefined) return value;
    if (OMML_BOOLEAN_PROPERTIES.has(key)) return '1';
    if (CHARACTER_PROPERTIES.has(key)) return '';
    return key === 'limLoc' ? 'undOvr' : fallback;
  }
  return fallback;
}

function enabled(node: XmlNode, key: string, fallback = false): boolean {
  return ENABLED_VALUES.has(property(node, key, fallback ? '1' : '0'));
}

function embeddedMathFaceIssue(run: XmlNode, direct: WordStyle, effective: WordStyle, slot: unknown): string | undefined {
  const [properties, repeatedProperties] = children(run, 'rPr');
  const styles = properties ? children(properties, 'sty') : [];
  const normal = property(run, 'nor', '0');
  if (repeatedProperties || styles.length > 1 || properties && children(properties, 'nor').length > 1 || !BOOLEAN_VALUES.has(normal)) {
    return 'ambiguous-math-run-style';
  }
  if (ENABLED_VALUES.has(normal)) return undefined;
  if (styles.length) {
    const face = MATH_STYLE_FACE.get(property(run, 'sty', ''));
    return face && face === wordFontFace(effective, slot) ? undefined : 'conflicting-math-run-style';
  }
  if ((slot === 'cs' ? direct.bCs ?? direct.iCs : direct.b ?? direct.i) !== undefined) return 'direct-word-math-face-unverified';
  return undefined;
}

function* descendants(node: XmlNode): IterableIterator<XmlNode> {
  yield node;
  for (const child of node.children) yield* descendants(child);
}

function hasEquationRowAlignment(row: XmlNode): boolean {
  for (const node of descendants(row)) {
    if (!OMML_NAMESPACES.has(node.ns) || node.local !== 'r' && node.local !== 'box') continue;
    if (enabled(node, 'aln') || children(node, `${node.local}Pr`).some(props => children(props, 'brk').length > 0)) return true;
  }
  return false;
}

function plainMathArgumentText(node: XmlNode, context?: OmmlRunContext): string | undefined {
  if (node.children.some(child => !isWordOmmlMetadata(child)
    && (!OMML_NAMESPACES.has(child.ns) || !RUN_CONTAINER_CHILDREN.has(child.local)))) return undefined;
  const runs = children(node, 'r');
  if (!runs.every(run => hasOnlyRunPropertiesAndText(run, context))) return undefined;
  return runs.flatMap(run => children(run, 't')).map(text => text.text).join('');
}

function allText(node: XmlNode): string {
  let result = node.text;
  for (const child of node.children) result += allText(child) + child.tail;
  return result;
}

class OmmlRenderer {
  private columnRows?: string[];
  private readonly diagnostics: OmmlDiagnostic[] = [];
  private readonly seenIssues = new WeakMap<XmlNode, Set<string>>();
  private readonly fragments = new WeakMap<XmlNode, string>();
  private readonly layoutNotes = new Set<string>();
  private readonly appearance = new Map<string, number[][]>();
  private readonly symbolMappings: OmmlConversion['provenance']['symbolMappings'] = [];
  private readonly symbolUnmapped: OmmlConversion['provenance']['symbolUnmapped'] = [];
  private readonly transformedText = new WeakMap<XmlNode, string>();

  constructor(private readonly root: XmlNode, private readonly runContext?: OmmlRunContext,
    private readonly wordContext?: WordOmmlContext) {}

  convert(): OmmlConversion {
    let text = this.render(this.root);
    for (const diagnostic of this.diagnostics) {
      const marker = diagnostic.marker ?? ommlGap(diagnostic.message);
      if (!text.includes(marker)) text += marker;
    }
    if (!hasNonspace(text)) text = this.issue(this.root, 'source empty', 'MATH_SOURCE_EMPTY', { reason: 'source-has-no-equation-content' });
    const readable = normalizeLatex(text), diagnostics = this.diagnostics;
    const limitations = [...new Set(diagnostics.map(diagnostic => diagnostic.message))].sort();
    const columnRows = !diagnostics.length && this.columnRows?.map(row => normalizeLatex(row).text.trim());
    return {
      text: readable.text, diagnostics, limitations, sourceCoverage: diagnostics.length ? 'partial' : 'accounted',
      ...(columnRows && { columnRows }),
      provenance: {
        backend: 'omml-latex', readability: readable.provenance,
        scope: 'single source OMML structural conversion',
        latexRequirements: ['amsmath', 'amssymb', 'unicode-math', 'Unicode TeX engine with a Unicode math font and source-language text fonts'],
        typographyAndPlacement: 'not-exactly-reconstructed', symbolMappings: this.symbolMappings, symbolUnmapped: this.symbolUnmapped,
        wordRunAppearance: Array.from(this.appearance, ([sourceXml, paths]) => ({ sourceXml, paths, scope: 'Word run text fill; color not exactly reconstructed' })),
        layoutNotes: [...this.layoutNotes].sort(), limitations,
      },
    };
  }

  private path(node: XmlNode): number[] {
    const result: number[] = [];
    for (let at: XmlNode | undefined = node; at && at !== this.root; at = at.parent) result.push(at.index);
    return result.reverse();
  }

  private fragment(node: XmlNode): string {
    let xml = this.fragments.get(node);
    if (xml === undefined) {
      xml = serializeXmlFragment(node, node !== this.root);
      this.fragments.set(node, xml);
    }
    return xml;
  }

  private issue(node: XmlNode, message: string, code = 'MATH_SOURCE_UNSUPPORTED', details: Record<string, unknown> = {}): string {
    let seen = this.seenIssues.get(node);
    if (!seen) this.seenIssues.set(node, seen = new Set());
    const key = JSON.stringify([code, message, details]);
    if (!seen.has(key)) {
      this.diagnostics.push({ ...details, code, path: this.path(node), element: node.local, message, sourceXml: this.fragment(node) });
      seen.add(key);
    }
    return typeof details.marker === 'string' ? details.marker : ommlGap(message);
  }

  private literal(node: XmlNode, value: string, enclosingFonts?: readonly MathFontCommand[], sourceSlot?: string, upright = false): string {
    if (!value) return '';
    let run: XmlNode | undefined = node;
    while (run && (run.local !== 'r' || !OMML_NAMESPACES.has(run.ns))) run = run === this.root ? undefined : run.parent;
    const [fontProps, duplicateProps] = run?.children.filter(child => child.local === 'rPr' && WORD_NAMESPACES.has(child.ns)) ?? [];
    const direct = wordProperties(fontProps), wordContext = this.wordContext, context = wordContext?.context;
    const formatting = run && wordContext?.context.runFormatting(fontProps, wordContext.paragraphStyle);
    const [fontStyle, styleIssues] = formatting ?? [direct, []];
    const projected: string[] = [];
    let scalarIndex = 0;
    for (const scalar of value) {
      const code = scalar.codePointAt(0)!, pua = isPuaCode(code);
      let decodedScalar = scalar;
      if (pua) {
        let fontResolution = duplicateProps ? { status: 'unknown', reason: 'duplicate-run-properties' }
          : styleIssues.length ? { status: 'unknown', reason: 'word-run-style-unresolved', issues: styleIssues }
          : (run && !fontStyle.fonts ? this.runContext?.resolveFont(run, code) : undefined)
            ?? resolveCharacterFont(fontStyle, code, context?.themeFonts);
        if (run && fontResolution.status === 'resolved' && context?.embeddedFonts?.has(fontResolution.name)) {
          const reason = embeddedMathFaceIssue(run, direct, fontStyle, fontResolution.slot);
          if (reason) fontResolution = { ...fontResolution, status: 'unknown', reason };
        }
        const font = fontResolution.status === 'resolved' ? fontResolution.name : undefined;
        const marker = symbolMarker(code), sourceCodepoint = marker.slice(1, -1), hex = sourceCodepoint.slice(2);
        const [decoded, proof] = this.runContext?.decodeFont?.(fontResolution, hex)
          ?? decodeWordFontSymbol(font, hex, fontStyle, context?.embeddedFonts, fontResolution.slot);
        const evidence = { ...proof, path: this.path(node), ...(sourceSlot && { sourceSlot }), scalarIndex, sourceCodepoint, fontResolution };
        if (decoded !== undefined) {
          this.symbolMappings.push({ ...evidence, decoded });
          decodedScalar = decoded;
        } else {
          this.symbolUnmapped.push({ ...evidence, marker });
          this.issue(node, `unresolved ${sourceCodepoint}`, 'SYMBOL_PUA_UNMAPPED', {
            marker: `\\text{${UNKNOWN_SYMBOL}}`, codePoint: sourceCodepoint, fontResolution,
          });
        }
      }
      if (isUnsupportedLatexScalar(decodedScalar)) this.issue(node, `unresolved ${symbolMarker(code).slice(1, -1)}`);
      projected.push(decodedScalar);
      scalarIndex++;
    }
    const text = projected.join('');
    this.transformedText.set(node, text);
    return latexText(text, { enclosing: enclosingFonts, upright });
  }

  private unexpectedTail(node: XmlNode): string {
    return hasNonspace(node.tail) ? this.issue(node, 'unexpected XML tail text') + this.literal(node, node.tail, undefined, 'tail') : '';
  }

  private content(node: XmlNode, allowed?: ReadonlySet<string>, renderer = (child: XmlNode) => this.render(child)): string {
    let result = hasNonspace(node.text) ? this.issue(node, 'unexpected XML text') + this.literal(node, node.text) : '';
    for (const child of node.children) {
      if (!OMML_NAMESPACES.has(child.ns) || !allowed?.has(child.local)) result += renderer(child);
      result += this.unexpectedTail(child);
    }
    return result;
  }

  private slot(node: XmlNode, name: string, optional = false): string {
    const found = children(node, name);
    if (found.length === 1) return this.render(found[0]!);
    if (!found.length) return optional ? '' : this.issue(node, `missing ${name}`);
    return this.issue(node, `duplicate ${name}`) + found.map(child => this.render(child)).join('');
  }

  private wordFill(node: XmlNode): string {
    const tag = node.local, attrs = wordFillAttributes(node);
    let result = '';
    if (attrs.kind === 'color') {
      if (!attrs.supported) result += this.issue(node, `unsupported Word fill color ${tag}`, 'MATH_SOURCE_UNSUPPORTED', { attributes: attributeRecord(node) });
      this.layoutNotes.add(`Word 2010 text fill: ${tag}=${attrs.value ?? 'None'}: color not exactly reconstructed`);
    } else if (!attrs.supported) {
      result += this.issue(node, `unsupported attributes on Word fill ${tag}`, 'MATH_SOURCE_UNSUPPORTED', { attributes: attributeRecord(node) });
    }
    if (hasDuplicateWordFillChoice(node)) result += this.issue(node, `duplicate Word fill choice ${tag}`);
    result += this.content(node, undefined, child => {
      if (isWordFillChild(node, child)) return this.wordFill(child);
      return this.issue(child, `unsupported Word fill ${tag}/${child.local}`) + this.render(child);
    });
    this.layoutNotes.add(`Word 2010 text fill: ${tag}: appearance retained in source XML`);
    return result;
  }

  private wordRunFill(node: XmlNode): string {
    const sourceXml = isSupportedWordFill(node) && !hasNonspace(node.tail) ? serializeXmlFragment(node, true, 'qnames') : this.fragment(node);
    const paths = this.appearance.get(sourceXml);
    if (paths) paths.push(this.path(node));
    else this.appearance.set(sourceXml, [this.path(node)]);
    return this.wordFill(node);
  }

  private propertyContent(node: XmlNode, allowed: ReadonlySet<string>): string {
    const tag = node.local, seen = new Set<string>();
    let result = node.attrs.length ? this.issue(node, `unsupported attributes on ${tag}`) : '';
    for (const child of node.children) {
      const key = child.local, name = clarkName(child);
      if (seen.has(name)) result += this.issue(child, `duplicate property ${key}`);
      seen.add(name);
      const math = OMML_NAMESPACES.has(child.ns);
      if (math && (NESTED_PROPERTIES.has(key) || tag === 'ctrlPr' && key === 'rPr')
        || WORD_NAMESPACES.has(child.ns) && (tag === 'rPr' || tag === 'ctrlPr')
        || this.runContext?.isRunProperties(child)) {
        result += this.render(child);
      } else if (!math || !allowed.has(key)) {
        result += this.issue(child, `unsupported ${tag}/${key}`) + this.literal(child, allText(child), undefined, 'subtree');
      } else {
        result += this.propertyValue(child, tag);
      }
      result += this.unexpectedTail(child);
    }
    if (hasNonspace(node.text)) result += this.issue(node, 'unexpected property text') + this.literal(node, node.text);
    return result;
  }

  private propertyValue(node: XmlNode, parentTag: string): string {
    const key = node.local, attrs = attributes(node);
    const value = attrs.find(([ns, name]) => OMML_NAMESPACES.has(ns) && name === 'val')?.[2];
    const unexpected = attrs.some(([ns, name]) => !OMML_NAMESPACES.has(ns) || name !== 'val' && !(key === 'brk' && name === 'alnAt'));
    const values = OMML_PROPERTY_VALUES.get(key);
    const invalid = value !== undefined && (OMML_BOOLEAN_PROPERTIES.has(key) && !BOOLEAN_VALUES.has(value) || values && !values.has(value));
    let result = unexpected || invalid
      ? this.issue(node, `unsupported property ${key}`, 'MATH_SOURCE_UNSUPPORTED', { attributes: attributeRecord(node) }) : '';
    if (node.children.length || hasNonspace(node.text)) result += this.issue(node, 'unexpected property content') + this.content(node);
    if (OMML_LAYOUT_PROPERTIES.has(key)) this.layoutNotes.add(`${parentTag}/${key}=${value ?? 'None'}: placement/typography not exactly reconstructed`);
    if (key === 'argSz' || key === 'aln' && (value === undefined || ENABLED_VALUES.has(value))) {
      this.layoutNotes.add(`${parentTag}/${key}: source XML retains layout preference`);
    }
    return result;
  }

  private render(node: XmlNode, enclosingFonts?: readonly MathFontCommand[], upright = false): string {
    const tag = node.local, math = OMML_NAMESPACES.has(node.ns);
    if (isWordRunTextFill(node)) return this.wordRunFill(node);
    if (isWordOmmlMetadata(node)) {
      if (tag === 'lastRenderedPageBreak' || tag === 'rStyle' || tag === 'br') this.layoutNotes.add(`Word math metadata: ${tag}`);
      return '';
    }
    if (WORD_NAMESPACES.has(node.ns) && OMML_WORD_PROPERTIES.has(tag)) {
      this.layoutNotes.add(`Word run property: ${tag}`);
      const invalidFonts = tag === 'rFonts' && (node.parent?.local !== 'rPr' || !WORD_NAMESPACES.has(node.parent.ns)
        || node.children.length > 0 || attributes(node).some(([ns, name]) => !WORD_NAMESPACES.has(ns) || !WORD_FONT_ATTRIBUTES.has(name)));
      return (invalidFonts ? this.issue(node, 'unsupported Word run fonts') : '') + this.content(node);
    }
    if (this.runContext?.isRunProperties(node)) {
      this.layoutNotes.add('DrawingML run properties: typography/placement retained in source XML');
      return this.hostAppearance(node);
    }
    if (WORD_NAMESPACES.has(node.ns) && tag === 'object' && this.wordContext?.resolveEmbeddedMath) {
      const embedded = this.wordContext.resolveEmbeddedMath(node);
      if (embedded) {
        this.layoutNotes.add('Nested Word embedded equation object decoded within OMML');
        return `{${embedded.latex}}`;
      }
    }
    if (!math) return this.unknown(node);
    const props = OMML_PROPERTIES.get(tag);
    if (props) return this.propertyContent(node, props);
    if (tag === 'mcs' || tag === 'mc') return this.content(node);
    const slots = OMML_SLOTS.get(tag);
    if (!slots && tag !== 't' && tag !== 'r' && !CONTAINERS.has(tag)) {
      if (node.attrs.length) this.issue(node, `unsupported attributes on ${tag}`, 'MATH_SOURCE_UNSUPPORTED',
        { attributes: attributeRecord(node), marker: '' });
      return this.unknown(node);
    }
    const attrs = node.attrs.length && !(tag === 't' && attributes(node).every(([ns, name]) => ns === XML_NAMESPACE && name === 'space'))
      ? this.issue(node, `unsupported attributes on ${tag}`, 'MATH_SOURCE_UNSUPPORTED', { attributes: attributeRecord(node) }) : '';
    if (tag === 't') {
      return attrs + this.literal(node, node.text, enclosingFonts, undefined, upright) + node.children.map(child =>
        this.issue(child, 'child inside math text') + this.render(child) + this.unexpectedTail(child)).join('');
    }
    if (CONTAINERS.has(tag)) return attrs + this.content(node);
    if (tag === 'r') return attrs + this.run(node, Boolean(attrs));
    if (!slots) return attrs + this.unknown(node);
    const extra = attrs + this.content(node, slots);
    const value = this.structure(node, slots);
    return value + extra + (tag === 'm' && new Set(children(node, 'mr').map(row => children(row, 'e').length)).size > 1
      ? this.issue(node, 'ragged matrix rows') : '');
  }

  private unknown(node: XmlNode): string {
    return this.issue(node, `uninterpreted ${node.local}`) + this.literal(node, node.text) + node.children.map(child =>
      this.render(child) + (hasNonspace(child.tail) ? this.literal(child, child.tail, undefined, 'tail') : '')).join('');
  }

  private hostAppearance(node: XmlNode): string {
    return this.content(node, undefined, child => this.runContext?.isAppearance(child) ? this.hostAppearance(child) : this.render(child));
  }

  private run(node: XmlNode, hasUnexpectedAttributes: boolean): string {
    const prior = this.diagnostics.length;
    const script = RUN_SCRIPT.get(property(node, 'scr', 'roman')), style = property(node, 'sty', 'i');
    const fonts: MathFontCommand[] = [];
    if (style === 'b' || style === 'bi') fonts.push(style === 'bi' || script ? 'boldsymbol' : 'mathbf');
    if (script) fonts.push(script);
    const normal = enabled(node, 'nor'), upright = style === 'p' && !script && !normal;
    const value = this.content(node, undefined, child => this.render(child, fonts, upright));
    if (!value) return '';
    if (normal && prior === this.diagnostics.length && !hasUnexpectedAttributes && hasOnlyRunPropertiesAndText(node, this.runContext)) {
      const source = children(node, 't').map(child => this.transformedText.get(child) ?? child.text).join('');
      return `\\text{${escapeLatexText(source)}}`;
    }
    return wrapMathFont(value, fonts);
  }

  private structure(node: XmlNode, slots: ReadonlySet<string>): string {
    const tag = node.local;
    const body = () => this.slot(node, 'e');
    switch (tag) {
      case 'f': {
        const num = this.slot(node, 'num'), den = this.slot(node, 'den');
        switch (property(node, 'type', 'bar')) {
          case 'noBar': case 'nobar': return `\\genfrac{}{}{0pt}{}{${num}}{${den}}`;
          case 'lin': return `{${num}}/{${den}}`;
          case 'skw': return `{}^{${num}}\\! / \\!{}_{${den}}`;
          default: return `\\frac{${num}}{${den}}`;
        }
      }
      case 'sSub':
      case 'sSup':
      case 'sSubSup':
      case 'sPre': {
        const sub = slots.has('sub') && !enabled(node, 'subHide') ? `_{${this.slot(node, 'sub')}}` : '';
        const sup = slots.has('sup') && !enabled(node, 'supHide') ? `^{${this.slot(node, 'sup')}}` : '';
        return tag === 'sPre' ? `{}${sub}${sup}{${body()}}` : `${scriptBase(body())}${sub}${sup}`;
      }
      case 'rad': {
        const degree = enabled(node, 'degHide') ? '' : this.slot(node, 'deg', true);
        return `\\sqrt${degree ? rootIndex(degree) : ''}{${body()}}`;
      }
      case 'd': return this.delimiter(node);
      case 'nary': return this.nary(node);
      case 'limLow':
      case 'limUpp': return `\\${tag === 'limLow' ? 'underset' : 'overset'}{${this.slot(node, 'lim')}}{${body()}}`;
      case 'func': {
        const name = this.functionName(node), argument = body();
        if (argument === '(' && plainMathArgumentText(children(node, 'e')[0]!, this.runContext) === '(') return `${name}(`;
        return `${name} {${argument}}`;
      }
      case 'm':
      case 'mr':
      case 'eqArr': return this.matrix(node);
      case 'acc': {
        const character = property(node, 'chr', '\u0302');
        if (character === '\u033f') return `\\overline{\\overline{${body()}}}`;
        const command = ACCENTS.get(character);
        return command ? `\\${command}{${body()}}` : this.issue(node, 'unsupported accent', 'MATH_SOURCE_UNSUPPORTED', { character })
          + `\\overset{${this.literal(node, character, undefined, 'chr')}}{${body()}}`;
      }
      case 'bar': {
        const fallback = children(node, 'barPr').length ? 'bot' : 'top';
        return `\\${property(node, 'pos', fallback) === 'bot' ? 'underline' : 'overline'}{${body()}}`;
      }
      case 'groupChr': {
        const character = property(node, 'chr', '⏟'), position = property(node, 'pos', 'bot');
        const command = GROUP_CHARACTERS.get(`${character}:${position}`);
        if (command) return `\\${command}{${body()}}`;
        const stacked = `\\${position === 'bot' ? 'underset' : 'overset'}{${this.literal(node, character, undefined, 'chr')}}{${body()}}`;
        if (GROUP_STACK_CHARACTERS.has(character)) return stacked;
        return this.issue(node, 'unsupported group character', 'MATH_SOURCE_UNSUPPORTED', { character, position }) + stacked;
      }
      case 'box': return `{${body()}}`;
      case 'borderBox': {
        const changed = [...OMML_PROPERTIES.get('borderBoxPr')!].some(key => enabled(node, key));
        return `${changed ? this.issue(node, 'border box edge/strike properties') : ''}\\boxed{${body()}}`;
      }
      case 'phant': {
        const visible = enabled(node, 'show', true);
        if (visible && enabled(node, 'zeroWid') && !enabled(node, 'zeroAsc') && !enabled(node, 'zeroDesc')) {
          const bases = children(node, 'e');
          const slash = bases.length === 1 ? plainMathArgumentText(bases[0]!, this.runContext) : undefined;
          const siblings = node.parent?.children;
          const hasFollowing = !!siblings && node.index + 1 < siblings.length;
          if (slash && /^[⧸/╱]$/u.test(slash) && hasFollowing) return '\\not ';
        }
        const value = `${visible ? '' : '\\phantom'}{${body()}}`;
        return PHANTOM_DIMENSIONS.some(key => enabled(node, key)) ? this.issue(node, 'unsupported phantom dimensions') + value : value;
      }
      default: throw new TypeError(`OMML structure renderer is missing for ${tag}.`);
    }
  }

  private delimiter(node: XmlNode): string {
    const begin = property(node, 'begChr', '('), end = property(node, 'endChr', ')');
    const args = children(node, 'e');
    let body: string;
    if (args.length) {
      const separator = this.literal(node, property(node, 'sepChr', '|'), undefined, 'sepChr');
      body = args.map(child => this.render(child)).join(separator);
    } else body = this.slot(node, 'e');
    const left = DELIMITERS.get(begin), right = DELIMITERS.get(end);
    if (left === undefined || right === undefined) {
      return this.issue(node, 'unsupported delimiter', 'MATH_SOURCE_UNSUPPORTED', { begin, end })
        + this.literal(node, begin, undefined, 'begChr') + body + this.literal(node, end, undefined, 'endChr');
    }
    if (/[（）]/.test(begin + end)) this.layoutNotes.add('Fullwidth delimiter: width not exactly reconstructed; source XML retains the glyph');
    return mathFence(left, body, right);
  }

  private nary(node: XmlNode): string {
    const character = property(node, 'chr', '∫'), command = naryCommand(character);
    const operator = command ? `\\${command}` : this.issue(node, 'unsupported nary character', 'MATH_SOURCE_UNSUPPORTED', { character })
      + this.literal(node, character, undefined, 'chr');
    const sub = this.slot(node, 'sub', true), sup = this.slot(node, 'sup', true);
    return operator + (sub && !enabled(node, 'subHide') ? `_{${sub}}` : '') + (sup && !enabled(node, 'supHide') ? `^{${sup}}` : '')
      + ` {${this.slot(node, 'e')}}`;
  }

  private functionName(node: XmlNode): string {
    const name = this.slot(node, 'fName'), names = children(node, 'fName');
    if (names.length !== 1) return name;
    const readable = normalizeLatex(name).text;
    // In an explicit fName, styled mathematical alphabets can still
    // spell an operator. Preserve its weight and any limit or base.
    const styled = /^\\(?:mathbf|boldsymbol)\{([A-Za-z]+)\}(?=$|[_^])/u.exec(readable);
    if (styled && MATH_FUNCTIONS.has(styled[1]!)) {
      return '\\boldsymbol{\\' + styled[1] + '}' + readable.slice(styled[0].length);
    }
    const rawName = plainMathArgumentText(names[0]!, this.runContext);
    if (!rawName || !/^[A-Za-z]+$/.test(rawName)) return name;
    if (readable !== rawName && readable !== `\\mathrm{${rawName}}` && readable !== `\\text{${rawName}}`) return name;
    return MATH_FUNCTIONS.has(rawName) ? `\\${rawName}` : `\\operatorname{${rawName}}`;
  }

  private isWholeEquation(node: XmlNode): boolean {
    const equation = node.parent;
    if (!equation || equation.local !== 'oMath' || !OMML_NAMESPACES.has(equation.ns) || equation.children.length !== 1
      || hasNonspace(equation.text) || hasNonspace(node.tail)) return false;
    if (equation === this.root) return true;
    return this.root.local === 'oMathPara' && equation.parent === this.root && !hasNonspace(this.root.text)
      && this.root.children.every(child => !hasNonspace(child.tail)
        && (child === equation || child.local === 'oMathParaPr' && OMML_NAMESPACES.has(child.ns)));
  }

  private matrix(node: XmlNode): string {
    const tag = node.local, slot = tag === 'm' ? 'mr' : 'e';
    const values = children(node, slot);
    if (!values.length) return this.issue(node, `missing ${slot}`);
    const rows = values.map(child => this.render(child));
    if (tag === 'mr') return rows.join(' & ');
    if (tag === 'eqArr' && rows.length === 1 && this.isWholeEquation(node) && !hasEquationRowAlignment(values[0]!)) return rows[0]!;
    if (tag === 'm' && values.length >= 2 && values.length <= 32 && this.isWholeEquation(node)
      && values.every(row => children(row, 'e').length === 1)) this.columnRows = rows;
    const env = tag === 'm' ? 'matrix' : 'gathered';
    return `\\begin{${env}}${rows.join(' \\\\ ')}\\end{${env}}`;
  }
}

export function renderOmml(root: XmlNode, runContext?: OmmlRunContext, wordContext?: WordOmmlContext): OmmlConversion {
  validateSource(root);
  return new OmmlRenderer(root, runContext, wordContext).convert();
}
