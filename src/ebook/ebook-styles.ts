import type { DefaultTreeAdapterMap } from 'parse5';
import { ebookCssImports, type EbookCssImport } from './ebook-css-resources.js';

type Element = DefaultTreeAdapterMap['element'];
export interface EbookStylesheet { href: string; source: string; unevaluated: string[] }
export interface StyleEvidence { property: string; value: string; selector: string; href: string; important: boolean; inherited?: boolean }
export interface EbookStyle { values: Record<string, string>; evidence: StyleEvidence[]; own: Record<string, string> }
interface Declaration { property: string; value: string; important: boolean }
interface Rule { selector: string; parts: string[]; relations: string[]; specificity: number; declarations: Declaration[]; key: string }
export interface EbookFontFace { family: string; descriptors: ReadonlyMap<string, string>; href: string }
export type StylesheetImportResolver = (baseHref: string, reference: string) => { css: string; resolvedHref: string; uncertainFonts?: boolean } | undefined;
interface CompiledStylesheet { rules: Rule[]; unevaluated: string[]; faces: Omit<EbookFontFace, 'href'>[]; imports: EbookCssImport[]; uncertainFonts: boolean }
const inherited = new Set(['color', 'font-size', 'font-family', 'font-style', 'font-weight', 'line-height', 'text-align', 'text-indent', 'visibility', 'writing-mode', '-webkit-writing-mode', 'list-style-type']);
const properties = new Set([...inherited, 'display', 'opacity', 'height', 'width', 'text-decoration', 'vertical-align', 'background-image', 'margin-top', 'margin-right', 'margin-bottom', 'margin-left', 'padding-top', 'padding-right', 'padding-bottom', 'padding-left']);
const attribute = (node: Element, name: string) => node.attrs.find(item => item.name === name)?.value ?? '';

const HTML_FONT_SIZES: Readonly<Record<string, string>> = {
  '1': '0.63em', '2': '0.83em', '3': '1em', '4': '1.17em', '5': '1.5em', '6': '2em', '7': '3em',
  '-2': '0.63em', '-1': '0.83em', '+0': '1em', '+1': '1.17em', '+2': '1.5em', '+3': '2em', '+4': '3em',
};
const ALIGNABLE_TAGS = new Set(['p', 'div', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'td', 'th', 'caption', 'blockquote']);
const UNIFORM_HEADING_WRAPPERS = new Set(['font', 'b', 'strong', 'span', 'a']);

function withoutComments(source: string) {
  let result = '', quote = '';
  for (let i = 0; i < source.length; i++) {
    const char = source[i]!;
    if (char === '\\') { result += source.slice(i, i + 2); i++; continue; }
    if (quote) { result += char; if (char === quote) quote = ''; continue; }
    if (char === '"' || char === "'") { quote = char; result += char; }
    else if (char === '/' && source[i + 1] === '*') { const end = source.indexOf('*/', i + 2); if (end < 0) break; i = end + 1; }
    else result += char;
  }
  return result;
}

function split(source: string, separator: string): string[] {
  const result: string[] = []; let start = 0, quote = '', depth = 0;
  for (let i = 0; i < source.length; i++) {
    const char = source[i]!;
    if (char === '\\') { i++; continue; }
    if (quote) { if (char === quote) quote = ''; continue; }
    if (char === '"' || char === "'") { quote = char; continue; }
    if (char === '(' || char === '[') depth++;
    else if (char === ')' || char === ']') depth--;
    else if (!depth && char === separator) { result.push(source.slice(start, i)); start = i + 1; }
  }
  result.push(source.slice(start)); return result;
}
function declarations(source: string): Declaration[] {
  const result: Declaration[] = [];
  for (const item of split(withoutComments(source), ';')) {
    const match = /^\s*([\w-]+)\s*:\s*([\s\S]*?)\s*$/.exec(item); if (!match) continue;
    const property = match[1]!.toLowerCase(), important = /!\s*important\s*$/i.test(match[2]!);
    const value = match[2]!.replace(/!\s*important\s*$/i, '').trim(); if (!value) continue;
    if (property === 'margin' || property === 'padding') {
      const parts = value.split(/\s+/); if (parts.length > 4 || parts.some(part => /[()]/.test(part))) continue;
      for (const [index, side] of ['top', 'right', 'bottom', 'left'].entries()) result.push({ property: `${property}-${side}`, value: parts[index] ?? parts[index === 2 ? 0 : 1] ?? parts[0]!, important });
    } else if (property === 'list-style') {
      const type = value.split(/\s+/).find(part => /^(?:none|disc|circle|square|decimal|lower-alpha|upper-alpha|lower-roman|upper-roman)$/.test(part));
      if (type) result.push({ property: 'list-style-type', value: type, important });
    } else if (property === 'background') {
      if (/\burl\s*\(/i.test(value)) result.push({ property: 'background-image', value, important });
      else if (/\bnone\b/i.test(value)) result.push({ property: 'background-image', value: 'none', important });
    } else if (properties.has(property)) result.push({ property, value, important });
  }
  return result;
}
function selector(value: string): Pick<Rule, 'parts' | 'relations' | 'specificity'> | undefined {
  if (value.length > 4096 || !/^[\w.*#\s>\-]+$/.test(value)) return;
  const parts = value.trim().split(/\s*(>)\s*|\s+/).filter(Boolean), compounds: string[] = [], relations: string[] = [];
  let relation = ' ';
  for (const part of parts) {
    if (part === '>') { if (!compounds.length || relation === '>') return; relation = '>'; continue; }
    if (!/^(?:[a-z][\w-]*|\*)?(?:[.#][\w-]+)*$/i.test(part) || !part) return;
    if (compounds.length) relations.push(relation); compounds.push(part); relation = ' ';
  }
  if (!compounds.length || compounds.length > 64 || relation === '>') return;
  const specificity = compounds.reduce((sum, part) => sum + (part.match(/#/g)?.length ?? 0) * 1e9 + (part.match(/\./g)?.length ?? 0) * 1e5 + (/^[a-z]/i.test(part) ? 1 : 0), 0);
  return { parts: compounds, relations, specificity };
}
function compound(node: Element, value: string) {
  const type = /^[\w-]+/.exec(value)?.[0]; if (type && node.tagName !== type.toLowerCase()) return false;
  for (const match of value.matchAll(/([.#])([\w-]+)/g)) if (match[1] === '#' ? attribute(node, 'id') !== match[2] : !attribute(node, 'class').split(/\s+/).includes(match[2]!)) return false;
  return true;
}
function matches(node: Element, rule: Rule, index = rule.parts.length - 1, memo = new WeakMap<Element, Map<number, boolean>>()): boolean {
  const stored = memo.get(node)?.get(index); if (stored !== undefined) return stored;
  const remember = (value: boolean) => { const entries = memo.get(node) ?? new Map<number, boolean>(); entries.set(index, value); memo.set(node, entries); return value; };
  if (!compound(node, rule.parts[index]!)) return remember(false);
  if (!index) return remember(true);
  let parent = node.parentNode;
  while (parent && 'tagName' in parent) {
    if (matches(parent, rule, index - 1, memo)) return remember(true);
    if (rule.relations[index - 1] === '>') return remember(false);
    parent = parent.parentNode;
  }
  return remember(false);
}

export class EbookStylesheetCache {
  private readonly compiled = new Map<string, CompiledStylesheet>();

  constructor(private readonly maxRules: number, private readonly exceeded: () => never) {}

  get(source: string): CompiledStylesheet {
    const cached = this.compiled.get(source);
    if (cached) {
      this.compiled.delete(source);
      this.compiled.set(source, cached);
      return cached;
    }
    const sheet: CompiledStylesheet = { rules: [], unevaluated: [], faces: [], imports: [], uncertainFonts: false };
    const css = withoutComments(source), ranges: { selector: string; body: string; nested: boolean }[] = [];
    let start = 0, body = 0, depth = 0, quote = '', nested = false, head = '';
    for (let i = 0; i < css.length; i++) {
      const char = css[i]!; if (char === '\\') { i++; continue; }
      if (quote) { if (char === quote) quote = ''; continue; }
      if (char === '"' || char === "'") { quote = char; continue; }
      if (!depth && char === ';') { const statement = css.slice(start, i + 1).trim(); if (statement) sheet.unevaluated.push(statement); start = i + 1; }
      else if (char === '{') { if (!depth) { head = css.slice(start, i).trim(); body = i + 1; nested = false; } else nested = true; depth++; }
      else if (char === '}' && depth && !--depth) { ranges.push({ selector: head, body: css.slice(body, i), nested }); start = i + 1; }
    }
    if (css.slice(start).trim()) sheet.unevaluated.push(css.slice(start).trim());
    try { sheet.imports = ebookCssImports(source); } catch { sheet.uncertainFonts = true; }
    const recognizedImports = new Set(sheet.imports.map(item => withoutComments(item.statement).trim()));
    sheet.uncertainFonts ||= sheet.unevaluated.some(statement =>
      /@layer\b/i.test(statement) || (/@import\b/i.test(statement) && !recognizedImports.has(statement)));
    for (const range of ranges) {
      if (!range.nested && /^@font-face$/i.test(range.selector)) {
        if (sheet.rules.length + sheet.faces.length >= this.maxRules) this.exceeded();
        const descriptors = new Map<string, string>();
        for (const item of split(range.body, ';')) {
          const at = item.indexOf(':');
          if (at > 0) descriptors.set(item.slice(0, at).trim().toLowerCase(), item.slice(at + 1).trim());
        }
        const family = cssFamilyName(descriptors.get('font-family') ?? '');
        if (family) sheet.faces.push({ family, descriptors }); else sheet.uncertainFonts = true;
        continue;
      }
      const affectsFont = /(?:^|[;{])\s*(?:font(?:-family|-weight|-style|-stretch|-variation-settings)?|all)\s*:|@font-face/i.test(range.body);
      if (range.nested || range.selector.startsWith('@')) {
        if (affectsFont) sheet.uncertainFonts = true;
        sheet.unevaluated.push(range.selector); continue;
      }
      if (unresolvedFontStyle(range.body)) sheet.uncertainFonts = true;
      const values = declarations(range.body);
      for (const value of split(range.selector, ',').map(item => item.trim())) {
        const parsed = selector(value); if (!parsed) { if (affectsFont) sheet.uncertainFonts = true; sheet.unevaluated.push(value); continue; }
        if (sheet.rules.length + sheet.faces.length >= this.maxRules) this.exceeded();
        const last = parsed.parts.at(-1)!, id = /#([\w-]+)/.exec(last)?.[1], cls = /\.([\w-]+)/.exec(last)?.[1], type = /^[a-z][\w-]*/i.exec(last)?.[0];
        const key = id ? `#${id}` : cls ? `.${cls}` : type ? type.toLowerCase() : '*';
        sheet.rules.push({ selector: value, ...parsed, declarations: values, key });
      }
    }
    if (source.length <= 512 * 1024 && sheet.rules.length + sheet.faces.length <= 4_096) {
      if (this.compiled.size >= 32) this.compiled.delete(this.compiled.keys().next().value!);
      this.compiled.set(source, sheet);
    }
    return sheet;
  }
}

function unresolvedFontStyle(css: string) {
  return /(?:^|;)\s*(?:font|font-(?:stretch|variation-settings|feature-settings|variant(?:-[\w-]+)?)|all)\s*:/i.test(css);
}

function cssFamilyName(value: string): string | undefined {
  const family = value.trim();
  const quoted = /^(?:"([^"\\]+)"|'([^'\\]+)')$/u.exec(family);
  return (quoted ? quoted[1] ?? quoted[2] : /^[\p{L}\p{N}_-]+(?:\s+[\p{L}\p{N}_-]+)*$/u.test(family) ? family : undefined)?.toLowerCase();
}

export class EbookStyles {
  readonly stylesheets: EbookStylesheet[] = [];
  private readonly rules: { rule: Rule; href: string }[] = [];
  private readonly candidates = new Map<string, number[]>();
  private readonly cache = new WeakMap<Element, EbookStyle>();
  private readonly faces = new Map<string, EbookFontFace[]>();
  private readonly sheetBases = new Map<string, string>();
  private faceCount = 0;
  uncertainFonts = false;

  constructor(private readonly maxRules: number, private readonly exceeded: () => never, private readonly sheets: EbookStylesheetCache) {}

  baseHref(originHref: string, fallback: string): string {
    return this.sheetBases.get(originHref) ?? fallback;
  }

  add(href: string, source: string, options?: { baseHref?: string; resolveImport?: StylesheetImportResolver; maxImportDepth?: number }) {
    const topBase = options?.baseHref ?? href;
    const maxDepth = options?.maxImportDepth ?? 32;
    const applySheet = (displayHref: string, canonicalBase: string, css: string, isRoot: boolean, activeStack: Set<string>, depth: number) => {
      const { rules, unevaluated, faces, imports, uncertainFonts } = this.sheets.get(css);
      const resolvedStatements = new Set<string>();
      for (const imp of imports) {
        if (imp.conditional || !options?.resolveImport || depth >= maxDepth) {
          this.uncertainFonts = true;
          continue;
        }
        const loaded = options.resolveImport(canonicalBase, imp.source);
        if (!loaded || activeStack.has(loaded.resolvedHref)) {
          this.uncertainFonts = true;
          continue;
        }
        resolvedStatements.add(withoutComments(imp.statement).trim());
        if (loaded.uncertainFonts) this.uncertainFonts = true;
        activeStack.add(loaded.resolvedHref);
        applySheet(loaded.resolvedHref, loaded.resolvedHref, loaded.css, false, activeStack, depth + 1);
        activeStack.delete(loaded.resolvedHref);
      }
      if (this.rules.length + this.faceCount + rules.length + faces.length > this.maxRules) this.exceeded();
      this.faceCount += faces.length;
      this.uncertainFonts ||= uncertainFonts;
      this.sheetBases.set(displayHref, canonicalBase);
      for (const face of faces) {
        const entries = this.faces.get(face.family) ?? [];
        entries.push({ ...face, href: canonicalBase });
        this.faces.set(face.family, entries);
      }
      if (isRoot) {
        this.stylesheets.push({ href, source: css, unevaluated: unevaluated.filter(statement => !resolvedStatements.has(statement)) });
      }
      for (const rule of rules) {
        const indexes = this.candidates.get(rule.key) ?? [];
        indexes.push(this.rules.length);
        this.candidates.set(rule.key, indexes);
        this.rules.push({ rule, href: displayHref });
      }
    };
    applySheet(href, topBase, source, true, new Set([topBase]), 0);
  }

  fontFaces(node: Element): readonly EbookFontFace[] {
    if (this.uncertainFonts) return [];
    for (let item: Element | undefined = node; item; item = item.parentNode && 'tagName' in item.parentNode ? item.parentNode : undefined) {
      if (unresolvedFontStyle(attribute(item, 'style')) || item.tagName === 'font' && attribute(item, 'face')) return [];
    }
    const family = cssFamilyName(split(this.style(node).values['font-family'] ?? '', ',')[0] ?? '');
    return family ? this.faces.get(family) ?? [] : [];
  }

  fontTraits(node: Element): { weight: string; style: string } {
    let weight: string | undefined, style: string | undefined;
    for (let item: Element | undefined = node; item && (!weight || !style);
      item = item.parentNode && 'tagName' in item.parentNode ? item.parentNode : undefined) {
      const own = this.style(item).own;
      const local = (key: string, implicit?: string) => {
        const value = own[key]?.toLowerCase();
        if (value === 'inherit' || value === 'unset') return;
        return value === 'initial' ? 'normal' : value ?? implicit;
      };
      weight ??= local('font-weight', /^(?:b|strong|th|h[1-6])$/.test(item.tagName) ? 'bold' : undefined);
      style ??= local('font-style', /^(?:i|em|cite|var|dfn|address)$/.test(item.tagName) ? 'italic' : undefined);
    }
    return { weight: weight ?? 'normal', style: style ?? 'normal' };
  }

  style(node: Element): EbookStyle {
    const cached = this.cache.get(node); if (cached) return cached;
    const parent = node.parentNode && 'tagName' in node.parentNode ? this.style(node.parentNode) : undefined;
    const values: Record<string, string> = {}, own: Record<string, string> = {}, evidence = new Map<string, StyleEvidence>(), ranks = new Map<string, number>();
    if (parent) for (const [property, value] of Object.entries(parent.values)) if (inherited.has(property)) {
      values[property] = value;
      const from = parent.evidence.find(item => item.property === property); if (from) evidence.set(property, { ...from, inherited: true });
    }
    const apply = (items: Declaration[], specificity: number, rule: string, href: string) => {
      for (const item of items) {
        const rank = (item.important ? 1e15 : 0) + specificity; if (rank < (ranks.get(item.property) ?? -Infinity)) continue;
        ranks.set(item.property, rank); own[item.property] = item.value;
        const value = item.value === 'inherit' || item.value === 'unset' && inherited.has(item.property) ? parent?.values[item.property] : /^(?:initial|unset)$/.test(item.value) ? undefined : item.value;
        if (value === undefined) delete values[item.property]; else values[item.property] = value;
        evidence.set(item.property, { property: item.property, value: item.value, selector: rule, href, important: item.important });
      }
    };
    const hints: Declaration[] = [];
    if (node.tagName === 'font') {
      const size = HTML_FONT_SIZES[attribute(node, 'size').trim()];
      if (size) hints.push({ property: 'font-size', value: size, important: false });
    } else if (ALIGNABLE_TAGS.has(node.tagName)) {
      const align = attribute(node, 'align').trim().toLowerCase();
      if (align === 'left' || align === 'right' || align === 'center' || align === 'justify') {
        hints.push({ property: 'text-align', value: align, important: false });
      }
    }
    if (hints.length) apply(hints, -1, '[presentational]', '#html-presentational');
    const indexes = new Set<number>();
    for (const key of ['*', node.tagName, `#${attribute(node, 'id')}`, ...attribute(node, 'class').split(/\s+/).filter(Boolean).map(value => `.${value}`)]) for (const index of this.candidates.get(key) ?? []) indexes.add(index);
    for (const index of [...indexes].sort((a, b) => a - b)) { const { rule, href } = this.rules[index]!; if (matches(node, rule)) apply(rule.declarations, rule.specificity, rule.selector, href); }
    const inline = attribute(node, 'style');
    if (inline) apply(declarations(inline), 1e13, '[style]', '#inline');
    const result = { values, own, evidence: [...evidence.values()] }; this.cache.set(node, result); return result;
  }
}

const CSS_FONT_SIZE_KEYWORDS: Readonly<Record<string, number>> = {
  large: 1.2, 'x-large': 1.5, 'xx-large': 2, 'xxx-large': 3,
};
function spacingEm(value: string | undefined) {
  return value && /^-?(?:\d*\.)?\d+(?:r?em)?$/i.test(value) ? Number.parseFloat(value) : undefined;
}
function fontSizeEm(value: string | undefined): number | undefined {
  if (!value) return undefined;
  const trimmed = value.trim().toLowerCase();
  if (Object.hasOwn(CSS_FONT_SIZE_KEYWORDS, trimmed)) return CSS_FONT_SIZE_KEYWORDS[trimmed];
  if (/^-?(?:\d*\.)?\d+%$/.test(trimmed)) return Number.parseFloat(trimmed) / 100;
  return spacingEm(trimmed);
}
export function styleHeading(style: EbookStyle, options?: { allowMarginOnly?: boolean; tocTargeted?: boolean }): number | undefined {
  const size = fontSizeEm(style.own['font-size']);
  const bold = /^(?:bold|[6-9]00)$/.test(style.values['font-weight'] ?? '');
  const centered = style.values['text-align'] === 'center';
  if (size !== undefined && size >= 1.2 && (centered || bold || options?.tocTargeted)) return size >= 1.7 ? 1 : 2;
  if (options?.allowMarginOnly !== false && centered && (spacingEm(style.own['margin-top']) ?? 0) >= 1 && (spacingEm(style.own['margin-bottom']) ?? 0) >= 0.5) return 3;
  return undefined;
}
/**
 * Detect a heading on a paragraph or leaf block whose entire visible text is wrapped
 * in a uniform presentational/styled inline chain (e.g. MOBI6 `<p><font size="7"><b>Title</b></font></p>`
 * or EBPAJ `<p id="toc-001"><span class="font-1em30">Chapter 1</span></p>`).
 */
export function uniformInlineHeading(node: Element, styles: EbookStyles, options?: { tocTargeted?: boolean }): number | undefined {
  const outer = styles.style(node);
  let current: Element = node;
  let size: number | undefined;
  let bold = /^(?:bold|[6-9]00)$/.test(outer.values['font-weight'] ?? '');
  const centered = outer.values['text-align'] === 'center';
  for (let depth = 0; depth < 8; depth++) {
    const meaningful = current.childNodes.filter(child => {
      if ('value' in child) return child.nodeName === '#text' && Boolean(child.value.trim());
      if (!('tagName' in child)) return false;
      if (child.tagName === 'a' && !child.childNodes.length) return false;
      return true;
    });
    if (meaningful.length !== 1) break;
    const only = meaningful[0]!;
    if (!('tagName' in only) || !UNIFORM_HEADING_WRAPPERS.has(only.tagName)) break;
    current = only;
    const style = styles.style(current);
    const localSize = fontSizeEm(style.own['font-size']);
    if (localSize !== undefined) size = localSize;
    if (current.tagName === 'b' || current.tagName === 'strong' || /^(?:bold|[6-9]00)$/.test(style.own['font-weight'] ?? '')) {
      bold = true;
    } else if (/^(?:normal|[1-5]00)$/.test(style.own['font-weight'] ?? '')) {
      bold = false;
    }
  }
  if (size !== undefined && size >= 1.2 && (centered || bold || options?.tocTargeted)) return size >= 1.7 ? 1 : 2;
  return undefined;
}
export function styleIndented(style: EbookStyle) { return (spacingEm(style.own['margin-left']) ?? 0) >= 1 && (spacingEm(style.own['margin-right']) ?? 0) >= 1; }
export function inlineScript(tag: string, style: EbookStyle): 'sub' | 'super' | undefined {
  const alignment = style.values['vertical-align'];
  if (alignment === 'sub' || alignment === 'super') return alignment;
  if (alignment !== undefined) return undefined;
  return tag === 'sub' ? 'sub' : tag === 'sup' ? 'super' : undefined;
}

export function isSmallerInlineStyle(style: EbookStyle, parent?: EbookStyle): boolean {
  const value = style.own['font-size'];
  if (!value) return false;
  if (value === 'smaller') return true;
  const length = /^((?:\d*\.)?\d+)(em|%|rem|px|pt)$/u.exec(value);
  if (!length) return false;
  const amount = Number(length[1]), unit = length[2];
  if (unit === '%') return amount < 100;
  if (unit === 'em') return amount < 1;
  const parentValue = /^((?:\d*\.)?\d+)(rem|px|pt)$/u.exec(parent?.values['font-size'] ?? '');
  if (!parentValue) return false;
  const parentAmount = Number(parentValue[1]), parentUnit = parentValue[2];
  if (unit === parentUnit) return amount < parentAmount;
  if (unit === 'rem' || parentUnit === 'rem') return false;
  return amount * (unit === 'pt' ? 4 / 3 : 1) < parentAmount * (parentUnit === 'pt' ? 4 / 3 : 1);
}
