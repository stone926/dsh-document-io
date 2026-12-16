import { hasPua, isPuaCode, symbolMarker } from '../font/symbol-maps.js';
import { applyThemeColorTint, readDrawingThemeColors, readDrawingThemeFonts } from '../font/font-theme.js';
import { decodeWordFontSymbol } from './word-fonts.js';
import type { WordEmbeddedFonts } from './word-fonts.js';
import { isWord, WORD_NAMESPACES, wordChild } from './word-package.js';
import { attr, attrLocal, someNode } from './word-xml.js';
import type { XmlNode } from './word-xml.js';

export type WordStyle = Record<string, unknown>;

type Fonts = Record<string, string | undefined>;

export function integer(value: string | undefined | null, fallback = 0): number {
  if (typeof value !== 'string') return fallback;
  const text = value.trim();
  if (!/^[+-]?[0-9]+(?:_[0-9]+)*$/.test(text)) return fallback;
  const parsed = Number(text.replace(/_/g, ''));
  return Number.isSafeInteger(parsed) ? parsed : fallback;
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

function nonEmpty(value: unknown): value is Record<string, unknown> {
  return isRecord(value) && Object.keys(value).length > 0;
}

function attributeRecord(node: XmlNode, namespaces?: ReadonlySet<string>): Record<string, string> {
  const result: Record<string, string> = {};
  for (let at = 0; at < node.attrs.length; at += 2) {
    const written = node.attrs[at]!, colon = written.indexOf(':');
    if (namespaces && (colon < 0 || !namespaces.has(node.scope.get(written.slice(0, colon)) ?? ''))) continue;
    result[attrLocal(written)] = node.attrs[at + 1]!;
  }
  return result;
}

const TOGGLES = new Set(['b', 'bCs', 'i', 'iCs', 'strike', 'dstrike', 'vanish', 'webHidden', 'specVanish', 'rtl', 'cs']);
const VALUES = new Set(['vertAlign', 'color', 'highlight', 'position', 'sz', 'lang', 'outlineLvl']);

export function properties(element: XmlNode | undefined): WordStyle {
  const result: WordStyle = {};
  if (!element) return result;
  for (const item of element.children) {
    if (!isWord(item)) continue;
    const key = item.local;
    if (key === 'rFonts') {
      const fonts = attributeRecord(item, WORD_NAMESPACES);
      if (fonts.cstheme !== undefined) fonts.csTheme = fonts.cstheme;
      result.fonts = fonts;
    }
    else if (key === 'u' || key === 'em') {
      const raw = attr(item, 'val');
      const value = raw === undefined ? (key === 'u' ? 'single' : 'unknown') : raw.trim();
      result[key === 'u' ? 'underline' : 'emphasisMark'] = !value || ['none', '0', 'false', 'off'].includes(value) ? false : value;
    } else if (TOGGLES.has(key)) {
      const value = attr(item, 'val') ?? '1';
      result[key === 'vanish' ? 'hidden' : key] = value !== '0' && value !== 'false' && value !== 'off';
    } else if (VALUES.has(key)) {
      const val = attr(item, 'val') ?? attr(item, 'eastAsia') ?? null;
      result[key] = typeof val === 'string' && !val.trim() ? null : val;
      if (key === 'lang') result.languages = attributeRecord(item);
      if (key === 'color') {
        const themeColor = attr(item, 'themeColor')?.trim();
        if (themeColor) result.themeColor = themeColor;
        const themeTint = attr(item, 'themeTint')?.trim();
        if (themeTint) result.themeTint = themeTint;
        const themeShade = attr(item, 'themeShade')?.trim();
        if (themeShade) result.themeShade = themeShade;
      }
    }
  }
  return result;
}

const FONT_SLOTS = ['ascii', 'hAnsi', 'eastAsia', 'cs'];

export function merge(...layers: WordStyle[]): WordStyle {
  const result: WordStyle = {};
  for (const layer of layers) {
    if ('color' in layer) {
      delete result.themeColor;
      delete result.themeTint;
      delete result.themeShade;
    }
    for (const key in layer) {
      const value = layer[key];
      if (!isRecord(value)) {
        result[key] = value;
        continue;
      }
      let target = result[key] as Record<string, unknown> | undefined;
      if (target === undefined) result[key] = target = {};
      if (key === 'fonts') {
        for (const slot of FONT_SLOTS) {
          if (slot in value || `${slot}Theme` in value) {
            delete target[slot];
            delete target[`${slot}Theme`];
          }
        }
      }
      Object.assign(target, value);
    }
  }
  return result;
}

function styleLayers(base: WordStyle, layers: readonly WordStyle[]): WordStyle {
  let result = merge(base);
  for (const layer of layers) {
    const absolute = { ...layer };
    for (const key of ['b', 'bCs', 'i', 'iCs', 'strike', 'hidden', 'webHidden', 'specVanish']) {
      if (key in absolute) {
        const value = absolute[key];
        delete absolute[key];
        if (value) result[key] = !result[key];
      }
    }
    result = merge(result, absolute);
  }
  return result;
}

function characterFontSlot(code: number, style: WordStyle): string | undefined {
  if (style.cs || style.rtl) return 'cs';
  const fonts = (isRecord(style.fonts) ? style.fonts : {}) as Fonts;
  if (fonts.eastAsia === 'Times New Roman' && fonts.ascii && fonts.ascii === fonts.hAnsi
    && !fonts.asciiTheme && !fonts.hAnsiTheme && !fonts.eastAsiaTheme) return 'ascii';
  if (code > 0xffff) return undefined;
  if (code <= 0x7f) return 'ascii';
  if (code >= 0x590 && code <= 0x7bf || code >= 0xfb1d && code <= 0xfb4f || code >= 0xfb50 && code <= 0xfdff
    || code >= 0xfe70 && code <= 0xfefe) return 'ascii';
  if (code >= 0x1100 && code <= 0x11ff || code >= 0x2f00 && code <= 0x4dbf || code >= 0x4e00 && code <= 0x9faf
    || code >= 0xa000 && code <= 0xa4cf || code >= 0xac00 && code <= 0xd7af || code >= 0xf900 && code <= 0xfaff
    || code >= 0xfe30 && code <= 0xfe6f || code >= 0xff00 && code <= 0xffef) return 'eastAsia';
  if (fonts.hint === 'eastAsia') {
    if (code >= 0xe000 && code <= 0xf8ff || code >= 0x2b0 && code <= 0x4ff || code >= 0x2000 && code <= 0x27bf
      || code >= 0x2e80 && code <= 0x2eff || code >= 0xfb00 && code <= 0xfb1c) return 'eastAsia';
    if ([0xa1, 0xa4, 0xa7, 0xa8, 0xaa, 0xad, 0xaf, 0xd7, 0xf7].includes(code) || code >= 0xb0 && code <= 0xb4
      || code >= 0xb6 && code <= 0xba || code >= 0xbc && code <= 0xbf) return 'eastAsia';
    const languages = isRecord(style.languages) ? style.languages : {};
    const language = 'eastAsia' in languages ? languages.eastAsia : style.lang || '';
    const chinese = String(language).toLowerCase().startsWith('zh');
    if (chinese && ([0xe0, 0xe1, 0xe8, 0xe9, 0xea, 0xec, 0xed, 0xf2, 0xf3, 0xf9, 0xfa, 0xfc].includes(code)
      || code >= 0x100 && code <= 0x2af || code >= 0x1e00 && code <= 0x1eff)) return 'eastAsia';
    if (code >= 0x100 && code <= 0x2af) return undefined;
  }
  return 'hAnsi';
}

export function resolveCharacterFont(style: WordStyle, code: number, themeFonts?: ReadonlyMap<string, string>): Record<string, unknown> {
  if (!nonEmpty(style.fonts)) {
    const info = isRecord(style.effectiveFont) ? style.effectiveFont : {};
    return info.status === 'resolved' ? { ...info } : { status: 'unknown', reason: 'font-unspecified' };
  }
  if (style.conditionalTableStyle) return { status: 'unknown', reason: 'conditional-table-style' };
  return slotFont(style, characterFontSlot(code, style), themeFonts);
}

function slotFont(style: WordStyle, slot: string | undefined, themeFonts?: ReadonlyMap<string, string>): Record<string, unknown> {
  if (slot === undefined) return { status: 'unknown', reason: 'font-slot-unverified' };
  const fonts = style.fonts as Fonts;
  const themeKey = fonts[`${slot}Theme`];
  if (themeKey) {
    const resolved = themeFonts?.get(themeKey);
    if (resolved) return { status: 'resolved', slot, name: resolved, theme: themeKey };
    return { status: 'unknown', slot, reason: 'theme-font' };
  }
  const font = fonts[slot];
  if (!font) return { status: 'unknown', slot, reason: 'font-slot-unspecified' };
  return { status: 'resolved', slot, name: font };
}

function parseThemeFonts(theme?: XmlNode): Map<string, string> {
  const map = new Map<string, string>();
  const fonts = readDrawingThemeFonts(theme);
  for (const prefix of ['major', 'minor'] as const) {
    const group = fonts[prefix];
    if (!group) continue;
    const { latin, cs, scripts } = group;
    const ea = group.ea ?? scripts.get('Hans') ?? scripts.get('Hant') ?? scripts.get('Jpan') ?? scripts.get('Hang');
    if (latin) {
      map.set(`${prefix}Ascii`, latin);
      map.set(`${prefix}HAnsi`, latin);
    }
    if (ea) map.set(`${prefix}EastAsia`, ea);
    if (cs) map.set(`${prefix}Bidi`, cs);
  }
  return map;
}

function roman(number: number): string | undefined {
  if (!(number > 0 && number < 4000)) return undefined;
  let out = '';
  for (const [value, token] of [[1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'], [100, 'C'], [90, 'XC'], [50, 'L'],
    [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I']] as const) {
    while (number >= value) {
      number -= value;
      out += token;
    }
  }
  return out;
}

const MAX_NUMBERING_LETTER_REPEATS = 4096;
const MAX_CHINESE_COUNTING_VALUE = 99999999;
const CHINESE_DIGITS = '〇一二三四五六七八九';
const CHINESE_UNITS = ['', '十', '百', '千'];
const CHINESE_GROUP_UNITS = ['', '万', '亿'];
const CIRCLED_DECIMAL_LIMIT = 20;
const CHINESE_TENS_CONVENTION = 'leading-one-spelled';
const TAIWANESE_ZERO_DIGIT = '零';
const MAX_TAIWANESE_COUNTING_THOUSAND = 999999;

function chineseGroup(group: number, zeroDigit = CHINESE_DIGITS[0]!): string {
  const digits = String(group).padStart(4, '0');
  let out = '', zero = false;
  for (let index = 0; index < 4; index++) {
    const value = digits.charCodeAt(index) - 48;
    if (!value) {
      zero = out !== '';
      continue;
    }
    if (zero) {
      out += zeroDigit;
      zero = false;
    }
    out += CHINESE_DIGITS[value]! + CHINESE_UNITS[3 - index]!;
  }
  return out;
}

function chineseCounting(number: number): string | undefined {
  if (!(number > 0 && number <= MAX_CHINESE_COUNTING_VALUE)) return undefined;
  const groups: number[] = [];
  for (let rest = number; rest; rest = Math.floor(rest / 10000)) groups.push(rest % 10000);
  let out = '', gap = false;
  for (let index = groups.length - 1; index >= 0; index--) {
    const group = groups[index]!;
    if (!group) {
      gap = true;
      continue;
    }
    if (gap && out) out += CHINESE_DIGITS[0];
    gap = false;
    out += chineseGroup(group) + CHINESE_GROUP_UNITS[index]!;
  }
  return out;
}

function taiwaneseCountingThousand(number: number): string | undefined {
  if (number < 0) return undefined;
  if (number > MAX_TAIWANESE_COUNTING_THOUSAND) return '';
  if (number === 0) return TAIWANESE_ZERO_DIGIT;
  const myriads = Math.floor(number / 10_000), remainder = number % 10_000;
  if (!myriads) {
    const glyphs = chineseGroup(remainder, TAIWANESE_ZERO_DIGIT);
    return number >= 10 && number < 20 ? glyphs.slice(1) : glyphs;
  }
  const upper = `${chineseGroup(myriads, TAIWANESE_ZERO_DIGIT)}萬`;
  if (!remainder) return upper;
  const separator = myriads % 10 === 0 || remainder < 1000 ? TAIWANESE_ZERO_DIGIT : '';
  return upper + separator + chineseGroup(remainder, TAIWANESE_ZERO_DIGIT);
}

export function formatNumber(number: number, format: string | null | undefined): string | undefined {
  if (!Number.isSafeInteger(number)) return undefined;
  if (format === 'decimal') return String(number);
  if (format === 'decimalZero') return number < 0 ? `-${String(-number).padStart(1, '0')}` : String(number).padStart(2, '0');
  if (format === 'decimalFullWidth') return String(number).replace(/[0-9]/g, digit => String.fromCharCode(digit.charCodeAt(0) + 0xfee0));
  if (format === 'chineseCounting' || format === 'chineseCountingThousand' || format === 'japaneseCounting') return chineseCounting(number);
  if (format === 'taiwaneseCountingThousand') return taiwaneseCountingThousand(number);
  if (format === 'decimalEnclosedCircle') {
    if (number > 0 && number <= CIRCLED_DECIMAL_LIMIT) return String.fromCharCode(0x2460 + number - 1);
    if (number >= 21 && number <= 35) return String.fromCharCode(0x323c + number);
    if (number >= 36 && number <= 50) return String.fromCharCode(0x328d + number);
    return undefined;
  }
  if (format === 'decimalEnclosedParen') return number > 0 && number <= 20 ? String.fromCharCode(0x2474 + number - 1) : undefined;
  if (format === 'upperRoman' || format === 'lowerRoman') {
    const value = roman(number);
    return value && format === 'lowerRoman' ? value.toLowerCase() : value;
  }
  if ((format === 'upperLetter' || format === 'lowerLetter') && number > 0) {
    const repeats = Math.floor((number - 1) / 26);
    if (repeats >= MAX_NUMBERING_LETTER_REPEATS) return undefined;
    const out = String.fromCharCode(65 + (number - 1) % 26).repeat(repeats + 1);
    return format === 'lowerLetter' ? out.toLowerCase() : out;
  }
  return undefined;
}

function numberingFormatProvenance(format: string | null | undefined): Record<string, unknown> | undefined {
  if (format === 'chineseCounting' || format === 'chineseCountingThousand' || format === 'japaneseCounting') {
    return { profile: 'ecma-376-17.18.59-chinese-grouping', zeroDigit: CHINESE_DIGITS[0],
      tensConvention: CHINESE_TENS_CONVENTION, maxValue: MAX_CHINESE_COUNTING_VALUE };
  }
  if (format === 'taiwaneseCountingThousand') {
    return { profile: 'word-taiwanese-counting-thousand', zeroDigit: TAIWANESE_ZERO_DIGIT,
      tensConvention: 'omit-leading-one-for-10-through-19', maxValue: MAX_TAIWANESE_COUNTING_THOUSAND, pastLimit: 'empty' };
  }
  if (format === 'decimalEnclosedCircle') {
    return { profile: 'ecma-376-17.18.59-enclosed-circle', circledLimit: CIRCLED_DECIMAL_LIMIT,
      continuation: 'U+3251-U+325F for 21-35, U+32B1-U+32BF for 36-50', pastLimit: 'unresolved-above-50' };
  }
  if (format === 'decimalEnclosedParen') {
    return { profile: 'ecma-376-17.18.59-enclosed-paren', enclosedLimit: 20, pastLimit: 'unresolved-above-20' };
  }
  if (format === 'decimalFullWidth') return { profile: 'ecma-376-17.18.59-fullwidth-decimal', digits: 'U+FF10-U+FF19' };
  return undefined;
}

interface StyleBase {
  styleChain: (string | null)[];
  styleName: string | null;
  styleNames: (string | null)[];
  runStyle: WordStyle;
  paragraphProperties: WordStyle;
  chain: readonly XmlNode[];
  issues: readonly string[];
  numbering?: Record<string, string | null>;
  plain?: WordStyle;
  conditional?: WordStyle;
}

interface RunBase {
  inherited: unknown[];
  style: WordStyle;
  issues: readonly string[];
  constant: boolean;
  resolved: Map<string, [WordStyle, readonly string[]]>;
}

const WORD_THEME_COLOR_MAP: Readonly<Record<string, string>> = {
  dark1: 'dk1',
  light1: 'lt1',
  dark2: 'dk2',
  light2: 'lt2',
  background1: 'lt1',
  text1: 'dk1',
  background2: 'lt2',
  text2: 'dk2',
  accent1: 'accent1',
  accent2: 'accent2',
  accent3: 'accent3',
  accent4: 'accent4',
  accent5: 'accent5',
  accent6: 'accent6',
  hyperlink: 'hlink',
  followedHyperlink: 'folHlink',
};

function resolveWordThemeColor(style: WordStyle, themeColors: ReadonlyMap<string, string>): string | undefined {
  if (typeof style.themeColor !== 'string') return undefined;
  const slot = WORD_THEME_COLOR_MAP[style.themeColor];
  if (!slot) return undefined;
  const baseHex = themeColors.get(slot);
  if (!baseHex) return undefined;
  let tint: number | undefined;
  if (typeof style.themeTint === 'string' && /^[0-9a-fA-F]{2}$/u.test(style.themeTint)) {
    tint = (255 - parseInt(style.themeTint, 16)) / 255;
  } else if (typeof style.themeShade === 'string' && /^[0-9a-fA-F]{2}$/u.test(style.themeShade)) {
    tint = -(255 - parseInt(style.themeShade, 16)) / 255;
  }
  return applyThemeColorTint(baseHex, tint).slice(1);
}

const NO_CHAIN: unknown[] = [];

export class WordContext {
  readonly defaults: WordStyle;
  readonly themeFonts: ReadonlyMap<string, string>;
  readonly themeColors: ReadonlyMap<string, string>;
  private readonly styles = new Map<string | undefined, XmlNode>();
  private readonly defaultStyles = new Map<string | undefined, string | undefined>();
  private readonly abstractLevels = new Map<string | undefined, Map<number, XmlNode>>();
  private readonly abstractRoots = new Map<string | undefined, XmlNode>();
  private readonly nums = new Map<string | undefined, XmlNode>();
  private readonly counters = new Map<string, Map<string | undefined, Map<number, number>>>();
  private readonly chains = new Map<string | undefined, { chain: readonly XmlNode[]; issues: readonly string[] }>();
  private readonly runProperties = new Map<XmlNode, WordStyle>();
  private readonly paragraphBases = new Map<string | undefined, StyleBase>();
  private runBases = new WeakMap<WordStyle, Map<string, RunBase>>();
  private templateRuns = new WeakMap<XmlNode, { paragraph: WordStyle; base: RunBase }>();
  private readonly styleLinks = new Map<XmlNode, boolean>();

  constructor(styles?: XmlNode, numbering?: XmlNode, theme?: XmlNode, readonly embeddedFonts?: WordEmbeddedFonts) {
    this.defaults = styles ? properties(wordChild(wordChild(wordChild(styles, 'docDefaults'), 'rPrDefault'), 'rPr')) : {};
    this.themeFonts = parseThemeFonts(theme);
    this.themeColors = readDrawingThemeColors(theme);
    for (const style of styles?.children ?? []) {
      if (style.local !== 'style') continue;
      const id = attr(style, 'styleId'), isDefault = attr(style, 'default');
      this.styles.set(id, style);
      if (isDefault === '1' || isDefault === 'true') this.defaultStyles.set(attr(style, 'type'), id);
    }
    for (const item of numbering?.children ?? []) {
      if (item.local === 'abstractNum') {
        const id = attr(item, 'abstractNumId'), levels = new Map<number, XmlNode>();
        for (const level of item.children) if (level.local === 'lvl') levels.set(integer(attr(level, 'ilvl')), level);
        this.abstractLevels.set(id, levels);
        this.abstractRoots.set(id, item);
      } else if (item.local === 'num') this.nums.set(attr(item, 'numId'), item);
    }
  }

  forgetStory(storyId: string): void {
    this.counters.delete(storyId);
  }

  releaseReadingCaches(): void {
    this.chains.clear();
    this.paragraphBases.clear();
    this.runBases = new WeakMap();
    this.templateRuns = new WeakMap();
  }

  private chain(id: string | undefined): { chain: readonly XmlNode[]; issues: readonly string[] } {
    let cached = this.chains.get(id);
    if (!cached) {
      const chain: XmlNode[] = [], issues: string[] = [], seen = new Set<string>();
      for (let at = id; at;) {
        if (seen.has(at)) {
          issues.push('STYLE_CYCLE');
          break;
        }
        seen.add(at);
        const style = this.styles.get(at);
        if (!style) {
          issues.push('STYLE_REFERENCE_UNRESOLVED');
          break;
        }
        chain.push(style);
        at = attr(wordChild(style, 'basedOn'), 'val');
      }
      this.chains.set(id, cached = { chain: chain.reverse(), issues });
    }
    return cached;
  }

  private styleRunProperties(style: XmlNode): WordStyle {
    let cached = this.runProperties.get(style);
    if (!cached) this.runProperties.set(style, cached = properties(wordChild(style, 'rPr')));
    return cached;
  }

  private paragraphBase(id: string | undefined): StyleBase {
    let base = this.paragraphBases.get(id);
    if (!base) {
      const { chain, issues } = this.chain(id);
      base = {
        chain, issues,
        styleChain: chain.map(style => attr(style, 'styleId') ?? null),
        styleName: chain.length ? attr(wordChild(chain[chain.length - 1], 'name'), 'val') ?? null : null,
        styleNames: [...chain].reverse().map(style => attr(wordChild(style, 'name'), 'val') ?? null),
        runStyle: styleLayers(this.defaults, chain.map(style => this.styleRunProperties(style))),
        paragraphProperties: merge(...chain.map(style => properties(wordChild(style, 'pPr')))),
      };
      for (const style of chain) {
        const numbering = wordChild(wordChild(style, 'pPr'), 'numPr');
        if (numbering) for (const item of numbering.children) (base.numbering ??= {})[item.local] = attr(item, 'val') ?? null;
      }
      this.paragraphBases.set(id, base);
    }
    return base;
  }

  paragraph(paragraph: XmlNode, storyId: string, conditionalTableStyle?: boolean): [WordStyle, readonly string[]];
  paragraph(paragraph: XmlNode, storyId: undefined): [WordStyle, readonly string[]] | undefined;
  paragraph(paragraph: XmlNode, storyId: string | undefined, conditionalTableStyle = false): [WordStyle, readonly string[]] | undefined {
    const direct = wordChild(paragraph, 'pPr'), reference = wordChild(direct, 'pStyle');
    const id = reference ? attr(reference, 'val') : this.defaultStyles.get('paragraph');
    const base = this.paragraphBase(id), own = properties(direct);
    let values = base.numbering;
    const ownNumbering = wordChild(direct, 'numPr');
    if (ownNumbering?.children.length) {
      values = { ...values };
      for (const item of ownNumbering.children) values[item.local] = attr(item, 'val') ?? null;
    }
    const numbered = values !== undefined && values.numId !== '0';
    let issues = base.issues, style: WordStyle;
    if (!numbered && !nonEmpty(own)) {
      const shared = conditionalTableStyle ? 'conditional' : 'plain';
      style = base[shared] ??= { styleId: id ?? null, styleChain: base.styleChain, styleName: base.styleName,
        styleNames: base.styleNames, runStyle: base.runStyle, ...merge(base.paragraphProperties),
        ...(conditionalTableStyle && { conditionalTableStyle: true }) };
    } else {
      style = { styleId: id ?? null, styleChain: base.styleChain, styleName: base.styleName,
        styleNames: base.styleNames, runStyle: base.runStyle, ...merge(base.paragraphProperties, own) };
      if (numbered) {
        if (storyId === undefined) return undefined;
        const [numbering, numberingIssues] = this.numbering(values!, storyId);
        style.numbering = numbering;
        if (numberingIssues.length) issues = [...issues, ...numberingIssues];
      }
      if (conditionalTableStyle) style.conditionalTableStyle = true;
    }
    if (direct && someNode(direct, item => item.local.endsWith('Change') || item.local === 'del' || item.local === 'ins')) {
      issues = [...issues, 'STRUCTURAL_REVISION_UNSUPPORTED'];
    }
    return [style, issues];
  }

  private runBase(direct: XmlNode | undefined, paragraphStyle: WordStyle): RunBase {
    const template = direct?.propertyTemplate;
    const replay = template && this.templateRuns.get(template);
    if (replay?.paragraph === paragraphStyle) return replay.base;
    const reference = wordChild(direct, 'rStyle');
    const id = reference ? attr(reference, 'val') : this.defaultStyles.get('character');
    const base = isRecord(paragraphStyle.runStyle) ? paragraphStyle.runStyle : this.defaults;
    const inherited = Array.isArray(paragraphStyle.styleChain) ? paragraphStyle.styleChain as unknown[] : NO_CHAIN;
    const conditional = Boolean(paragraphStyle.conditionalTableStyle);
    let key = (conditional ? '1' : '0') + (id === undefined ? '' : '=' + id);
    if (direct) {
      for (const child of direct.children) {
        key += '\u0001' + child.local;
        for (const part of child.attrs) key += '\u0002' + part;
      }
    }
    let bases = this.runBases.get(base);
    if (!bases) this.runBases.set(base, bases = new Map());
    let entry = bases.get(key);
    if (!entry || entry.inherited !== inherited) {
      const { chain, issues } = this.chain(id);
      const style = merge(styleLayers(base, chain.map(item => this.styleRunProperties(item))), properties(direct));
      const resolvedThemeColor = resolveWordThemeColor(style, this.themeColors);
      if (resolvedThemeColor) style.color = resolvedThemeColor;
      style.styleChain = [...inherited, ...chain.map(item => attr(item, 'styleId') ?? null)];
      if (conditional) style.conditionalTableStyle = true;
      entry = { inherited, style, issues, constant: !nonEmpty(style.fonts) || conditional, resolved: new Map() };
      bases.set(key, entry);
    }
    if (template) this.templateRuns.set(template, { paragraph: paragraphStyle, base: entry });
    return entry;
  }

  runFormatting(direct: XmlNode | undefined, paragraphStyle: WordStyle): [WordStyle, readonly string[]] {
    const { style, issues } = this.runBase(direct, paragraphStyle);
    const paragraphId = typeof paragraphStyle.styleId === 'string' ? paragraphStyle.styleId : undefined;
    const inherited = this.chain(paragraphId).issues;
    return [style, inherited.length ? [...inherited, ...issues] : issues];
  }

  run(run: XmlNode, paragraphStyle: WordStyle): [WordStyle, readonly string[]] {
    const base = this.runBase(wordChild(run, 'rPr'), paragraphStyle), { style } = base;
    const slots: (string | undefined)[] = [];
    for (const item of run.children) {
      if (!isWord(item) || item.local !== 't' && item.local !== 'delText' && item.local !== 'instrText' && item.local !== 'delInstrText') continue;
      const text = item.text;
      if (base.constant) {
        if (text && !slots.length) slots.push('constant');
        continue;
      }
      for (let at = 0; at < text.length; at++) {
        let code = text.charCodeAt(at);
        if (code >= 0xd800 && code <= 0xdbff && at + 1 < text.length) code = text.codePointAt(at++)!;
        const slot = characterFontSlot(code, style);
        if (!slots.includes(slot)) slots.push(slot);
      }
    }
    const key = slots.join('\u0001');
    let resolved = base.resolved.get(key);
    if (!resolved) {
      const names = new Set<unknown>();
      let known = true, theme = false, unknownReason: unknown, hasUnknown = false;
      for (const slot of slots) {
        const info = base.constant ? resolveCharacterFont(style, 0, this.themeFonts) : slotFont(style, slot, this.themeFonts);
        if (info.status === 'resolved') names.add(info.name);
        else {
          known = false;
          if (!hasUnknown) {
            unknownReason = info.reason;
            hasUnknown = true;
          }
        }
        if (info.reason === 'theme-font') theme = true;
      }
      resolved = [{ ...style,
        effectiveFont: slots.length && known && names.size === 1
          ? { status: 'resolved', name: names.values().next().value }
          : { status: 'unknown', reason: names.size > 1 ? 'mixed-font-slots' : hasUnknown ? unknownReason ?? null : 'font-unspecified' },
        fontResolution: 'per-character-slots' }, theme ? [...base.issues, 'THEME_FONT_UNRESOLVED'] : base.issues];
      base.resolved.set(key, resolved);
    }
    return resolved;
  }

  private storyCounters(storyId: string, numId: string | undefined): Map<number, number> {
    let story = this.counters.get(storyId);
    if (!story) this.counters.set(storyId, story = new Map());
    let counters = story.get(numId);
    if (!counters) story.set(numId, counters = new Map());
    return counters;
  }

  private numbering(values: Record<string, string | null>, storyId: string): [Record<string, unknown>, string[]] {
    const numId = values.numId ?? undefined, level = integer(values.ilvl);
    const result: Record<string, unknown> = { numId: numId ?? null, ilvl: level, status: 'unresolved', resolvedMarker: null };
    if (!(level >= 0 && level <= 8)) return [result, ['NUMBERING_LEVEL_UNSUPPORTED']];
    const num = this.nums.get(numId);
    if (!num) return [result, ['NUMBERING_REFERENCE_UNRESOLVED']];
    const reference = wordChild(num, 'abstractNumId');
    const abstractId = reference ? attr(reference, 'val') : undefined;
    const levels = new Map(this.abstractLevels.get(abstractId)), starts = new Map<number, number>();
    for (const override of num.children) {
      if (override.local !== 'lvlOverride') continue;
      const index = integer(attr(override, 'ilvl'));
      const replacement = wordChild(override, 'lvl'), start = wordChild(override, 'startOverride');
      if (replacement) levels.set(index, replacement);
      if (start) starts.set(index, integer(attr(start, 'val'), 1));
    }
    const definition = levels.get(level);
    if (!definition) return [result, ['NUMBERING_REFERENCE_UNRESOLVED']];
    const format = wordChild(definition, 'numFmt'), text = wordChild(definition, 'lvlText');
    Object.assign(result, {
      abstractNumId: abstractId ?? null,
      numFmt: format ? attr(format, 'val') ?? null : 'decimal',
      lvlText: text ? attr(text, 'val') ?? '' : '',
      suffix: attr(wordChild(definition, 'suff'), 'val') ?? 'tab',
      lvlRestart: attr(wordChild(definition, 'lvlRestart'), 'val') ?? null,
      levelStyle: properties(wordChild(definition, 'rPr')),
    });
    const startOf = (index: number, item: XmlNode | undefined) => {
      const start = wordChild(item, 'start');
      return starts.get(index) ?? (start ? integer(attr(start, 'val'), 1) : 1);
    };
    const counters = this.storyCounters(storyId, numId);
    for (const deeper of [...counters.keys()]) {
      if (deeper <= level) continue;
      const restart = wordChild(levels.get(deeper), 'lvlRestart');
      const trigger = restart ? integer(attr(restart, 'val'), deeper) : deeper;
      if (trigger && level < trigger) counters.delete(deeper);
    }
    counters.set(level, (counters.get(level) ?? startOf(level, definition) - 1) + 1);
    const lvlText = result.lvlText as string;
    let marker = lvlText;
    const issues: string[] = [], unresolvedLevels: number[] = [], markedLevels: number[] = [];
    const levelProvenance: Record<number, unknown> = {};
    let symbolProvenance: Record<string, unknown>[] = [];
    const abstractRoot = this.abstractRoots.get(abstractId);
    if (result.numFmt === 'bullet') {
      const bullet = this.bulletMarker(marker, definition, abstractRoot, num);
      marker = bullet.marker;
      symbolProvenance = bullet.evidence;
      issues.push(...bullet.issues);
      if (bullet.issues.length) unresolvedLevels.push(0);
    } else {
      for (const match of lvlText.matchAll(/%(\d+)/g)) {
        const token = match[0], index = Number(match[1]);
        const unresolved = (code: string) => {
          issues.push(code);
          unresolvedLevels.push(index);
          marker = marker.replace(token, () => `[#${BigInt(match[1]!)}?]`);
        };
        if (!(index >= 1 && index <= 9)) {
          unresolved('NUMBERING_FORMAT_UNSUPPORTED');
          continue;
        }
        const target = levels.get(index - 1);
        if (!target) {
          unresolved('NUMBERING_REFERENCE_UNRESOLVED');
          continue;
        }
        const targetFormat = attr(wordChild(target, 'numFmt'), 'val') ?? 'decimal';
        const replacement = formatNumber(counters.get(index - 1) ?? startOf(index - 1, target), targetFormat);
        if (replacement === undefined) {
          unresolved('NUMBERING_FORMAT_UNSUPPORTED');
          continue;
        }
        const probe = numberingFormatProvenance(targetFormat);
        if (probe) levelProvenance[index] = { numFmt: targetFormat, ...probe };
        markedLevels.push(index);
        marker = marker.replace(token, () => replacement);
      }
    }
    const fatal: string[] = [];
    if (wordChild(definition, 'isLgl') || wordChild(definition, 'lvlPicBulletId')) {
      issues.push('NUMBERING_FORMAT_UNSUPPORTED');
      fatal.push('NUMBERING_FORMAT_UNSUPPORTED');
    }
    if (this.hasStyleLink(num) || abstractRoot && this.hasStyleLink(abstractRoot)) {
      issues.push('NUMBERING_STYLE_LINK_UNSUPPORTED');
      fatal.push('NUMBERING_STYLE_LINK_UNSUPPORTED');
    }
    if (!marker && !markedLevels.length && !fatal.length) fatal.push('NUMBERING_MARKER_EMPTY');
    const resolvedMarker = fatal.length ? null : marker;
    const provenance: Record<string, unknown> = {};
    if (Object.keys(levelProvenance).length) provenance.levelFormats = levelProvenance;
    if (symbolProvenance.length) provenance.symbols = symbolProvenance;
    if (Object.keys(provenance).length) result.provenance = provenance;
    Object.assign(result, {
      numberingState: Object.fromEntries(counters), markerLevels: markedLevels, unresolvedLevels,
      markerFatalCodes: fatal, resolvedMarker,
      status: issues.length ? resolvedMarker ? 'partial' : 'unresolved' : 'resolved',
    });
    return [result, issues];
  }

  private hasStyleLink(root: XmlNode): boolean {
    let linked = this.styleLinks.get(root);
    if (linked === undefined) {
      this.styleLinks.set(root, linked = someNode(root, item => item.local === 'numStyleLink' || item.local === 'styleLink'));
    }
    return linked;
  }

  private bulletMarker(marker: string, level: XmlNode, abstractRoot: XmlNode | undefined, num: XmlNode) {
    const evidence: Record<string, unknown>[] = [];
    if (!hasPua(marker)) return { marker, issues: [] as string[], evidence };
    let style = this.defaults;
    for (const root of [abstractRoot, num]) if (root) style = merge(style, properties(wordChild(root, 'rPr')));
    style = merge(style, properties(wordChild(level, 'rPr')));
    let out = '', missing = false, scalarIndex = 0;
    for (const character of marker) {
      const index = scalarIndex++;
      const code = character.codePointAt(0)!;
      if (!isPuaCode(code)) {
        out += character;
        continue;
      }
      const resolution = resolveCharacterFont(style, code, this.themeFonts);
      const font = resolution.status === 'resolved' ? resolution.name as string | undefined : undefined;
      const [text, detail] = decodeWordFontSymbol(font, code.toString(16), style, this.embeddedFonts, resolution.slot);
      if (text === undefined) {
        missing = true;
        out += symbolMarker(code);
        continue;
      }
      out += text;
      evidence.push({ ...detail, scalarIndex: index, sourceCode: symbolMarker(code).slice(1, -1), fontResolution: resolution });
    }
    return { marker: out, issues: missing ? ['NUMBERING_SYMBOL_UNRESOLVED'] : [], evidence };
  }
}
