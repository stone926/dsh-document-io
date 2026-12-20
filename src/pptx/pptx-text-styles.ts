import type { DrawingThemeFonts } from '../font/font-theme.js';
import { DRAWING_FONT_FACES, type DrawingFontFace, type PptxEmbeddedFonts } from './pptx-fonts.js';
import { masterPlaceholder, masterTextStyle, matchingPlaceholder, placeholderOf } from './pptx-placeholders.js';
import { A, C, CX, P, child, children, get, isXml, xmlInteger } from './pptx-xml.js';
import { decodeSymbol } from '../font/symbol-maps.js';
import type { XmlNode } from '../word/word-xml.js';

export interface DrawingStylePart { root: XmlNode; part: string }
export interface DrawingFontTheme {
  fonts: DrawingThemeFonts;
  part: string;
  base?: DrawingStylePart;
  colors?: ReadonlyMap<string, string>;
  formats?: XmlNode;
}

type FontScope = 'run' | 'paragraph' | 'list-style' | 'shape-style' | 'layout-placeholder' | 'master-placeholder'
  | 'master-text-style' | 'presentation-default' | 'notes-style' | 'chart-text-style' | 'theme-object-default';
type FontSlot = 'latin' | 'sym';

interface StyleNode {
  node: XmlNode;
  part: string;
  scope: FontScope;
}

interface ParagraphStyle {
  properties: XmlNode[];
  fonts: StyleNode[];
}

export interface DrawingFont {
  typeface?: string;
  source: { part: string; scope: FontScope; property: string; slot: FontSlot | 'fontRef'; declaredTypeface?: string; themePart?: string };
}

interface FontSlots { latin?: DrawingFont; symbol?: DrawingFont; face?: DrawingFontFace }

interface DrawingStyleOptions {
  layout?: DrawingStylePart;
  master?: DrawingStylePart;
  notesMaster?: DrawingStylePart;
  defaults?: DrawingStylePart;
  theme?: DrawingFontTheme;
  embeddedFonts?: PptxEmbeddedFonts;
  normalized?: boolean;
}

export function drawingFontEvidence(font: DrawingFont | undefined): Record<string, unknown> {
  return font ? { fontSource: font.source } : {};
}

export function levelOf(paragraph: XmlNode): number {
  return Math.max(0, Math.min(8, xmlInteger(get(child(paragraph, A, 'pPr'), 'lvl')) ?? 0));
}

export class DrawingTextStyles {
  private readonly paragraphs = new WeakMap<XmlNode, ParagraphStyle>();

  constructor(readonly part: string, private readonly options: DrawingStyleOptions = {}) {}

  get layout() { return this.options.layout; }

  hasEmbeddedFont(typeface: string | undefined): boolean {
    return this.options.embeddedFonts?.has(typeface) ?? false;
  }

  decodeFont(typeface: string | undefined, face: DrawingFontFace | undefined, hex: string): ReturnType<typeof decodeSymbol> {
    const [text, evidence] = this.options.embeddedFonts?.decode(typeface, face, hex) ?? decodeSymbol(typeface, hex);
    return [text, this.options.normalized && evidence.recovery
      ? { ...evidence, recovery: { ...evidence.recovery, sourceLayer: 'normalized' } } : evidence];
  }

  private paragraph(paragraph: XmlNode): ParagraphStyle {
    const prior = this.paragraphs.get(paragraph);
    if (prior) return prior;
    const properties: XmlNode[] = [], fonts: StyleNode[] = [];
    const levelKey = `lvl${levelOf(paragraph) + 1}pPr`;
    const add = (node: XmlNode | undefined, part: string, scope: FontScope) => {
      if (!node) return;
      properties.push(node);
      const defaults = child(node, A, 'defRPr');
      if (defaults) fonts.push({ node: defaults, part, scope });
    };
    const addList = (list: XmlNode | undefined, part: string, scope: FontScope) => {
      add(child(list, A, levelKey), part, scope);
      add(child(list, A, 'defPPr'), part, scope);
    };
    const addReference = (style: XmlNode | undefined, part: string, scope: FontScope) => {
      const node = child(style, A, 'fontRef');
      if (node) fonts.push({ node, part, scope });
    };
    const addPlaceholder = (shape: XmlNode | undefined, part: DrawingStylePart | undefined, scope: FontScope) => {
      if (!shape || !part) return;
      addList(child(child(shape, P, 'txBody'), A, 'lstStyle'), part.part, scope);
      if (isXml(shape, P, 'sp')) addReference(child(shape, P, 'style'), part.part, scope);
    };

    add(child(paragraph, A, 'pPr'), this.part, 'paragraph');
    const body = paragraph.parent, shape = body?.parent;
    addList(child(body, A, 'lstStyle'), this.part, 'list-style');
    if (shape && isXml(body, P, 'txBody')) {
      const { layout, master, notesMaster, defaults, theme } = this.options;
      const placeholder = placeholderOf(shape);
      const layoutShape = placeholder && matchingPlaceholder(layout?.root, placeholder, 'idx');
      const layoutPlaceholder = layoutShape && placeholderOf(layoutShape);
      const masterShape = layoutPlaceholder && masterPlaceholder(master?.root, layoutPlaceholder);
      if (isXml(shape, P, 'sp')) addReference(child(shape, P, 'style'), this.part, 'shape-style');
      addPlaceholder(layoutShape, layout, 'layout-placeholder');
      addPlaceholder(masterShape, master, 'master-placeholder');
      if (notesMaster) {
        addPlaceholder(placeholder && matchingPlaceholder(notesMaster.root, placeholder, 'type'), notesMaster, 'master-placeholder');
        addList(child(notesMaster.root, P, 'notesStyle'), notesMaster.part, 'notes-style');
      }
      if (!placeholder && defaults) addList(defaults.root, defaults.part, 'presentation-default');
      const objectDefaults = child(theme?.base?.root, A, 'objectDefaults');
      if (theme?.base && objectDefaults && !placeholder) {
        const textbox = get(child(child(shape, P, 'nvSpPr'), P, 'cNvSpPr'), 'txBox');
        const definition = child(objectDefaults, A, textbox === 'true' || textbox === '1' ? 'txDef' : 'spDef');
        addList(child(definition, A, 'lstStyle'), theme.base.part, 'theme-object-default');
        addReference(child(definition, A, 'style'), theme.base.part, 'theme-object-default');
      }
      if (master) addList(child(child(master.root, P, 'txStyles'), P, masterTextStyle(layoutPlaceholder ?? placeholder)),
        master.part, 'master-text-style');
      if (placeholder && defaults) addList(defaults.root, defaults.part, 'presentation-default');
    } else if (isXml(body, C, 'rich') || isXml(body, CX, 'rich')) {
      const ns = body.ns === CX ? CX : C;
      for (let parent = body.parent?.parent; parent; parent = parent.parent) {
        const chartStyle = child(parent, ns, 'txPr');
        const [style, extra] = children(chartStyle, A, 'p');
        if (style && !extra) add(child(style, A, 'pPr'), this.part, 'chart-text-style');
        addList(child(chartStyle, A, 'lstStyle'), this.part, 'chart-text-style');
      }
    }
    const result = { properties, fonts };
    this.paragraphs.set(paragraph, result);
    return result;
  }

  paragraphProperties(paragraph: XmlNode): readonly XmlNode[] {
    return this.paragraph(paragraph).properties;
  }

  typeface(declaration: string | undefined): string | undefined {
    const reference = /^\+(m[jn])-(lt|ea|cs)$/.exec(declaration ?? '');
    if (!reference) return declaration || undefined;
    const group = this.options.theme?.fonts[reference[1] === 'mj' ? 'major' : 'minor'];
    const slot = reference[2] === 'lt' ? 'latin' : reference[2] === 'ea' ? 'ea' : 'cs';
    const font = group?.[slot];
    return font && !font.startsWith('+') ? font : undefined;
  }

  private font(property: StyleNode, slot: FontSlot): DrawingFont | undefined {
    const [face, extra] = children(property.node, A, slot);
    if (!face) return;
    const declaredTypeface = extra ? undefined : get(face, 'typeface');
    const themePart = declaredTypeface?.startsWith('+') ? this.options.theme?.part : undefined;
    const name = isXml(property.node, A, 'defRPr') ? property.node.parent?.local ?? 'defRPr' : property.node.local;
    return { typeface: this.typeface(declaredTypeface), source: { part: property.part, scope: property.scope,
      property: name, slot, declaredTypeface, themePart } };
  }

  private reference(property: StyleNode): DrawingFont | undefined {
    const index = get(property.node, 'idx');
    const declaredTypeface = index === 'major' ? '+mj-lt' : index === 'minor' ? '+mn-lt' : undefined;
    if (index === 'none') return;
    return { typeface: this.typeface(declaredTypeface), source: { part: property.part, scope: property.scope, property: 'style', slot: 'fontRef',
      declaredTypeface, themePart: this.options.theme?.part } };
  }

  fonts(paragraph: XmlNode | undefined, ...runProperties: (XmlNode | undefined)[]): FontSlots {
    const inherited = paragraph ? this.paragraph(paragraph).fonts : [];
    const direct = runProperties.flatMap(node => node ? [{ node, part: this.part, scope: 'run' as const }] : []);
    let latin: DrawingFont | undefined, symbol: DrawingFont | undefined;
    let bold: string | undefined, italic: string | undefined;
    for (const properties of [...direct, ...inherited]) {
      if (isXml(properties.node, A, 'fontRef')) {
        latin ??= this.reference(properties);
        continue;
      }
      latin ??= this.font(properties, 'latin');
      symbol ??= this.font(properties, 'sym');
      bold ??= get(properties.node, 'b');
      italic ??= get(properties.node, 'i');
    }
    return { latin, symbol, face: drawingFontFace(bold, italic) };
  }
}

function drawingFontFace(bold?: string, italic?: string): DrawingFontFace | undefined {
  const values = [bold, italic].map(value => value === undefined || value === '0' || value === 'false' ? 0
    : value === '1' || value === 'true' ? 1 : NaN);
  return DRAWING_FONT_FACES[values[0]! + 2 * values[1]!];
}
