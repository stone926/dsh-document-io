import { applyThemeColorTint, colorWord } from '../font/font-theme.js';
import { lineAttributes } from '../office/shape-graph.js';
import type { XmlNode } from '../word/word-xml.js';
import { A, P, child, children, get, isNamespace, isXml, xmlInteger } from './pptx-xml.js';

export type DiagramPaint = ReturnType<ReturnType<typeof diagramColors>>;

const fills = new Set(['noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill']);

function list(formats: XmlNode | undefined, key: string) {
  const tables = children(formats, A, key);
  return tables.length === 1 ? tables[0]!.children : [];
}

function localFill(parent?: XmlNode) {
  const choices = parent?.children.filter(n => isNamespace(n.ns, A) && fills.has(n.local));
  return choices && choices.length > 1 ? null : choices?.[0];
}

// References select a style first. Its phClr is supplied by the reference.
// A local fill (including a gradient or noFill) replaces the entire paint.
export function diagramColors(theme: ReadonlyMap<string, string> | undefined, slide: XmlNode, layout?: XmlNode, master?: XmlNode,
  formats?: XmlNode) {
  const lines = list(formats, 'lnStyleLst'), normal = list(formats, 'fillStyleLst'), background = list(formats, 'bgFillStyleLst');
  const base = child(master, P, 'clrMap');
  const override = child(slide, P, 'clrMapOvr') ?? child(layout, P, 'clrMapOvr');
  const mapping = !override || child(override, A, 'masterClrMapping') ? base : child(override, A, 'overrideClrMapping');
  const resolve = (fill?: XmlNode, placeholder?: string) => {
    if (!fill || fill.children.length !== 1) return;
    const color = fill.children[0]!, key = get(color, 'val');
    if (!key) return;
    const slot = get(mapping, key) ?? (/^(?:lt|dk)[12]$/u.test(key) ? key : undefined);
    const value = isXml(color, A, 'srgbClr') ? key : isXml(color, A, 'schemeClr')
      ? key === 'phClr' ? placeholder : slot && theme?.get(slot) : undefined;
    if (!value || !/^[a-f0-9]{6}$/iu.test(value)) return;
    if (!color.children.length) return value;
    const [first, second] = color.children;
    if (!first || color.children.length > 2) return;
    if (!second && isXml(first, A, 'alpha') && get(first, 'val') === '100000') return value;
    if (!isXml(first, A, 'lumMod') || second && !isXml(second, A, 'lumOff')) return;
    const mod = Number(get(first, 'val')), offset = second ? Number(get(second, 'val')) : 0;
    if (!(mod >= 0 && mod <= 100000) || second && mod + offset !== 100000) return;
    if (mod < 100000 && second && offset <= 0) return;
    const tint = (second ? offset : mod - 100000) / 100000;
    return applyThemeColorTint(value, tint).slice(1);
  };
  const word = (fill: XmlNode | null | undefined, reference?: XmlNode) => {
    if (!fill || !isXml(fill, A, 'solidFill')) return;
    const value = resolve(fill, resolve(reference));
    return value && colorWord(value);
  };
  return (properties?: XmlNode, style?: XmlNode) => {
    const line = child(properties, A, 'ln');
    const lineRef = child(style, A, 'lnRef'), fillRef = child(style, A, 'fillRef');
    const lineIndex = xmlInteger(get(lineRef, 'idx')) ?? 0, fillIndex = xmlInteger(get(fillRef, 'idx')) ?? 0;
    const entry = lines[lineIndex - 1];
    const inherited = isXml(entry, A, 'ln') ? entry : undefined;
    const inheritedFill = fillIndex >= 1000 ? background[fillIndex - 1001] : normal[fillIndex - 1];
    const direct = localFill(line), surface = localFill(properties);
    const ink = direct === undefined ? localFill(inherited) : direct;
    const stroke = word(ink, lineRef), fill = word(surface === undefined ? inheritedFill : surface, fillRef);
    const traits = lineAttributes(line, inherited), { dash } = traits;
    const pattern = !dash || dash === 'solid' ? '' : /^(?:dot|sysDot)$/u.test(dash) ? 'dotted ' : 'dashed ';
    return { stroke, fill, border: stroke && pattern + stroke, traits, noLine: !!ink && isXml(ink, A, 'noFill') };
  };
}
