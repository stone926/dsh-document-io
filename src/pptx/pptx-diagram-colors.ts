import { applyThemeColorTint, rgbToHsl } from '../font/font-theme.js';
import type { XmlNode } from '../word/word-xml.js';
import { A, P, child, get, isXml } from './pptx-xml.js';

// Broad colour words are useful when reading a legend. Values with
// unsupported transformations or conflicting colour mappings stay unclassified.
function colorWord(value: string) {
  if (!/^[a-f0-9]{6}$/iu.test(value)) return;
  const { h, l, span } = rgbToHsl(value);
  if (span < 16) return l < .14 ? 'black' : l > .91 ? 'white' : 'gray';
  if (span < 47 || l < .14) return;
  const hue = h * 360;
  return hue < 16 || hue >= 346 ? 'red' : hue < 42 ? l < .34 ? 'brown' : 'orange'
    : hue < 68 ? 'yellow' : hue < 163 ? 'green' : hue < 190 ? 'teal' : hue < 200 ? 'sky blue'
    : hue < 254 ? 'blue' : hue < 297 ? 'purple' : 'pink';
}

export function diagramColors(theme: ReadonlyMap<string, string> | undefined, slide: XmlNode, layout?: XmlNode, master?: XmlNode) {
  const base = child(master, P, 'clrMap');
  const override = child(slide, P, 'clrMapOvr') ?? child(layout, P, 'clrMapOvr');
  const mapping = !override || child(override, A, 'masterClrMapping') ? base : child(override, A, 'overrideClrMapping');
  const resolve = (properties?: XmlNode) => {
    const fill = child(properties, A, 'solidFill');
    if (!fill || fill.children.length !== 1 || child(properties, A, 'noFill')) return;
    const color = fill.children[0]!, key = get(color, 'val');
    if (!key) return;
    const slot = get(mapping, key) ?? (/^(?:lt|dk)[12]$/u.test(key) ? key : undefined);
    const value = isXml(color, A, 'srgbClr') ? key : isXml(color, A, 'schemeClr') && slot ? theme?.get(slot) : undefined;
    if (!value) return;
    if (!color.children.length) return colorWord(value);
    const [first, second] = color.children;
    if (!first || color.children.length > 2) return;
    if (!second && isXml(first, A, 'alpha') && get(first, 'val') === '100000') return colorWord(value);
    if (!isXml(first, A, 'lumMod') || second && !isXml(second, A, 'lumOff')) return;
    const mod = Number(get(first, 'val')), offset = second ? Number(get(second, 'val')) : 0;
    if (!(mod >= 0 && mod <= 100000) || second && mod + offset !== 100000) return;
    if (mod < 100000 && second && offset <= 0) return;
    const tint = (second ? offset : mod - 100000) / 100000;
    return colorWord(applyThemeColorTint(value, tint).slice(1));
  };
  return (properties?: XmlNode) => {
    const line = child(properties, A, 'ln');
    const stroke = resolve(line), fill = resolve(properties);
    const dash = get(child(line, A, 'prstDash'), 'val');
    const pattern = !dash || dash === 'solid' ? '' : /^(?:dot|sysDot)$/u.test(dash) ? 'dotted ' : 'dashed ';
    return { stroke, fill, border: stroke && pattern + stroke };
  };
}
