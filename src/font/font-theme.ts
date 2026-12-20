import { plainAttr, type XmlNode } from '../word/word-xml.js';

const DRAWING_NAMESPACES = new Set([
  'http://schemas.openxmlformats.org/drawingml/2006/main', 'http://purl.oclc.org/ooxml/drawingml/main',
]);

export interface DrawingThemeFontGroup {
  latin?: string;
  ea?: string;
  cs?: string;
  scripts: ReadonlyMap<string, string>;
}

export interface DrawingThemeFonts {
  present: boolean;
  major?: DrawingThemeFontGroup;
  minor?: DrawingThemeFontGroup;
}

function children(node: XmlNode, name: string): XmlNode[] {
  return node.children.filter(child => child.ns === node.ns && child.local === name);
}

function one(node: XmlNode, name: string): XmlNode | undefined {
  const found = children(node, name);
  return found.length === 1 ? found[0] : undefined;
}

function group(node: XmlNode | undefined): DrawingThemeFontGroup | undefined {
  if (!node) return undefined;
  const face = (slot: string) => {
    const entry = one(node, slot);
    return entry && (plainAttr(entry, 'typeface')?.trim() || undefined);
  };
  const scripts = new Map<string, string>();
  const seen = new Set<string>();
  for (const entry of children(node, 'font')) {
    const script = plainAttr(entry, 'script'), typeface = plainAttr(entry, 'typeface')?.trim();
    if (!script) continue;
    if (seen.has(script)) scripts.delete(script);
    else if (typeface) scripts.set(script, typeface);
    seen.add(script);
  }
  return { latin: face('latin'), ea: face('ea'), cs: face('cs'), scripts };
}

export function readDrawingThemeFonts(root?: XmlNode): DrawingThemeFonts {
  if (!root || !DRAWING_NAMESPACES.has(root.ns)) return { present: false };
  const containers = root.local === 'theme' ? children(root, 'themeElements') : root.local === 'themeOverride' ? [root] : [];
  const schemes = containers.flatMap(container => children(container, 'fontScheme'));
  if (containers.length !== 1 || schemes.length !== 1) return { present: schemes.length > 0 };
  const scheme = schemes[0]!;
  return { present: true, major: group(one(scheme, 'majorFont')), minor: group(one(scheme, 'minorFont')) };
}

const THEME_COLOR_SLOTS = ['dk1', 'lt1', 'dk2', 'lt2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'] as const;

export function readDrawingThemeColors(root?: XmlNode): ReadonlyMap<string, string> {
  const result = new Map<string, string>();
  if (!root || !DRAWING_NAMESPACES.has(root.ns)) return result;
  const containers = root.local === 'theme' ? children(root, 'themeElements') : root.local === 'themeOverride' ? [root] : [];
  const schemes = containers.flatMap(container => children(container, 'clrScheme'));
  if (containers.length !== 1 || schemes.length !== 1) return result;
  const scheme = schemes[0]!;
  for (const slot of THEME_COLOR_SLOTS) {
    const entry = one(scheme, slot);
    if (!entry) continue;
    const srgb = one(entry, 'srgbClr');
    const sys = one(entry, 'sysClr');
    const hex = (srgb && plainAttr(srgb, 'val')) ?? (sys && plainAttr(sys, 'lastClr'));
    if (hex && /^[0-9a-fA-F]{6}$/u.test(hex)) result.set(slot, hex.toUpperCase());
  }
  return result;
}

export function rgbToHsl(hex: string) {
  const r = parseInt(hex.slice(0, 2), 16) / 255;
  const g = parseInt(hex.slice(2, 4), 16) / 255;
  const b = parseInt(hex.slice(4, 6), 16) / 255;
  const max = Math.max(r, g, b), min = Math.min(r, g, b);
  let h = 0, s = 0;
  const l = (max + min) / 2;
  if (max !== min) {
    const d = max - min;
    s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
    h = max === r ? ((g - b) / d + (g < b ? 6 : 0)) / 6
      : max === g ? ((b - r) / d + 2) / 6
      : ((r - g) / d + 4) / 6;
  }
  return { h, s, l, span: (max - min) * 255 };
}

// Broad colour words are useful when reading a legend. Values with
// unsupported transformations or conflicting colour mappings stay unclassified.
export function colorWord(value: string) {
  if (!/^[a-f0-9]{6}$/iu.test(value)) return;
  const { h, l, span } = rgbToHsl(value);
  if (span < 16) return l < .14 ? 'black' : l > .91 ? 'white' : 'gray';
  if (span < 47 || l < .14) return;
  const hue = h * 360;
  return hue < 16 || hue >= 346 ? 'red' : hue < 42 ? l < .34 ? 'brown' : 'orange'
    : hue < 68 ? 'yellow' : hue < 163 ? 'green' : hue < 190 ? 'teal' : hue < 200 ? 'sky blue'
    : hue < 254 ? 'blue' : hue < 297 ? 'purple' : 'pink';
}

export function applyThemeColorTint(hex: string, tint: number | undefined): string {
  if (!/^[0-9a-fA-F]{6}$/u.test(hex) || tint === undefined || !Number.isFinite(tint) || tint === 0) {
    return `#${hex.toUpperCase()}`;
  }
  const { h, s, l: lightness } = rgbToHsl(hex);
  let l = tint < 0 ? lightness * (1 + tint) : lightness * (1 - tint) + tint;
  l = Math.max(0, Math.min(1, l));
  const hue2rgb = (p: number, q: number, t: number) => {
    let x = t;
    if (x < 0) x += 1;
    if (x > 1) x -= 1;
    if (x < 1 / 6) return p + (q - p) * 6 * x;
    if (x < 1 / 2) return q;
    if (x < 2 / 3) return p + (q - p) * (2 / 3 - x) * 6;
    return p;
  };
  let nr: number, ng: number, nb: number;
  if (s === 0) {
    nr = ng = nb = l;
  } else {
    const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
    const p = 2 * l - q;
    nr = hue2rgb(p, q, h + 1 / 3);
    ng = hue2rgb(p, q, h);
    nb = hue2rgb(p, q, h - 1 / 3);
  }
  const byte = (v: number) => Math.round(Math.max(0, Math.min(255, v * 255))).toString(16).toUpperCase().padStart(2, '0');
  return `#${byte(nr)}${byte(ng)}${byte(nb)}`;
}
