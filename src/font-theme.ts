import { plainAttr, type XmlNode } from './word-xml.js';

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
