import { canonicalSymbolFont, decodeSymbol, hasPua, isPua, symbolMarker } from './symbol-maps.js';
import type { SymbolEvidence } from './symbol-maps.js';
import { A, M, child, descendants, get, isNamespace, isXml } from './pptx-xml.js';
import { attrLocal } from './word-xml.js';
import type { XmlNode } from './word-xml.js';

const WORD = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

export interface CompatibilityAlert extends Record<string, unknown> { code: string; severity: 'warning' | 'info'; part: string }
export interface CompatibilityAudit {
  alerts?: CompatibilityAlert[];
  mappings?: SymbolEvidence[];
  unmapped?: SymbolEvidence[];
  oleObjects?: Record<string, unknown>[];
}

function wordFont(properties: XmlNode): string | undefined {
  const fonts = child(properties, WORD, 'rFonts');
  if (!fonts) return undefined;
  const values = new Set<string>();
  for (let at = 0; at < fonts.attrs.length; at += 2) {
    const slot = attrLocal(fonts.attrs[at]!);
    if (slot === 'ascii' || slot === 'hAnsi') values.add(fonts.attrs[at + 1]!);
  }
  return values.size === 1 ? values.values().next().value : undefined;
}

function declaredFont(node: XmlNode, symbol: boolean): string | undefined {
  let fallback: string | undefined;
  for (let parent = node.parent; parent; parent = parent.parent) {
    const props = parent.children.filter(node => isXml(node, A, 'rPr') || isXml(node, A, 'defRPr') || isXml(node, WORD, 'rPr'));
    for (const property of props) {
      const sym = child(property, A, 'sym');
      if (symbol && sym) return get(sym, 'typeface');
      const fromWord = wordFont(property);
      if (fromWord !== undefined) return fromWord;
      const latin = child(property, A, 'latin');
      if (latin) {
        if (!symbol) return get(latin, 'typeface');
        fallback ??= get(latin, 'typeface');
      }
      const ea = child(property, A, 'ea') ?? child(property, A, 'cs');
      if (ea && !fallback) fallback = get(ea, 'typeface');
    }
    if (isXml(parent, A, 'p')) {
      const defaults = child(child(parent, A, 'pPr'), A, 'defRPr');
      const sym = child(defaults, A, 'sym'), latin = child(defaults, A, 'latin');
      if (symbol && sym) return get(sym, 'typeface');
      if (latin) {
        if (!symbol) return get(latin, 'typeface');
        fallback ??= get(latin, 'typeface');
      }
      break;
    }
  }
  return fallback;
}

interface SymbolAlert extends CompatibilityAlert {
  sourceIds: string[]; codePoints: string[]; characterCount: number;
}

export function projectSymbols(root: XmlNode, part: string, audit: CompatibilityAudit, slide?: number): void {
  const summary: Partial<Record<'mappings' | 'unmapped', SymbolAlert>> = {};
  let index = 0;
  for (const node of descendants(root, undefined, 't')) {
    if (!isNamespace(node.ns, A) && !isNamespace(node.ns, M)) continue;
    const sourceId = `${part}:text:${index++}`;
    if (!node.text) continue;
    const latin = declaredFont(node, false), decodeBytes = Boolean(canonicalSymbolFont(latin));
    const containsPrivate = hasPua(node.text);
    if (!decodeBytes && !containsPrivate) continue;
    const symbolFont = containsPrivate ? declaredFont(node, true) : undefined;
    const pieces: string[] = [], mappings: SymbolEvidence[] = [], unmapped: SymbolEvidence[] = [];
    let scalarIndex = 0;
    for (const scalar of node.text) {
      const pua = isPua(scalar), code = scalar.codePointAt(0)!;
      if (pua || decodeBytes && code >= 0x20 && code <= 0xff) {
        const marker = symbolMarker(code), sourceCodepoint = marker.slice(1, -1);
        const [decoded, evidence] = decodeSymbol(pua ? symbolFont : latin, sourceCodepoint.slice(2));
        const record = { scalarIndex, sourceCodepoint, ...evidence };
        if (decoded === undefined) unmapped.push({ ...record, marker });
        else if (decoded !== scalar) mappings.push({ ...record, decoded });
        pieces.push(decoded ?? marker);
      } else pieces.push(scalar);
      scalarIndex++;
    }
    const text = pieces.join('');
    if (text === node.text) continue;
    node.text = text;
    const context = { format: 'pptx', part, sourceId, ...(slide !== undefined && { slide }) };
    for (const [key, records] of [['mappings', mappings], ['unmapped', unmapped]] as const) {
      const list = audit[key] ??= [];
      for (const entry of records) list.push({ ...context, ...entry });
      if (!records.length) continue;
      let prior = summary[key];
      if (!prior) {
        const mapped = key === 'mappings';
        prior = summary[key] = { ...context, code: mapped ? 'SYMBOL_PUA_DECODED' : 'SYMBOL_PUA_UNMAPPED',
          sourceIds: [], codePoints: [], characterCount: 0, severity: mapped ? 'info' : 'warning',
          message: mapped ? 'Declared-font symbols decoded with locked mapping evidence.'
            : 'Symbols have no verified font mapping; visible codepoint markers retain their source positions.' };
        (audit.alerts ??= []).push(prior);
      }
      prior.sourceIds.push(sourceId);
      prior.codePoints = Array.from(new Set([...prior.codePoints, ...records.map(entry => String(entry.sourceCodepoint))])).sort();
      prior.characterCount += records.length;
    }
  }
}
