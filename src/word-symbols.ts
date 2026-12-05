import { isFontPuaConflict } from './font-pua-policy.js';
import { canonicalSymbolFont, decodeSymbol, hasPua, isPuaCode, symbolCode, symbolFontTable, symbolMarker } from './symbol-maps.js';
import { resolveCharacterFont } from './word-context.js';
import type { WordStyle } from './word-context.js';
import { decodeWordFontSymbol } from './word-fonts.js';
import type { WordEmbeddedFonts } from './word-fonts.js';
import type { Attributes, BuildIssue, BuildObject, BuildRepresentation } from './word-graph-builder.js';

export interface Materialized { issues: BuildIssue[]; representations: BuildRepresentation[] }

function hex4(code: number): string {
  return code.toString(16).toUpperCase().padStart(4, '0');
}

export function objectIssue(out: Materialized, object: BuildObject, code: string, message: string,
  options: { knownLoss?: boolean; severity?: string; details?: Attributes } = {}): BuildIssue {
  const id = `${object.sourceId}:issue:${code.toLowerCase()}`;
  let issue = object.issueIds.find(item => item.id === id);
  if (!issue) {
    const equation = object.kind === 'equation';
    issue = { id, sourceId: object.sourceId, code, severity: options.severity ?? 'warning', scope: 'object', message,
      knownLoss: options.knownLoss ?? false, source: { ...object.locator, nodePath: [...object.locator.nodePath] },
      fallback: { kind: equation ? 'source-text' : 'layout-index', route: object.route,
        resources: equation ? ['reading.txt', 'source.xml', 'layout/index.txt'] : ['layout/index.txt'] },
      details: options.details ?? {} };
    out.issues.push(issue);
    object.issueIds = [...object.issueIds, issue];
  }
  return issue;
}

export function objectRepresentation(out: Materialized, object: BuildObject, role: string, text: string | undefined,
  fields: Attributes = {}): BuildRepresentation {
  const id = `${object.sourceId}:representation:${role}`;
  const representation = { id, ownerId: object.sourceId, sourceId: object.sourceId, role,
    kind: object.kind === 'equation' ? 'latex' : 'text', status: 'ready', origin: 'deterministic-transform', execution: 'ready',
    admission: 'accepted', sourceCoverage: 'accounted', correctness: 'not-independently-verified', visualMatch: 'not-verified',
    issueIds: [...object.issueIds], ...(text !== undefined && { text }), provenance: {}, ...fields } as BuildRepresentation;
  const prior = object.representationIds.findIndex(item => item.id === id);
  if (prior < 0) {
    out.representations.push(representation);
    object.representationIds = [...object.representationIds, representation];
  } else {
    out.representations[out.representations.indexOf(object.representationIds[prior]!)] = representation;
    object.representationIds = object.representationIds.map((item, index) => index === prior ? representation : item);
  }
  return representation;
}

export function reportWordSymbolConflicts(out: Materialized, object: BuildObject, mappings: readonly Attributes[]): void {
  if (object.attributes.excludedFromDefault) return;
  const seen = new Set<string>();
  const conflicts = mappings.filter(mapping => {
    if (!isFontPuaConflict(mapping.conflict)) return false;
    const occurrence = JSON.stringify([mapping.sourceId, mapping.path, mapping.sourceSlot, mapping.scalarIndex]);
    if (seen.has(occurrence)) return false;
    seen.add(occurrence);
    return true;
  });
  if (conflicts.length) {
    objectIssue(out, object, 'SYMBOL_PUA_CONFLICT', 'Font mappings disagree for the same source character. Reading uses the selected mapping.',
      { details: { mappings: conflicts } });
  }
}

export function materializeSymbol(out: Materialized, object: BuildObject, embedded?: WordEmbeddedFonts): void {
  const attributes = object.attributes;
  const [text, evidence] = decodeWordFontSymbol(attributes.font, attributes.char ?? '', (attributes.style as WordStyle | undefined) ?? {}, embedded);
  reportWordSymbolConflicts(out, object, [evidence]);
  if (text === undefined) {
    objectIssue(out, object, 'SYMBOL_PUA_UNMAPPED', 'Font symbol has no verified character mapping.',
      { details: { originalFont: attributes.font ?? null, originalCode: attributes.char ?? null, mapping: evidence } });
    attributes.disposition = 'unresolved';
    const code = symbolCode(attributes.char ?? '');
    objectRepresentation(out, object, 'reading', code === undefined ? '[symbol: invalid code]' : marker(code),
      { sourceCoverage: 'partial', provenance: evidence });
    return;
  }
  attributes.disposition = 'represented';
  objectIssue(out, object, 'SYMBOL_PUA_DECODED', 'Declared-font symbol decoded with source mapping evidence.',
    { severity: 'info', details: { mappings: [evidence] } });
  objectRepresentation(out, object, 'reading', text, { provenance: evidence });
}

function marker(code: number): string {
  return code < 0 ? `[U+-${hex4(-code).replace(/^0/, '')}]` : symbolMarker(code);
}

const symbolStyles = new WeakMap<WordStyle, boolean>();
function declaresSymbolFont(style: WordStyle): boolean {
  let declares = symbolStyles.get(style);
  if (declares === undefined) {
    const fonts = style.fonts && typeof style.fonts === 'object' ? Object.values(style.fonts) : [];
    const effective = (style.effectiveFont as { name?: unknown } | undefined)?.name;
    declares = [...fonts, effective].some(name => canonicalSymbolFont(name) !== undefined);
    symbolStyles.set(style, declares);
  }
  return declares;
}

export function needsWordTextDecoding(text: string, style: WordStyle): boolean {
  return hasPua(text) || declaresSymbolFont(style);
}

function uniqueSymbolSlotFont(style: WordStyle): { slot: string; name: string } | undefined {
  if (!style.fonts || typeof style.fonts !== 'object') return undefined;
  const fonts = style.fonts as Record<string, unknown>;
  const candidates: { slot: string; name: string; canonical: string }[] = [];
  for (const slot of ['cs', 'hAnsi', 'ascii', 'eastAsia']) {
    const raw = fonts[slot];
    if (typeof raw !== 'string') continue;
    const canonical = canonicalSymbolFont(raw);
    if (canonical) candidates.push({ slot, name: raw, canonical });
  }
  const distinct = new Set(candidates.map(item => item.canonical));
  if (distinct.size !== 1) return undefined;
  const chosen = candidates[0]!;
  return { slot: chosen.slot, name: chosen.name };
}

export function materializeText(out: Materialized, object: BuildObject, themeFonts?: ReadonlyMap<string, string>, embedded?: WordEmbeddedFonts): void {
  const attributes = object.attributes, text = (attributes.text as string | undefined) ?? '';
  const style = (attributes.style as WordStyle | undefined) ?? {};
  if (!needsWordTextDecoding(text, style)) return;
  const unknown: Attributes[] = [], evidence: Attributes[] = [];
  let decoded = '', materialized = false, index = 0;
  for (const character of text) {
    const code = character.codePointAt(0)!;
    const resolution = resolveCharacterFont(style, code, themeFonts);
    const font = resolution.status === 'resolved' ? resolution.name as string | undefined : undefined;
    const table = font ? symbolFontTable(font) : undefined;
    if (isPuaCode(code)) {
      let [mapped, proof] = decodeWordFontSymbol(font, hex4(code), style, embedded, resolution.slot);
      let usedResolution = resolution;
      let fallbackBasis: string | undefined;
      if (mapped === undefined && code >= 0xf020 && code <= 0xf0ff && !table && !embedded?.has(font) && !style.conditionalTableStyle) {
        const fallback = uniqueSymbolSlotFont(style);
        if (fallback && !embedded?.has(fallback.name)) {
          const [altMapped, altProof] = decodeSymbol(fallback.name, hex4(code));
          if (altMapped !== undefined) {
            mapped = altMapped;
            proof = altProof;
            usedResolution = { status: 'resolved', slot: fallback.slot, name: fallback.name, primaryResolution: resolution };
            fallbackBasis = 'symbol-slot-fallback';
          }
        }
      }
      materialized = true;
      if (mapped === undefined) {
        decoded += symbolMarker(code);
        unknown.push({ scalarIndex: index, ...proof, codePoint: `U+${hex4(code)}`, fontResolution: resolution });
      } else {
        decoded += mapped;
        evidence.push({ scalarIndex: index, ...(fallbackBasis ? { basis: fallbackBasis } : {}), fontResolution: usedResolution, ...proof });
      }
    } else if (table && code >= 0x20 && code <= 0xff && table.bytes.get(code) !== character) {
      materialized = true;
      const mapped = table.bytes.get(code);
      if (mapped === undefined) {
        decoded += symbolMarker(code);
        unknown.push({ scalarIndex: index, codePoint: `U+${hex4(code)}`, fontResolution: resolution });
      } else {
        decoded += mapped;
        evidence.push({ scalarIndex: index, basis: 'run-font-reduction', mappedByte: code, fontResolution: resolution, ...table.evidence });
      }
    } else decoded += character;
    index++;
  }
  if (!materialized) return;
  for (const representation of object.representationIds) if (representation.kind === 'text') representation.admission = 'rejected';
  if (unknown.length) {
    objectIssue(out, object, 'SYMBOL_PUA_UNMAPPED', 'Private-use text has no verified font mapping.',
      { details: { characters: unknown, fontContext: style } });
  }
  if (evidence.length) {
    reportWordSymbolConflicts(out, object, evidence);
    objectIssue(out, object, 'SYMBOL_PUA_DECODED', 'Declared-font text decoded with source mapping evidence.',
      { severity: 'info', details: { mappings: evidence } });
  }
  attributes.disposition = unknown.length ? 'unresolved' : 'represented';
  objectRepresentation(out, object, 'reading', decoded, { sourceCoverage: unknown.length ? 'partial' : 'accounted',
    provenance: { backend: 'word-symbol-materializer', mappings: evidence, unresolvedCharacters: unknown } });
}
