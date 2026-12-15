import type { DocAnchoredSymbol } from '../doc/doc-binary-symbol-anchors.js';
import { isFontPuaConflict } from '../font/font-pua-policy.js';
import { hasPua, isPuaCode, symbolCode, symbolMarker, type SymbolEvidence } from '../font/symbol-maps.js';
import { resolveCharacterFont } from './word-context.js';
import type { WordStyle } from './word-context.js';
import { decodeWordFontSymbol, explicitWordSymbolCode } from './word-fonts.js';
import type { WordEmbeddedFonts } from './word-fonts.js';
import type { Attributes, BuildIssue, BuildObject, BuildRepresentation } from './word-graph-builder.js';

export interface Materialized { issues: BuildIssue[]; representations: BuildRepresentation[] }

export function wordSymbolSource<T extends SymbolEvidence>(evidence: T, object: BuildObject): T {
  return object.locator.origin === 'normalized' && evidence.recovery
    ? { ...evidence, recovery: { ...evidence.recovery, sourceLayer: 'normalized' } } : evidence;
}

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

export function reportWordSymbolConflicts(out: Materialized, object: BuildObject, mappings: readonly SymbolEvidence[]): void {
  if (object.attributes.excludedFromDefault) return;
  const seen = new Set<string>();
  const conflicts = mappings.filter(mapping => {
    if (!isFontPuaConflict(mapping.conflict)) return false;
    if (mapping.recovery?.derivation === 'heuristic' && !(mapping.symbolTable as { contradicted?: boolean } | undefined)?.contradicted) return false;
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
  const lexical = explicitWordSymbolCode(attributes.char);
  const [text, detail] = decodeWordFontSymbol(attributes.font, lexical, (attributes.style as WordStyle | undefined) ?? {}, embedded);
  const evidence = wordSymbolSource(detail, object);
  reportWordSymbolConflicts(out, object, [evidence]);
  if (text === undefined) {
    objectIssue(out, object, 'SYMBOL_PUA_UNMAPPED', 'Font symbol has no supported character mapping.',
      { details: { originalFont: attributes.font ?? null, originalCode: attributes.char ?? null, mapping: evidence } });
    attributes.disposition = 'unresolved';
    const code = symbolCode(lexical);
    objectRepresentation(out, object, 'reading', code === undefined ? '[symbol: invalid code]' : symbolMarker(code),
      { sourceCoverage: 'partial', provenance: evidence });
    return;
  }
  attributes.disposition = 'represented';
  if (evidence.recovery?.derivation !== 'heuristic') {
    objectIssue(out, object, 'SYMBOL_PUA_DECODED', 'Declared-font symbol decoded with source mapping evidence.',
      { severity: 'info', details: { mappings: [evidence] } });
  }
  objectRepresentation(out, object, 'reading', text, { provenance: evidence });
}

export function materializeText(out: Materialized, object: BuildObject, themeFonts?: ReadonlyMap<string, string>, embedded?: WordEmbeddedFonts,
  original?: ReadonlyMap<number, DocAnchoredSymbol>): void {
  const attributes = object.attributes, text = (attributes.text as string | undefined) ?? '';
  const style = (attributes.style as WordStyle | undefined) ?? {};
  if (!hasPua(text)) return;
  const unknown: Attributes[] = [], evidence: (ReturnType<typeof decodeWordFontSymbol>[1])[] = [];
  let decoded = '', index = 0, offset = 0;
  for (const character of text) {
    const scalarIndex = index++, code = character.codePointAt(0)!;
    const previous = offset;
    offset += character.length;
    if (!isPuaCode(code)) {
      decoded += character;
      continue;
    }
    const resolution = resolveCharacterFont(style, code, themeFonts);
    const font = resolution.status === 'resolved' ? resolution.name : undefined;
    let [mapped, proof] = decodeWordFontSymbol(font, hex4(code), style, embedded, resolution.slot);
    proof = wordSymbolSource(proof, object);
    const source = original?.get(previous);
    if (source) {
      const originalDocText = { cp: source.cp, fc: source.fc, mapping: 'unique-exact-paragraph', symbol: source.mapping };
      if (mapped === undefined && !embedded?.has(font)) {
        mapped = source.text;
        proof = { ...source.mapping, originalDocText, convertedFontResolution: resolution };
      } else proof = { ...proof, originalDocText };
    }
    const occurrence = { ...proof, scalarIndex, codePoint: `U+${hex4(code)}`, fontResolution: proof.fontResolution ?? resolution };
    if (mapped === undefined) unknown.push(occurrence);
    else evidence.push(occurrence);
    decoded += mapped ?? symbolMarker(code);
  }
  for (const representation of object.representationIds) if (representation.kind === 'text') representation.admission = 'rejected';
  if (unknown.length) {
    objectIssue(out, object, 'SYMBOL_PUA_UNMAPPED', 'Private-use text has no supported font mapping.',
      { details: { characters: unknown, fontContext: style } });
  }
  reportWordSymbolConflicts(out, object, [...evidence, ...unknown]);
  const supported = evidence.filter(mapping => mapping.recovery?.derivation !== 'heuristic');
  if (supported.length) {
    objectIssue(out, object, 'SYMBOL_PUA_DECODED', 'Declared-font text decoded with source mapping evidence.',
      { severity: 'info', details: { mappings: supported } });
  }
  attributes.disposition = unknown.length ? 'unresolved' : 'represented';
  objectRepresentation(out, object, 'reading', decoded, { sourceCoverage: unknown.length ? 'partial' : 'accounted',
    provenance: { backend: 'word-symbol-materializer', mappings: evidence, unresolvedCharacters: unknown } });
}
