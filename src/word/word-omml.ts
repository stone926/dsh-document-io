import { OmmlSourceError, renderOmml } from '../office/office-math-omml.js';
import type { OmmlConversion, WordOmmlEmbeddedMath } from '../office/office-math-omml.js';
import type { WordContext, WordStyle } from './word-context.js';
import type { BuildObject } from './word-graph-builder.js';
import { recursiveWordOmmlText } from './word-omml-text.js';
import { objectIssue, objectRepresentation, reportWordSymbolConflicts, wordSymbolSource } from './word-symbols.js';
import type { Materialized } from './word-symbols.js';
import type { XmlNode } from './word-xml.js';

function sourceText(root: XmlNode, resolveEmbeddedMath?: (node: XmlNode) => WordOmmlEmbeddedMath | undefined) {
  const source = recursiveWordOmmlText(root, false, resolveEmbeddedMath);
  return { ...source, reading: source.limitations.length ? recursiveWordOmmlText(root, true, resolveEmbeddedMath).text : source.text };
}

type OmmlSourceText = ReturnType<typeof sourceText>;

export type WordOmmlResult =
  | { status: 'blocked'; error: string }
  | { status: 'fallback'; error: string; source: OmmlSourceText }
  | { status: 'converted'; conversion: OmmlConversion; source: OmmlSourceText };

export function interpretWordOmml(root: XmlNode, context?: WordContext, paragraphStyle: WordStyle = {},
  resolveEmbeddedMath?: (node: XmlNode) => WordOmmlEmbeddedMath | undefined): WordOmmlResult {
  let conversion: OmmlConversion;
  try {
    conversion = renderOmml(root, undefined, context && { context, paragraphStyle, ...(resolveEmbeddedMath && { resolveEmbeddedMath }) });
  } catch (error) {
    if (error instanceof OmmlSourceError) return { status: 'blocked', error: error.message.slice(0, 500) };
    if (error instanceof RangeError || error instanceof TypeError) {
      return { status: 'fallback', error: error.message.slice(0, 500), source: sourceText(root, resolveEmbeddedMath) };
    }
    throw error;
  }
  return { status: 'converted', conversion, source: sourceText(root, resolveEmbeddedMath) };
}

export function applyWordOmml({ object, omml }: { object: BuildObject; omml: WordOmmlResult }, extra: Materialized): void {
  const { attributes } = object;
  const converted = omml.status === 'converted' ? omml.conversion : undefined;
  attributes.disposition = attributes.excludedFromDefault ? 'excluded'
    : converted && !converted.diagnostics.length && !attributes.knownError ? 'represented' : 'unresolved';

  if (omml.status === 'blocked') {
    objectIssue(extra, object, 'MATH_SOURCE_INVALID', 'Source OMML cannot be parsed safely.', { details: { error: omml.error } });
    objectRepresentation(extra, object, 'reading', undefined, {
      execution: 'blocked', status: 'blocked', admission: 'rejected', sourceCoverage: 'unknown',
    });
    return;
  }

  let reason: 'MATH_CONVERSION_FAILED' | 'MATH_KNOWN_ERROR' | undefined;
  if (omml.status === 'fallback') {
    reason = 'MATH_CONVERSION_FAILED';
    objectIssue(extra, object, reason, omml.error);
  } else {
    const { diagnostics, provenance, sourceCoverage, text } = omml.conversion;
    provenance.symbolMappings = provenance.symbolMappings.map(mapping => wordSymbolSource(mapping, object));
    provenance.symbolUnmapped = provenance.symbolUnmapped.map(mapping => wordSymbolSource(mapping, object));
    const supported = provenance.symbolMappings.filter(mapping => mapping.recovery?.derivation !== 'heuristic');
    if (supported.length) {
      objectIssue(extra, object, 'SYMBOL_PUA_DECODED', 'OMML symbols decoded with source mapping evidence.',
        { severity: 'info', details: { mappings: supported } });
    }
    const byCode = new Map<string, OmmlConversion['diagnostics']>();
    for (const diagnostic of diagnostics) {
      const entries = byCode.get(diagnostic.code);
      if (entries) entries.push(diagnostic);
      else byCode.set(diagnostic.code, [diagnostic]);
    }
    for (const [code, entries] of byCode) {
      objectIssue(extra, object, code, 'OMML LaTeX reading contains explicit source limitations.', { details: { diagnostics: entries } });
    }
    attributes.mathProfile = { diagnostics, layoutNotes: provenance.layoutNotes };
    if (attributes.knownError) {
      reason = 'MATH_KNOWN_ERROR';
      objectIssue(extra, object, reason, 'Source equation is marked with a known mathematical error.', { knownLoss: true });
      objectRepresentation(extra, object, 'candidate', text, { admission: 'rejected', correctness: 'known-error', sourceCoverage, provenance });
    }
  }

  const source = omml.source;
  objectRepresentation(extra, object, 'source-text', source.text, { kind: 'text',
    sourceCoverage: source.limitations.length ? 'partial' : 'accounted', provenance: source.provenance });
  if (reason) {
    objectRepresentation(extra, object, 'reading', source.reading, { kind: 'text', sourceCoverage: 'partial',
      provenance: { ...source.provenance, reason } });
  } else if (converted) {
    reportWordSymbolConflicts(extra, object, [...converted.provenance.symbolMappings, ...converted.provenance.symbolUnmapped]);
    objectRepresentation(extra, object, 'reading', converted.text, { sourceCoverage: converted.sourceCoverage,
      provenance: converted.provenance, diagnostics: converted.diagnostics });
  }
}
