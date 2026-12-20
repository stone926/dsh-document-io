import { decodeOriginalPptSymbol } from './legacy-ppt-text.js';
import { isObjectMarker } from './pptx-compat-objects.js';
import type { OriginalPptSymbol } from './pptx-ppt-source-text.js';
import { PptxSymbolAudit } from './pptx-symbol-audit.js';
import { DrawingTextStyles, drawingFontEvidence } from './pptx-text-styles.js';
import { isParagraphFormula, setDrawingTextReading } from './pptx-text.js';
import { canonicalSymbolFont, hasPua, isPua, symbolMarker, UNKNOWN_SYMBOL } from '../font/symbol-maps.js';
import type { SymbolEvidence } from '../font/symbol-maps.js';
import { A, A14, M, child, children, descendants, isNamespace, isXml } from './pptx-xml.js';
import type { XmlNode } from '../word/word-xml.js';

export interface CompatibilityAlert extends Record<string, unknown> { code: string; severity: 'warning' | 'info'; part: string }
export interface CompatibilityAudit {
  alerts?: CompatibilityAlert[];
  mappings?: SymbolEvidence[];
  unmapped?: SymbolEvidence[];
  oleObjects?: Record<string, unknown>[];
}

function sourceText(node: XmlNode): boolean {
  for (let parent = node.parent; parent; parent = parent.parent) {
    if (isXml(parent, A14, 'm') || isNamespace(parent.ns, M)) return false;
  }
  return true;
}

export function projectSymbols(root: XmlNode, part: string, audit: CompatibilityAudit, slide?: number,
  styles = new DrawingTextStyles(part), originalSymbols?: ReadonlyMap<XmlNode, ReadonlyMap<number, OriginalPptSymbol>>): void {
  const collector = new PptxSymbolAudit(audit);
  let index = 0;
  for (const node of descendants(root, undefined, 't')) {
    if (!isNamespace(node.ns, A) && !isNamespace(node.ns, M)) continue;
    const sourceId = `${part}:text:${index++}`;
    const run = node.parent, paragraph = run?.parent;
    if (!isNamespace(node.ns, A) || !node.text || !sourceText(node)
      || !(isXml(run, A, 'r') || isXml(run, A, 'fld')) || !isXml(paragraph, A, 'p') || isParagraphFormula(run)) continue;
    const owner = paragraph.parent?.parent;
    if (owner && isObjectMarker(owner)) continue;
    const [runProperties, extraRunProperties] = children(run, A, 'rPr');
    const [fieldProperties, extraFieldProperties] = children(run, A, 'pPr');
    const ambiguous = Boolean(extraRunProperties || extraFieldProperties);
    if (!hasPua(node.text)) continue;
    const { latin, symbol, face } = ambiguous ? {} : styles.fonts(paragraph, runProperties, child(fieldProperties, A, 'defRPr'));
    const pieces: string[] = [], mappings: SymbolEvidence[] = [], unmapped: SymbolEvidence[] = [];
    const original = originalSymbols?.get(node);
    let scalarIndex = 0, offset = 0;
    for (const scalar of node.text) {
      if (isPua(scalar)) {
        const code = scalar.codePointAt(0)!, marker = symbolMarker(code), sourceCodepoint = marker.slice(1, -1);
        const hex = sourceCodepoint.slice(2), font = symbol ?? latin;
        const originalSymbol = ambiguous ? undefined : original?.get(offset);
        const proof = originalSymbol?.code === code ? originalSymbol : undefined;
        const normalizedHasBinding = Boolean(symbol || canonicalSymbolFont(font?.typeface) || styles.hasEmbeddedFont(font?.typeface));
        const [normalized, normalizedEvidence] = styles.decodeFont(font?.typeface, face, hex);
        const [sourceValue, sourceEvidence] = proof ? decodeOriginalPptSymbol(proof.font, proof.run, hex) : [];
        const sourceDeclines = proof?.font.embeddedFaces && sourceValue === undefined;
        const conflict = normalizedHasBinding && normalized !== undefined && sourceValue !== undefined && normalized !== sourceValue;
        const useSource = proof && (!normalizedHasBinding || sourceDeclines);
        const decoded = conflict ? undefined : useSource ? sourceValue : normalized;
        const record = { scalarIndex, sourceCodepoint, ...(useSource ? sourceEvidence : normalizedEvidence), ...drawingFontEvidence(font),
          ...(proof && { originalPptText: proof.evidence }),
          ...(conflict && { originalPptConflict: { original: sourceValue, normalized, originalFont: proof?.font.name, normalizedFont: font?.typeface } }) };
        if (decoded === undefined) unmapped.push({ ...record, marker });
        else if (decoded !== scalar) mappings.push({ ...record, decoded });
        pieces.push(decoded ?? UNKNOWN_SYMBOL);
      } else pieces.push(scalar);
      scalarIndex++;
      offset += scalar.length;
    }
    const text = pieces.join('');
    if (text === node.text) continue;
    setDrawingTextReading(node, text);
    const context = { format: 'pptx', part, sourceId, ...(slide !== undefined && { slide }) };
    collector.record('mappings', context, mappings);
    collector.record('unmapped', context, unmapped);
  }
  collector.finish();
}
