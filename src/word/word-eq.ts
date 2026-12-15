import { normalizeLatex } from '../office/office-math-latex.js';
import { EqParser, EqUnsupported, eqFieldStart } from './word-eq-parser.js';
import type { EqNode } from './word-eq-parser.js';
import { eqDisplaced, eqScript, renderEq } from './word-eq-render.js';
import type { EqStyles } from './word-eq-render.js';
import { isWordSpace, stripWordSpace } from './word-text-space.js';

const PROFILE = 'word-eq-static-v2';
const REFERENCE = 'https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oe376/1ed1a602-444f-40a4-a056-47f49f911a0a';
const CHARACTER_LIMIT = 65_536;
const UNRESOLVED_CHARACTER = /[\p{Co}\p{Cc}\p{Cs}\p{Cf}]/u;

type EqRun = Record<string, unknown>;
type EqDiagnostic = { code: string; message: string; offset: number };
type EqProvenance = {
  backend: 'word-eq-static-latex';
  profile: typeof PROFILE;
  activation: 'none';
  reference: typeof REFERENCE;
  correctness: 'not-independently-verified';
  layout: 'not-reconstructed';
  instructionStyleSource?: 'source-run-character-ranges';
  instructionSymbolMappings?: unknown[];
  readability?: ReturnType<typeof normalizeLatex>['provenance'];
};
type EqEvidence = {
  sourceText: string;
  diagnostics: EqDiagnostic[];
  provenance: EqProvenance;
};
export type EqConversion = EqEvidence & ({ status: 'partial' } | { status: 'converted'; text: string });

function sourceStyles(runs: readonly EqRun[], length: number): EqStyles {
  const styles: (Record<string, unknown> | undefined)[] = new Array(length);
  let previous = 0;
  for (const { start, end, style } of runs) {
    if (start !== previous || typeof end !== 'number' || !Number.isInteger(end) || end < previous || end > length) {
      throw new EqUnsupported('EQ_STYLE_SPAN_INVALID', 'Instruction run ranges must cover the source in order.', previous);
    }
    styles.fill(style as Record<string, unknown> | undefined, previous, end);
    previous = end;
  }
  if (previous !== length) {
    throw new EqUnsupported('EQ_STYLE_SPAN_INVALID', 'Instruction run ranges do not cover the complete source.', previous);
  }
  return styles;
}

function markLiteralPositions(nodes: readonly EqNode[], content: Uint8Array): void {
  for (const node of nodes) {
    if (node.kind === 'literal') {
      for (const position of node.positions) content[position] = 1;
    } else {
      for (const arg of node.arguments) markLiteralPositions(arg, content);
    }
  }
}

function validateStructuralStyle(source: readonly string[], styles: EqStyles, nodes: readonly EqNode[], escapes: readonly number[]): void {
  const styled = (style: EqStyles[number]) => eqScript(style) !== 'baseline' || eqDisplaced(style);
  if (!styles.some(styled)) return;
  const content = new Uint8Array(source.length);
  markLiteralPositions(nodes, content);
  for (const position of escapes) content[position] = 1;
  if (styles.some((style, position) => !content[position] && !isWordSpace(source[position]!) && styled(style))) {
    throw new EqUnsupported('EQ_STRUCTURE_STYLE_UNSUPPORTED',
      'Run scripts or displacement on structural instruction characters require additional source interpretation.', 0);
  }
}

export function convertEq(instruction: string, runs?: readonly EqRun[] | null): EqConversion {
  const provenance: EqProvenance = { backend: 'word-eq-static-latex', profile: PROFILE, activation: 'none', reference: REFERENCE,
    correctness: 'not-independently-verified', layout: 'not-reconstructed' };
  const evidence: EqEvidence = { sourceText: stripWordSpace(instruction), diagnostics: [], provenance };
  try {
    const start = eqFieldStart(instruction);
    if (start === undefined) throw new EqUnsupported('EQ_FIELD_TYPE_INVALID', 'Instruction is not an EQ field.', 0);
    const source = instruction.length <= 2 * CHARACTER_LIMIT ? Array.from(instruction) : undefined;
    if (!source || source.length > CHARACTER_LIMIT) {
      throw new EqUnsupported('EQ_LENGTH_LIMIT', 'EQ instruction exceeds the static interpretation character budget.', 0);
    }
    if (source.some(char => UNRESOLVED_CHARACTER.test(char) && char !== '\t' && char !== '\r' && char !== '\n')) {
      throw new EqUnsupported('EQ_CHARACTER_UNRESOLVED', 'EQ contains unresolved private-use or control characters.', 0);
    }
    if (runs?.length) provenance.instructionStyleSource = 'source-run-character-ranges';
    const styles = runs?.length ? sourceStyles(runs, source.length) : [];
    const parser = new EqParser(source, start), nodes = parser.sequence();
    validateStructuralStyle(source, styles, nodes, parser.literalEscapes);
    const value = stripWordSpace(renderEq(nodes, styles));
    if (!value) throw new EqUnsupported('EQ_CONTENT_EMPTY', 'EQ instruction contains no displayed source content.', start);
    const readable = normalizeLatex(value);
    provenance.readability = readable.provenance;
    return { ...evidence, status: 'converted', text: readable.text };
  } catch (error) {
    if (!(error instanceof EqUnsupported)) throw error;
    evidence.diagnostics.push({ code: error.code, message: error.message, offset: error.offset });
    return { ...evidence, status: 'partial' };
  }
}

export function convertEqField(job: { instruction: string; runs?: readonly EqRun[] | null; structureUnresolved?: boolean }): EqConversion {
  const converted = convertEq(job.instruction, job.runs);
  if (!job.structureUnresolved) return converted;
  const { sourceText, diagnostics, provenance } = converted;
  diagnostics.push({ code: 'EQ_FIELD_STRUCTURE_UNRESOLVED',
    message: 'Nontext instruction content, nested fields or uncertain field boundaries remain source evidence; the assembled text is incomplete.',
    offset: 0 });
  return { status: 'partial', sourceText, diagnostics, provenance };
}
