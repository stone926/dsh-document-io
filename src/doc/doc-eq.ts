import { createHash } from 'node:crypto';
import { DocEqSource } from './doc-eq-source.js';
import { eqError } from './doc-fields-structures.js';
import type { DocFieldConfig, DocFieldEntry, DocFieldViewProof, DocInstructionRun } from './doc-fields-types.js';
import { DOC_EXCLUDE } from './doc-styles-properties.js';
import type { DocViewFlags } from './doc-styles-properties.js';
import { EqParser, EqUnsupported, eqFieldStart } from '../word/word-eq-parser.js';
import { convertEq } from '../word/word-eq.js';
import { isWordSpace } from '../word/word-text-space.js';

const PROFILE = 'original-doc-eq-display-v1';
const HASH_VERSION = 'original-doc-eq-instruction-v1';
export const DOC_EQ_HASH_ALGORITHM = 'sha256:canonical-json-utf8:' + HASH_VERSION;
const SPECIFICATIONS = {
  fonts: 'https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/18b7d35b-ad29-4723-893b-82aa30c64ced',
  FFN: 'https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/ff407d64-3478-4b56-9b98-6dbcfc66a4ae',
  fontDefaults: 'https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/0e246123-e907-4ad1-9dfc-558512e2b052',
  characters: 'https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/7022285b-9621-42e9-ad4d-4e02c115ef18',
  paragraphs: 'https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/484822ee-a9d9-4af4-8423-29fda67a6a58',
};
const DELIMITERS = new Set(['\\', '(', ')', ',', ';']);
type EqCharacter = { cp: number } & ReturnType<DocEqSource['textUnit']>;

function canonical(value: unknown): unknown {
  if (Array.isArray(value)) return value.map(canonical);
  if (value && typeof value === 'object') {
    const values = value as Record<string, unknown>;
    return Object.fromEntries(Object.keys(values).sort().map(key => [key, canonical(values[key])]));
  }
  return value;
}

export function docEqInstructionSha256(instruction: string, instructionRuns: readonly unknown[]): string {
  return createHash('sha256').update(JSON.stringify(canonical({ version: HASH_VERSION, instruction, instructionRuns }))).digest('hex');
}

function glyph(character: EqCharacter): string {
  return character.symbol && DELIMITERS.has(character.text) ? '\\' + character.text : character.text;
}

function styled(style: ReturnType<DocEqSource['effective']>['style']): boolean {
  return style.vertAlign !== 'baseline' || style.position !== '0';
}

function sourcePrefix(field: DocFieldEntry, context: DocEqSource, children: readonly DocFieldEntry[], byCp: ReadonlyMap<number, EqCharacter>) {
  const beginCp = field.beginCp, stop = children[0]?.beginCp ?? field.endCp!;
  let prefix = '';
  for (let cp = beginCp + 1; cp < stop; cp++) prefix += String.fromCharCode(context.code(cp));
  let length = eqFieldStart(prefix);
  if (length === undefined) {
    throw eqError('NESTED_FIELD_UNSUPPORTED', "EQ keyword is not proved by this field's contiguous source instruction.", { beginCp });
  }
  while (length < prefix.length && isWordSpace(prefix[length]!)) length++;
  for (let cp = beginCp + 1; cp <= beginCp + length; cp++) {
    const character = byCp.get(cp);
    if (!character || character.symbol) {
      throw eqError('NESTED_FIELD_UNSUPPORTED', 'EQ prefix contains a control or symbol rather than source keyword text.', { beginCp });
    }
  }
  return length;
}

interface CompositionProof {
  beginCp: number;
  endCp: number;
  prefixCpRange: [number, number];
  skeletonInstruction: string;
  placeholders: { position: number; childBeginCp: number }[];
  unproved?: string;
  rootLiteralDelimiterCps?: number[];
}

function compositionProof(field: DocFieldEntry, context: DocEqSource, children: readonly DocFieldEntry[],
  byCp: ReadonlyMap<number, EqCharacter>, prefixLength: number): CompositionProof {
  const { beginCp } = field, endCp = field.endCp!;
  const placeholders: CompositionProof['placeholders'] = [], positions: number[] = [], source: string[] = [];
  let childIndex = 0;
  for (let cursor = beginCp + 1; cursor < endCp;) {
    context.tick();
    const child = children[childIndex];
    if (child && cursor === child.beginCp) {
      placeholders.push({ position: positions.length, childBeginCp: child.beginCp });
      positions.push(cursor);
      source.push('\ufffc');
      cursor = child.endCp! + 1;
      childIndex++;
      continue;
    }
    const character = byCp.get(cursor);
    if (!character) throw eqError('NESTING_INVALID', 'A field control is outside its direct-child structure.', { cp: cursor });
    for (const value of glyph(character)) {
      source.push(value);
      positions.push(cursor);
    }
    cursor++;
  }
  const proof: CompositionProof = { beginCp, endCp, prefixCpRange: [beginCp + 1, beginCp + 1 + prefixLength],
    skeletonInstruction: source.join(''), placeholders };
  const parser = new EqParser(source, prefixLength);
  try {
    const nodes = parser.sequence(), pending = [...nodes], literalPositions = new Set<number>();
    if (!nodes.length) proof.unproved = 'empty-display-syntax';
    while (pending.length) {
      context.tick();
      const node = pending.pop()!;
      if (node.kind === 'literal') {
        for (const position of node.positions) literalPositions.add(position);
      } else {
        for (const argument of node.arguments) pending.push(...argument);
      }
    }
    if (placeholders.some(({ position }) => !literalPositions.has(position))) proof.unproved = 'child-is-not-in-a-literal-source-slot';
    const escapes = new Set(parser.literalEscapes), unsafe: number[] = [];
    for (const node of nodes) {
      if (node.kind !== 'literal') continue;
      for (const [index, value] of node.characters.entries()) {
        const position = node.positions[index]!;
        if (DELIMITERS.has(value) && !escapes.has(position - 1)) unsafe.push(positions[position]!);
      }
    }
    if (unsafe.length) proof.rootLiteralDelimiterCps = unsafe;
  } catch (error) {
    if (!(error instanceof EqUnsupported)) throw error;
    proof.unproved = error.code;
  }
  return proof;
}

export class DocEqFields {
  private children?: Map<number | null, DocFieldEntry[]>;

  constructor(private readonly context: DocEqSource, private readonly entries: readonly DocFieldEntry[],
    private readonly config: DocFieldConfig) {}

  private descendants(entry: DocFieldEntry): DocFieldEntry[] {
    if (!this.children) {
      const index = new Map<number | null, DocFieldEntry[]>();
      for (const field of this.entries) {
        this.context.tick();
        const children = index.get(field.parentBeginCp);
        if (children) children.push(field);
        else index.set(field.parentBeginCp, [field]);
      }
      this.children = index;
    }
    const { beginCp, endCp } = entry, nested = new Map<number, DocFieldEntry>(), pending = [...this.childrenOf(entry)];
    while (pending.length) {
      this.context.tick();
      const field = pending.pop()!;
      if (nested.has(field.beginCp) || beginCp >= field.beginCp || field.endCp === null
        || field.beginCp >= field.endCp || field.endCp >= endCp!) {
        throw eqError('NESTING_INVALID', 'EQ subtree is outside its verified source field.');
      }
      nested.set(field.beginCp, field);
      for (const child of this.childrenOf(field)) pending.push(child);
    }
    return [...nested.values()];
  }

  private childrenOf(field: DocFieldEntry): readonly DocFieldEntry[] {
    return this.children?.get(field.beginCp) ?? [];
  }

  populate(entry: DocFieldEntry): void {
    entry.sourceKind = 'eq-instruction';
    entry.fieldTypeName = 'EQ';
    const { beginCp: begin, endCp, endFlags } = entry, context = this.context;
    if (endCp === null || endCp - begin > (this.config.maxWordEqInstructionCharacters ?? 65_536)) {
      throw eqError('BUDGET_EXCEEDED', 'Original EQ field exceeds its character budget.');
    }
    if (entry.separatorCp !== null || (endFlags! & ~0x1c) !== (entry.depth ? 0x40 : 0)) {
      throw eqError('FIELD_FLAGS_UNSUPPORTED', 'Only nonprivate EQ display instructions without cached result are admitted.');
    }
    const paragraph = context.paragraph(begin, endCp);
    context.zeroPrms(begin, endCp + 1);
    const nested = this.descendants(entry);
    const evidence: Record<string, unknown>[] = [], byCp = new Map<number, EqCharacter>(), states: DocViewFlags[] = [];
    for (let cp = begin; cp <= endCp; cp++) {
      context.tick();
      const state = context.effective(cp, paragraph), sourceCodeUnit = context.code(cp), { piece, fc: offset } = context.piece(cp);
      const { flags, style, fieldSpec, directRun, characterStyleChain } = state;
      const ev: Record<string, unknown> = { cp, sourceCodeUnit, stream: 'WordDocument', offset, byteLength: piece.width,
        sourceHex: context.document.toString('hex', offset, offset + piece.width), flags, style, fieldSpec, directRun, characterStyleChain };
      if (sourceCodeUnit === 0x13 || sourceCodeUnit === 0x15) {
        if (!fieldSpec) throw eqError('FIELD_SPEC_INVALID', 'EQ field boundary lacks effective sprmCFSpec=1.', { cp });
        if (styled(style)) throw eqError('CONTROL_STYLE_UNSUPPORTED', 'EQ boundary scripts or displacement need additional display interpretation.', { cp });
        ev.fieldControl = true;
      } else if (cp !== begin && cp !== endCp) {
        const character = context.textUnit(cp, state);
        Object.assign(ev, character);
        byCp.set(cp, { cp, ...character });
      }
      evidence.push(ev);
      states.push(flags);
    }
    const omitted = new Set<number>(), prefixes = new Map<number, number>(), fields = [entry, ...nested];
    let styledNestedPrefix = false;
    for (const field of fields) {
      if (field !== entry && (field.fieldType !== 49 || field.separatorCp !== null || (field.endFlags! & ~0x1c) !== 0x40)) {
        throw eqError('NESTED_FIELD_UNSUPPORTED', 'Nested field is not a nonprivate EQ display instruction.');
      }
      const length = sourcePrefix(field, context, this.childrenOf(field), byCp);
      prefixes.set(field.beginCp, length);
      if (field === entry) continue;
      for (let cp = field.beginCp + 1; cp <= field.beginCp + length; cp++) {
        if (styled(byCp.get(cp)!.style)) styledNestedPrefix = true;
        omitted.add(cp);
      }
    }
    const composition = nested.length
      ? fields.map(field => compositionProof(field, context, this.childrenOf(field), byCp, prefixes.get(field.beginCp)!)) : [];
    const unsafeComposition = composition.some(proof => proof.unproved || (proof.beginCp !== begin && proof.rootLiteralDelimiterCps));
    const runs: DocInstructionRun[] = [];
    let instruction = '', cursor = 0;
    for (const [cp, character] of byCp) {
      if (omitted.has(cp)) continue;
      const text = glyph(character), end = cursor + Array.from(text).length;
      instruction += text;
      runs.push({ start: cursor, end, sourceCpRange: [cp, cp + 1], style: character.style });
      cursor = end;
    }
    if (eqFieldStart(instruction) === undefined) throw eqError('TYPE_MISMATCH', 'Field type EQ does not agree with its instruction keyword.');
    const excludedBy: string[] = [];
    for (const name of DOC_EXCLUDE) {
      if (states.some(flags => flags[name] !== states[0]![name])) {
        throw eqError('VISIBILITY_MIXED', 'EQ instruction or its controls have mixed visibility/revision boundaries.');
      }
      if (states[0]![name]) excludedBy.push(name);
    }
    const eqVisibilityEvidence: DocFieldViewProof = { policy: PROFILE, status: excludedBy.length ? 'excluded' : 'accepted',
      currentViewVisibility: excludedBy.length ? 'excluded' : 'visible', excludedBy: excludedBy.sort(),
      basis: 'Complete original field instructions and controls; effective source styles, direct CHPX, font table and zero PCD.PRM.',
      normalizedCorrespondence: 'unknown', specifications: SPECIFICATIONS };
    const { fonts, defaults, meta } = context.fonts(), instructionSha256 = docEqInstructionSha256(instruction, runs);
    Object.assign(entry, { mappingStatus: 'mapped', instruction, instructionRuns: runs, instructionSha256,
      instructionHashAlgorithm: DOC_EQ_HASH_ALGORITHM, eqVisibilityEvidence,
      instructionEvidence: { policy: PROFILE, sourceCpRange: [begin, endCp + 1], instructionCpRange: [begin + 1, endCp],
        characters: evidence, paragraph, fontTable: { ...meta, fonts, defaults },
        omittedNestedPrefixCps: [...omitted].sort((left, right) => left - right), nestedComposition: composition } });
    const syntax = convertEq(instruction, runs), diagnostics: NonNullable<DocFieldEntry['equation']>['diagnostics'] = [...syntax.diagnostics];
    if (styledNestedPrefix) diagnostics.push({ code: 'DOC_EQ_NESTED_PREFIX_STYLE_UNSUPPORTED',
      message: 'Nested EQ prefix has source script/displacement not reproduced in the composed instruction.' });
    if (unsafeComposition) diagnostics.push({ code: 'DOC_EQ_NESTED_COMPOSITION_UNPROVED',
      message: 'Nested field display syntax cannot be proved to preserve the enclosing source AST argument boundaries.' });
    const ready = syntax.status === 'converted' && !styledNestedPrefix && !unsafeComposition;
    entry.equation = { status: ready ? 'ready' : 'partial', sourceCoverage: ready ? 'accounted' : 'partial', diagnostics,
      ...(ready && { text: syntax.text }), provenance: { ...syntax.provenance, sourceKind: 'eq-instruction',
        instructionSha256, instructionHashAlgorithm: DOC_EQ_HASH_ALGORITHM, sourceCpRange: [begin, endCp + 1], styleProfile: PROFILE } };
    entry.provenance.identity = 'source-eq-field-structural-binding';
  }
}
