import { hyperlinkResult } from './doc-saved-fields.js';
import { DocFieldError, DocFieldStructures, docEvidenceBytes, docFibFlags, docU16, docUpperBound, readDocPlc, visibilityError } from './doc-fields-structures.js';
import type { DocCpRange, DocFieldConfig, DocFieldDiagnostic, DocFieldEntry, DocFieldSource, DocFieldViewProof } from './doc-fields-types.js';
import { DocFkp } from './doc-styles-fkp.js';
import type { DocFkpKind } from './doc-styles-fkp.js';
import { DOC_EXCLUDE, docDefaultViewFlags, docStylePrls, docViewFlag } from './doc-styles-properties.js';
import type { DocViewFlags } from './doc-styles-properties.js';
import { DocStylesheet } from './doc-styles-sheet.js';

const SPECIFICATIONS = {
  propertyOrder: 'https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/d8b66123-1a3d-4e06-94c5-5ab16e9b6417',
  propertyDefaults: 'https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/9ac56e29-8488-4b0a-a009-86a26e2f175e',
  styleInheritance: 'https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/9258b41c-ff0a-4c96-a3a9-610664dabbeb',
  StdfBase: 'https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/df0f4654-071d-442f-8563-752d7e0285ef',
  STSH: 'https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/c8ee0f39-02c3-4caa-b27a-6a97600130fe',
  Stshif: 'https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/0e246123-e907-4ad1-9dfc-558512e2b052',
  PAPX: 'https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/580510b8-df7a-467e-a51c-0d71eb15c7cd',
  tableMembership: 'https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/e32f7b2f-4759-4e8f-9ef9-e0cdfd11a335',
  characterProperties: 'https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/7022285b-9621-42e9-ad4d-4e02c115ef18',
  paragraphProperties: 'https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/484822ee-a9d9-4af4-8423-29fda67a6a58',
  fieldResultFlags: 'https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/28ab752b-055a-4725-8797-159bba0d125c',
  ToggleOperand: 'https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/bc4ca98b-68ca-49dc-a091-1460e42d781e',
  LSPD: 'https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/fcdd2b79-9d47-4e0c-b1fd-705aeab88e41',
};

type DirectFormat = ReturnType<DocFieldStyles['readRun']>;
type ParagraphFormat = ReturnType<DocFieldStyles['readParagraph']>;
export type DocParagraphFormat = ParagraphFormat;
const STRUCTURAL_MARKS = new Set([7, 11, 12, 13]);

export class DocFieldStyles {
  readonly structures: DocFieldStructures;
  protected readonly stylesheet: DocStylesheet;
  private readonly formatPages: DocFkp;
  private readonly btes: Record<DocFkpKind, [number[], Buffer[]]>;
  private readonly pieceProperties: ReturnType<DocFieldStructures['pieceProperties']>;
  private readonly runs = new Map<string, DirectFormat>();
  private readonly paragraphs = new Map<number, ParagraphFormat>();
  private readonly maxWork: number;
  private work = 0;

  constructor(readonly document: Buffer, table: Buffer, private readonly source: DocFieldSource,
    protected readonly config: DocFieldConfig, eqProfile = false) {
    this.maxWork = config.maxWordFieldVisibilityWork ?? Math.max(1_000_000, 16 * source.mainChars);
    const flags = docFibFlags(document, visibilityError);
    if (flags & (0x0100 | 0x8000)) throw visibilityError('ENCRYPTED', 'Encrypted/obfuscated formatting cannot be proved.');
    this.structures = new DocFieldStructures(document, table, source, visibilityError, flags);
    this.pieceProperties = this.structures.pieceProperties(() => this.tick());
    const limit = config.maxWordFieldVisibilityBteRecords ?? 200_000;
    this.btes = { chpx: readDocPlc(this.structures.pair(12)[0], 4, limit, visibilityError),
      papx: readDocPlc(this.structures.pair(13)[0], 4, limit, visibilityError) };
    const maxSprms = config.maxWordFieldVisibilitySprms ?? 256;
    this.prls = (raw, offset, kind) => docStylePrls(raw, offset, kind, eqProfile, maxSprms, () => this.tick());
    this.stylesheet = new DocStylesheet(this.structures, config, () => this.tick(), this.prls);
    this.formatPages = new DocFkp(document, config, 'visibility');
  }

  private readonly prls: ConstructorParameters<typeof DocStylesheet>[3];

  tick() {
    if (++this.work > this.maxWork) throw visibilityError('BUDGET_EXCEEDED', 'Visibility CP/property work exceeds its budget.', { maxWork: this.maxWork });
  }

  code(cp: number) {
    this.tick();
    return this.structures.code(cp);
  }

  piece(cp: number) {
    this.tick();
    return this.structures.piece(cp);
  }

  zeroPrms(start: number, end: number) {
    const lo = this.piece(start).index, hi = this.piece(end - 1).index;
    const { prms, pcdFlags } = this.pieceProperties;
    for (let index = lo; index <= hi; index++) {
      this.tick();
      if (prms[index] || pcdFlags[index]! & 4) {
        throw visibilityError('PRM_UNSUPPORTED', 'Visibility range overlaps unsupported piece properties.',
          { pieceIndex: index, prm: prms[index], pcdFlags: pcdFlags[index] });
      }
    }
  }

  private readRun(pageNumber: number, kind: DocFkpKind, run: ReturnType<DocFkp['format']>) {
    const { data, offset, runIndex, fcRange } = run;
    const para = kind === 'papx', istd = para ? docU16(data, 0, visibilityError) : null;
    return { stream: 'WordDocument', pageNumber, runIndex, fcRange, grpprlOffset: offset, grpprlHex: data.toString('hex'), istd,
      properties: this.prls(para ? data.subarray(2) : data, offset + (para ? 2 : 0), para ? 'para' : 'char') };
  }

  formatting(cp: number, kind: DocFkpKind): DirectFormat {
    const { piece, fc } = this.piece(cp), [fcs, pns] = this.btes[kind];
    const index = docUpperBound(fcs, fc) - 1;
    if (index < 0 || index >= pns.length || fc + piece.width > fcs[index + 1]!) {
      throw visibilityError('FKP_INVALID', 'Character is outside live formatting BTE ranges.', { cp, kind });
    }
    const pageNumber = pns[index]!.readUInt32LE() & 0x3fffff;
    const run = this.formatPages.format(kind, pageNumber, cp, fc, piece.width);
    const key = kind + ':' + pageNumber + ':' + run.runIndex;
    let known = this.runs.get(key);
    if (!known) {
      known = this.readRun(pageNumber, kind, run);
      this.runs.set(key, known);
    }
    return known;
  }

  private readParagraph(start: number, stop: number) {
    for (let cp = start; cp < stop; cp++) {
      if (STRUCTURAL_MARKS.has(this.code(cp))) {
        throw visibilityError('PARAGRAPH_UNSUPPORTED', 'Field crosses a paragraph or includes table/section/style-separator content.');
      }
    }
    this.zeroPrms(start, stop + 1);
    const papx = this.formatting(stop, 'papx'), styleChain = this.stylesheet.chain(papx.istd!, 1);
    const defaultCharacterStyleChain = this.stylesheet.chain(0xA, 2);
    if (defaultCharacterStyleChain.some(style => style.characterProperties.some(prl => docViewFlag(Number(prl.opcode))))) {
      throw visibilityError('STYLE_UNSUPPORTED', 'Default character style changes visibility; application order is outside this profile.');
    }
    const baseFlags = docDefaultViewFlags(), declared = new Set<string>();
    for (const style of styleChain) {
      for (const prl of style.characterProperties) {
        const flag = docViewFlag(Number(prl.opcode));
        if (!flag) continue;
        if (declared.has(flag) && baseFlags[flag] !== Boolean(prl.value)) {
          throw visibilityError('STYLE_CONFLICT', 'Inherited style visibility declarations conflict; precedence is not inferred.', { property: flag });
        }
        declared.add(flag);
        baseFlags[flag] = Boolean(prl.value);
      }
    }
    let tableDepth = 0;
    for (const prl of papx.properties) {
      const op = Number(prl.opcode);
      if (op === 0x6649 && typeof prl.value === 'number') tableDepth = prl.value;
      else if (op === 0x2416 && prl.value === 1 && tableDepth === 0) tableDepth = 1;
    }
    const cellTerminated = this.code(stop) === 7;
    if (cellTerminated && tableDepth === 0) tableDepth = 1;
    if (tableDepth > 1) {
      throw visibilityError('PARAGRAPH_UNSUPPORTED', 'Nested table paragraph is outside the admitted top-level table profile.', { tableDepth });
    }
    return { cpRange: [start, stop + 1] as DocCpRange, markCp: stop, papx, styleChain, defaultCharacterStyleChain, baseFlags,
      tableDepth, styleTable: this.stylesheet.meta,
      tableDepthBasis: tableDepth > 0
        ? 'complete direct PAPX contains verified table-cell properties; zero PCD.PRM'
        : 'complete direct PAPX contains verified paragraph properties; zero PCD.PRM' };
  }

  paragraph(begin: number, end: number): ParagraphFormat {
    let stop = end;
    while (stop < this.source.mainChars && this.code(stop) !== 13 && this.code(stop) !== 7) {
      if (STRUCTURAL_MARKS.has(this.code(stop))) {
        throw visibilityError('PARAGRAPH_UNSUPPORTED', 'Table/section/style-separator paragraph needs additional formatting evaluation.');
      }
      stop++;
    }
    if (stop >= this.source.mainChars) throw visibilityError('PARAGRAPH_UNSUPPORTED', 'No live paragraph mark follows the field.');
    const cached = this.paragraphs.get(stop);
    if (cached && begin >= cached.cpRange[0]) return cached;
    let start = begin;
    while (start && this.code(start - 1) !== 13 && this.code(start - 1) !== 7) start--;
    const paragraph = this.readParagraph(start, stop);
    this.paragraphs.set(stop, paragraph);
    return paragraph;
  }

  analyze(entry: DocFieldEntry, parent?: DocFieldEntry): DocFieldViewProof {
    if (entry.mappingStatus !== 'mapped') throw visibilityError('UNMAPPED', 'Unmapped or unsafe source field cannot be admitted.');
    const { beginCp: begin, endCp: end, endFlags, separatorCp } = entry;
    const nested = parent?.currentViewAdmission === 'accepted' && hyperlinkResult(entry, parent);
    if (end === null || separatorCp === null || !Number.isInteger(endFlags) || (endFlags! & ~0x1c) !== (nested ? 0xc0 : 0x80)) {
      throw visibilityError('FLAGS_UNSUPPORTED', 'Field display, structure or private-result flags are outside the saved-result profile.');
    }
    const paragraph = this.paragraph(begin, end);
    this.zeroPrms(begin, end + 1);
    const spans: (DirectFormat & { cpRange: DocCpRange; effectiveFlags: DocViewFlags })[] = [];
    for (let cp = begin; cp <= end; cp++) {
      const run = this.formatting(cp, 'chpx'), previous = spans[spans.length - 1];
      if (previous && previous.pageNumber === run.pageNumber && previous.runIndex === run.runIndex) {
        previous.cpRange[1] = cp + 1;
        continue;
      }
      const flags = { ...paragraph.baseFlags };
      for (const prl of run.properties) {
        const property = docViewFlag(Number(prl.opcode));
        if (property) flags[property] = prl.value < 2 ? Boolean(prl.value)
          : paragraph.baseFlags[property] !== (prl.value === 0x81);
      }
      spans.push({ ...run, cpRange: [cp, cp + 1], effectiveFlags: flags });
    }
    const excludedStates = new Set<boolean>(), semanticDeleted = new Set<boolean>(), boundaryDeleted = new Set<boolean>();
    const excludedBy = new Set<string>();
    for (const { cpRange: [start, stop], effectiveFlags: flags } of spans) {
      if ((start <= begin && begin < stop) || (start <= end && end < stop)) boundaryDeleted.add(flags.deletedRevision);
      if (start < end && stop > separatorCp) {
        excludedStates.add(DOC_EXCLUDE.some(name => flags[name]));
        semanticDeleted.add(flags.deletedRevision);
        for (const name of DOC_EXCLUDE) if (flags[name]) excludedBy.add(name);
      }
    }
    if (excludedStates.size !== 1 || semanticDeleted.size !== 1 || [...boundaryDeleted].some(value => !semanticDeleted.has(value))) {
      throw visibilityError('MIXED', 'Field result has mixed visibility or revision boundaries; substitution is not admitted.');
    }
    const excluded = excludedStates.has(true);
    return { status: excluded ? 'excluded' : 'accepted', currentViewVisibility: excluded ? 'excluded' : 'visible',
      savedResultFlags: { raw: endFlags, resultsDirty: Boolean(endFlags! & 4), resultsEdited: Boolean(endFlags! & 8), locked: Boolean(endFlags! & 0x10),
        interpretation: 'Saved source result; editing and recalculation flags do not establish freshness or trigger evaluation.' },
      paragraph, directCharacterRuns: spans, excludedBy: [...excludedBy].sort(),
      basis: 'Defaults and verified styles followed by complete direct CHPX; zero PCD.PRM; paragraph layout and list markers are separate from character visibility.',
      policyScope: 'Stored source content; hidden/web-hidden/field-hidden/deleted content is excluded; insertions and saved results are retained without execution.',
      normalizedCorrespondence: 'unknown', specifications: SPECIFICATIONS };
  }
}

export function applyDocFieldVisibility(document: Buffer, table: Buffer, parsed: DocFieldSource,
  entries: readonly DocFieldEntry[], config: DocFieldConfig = {}): DocFieldDiagnostic[] {
  if (!entries.length) return [];
  let ready: { context: DocFieldStyles } | { error: DocFieldError };
  try {
    ready = { context: new DocFieldStyles(document, table, parsed, config) };
  } catch (error) {
    if (!(error instanceof DocFieldError)) throw error;
    ready = { error };
  }
  const issues: DocFieldDiagnostic[] = [], maxOutput = config.maxWordFieldVisibilityEvidenceBytes ?? 32 * 1024 ** 2;
  let outputBytes = 0;
  const parents = new Map(entries.filter(entry => entry.containsNestedField).map(entry => [entry.beginCp, entry]));
  for (const entry of entries) {
    if (entry.sourceKind === 'saved-field' && (entry.mappingStatus !== 'mapped' || entry.depth || entry.fieldType === 13)) continue;
    try {
      let proof;
      if (entry.sourceKind === 'eq-instruction') {
        proof = entry.eqVisibilityEvidence;
        if (entry.mappingStatus !== 'mapped' || !proof) {
          throw new DocFieldError('DOC_EQ_VISIBILITY_UNAVAILABLE', 'Original EQ instruction has no complete source display proof.');
        }
      } else {
        if ('error' in ready) throw ready.error;
        if (outputBytes >= maxOutput) throw visibilityError('BUDGET_EXCEEDED', 'Visibility evidence exceeds its output-byte budget.');
        proof = ready.context.analyze(entry, entry.parentBeginCp === null ? undefined : parents.get(entry.parentBeginCp));
        outputBytes += docEvidenceBytes(proof);
        if (outputBytes > maxOutput) throw visibilityError('BUDGET_EXCEEDED', 'Visibility evidence exceeds its output-byte budget.');
      }
      entry.currentViewVisibility = proof.currentViewVisibility;
      entry.currentViewAdmission = proof.status;
      entry.visibilityEvidence = proof;
    } catch (error) {
      if (!(error instanceof DocFieldError)) throw error;
      const detail = { code: error.code, message: error.message, details: error.details, beginCp: entry.beginCp };
      entry.currentViewVisibility = 'unknown';
      entry.currentViewAdmission = 'not-established';
      entry.visibilityEvidence = { status: 'unknown', diagnostics: [detail], normalizedCorrespondence: 'unknown',
        specifications: SPECIFICATIONS };
      issues.push(detail);
    }
  }
  return issues;
}
