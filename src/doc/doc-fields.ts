import type { CfbFile } from '../cfb/cfb-file.js';
import { bindSavedField, hyperlinkResult } from './doc-saved-fields.js';
import { DocEqSource } from './doc-eq-source.js';
import { DocEqFields } from './doc-eq.js';
import { DocFieldAssets, docPictureLimit } from './doc-fields-assets.js';
import { DocFieldIdentity, docDirectViewModifiers } from './doc-fields-identity.js';
import { DocFieldError, DocFieldStructures, docFibFlags, fieldError, readDocPlc } from './doc-fields-structures.js';
import type { DocFieldConfig, DocFieldEntry, DocFieldPair, DocFieldResult, DocFieldScope, DocFieldSource } from './doc-fields-types.js';
import { wordTokens } from '../word/word-text-space.js';

export type { DocFieldConfig, DocFieldEntry, DocFieldResult, DocFieldSource } from './doc-fields-types.js';
export const DEFAULT_MAX_BINARY_FIELDS = 200_000;
const DEFAULT_FIELD_CONTROL_SCAN_CHARACTERS = 100 * 1024 ** 2;
const OLE_TYPES = new Map([[0x38, 'LINK'], [0x3A, 'EMBED'], [0x57, 'CONTROL']]);
const CONTROL_TAGS = new Set([0x13, 0x14, 0x15]);
const CONTROL_NAMES = ['beginCp', 'separatorCp', 'endCp'] as const;
const CONTROL_PATTERNS = [...CONTROL_TAGS].map(tag => [Buffer.from([tag]), Buffer.from([tag, 0])] as const);
const MAPPING_METHOD = 'PlcfldMom-CLX-PCD-CHPX-sprmCPicLocation';
const SPECIFICATIONS = {
  ObjectPool: 'https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/f7983581-d107-4a1f-b5f7-f3650e777c04',
  DirectCharacterFormatting: 'https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/be58bf9c-d1d3-40cc-91ee-36452d7939b2',
  CharacterProperties: 'https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/7022285b-9621-42e9-ad4d-4e02c115ef18',
  Plcfld: 'https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/751b09bb-72f0-45ef-8e87-666dea68219f',
  grffldEnd: 'https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/28ab752b-055a-4725-8797-159bba0d125c',
  PlcBteChpx: 'https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/e8121c61-b84e-496c-8213-0dabb3e49d7c',
  ChpxFkp: 'https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/f5f10f04-d4cc-4ebd-86df-0de6d227675c',
  PnFkpChpx: 'https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/0ba67316-ce25-4c87-b0cc-bd63d58466bd',
  Sprm: 'https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/099eb99c-a927-4caf-a80c-66254ea83d6a',
  PICFAndOfficeArtData: 'https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/dedb7505-8cc4-4053-aa2d-431b18d4bd97',
};

function readControls(entries: DocFieldEntry[], cps: readonly number[], records: readonly Buffer[], fieldMeta: DocFieldPair, maxDepth: number,
  codeAt: (cp: number) => number) {
  const stack: DocFieldEntry[] = [];
  for (const [recordIndex, record] of records.entries()) {
    const cp = cps[recordIndex]!, tag = record[0]! & 31, value = record[1]!, recordHex = record.toString('hex');
    if (!CONTROL_TAGS.has(tag) || codeAt(cp) !== tag) {
      throw fieldError('CONTROL_INVALID', 'Plcfld and live text field controls disagree.', { cp, fldHex: recordHex });
    }
    const parent = stack[stack.length - 1];
    if (tag === 0x13) {
      const depth = stack.length;
      if (depth >= maxDepth) throw fieldError('BUDGET_EXCEEDED', 'Field nesting budget exceeded.', { depth });
      const entry: DocFieldEntry = { beginCp: cp, separatorCp: null, endCp: null, fieldType: value,
        fieldTypeName: OLE_TYPES.get(value) ?? null, depth, containsNestedField: false, parentBeginCp: parent?.beginCp ?? null,
        mappingStatus: 'unmapped', storagePath: null, equation: null, picture: null, diagnostics: [],
        currentViewVisibility: 'unknown', currentViewAdmission: 'not-established',
        provenance: { fieldBegin: { ...fieldMeta, recordHex, recordIndex,
          cpOffset: fieldMeta.offset + recordIndex * 4, fldOffset: fieldMeta.offset + cps.length * 4 + recordIndex * 2 } } };
      if (parent) parent.containsNestedField = true;
      entries.push(entry);
      stack.push(entry);
    } else if (tag === 0x14) {
      if (!parent || parent.separatorCp !== null) throw fieldError('CONTROL_INVALID', 'Orphan or repeated field separator.', { cp });
      parent.separatorCp = cp;
      parent.provenance.separatorFldHex = recordHex;
    } else {
      const entry = stack.pop();
      if (!entry) throw fieldError('CONTROL_INVALID', 'Orphan field end.', { cp });
      const { beginCp, separatorCp } = entry, resultCpStart = separatorCp === null ? null : separatorCp + 1;
      entry.endCp = cp;
      entry.endFlags = value;
      entry.cachedResultCpRange = resultCpStart === null ? null : [resultCpStart, cp];
      entry.locator = { kind: 'doc-binary-field', stream: 'WordDocument', cpStart: beginCp, cpEnd: cp + 1,
        beginCp, separatorCp, endCp: cp, resultCpStart, resultCpEnd: cp };
      entry.provenance.endFldHex = recordHex;
      if (Boolean(value & 0x80) !== (separatorCp !== null) || Boolean(value & 0x40) !== Boolean(entry.depth)) {
        throw fieldError('FLAGS_INVALID', 'Field nesting/separator flags disagree with field structure.', { cp });
      }
    }
  }
  if (stack.length) throw fieldError('CONTROL_INVALID', 'Field list contains an unterminated field.');
}

function scanControls(document: Buffer, source: DocFieldSource, listed: ReadonlySet<number>, budget: number, start: number): number {
  let scanned = 0, provedChars = start;
  for (const piece of source.pieces) {
    const cpStart = Math.max(start, piece.cpStart), { cpEnd, width } = piece;
    const offset = piece.offset + (cpStart - piece.cpStart) * width;
    const length = Math.min(cpEnd, source.mainChars) - cpStart;
    if (length <= 0) continue;
    const allowed = Math.max(0, Math.min(length, budget - scanned));
    if (allowed) {
      const raw = document.subarray(offset, offset + allowed * width);
      for (const patterns of CONTROL_PATTERNS) {
        const pattern = patterns[width === 1 ? 0 : 1];
        for (let position = raw.indexOf(pattern); position >= 0; position = raw.indexOf(pattern, position + 1)) {
          if (position % width) continue;
          const cp = cpStart + position / width;
          if (!listed.has(cp)) throw fieldError('CONTROL_UNLISTED', 'Story contains an unlisted field control; field nesting is not proved.', { cp });
        }
      }
      scanned += allowed;
      provedChars = Math.max(provedChars, cpStart + allowed);
    }
    if (allowed < length) return provedChars;
  }
  return source.mainChars;
}

export function readDocFieldControls(structures: DocFieldStructures, [raw, fieldMeta]: [Buffer, DocFieldPair],
  config: DocFieldConfig, entries: DocFieldEntry[], codeAt: (cp: number) => number, scanWhenEmpty = false, start = 0) {
  const maxFields = config.maxWordBinaryFields ?? config.maxWordObjects ?? DEFAULT_MAX_BINARY_FIELDS;
  const [cps, records] = raw.length ? readDocPlc(raw, 2, config.maxWordFieldRecords ?? maxFields * 3, fieldError, start ? 'Plcfld' : 'PlcfldMom') : [[], []];
  if (start) for (let i = 0; i < records.length; i++) cps[i] = cps[i]! + start;
  readControls(entries, cps, records, fieldMeta, config.maxWordFieldDepth ?? config.maxXmlDepth ?? 256, codeAt);
  const listed = new Set(cps.slice(0, -1));
  const provedChars = records.length || scanWhenEmpty ? scanControls(structures.document, structures.source, listed,
    config.maxWordFieldControlScanCharacters ?? DEFAULT_FIELD_CONTROL_SCAN_CHARACTERS, start) : start;
  return { listed, provedChars };
}

type CharacterProperties = ReturnType<DocFieldIdentity['properties']>;
type CompleteField = DocFieldEntry & { endCp: number; separatorCp: number; endFlags: number; cachedResultCpRange: [number, number] };

function isIsolated(character: CharacterProperties['evidence']): boolean {
  return character.fcRange[0] === character.fc && character.fcRange[1] === character.fc + character.width;
}

function bindPicture(entry: CompleteField, identity: DocFieldIdentity, assets: DocFieldAssets, config: DocFieldConfig, codeAt: (cp: number) => number) {
  const startInstruction = entry.beginCp + 1, stopInstruction = entry.separatorCp;
  if (stopInstruction - startInstruction > docPictureLimit(config, 'maxWordFieldPictureInstructionCharacters', 4096)) {
    throw fieldError('BUDGET_EXCEEDED', 'QUOTE instruction evidence exceeds its character budget.');
  }
  let instruction = '';
  for (let cp = startInstruction; cp < stopInstruction; cp++) instruction += String.fromCharCode(codeAt(cp));
  entry.instructionEvidence = { text: instruction, cpRange: [startInstruction, stopInstruction],
    role: 'stored-instruction-not-evaluated', semanticInterpretation: 'none' };
  if (wordTokens(instruction)[0]?.toUpperCase() !== 'QUOTE') {
    throw fieldError('PICTURE_INSTRUCTION_UNSUPPORTED', 'Field 35 has no verified QUOTE keyword.');
  }
  const [start, stop] = entry.cachedResultCpRange;
  if (stop !== start + 1 || codeAt(start) !== 1) {
    throw fieldError('PICTURE_RESULT_UNSUPPORTED', 'QUOTE cached picture result must be exactly one U+0001.');
  }
  const { evidence, props } = identity.properties(start), location = props.get(0x6A03);
  entry.provenance.cachedPictureCharacter = evidence;
  if (!isIsolated(evidence)) throw fieldError('PICTURE_NOT_ISOLATED', 'Cached picture character must be the sole character of its CHPX run.');
  if (props.get(0x0855) !== 1 || location === undefined || location < 0) {
    throw fieldError('PICTURE_IDENTITY_UNVERIFIED', 'Cached picture lacks direct CFSpec=1 and a nonnegative CPicLocation.');
  }
  if ([0x0806, 0x080A, 0x0856].some(opcode => (props.get(opcode) ?? 0) !== 0)) {
    throw fieldError('PICTURE_IDENTITY_UNVERIFIED', 'Binary-data or OLE-object flags exclude the cached PNG profile.');
  }
  entry.picture = assets.picture(location);
  if (entry.picture.provenance.displayRole.status !== 'verified') {
    throw fieldError('PICTURE_ROLE_UNVERIFIED', 'PICF asset is not proved to be the sole inline pib display picture.');
  }
  entry.mappingStatus = 'mapped';
  entry.provenance.identity = 'source-field-cached-picture-structural-binding';
  entry.provenance.directViewModifiers = docDirectViewModifiers(evidence.prls);
}

function bindOle(entry: CompleteField, separator: CharacterProperties, ole: CfbFile, assets: DocFieldAssets, decodeEquations: boolean) {
  const { evidence, props } = separator;
  if (!isIsolated(evidence)) throw fieldError('SEPARATOR_NOT_ISOLATED', 'OLE separator is not the sole character of its identity run.');
  if ([0x080A, 0x0855, 0x0856].some(opcode => props.get(opcode) !== 1) || !props.has(0x6A03)) {
    throw fieldError('IDENTITY_UNVERIFIED', 'Separator lacks explicit consistent OLE identity properties.');
  }
  const objectName = '_' + props.get(0x6A03)!;
  const pool = ole.entry('ObjectPool'), storage = ole.entry(['ObjectPool', objectName]);
  if (pool?.type !== 'storage' || storage?.type !== 'storage') {
    throw fieldError('STORAGE_MISSING', 'Referenced ObjectPool storage is absent.', { storagePath: 'ObjectPool/' + objectName });
  }
  const storagePath = `${pool.name}/${storage.name}`;
  entry.mappingStatus = 'mapped';
  entry.storagePath = storagePath;
  entry.provenance.identity = 'source-field-structural-binding';
  entry.provenance.directViewModifiers = docDirectViewModifiers(evidence.prls);
  if (decodeEquations) entry.equation = assets.equation(storagePath);
}

function fieldDiagnostic(error: DocFieldError) {
  return { code: error.code, message: error.message, details: error.details };
}

export function readDocFields(ole: CfbFile, document: Buffer, table: Buffer, parsed: DocFieldSource,
  config: DocFieldConfig = {}, { decodeEquations = true, scope }: { decodeEquations?: boolean; scope?: DocFieldScope } = {}): DocFieldResult {
  const method = scope ? 'Plcfld-CLX-PCD-CHPX-sprmCPicLocation' : MAPPING_METHOD;
  const result: DocFieldResult = { entries: [], issues: [], story: scope?.part ?? 'body', mappingMethod: method,
    currentViewVisibility: 'unknown', currentViewAdmission: 'not-established',
    boundaries: [scope ? 'Local field-table coordinates are translated to document character positions.' : 'Only main-story PlcfldMom fields are mapped.',
      'Only zero PCD.PRM and verified fixed-length character SPRMs are supported.',
      'Storage bindings require isolated verified controls. A nested EMBED must occupy the entire saved result of a top-level HYPERLINK.',
      'QUOTE (35) cached pictures require a single U+0001, direct picture identity, and a sole inline pib property; arguments are never evaluated.',
      'Verified nesting requires all story field controls to be listed in its field table.',
      'View admission uses a separate visibility assessment.',
      'Field positions identify occurrences in the original DOC.'], specifications: SPECIFICATIONS };
  const { entries, issues } = result;
  const maxFields = config.maxWordBinaryFields ?? config.maxWordObjects ?? DEFAULT_MAX_BINARY_FIELDS;
  const maxWork = config.maxWordFieldPieceVisits ?? 3 * parsed.mainChars + 16 * maxFields;
  let visits = 0;
  function visit(message = 'CP/piece lookup budget exceeded.') {
    if (++visits > maxWork) throw fieldError('BUDGET_EXCEEDED', message);
  }
  try {
    const flags = docFibFlags(document, fieldError);
    if (flags & (0x0100 | 0x8000) || ole.entry('EncryptedPackage')) {
      throw fieldError('ENCRYPTED', 'Encrypted or obfuscated OLE-storage identity is unavailable.');
    }
    const structures = new DocFieldStructures(document, table, parsed, fieldError, flags);
    const codeAt = (cp: number) => { visit(); return structures.code(cp); };
    const fieldTable = structures.pair(scope?.pair ?? 16);
    result.fieldTable = fieldTable[1];
    const { listed, provedChars } = readDocFieldControls(structures, fieldTable, config, entries, codeAt, false, scope?.start);
    if (!listed.size) return result;
    let prcCount = 0;
    const descriptors = structures.pieceProperties(() => {
      if (++prcCount > (config.maxWordFieldPrcRecords ?? 10_000)) throw fieldError('BUDGET_EXCEEDED', 'CLX PRC record budget exceeded.');
    });
    const [bte, bteMeta] = structures.pair(12);
    const bteRecords = readDocPlc(bte, 4, config.maxWordFieldChpxBteRecords ?? 200_000, fieldError, 'PlcBteChpx');
    result.chpxTable = bteMeta;
    const identity = new DocFieldIdentity(structures, config, descriptors, bteRecords, visit);
    const assets = new DocFieldAssets(ole, config);
    const lookup = (cp: number) => {
      const { props, evidence } = identity.properties(cp);
      const location = props.get(0x6A03);
      if (location === undefined || !isIsolated(evidence) || props.get(0x0855) !== 1 || props.get(0x0806) !== 1) return;
      for (const key of ['0x6A03', '0x0855', '0x0806']) if (evidence.prls.filter(prl => prl.opcode === key).length !== 1) return;
      return assets.hyperlink(location);
    };
    let eq: DocEqFields | undefined;
    const parents = new Map(entries.filter(entry => entry.containsNestedField).map(entry => [entry.beginCp, entry]));
    for (const [index, entry] of entries.entries()) {
      try {
        if (index >= maxFields) throw fieldError('BUDGET_EXCEEDED', 'Field count budget exceeded; this field keeps its structure without a binding.', { maxFields });
        if (entry.beginCp >= provedChars) throw fieldError('BUDGET_EXCEEDED', 'Field begins after the verified story field-control scan prefix.',
          { scanPrefixCharacters: provedChars });
        if (entry.fieldType === 49) {
          entry.sourceKind = 'eq-instruction';
          entry.fieldTypeName = 'EQ';
          eq ??= new DocEqFields(new DocEqSource(document, table, parsed, config), entries, config);
          eq.populate(entry);
          assets.measureEqInstruction(entry);
          continue;
        }
        if (bindSavedField(entry, structures, visit, lookup)) continue;
        const picture = entry.fieldType === 35;
        if (picture) {
          entry.sourceKind = 'cached-picture';
          entry.fieldTypeName = 'QUOTE';
        } else if (!OLE_TYPES.has(entry.fieldType)) {
          throw fieldError('TYPE_UNSUPPORTED', 'Field type has no verified OLE-object identity rule.', { fieldType: entry.fieldType });
        }
        if (entry.separatorCp === null) throw fieldError('NO_RESULT', 'OLE field has no saved-result separator.');
        const field = entry as CompleteField, { beginCp, endCp, endFlags } = field;
        const nested = entry.parentBeginCp !== null && hyperlinkResult(entry, parents.get(entry.parentBeginCp));
        if (entry.depth && !nested || entry.containsNestedField || endFlags & (2 | 0x20)) {
          throw fieldError('UNSAFE_FLAGS', 'Field nesting or private-result flags prevent binding.', { endFlags });
        }
        visit();
        const start = structures.piece(beginCp).index;
        visit();
        const stop = structures.piece(endCp).index;
        for (let index = start; index <= stop; index++) {
          visit('Field piece-visit budget exceeded.');
          const prm = descriptors.prms[index];
          if (prm) throw fieldError('PRM_UNSUPPORTED', 'Field overlaps unsupported PCD.PRM.', { pieceIndex: index, prm });
          if (descriptors.pcdFlags[index]! & 4) throw fieldError('PCD_INVALID', 'PCD.fDirty must be zero.', { pieceIndex: index });
        }
        for (let cp = beginCp + 1; cp < endCp; cp++) {
          if (CONTROL_TAGS.has(codeAt(cp)) && !listed.has(cp)) throw fieldError('CONTROL_UNLISTED', 'Field range contains an unlisted field control.', { cp });
        }
        const controls = {} as Record<typeof CONTROL_NAMES[number], CharacterProperties>;
        for (const name of CONTROL_NAMES) {
          const cp = field[name], property = identity.properties(cp);
          controls[name] = property;
          if (property.props.get(0x0855) !== 1) throw fieldError('SPEC_UNVERIFIED', 'Field control has no direct sprmCFSpec=1.', { cp });
        }
        entry.provenance.controls = Object.fromEntries(CONTROL_NAMES.map(name => [name, controls[name].evidence]));
        if (picture) bindPicture(field, identity, assets, config, codeAt);
        else bindOle(field, controls.separatorCp, ole, assets, decodeEquations);
      } catch (error) {
        if (!(error instanceof DocFieldError)) throw error;
        if (entry.sourceKind === 'eq-instruction') {
          entry.mappingStatus = 'unmapped';
          entry.equation = null;
          if (error.code === 'DOC_FIELD_BUDGET_EXCEEDED') {
            delete entry.instructionEvidence;
            delete entry.instructionRuns;
            delete entry.eqVisibilityEvidence;
          }
        }
        const detail = { ...fieldDiagnostic(error), beginCp: entry.beginCp };
        entry.diagnostics.push(detail);
        issues.push(detail);
      }
    }
  } catch (error) {
    if (!(error instanceof DocFieldError)) throw error;
    const detail = fieldDiagnostic(error);
    issues.push(detail);
    for (const entry of entries) {
      entry.mappingStatus = 'unmapped';
      entry.storagePath = entry.equation = entry.picture = null;
      entry.diagnostics.push(detail);
    }
  }
  for (const entry of entries) entry.mapping = { status: entry.mappingStatus, method: entry.sourceKind === 'saved-field' ? 'Plcfld-CLX-saved-range' : method };
  return result;
}
