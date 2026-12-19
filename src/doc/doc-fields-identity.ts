import { docHexOpcode, docPrl, docShading, docSprmSize, docU16, docUpperBound, fieldError, needDocRange } from './doc-fields-structures.js';
import type { DocFieldStructures, DocPrl } from './doc-fields-structures.js';
import type { DocFieldConfig } from './doc-fields-types.js';
import { DOC_LANGUAGE_SLOTS, DOC_NO_PROOF, validDocToggle } from './doc-styles-properties.js';
import { DocFkp } from './doc-styles-fkp.js';

const DIRECT = new Set([
  0x0800, 0x0801, 0x0802, 0x4804, 0x6805, 0x0806, 0x4807, 0x2A0C, 0x0811, 0x6815, 0x6816, 0x0818, 0x0819,
  0x0835, 0x0836, 0x0837, 0x0838, 0x0839, 0x083A, 0x083B, 0x083C, 0x2A3E, 0x8840, 0x2A42, 0x4A43, 0x4845, 0x2A48,
  0x4A4A, 0x484B, 0x4A4F, 0x4A50, 0x4A51, 0x2A53, 0x0854, 0x286F, 0x6870, ...DOC_LANGUAGE_SLOTS.keys(), DOC_NO_PROOF, 0x4A61, 0x2A86,
  0x6A03, 0x080A, 0x0855, 0x0856, 0x4A5E, 0x085C, 0x085D, 0x4852, 0x4866,
]);
const VIEW = new Map([
  ['0x0800', 'deleted-revision'], ['0x0801', 'inserted-revision'], ['0x0802', 'field-hidden'],
  ['0x0811', 'web-hidden'], ['0x083C', 'hidden'],
]);
const CHPX = 'WordDocument/CHPX';

export function docDirectViewModifiers(prls: readonly DocPrl[]) {
  return prls.flatMap(prl => {
    const meaning = VIEW.get(prl.opcode);
    return meaning ? [{ ...prl, meaning }] : [];
  });
}

function directPrls(raw: Buffer, offset: number, limit: number): DocPrl[] {
  const result: DocPrl[] = [];
  for (let cursor = 0; cursor < raw.length;) {
    if (result.length >= limit) throw fieldError('BUDGET_EXCEEDED', 'SPRM count exceeds its budget.');
    const opcode = docU16(raw, cursor, fieldError, CHPX), length = docSprmSize[opcode >>> 13];
    const details = { opcode: docHexOpcode(opcode), offset: offset + cursor };
    if (opcode === 0xCA71) {
      result.push(docShading(raw, cursor + 2, offset + cursor, fieldError));
      cursor += 13;
      continue;
    }
    if (length === undefined) {
      throw fieldError('SPRM_UNSUPPORTED', 'Variable-length SPRM has no verified decoder.', details);
    }
    needDocRange(raw, cursor + 2, length, fieldError, CHPX);
    if (!DIRECT.has(opcode)) throw fieldError('SPRM_UNSUPPORTED', 'SPRM semantics are not verified for field identity.', details);
    const prl = docPrl(opcode, raw.subarray(cursor + 2, cursor + 2 + length), offset + cursor, opcode === 0x6A03);
    if (opcode === DOC_NO_PROOF && !validDocToggle(prl.value)) {
      throw fieldError('SPRM_INVALID', 'Proofing flag is outside its toggle range.', details);
    }
    if (opcode === 0x4A61 && prl.value > 3276) {
      throw fieldError('SPRM_INVALID', 'Complex-script font size is outside the specified range.', details);
    }
    if (opcode === 0x2A86 && prl.value !== 0 && prl.value !== 1 && prl.value !== 2 && prl.value !== 4) {
      throw fieldError('SPRM_INVALID', 'Font substitution category is outside the specified range.', details);
    }
    result.push(prl);
    cursor += 2 + length;
  }
  return result;
}

interface DirectRun {
  stream: 'WordDocument';
  pageNumber: number;
  pageOffset: number;
  runIndex: number;
  fcRange: [number, number];
  grpprlOffset: number;
  grpprlHex: string;
  prls: DocPrl[];
}

export class DocFieldIdentity {
  private readonly pages: DocFkp;
  private readonly runs = new Map<number, DirectRun>();

  constructor(private readonly structures: DocFieldStructures, private readonly config: DocFieldConfig,
    private readonly descriptors: ReturnType<DocFieldStructures['pieceProperties']>,
    private readonly bte: [number[], Buffer[]], private readonly visit: () => void) {
    this.pages = new DocFkp(structures.document, config, 'field');
  }

  properties(cp: number) {
    this.visit();
    const { index, piece, fc } = this.structures.piece(cp), { width } = piece, { prms, pcdFlags, prmOffset } = this.descriptors;
    const pcdPrm = prms[index]!;
    if (pcdPrm) throw fieldError('PRM_UNSUPPORTED', 'Nonzero PCD.PRM can override CHPX; identity is not inferred.', { pieceIndex: index, prm: pcdPrm, cp });
    const [fcs, pns] = this.bte, bteIndex = docUpperBound(fcs, fc) - 1;
    if (bteIndex < 0 || bteIndex >= pns.length || fc + width > fcs[bteIndex + 1]!) {
      throw fieldError('CHPX_INVALID', 'Character is outside the live CHPX BTE ranges.', { cp, fc });
    }
    const pnRaw = pns[bteIndex]!.readUInt32LE(), pageNumber = pnRaw & 0x3fffff;
    const { runIndex, fcRange, data, offset, pageOffset } = this.pages.format('chpx', pageNumber, cp, fc, width);
    const key = pageNumber * 128 + runIndex;
    let run = this.runs.get(key);
    if (!run) {
      run = { stream: 'WordDocument', pageNumber, pageOffset, runIndex, fcRange, grpprlOffset: offset, grpprlHex: data.toString('hex'),
        prls: directPrls(data, offset, this.config.maxWordFieldSprmsPerRun ?? 128) };
      this.runs.set(key, run);
    }
    return { evidence: { pieceIndex: index, cp, fc, width, pcdPrm, pcdFlags: pcdFlags[index]!,
      pcdPrmOffset: prmOffset + index * 8, bteIndex, pnRaw, ...run },
    props: new Map(run.prls.map(prl => [Number(prl.opcode), prl.value])) };
  }
}
