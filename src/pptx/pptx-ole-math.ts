import { hasCfbSignature, openCfb } from '../cfb/cfb-file.js';
import { DocumentError, isSourceFailure, memoryFailure } from '../errors.js';
import { compoundPackagePayload } from './pptx-ole-native.js';
import { pptxRelationshipKind, type PptxPackage } from './pptx-package.js';
import { readPptxXmlFragment, type PptxFragmentContainer, type PptxXmlFragment } from './pptx-xml-fragments.js';
import type { DocumentConfig } from '../service-types.js';
import { hasFormulaContent } from '../office/office-math-gaps.js';
import { readEmbeddedObject } from '../word/word-embedded-object.js';
import { equationHash, type EquationFacts } from '../word/word-equation-stream.js';
import type { XlsxRelationship } from '../xlsx/xlsx-opc.js';

export interface OleMathSource { program: string; relationshipId: string }
interface OleMathPayload { program: string; data: Buffer; relatedPart: string; evidence: EquationFacts }
export interface BoundPptxXmlFragment { fragment: PptxXmlFragment; relatedPart: string }

export interface OleMathResult {
  equation: boolean;
  text?: string;
  formulaFragment?: BoundPptxXmlFragment;
  status: 'decoded' | 'partial' | 'empty' | 'xml-fragment' | 'unavailable' | 'unrecognized';
  evidence: EquationFacts;
}

export type OleMathReader = (source: OleMathSource) => Promise<OleMathResult | undefined>;

export function isEquationProgram(program: string): boolean {
  return program.toLowerCase().startsWith('equation.');
}

export class PptxOleMath {
  private attempts = 0;
  private bytes = 0;

  constructor(private readonly pkg: PptxPackage | undefined, private readonly config: DocumentConfig, private readonly normalized = false) {}

  async read({ program, relationshipId }: OleMathSource, relationships: ReadonlyMap<string, XlsxRelationship>): Promise<OleMathResult | undefined> {
    const equation = isEquationProgram(program);
    if (program && !equation) return;

    const { pkg } = this;
    if (!pkg) return;
    const relation = relationships.get(relationshipId);
    const kind = relation && pptxRelationshipKind(relation);
    const internal = kind === 'oleObject' || equation && kind === 'package';
    if (!equation && !internal) return;
    const part = internal ? pkg.target(relation) : undefined;
    const size = part ? pkg.archive.size(part) : undefined;
    const evidence = { relationshipId, ...(kind && { relationshipKind: kind }),
      ...(part && { relatedPart: part }), ...(size !== undefined && { objectBytes: size }) };
    const unavailable = (reason: string): OleMathResult => ({ equation, status: 'unavailable', evidence: { ...evidence, reason } });
    if (relation?.external) return unavailable('external-relationship');
    if (relation?.target.includes('#')) return unavailable('relationship-fragment');
    if (!internal) return unavailable('missing-ole-relationship');
    if (!part || !size) return unavailable('missing-or-empty-ole-part');

    const budget = this.admission(size);
    if (budget) return unavailable(budget);
    pkg.check();
    try {
      const data = pkg.archive.readSync(part, this.objectLimit());
      return await this.decode({ program, data, relatedPart: part, evidence }, kind === 'oleObject', this.normalized ? 'normalized' : 'original');
    } catch (error) {
      const exhausted = memoryFailure(error);
      if (exhausted) throw exhausted;
      if (!(error instanceof DocumentError) || !isSourceFailure(error.code, error.reason)) throw error;
      return unavailable(error.code);
    }
  }

  async readPayload(payload: OleMathPayload): Promise<OleMathResult | undefined> {
    const { program, data, evidence, relatedPart } = payload;
    const equation = isEquationProgram(program);
    if (program && !equation) return;
    const reason = this.admission(data.length);
    if (reason) return { equation, status: 'unavailable', evidence: { ...evidence, relatedPart, objectBytes: data.length, reason } };
    return this.decode({ ...payload, evidence: { ...evidence, relatedPart, objectBytes: data.length } }, true);
  }

  private objectLimit(): number {
    return Math.min(this.config.maxInputBytes, this.config.maxArtifactBytes);
  }

  private admission(size: number): string | undefined {
    if (!size || size > this.objectLimit()) return 'ole-object-byte-budget';
    if (this.attempts >= this.config.maxArchiveEntries || this.bytes + size > this.config.maxUncompressedBytes) {
      return 'presentation-ole-budget';
    }
    this.attempts++;
    this.bytes += size;
  }

  private async decode({ program, data, relatedPart, evidence }: OleMathPayload, compoundAllowed: boolean,
    sourceLayer: 'original' | 'normalized' = 'original'): Promise<OleMathResult> {
    const equation = isEquationProgram(program), objectSha256 = equationHash(data);
    const source = { ...evidence, objectSha256 };
    const unavailable = (reason: string): OleMathResult => ({ equation, status: 'unavailable', evidence: { ...source, reason } });
    const omml = async (bytes: Buffer, container?: PptxFragmentContainer): Promise<OleMathResult | undefined> => {
      const fragment = await readPptxXmlFragment(bytes, this.config);
      this.pkg?.check();
      if (fragment?.kind !== 'omml') return;
      if (container) fragment.container = container;
      return { equation, status: 'xml-fragment', formulaFragment: { fragment, relatedPart },
        evidence: { ...source, fragmentKind: fragment.kind, ...(container && { container }) } };
    };
    try {
      const compound = hasCfbSignature(data);
      if (equation && !compound) {
        const fragment = await omml(data);
        if (fragment) return fragment;
      }
      if (!compoundAllowed) return unavailable('missing-ole-relationship');
      const decoded = readEmbeddedObject(program, relatedPart, data.length, data, objectSha256, sourceLayer);
      const { result } = decoded;
      if (equation && compound && (result.code === 'MTEF_STREAM_MISSING' || result.code === 'AXMATH_STREAM_MISSING')) {
        const file = openCfb(data, { maxInputBytes: this.objectLimit(), maxEntries: this.config.maxArchiveEntries });
        try {
          const payload = compoundPackagePayload(file);
          if (payload) {
            const fragment = await omml(payload.data, { wrapper: payload.wrapper, packageSha256: objectSha256, packageBytes: data.length });
            if (fragment) return fragment;
          }
        } finally { file.close(); }
      }
      const text = typeof result.text === 'string' && hasFormulaContent(result.text)
        ? result.text : undefined;
      const provenance = result.provenance as { mathematicalContent?: unknown; sourceFullyParsed?: unknown } | undefined;
      const diagnostics = Array.isArray(result.diagnostics) ? result.diagnostics as { code?: unknown }[] : [];
      const emptySource = !text && (equation || decoded.isEquation)
        && provenance?.mathematicalContent === 'empty-source' && provenance.sourceFullyParsed === true
        && diagnostics.every(d => d.code === 'MTEF_EMPTY_OUTPUT');
      return { equation: equation || decoded.isEquation, text, status: text ? decoded.incomplete ? 'partial' : 'decoded'
        : emptySource ? 'empty' : equation || decoded.isEquation ? 'unavailable' : 'unrecognized',
        evidence: { ...source, decoder: result } };
    } catch (error) {
      const exhausted = memoryFailure(error);
      if (exhausted) throw exhausted;
      if (!(error instanceof DocumentError) || !isSourceFailure(error.code, error.reason)) throw error;
      return unavailable(error.code);
    }
  }
}
