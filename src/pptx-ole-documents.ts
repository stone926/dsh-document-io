import { hash } from 'node:crypto';
import { mkdir, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { identifyCfbDocument } from './cfb-directory.js';
import { hasCfbSignature, openCfb, type CfbFile } from './cfb-file.js';
import { EMBEDDED_OFFICE_DIRECTORY, EMBEDDED_OFFICE_MANIFEST, EMBEDDED_OFFICE_SCHEMA, MAX_EMBEDDED_OFFICE_DEPTH,
  MAX_EMBEDDED_OFFICE_PART_BYTES, isEmbeddedOfficePlacement, type EmbeddedOfficeFormat, type EmbeddedOfficePlacement } from './embedded-office-artifacts.js';
import { DocumentError, isSourceFailure, memoryFailure } from './errors.js';
import { inspectDoc } from './legacy-office.js';
import { inspectPptRecords } from './legacy-ppt.js';
import { inspectBiff, standaloneBiffChart } from './legacy-xls.js';
import type { PptxEmbeddedBinding } from './pptx-compat-objects.js';
import { readEmbeddedWorkbookCharts, type EmbeddedWorkbookChart, type EmbeddedWorkbookCharts } from './pptx-embedded-workbook-charts.js';
import { compoundPackagePayload, type OlePackageWrapper } from './pptx-ole-native.js';
import { pptxFailures, pptxRelationshipKind, type PptxPackage } from './pptx-package.js';
import type { BoundPptxXmlFragment } from './pptx-ole-math.js';
import { readPptxXmlFragment } from './pptx-xml-fragments.js';
import { isXml, P } from './pptx-xml.js';
import type { DocumentConfig } from './service-types.js';
import { isWord } from './word-package.js';
import { readXml, stopXml, XmlBudget } from './word-xml.js';
import { WorkbookBudget } from './xlsx-budget.js';
import { identifyOfficePackage, type OfficeZipFormat, type XlsxRelationship } from './xlsx-opc.js';
import { isSpreadsheetNamespace } from './xlsx-xml.js';
import { hasZipSignature, XlsxZip } from './xlsx-zip.js';

const MIB = 1024 ** 2;
const MAX_TOTAL_PROBE_BYTES = 64 * MIB;
const MAX_EXPANDED_BYTES = 128 * MIB;
const MAX_REFERENCES = 512;
const MAX_PROBES = 4096;
const MAX_CHART_XML_BYTES = 8 * MIB;
const MANIFEST_OVERHEAD = Buffer.byteLength(JSON.stringify({ schema: EMBEDDED_OFFICE_SCHEMA, documents: [] }));

interface ZipPayload { format: OfficeZipFormat; workbook?: { archive: XlsxZip; part: string } }
interface Payload { format?: EmbeddedOfficeFormat; data: Buffer; wrapper?: OlePackageWrapper; workbook?: ZipPayload['workbook'] }
type StoredPayload = Omit<EmbeddedOfficePlacement, 'page' | 'sourceId' | 'sourceObject' | 'relationshipId'>;
type Placement = Pick<EmbeddedOfficePlacement, 'page' | 'sourceId' | 'sourceObject' | 'relationshipId' | 'relatedPart'>;
type OriginalOleDocument = Pick<Placement, 'sourceId' | 'relationshipId' | 'relatedPart'> & { program: string; data: Buffer };
export interface PptxEmbeddedDocumentReading {
  document?: EmbeddedOfficePlacement;
  charts: EmbeddedWorkbookChart[];
  relatedPart: string;
  fragment?: never;
  unsupportedChart?: never;
}
type EmbeddedReading = PptxEmbeddedDocumentReading
  | BoundPptxXmlFragment & { document?: never; unsupportedChart?: never; charts?: never }
  | { unsupportedChart: true; relatedPart: string; document?: never; fragment?: never; charts?: never };

function sourceFailure(error: unknown): error is DocumentError {
  const exhausted = memoryFailure(error);
  if (exhausted) throw exhausted;
  return error instanceof DocumentError && isSourceFailure(error.code, error.reason);
}

async function zipPayload(data: Buffer, config: DocumentConfig, signal?: AbortSignal): Promise<ZipPayload | undefined> {
  if (!hasZipSignature(data)) return;
  const archive = await XlsxZip.open(data, config, signal);
  const identified = await identifyOfficePackage(archive, new WorkbookBudget(config, signal, true), signal);
  if (!identified) return;
  const { format, part } = identified;
  let valid = false, observed = 0;
  await readXml(archive.read(part, config.maxUncompressedBytes ?? MAX_EXPANDED_BYTES),
    new XmlBudget(pptxFailures, 1, config.maxXmlDepth, 64 * 1024), {
      open(node) {
        valid = format === 'docx' ? isWord(node, 'document') : format === 'pptx' ? isXml(node, P, 'presentation')
          : node.local === 'workbook' && isSpreadsheetNamespace(node.ns);
        return stopXml();
      },
    }, bytes => {
      observed += bytes;
      if (observed > Math.min(config.maxXmlBytes ?? Infinity, MIB)) pptxFailures.tooLarge('Embedded Office main XML header exceeds its byte budget.');
    });
  if (valid) return { format, ...(format === 'xlsx' && { workbook: { archive, part } }) };
}

function cfbFormat(file: CfbFile, config: DocumentConfig): EmbeddedOfficeFormat | 'standalone-chart' {
  const format = identifyCfbDocument(file, true);
  const missing = () => new DocumentError('DOCUMENT_CORRUPT', 'Embedded Office CFB has no readable main stream.', { stage: 'parse' });
  if (format === 'doc') inspectDoc(file);
  else if (format === 'xls') {
    const stream = file.stream('Workbook') ?? file.stream('Book');
    if (!stream) throw missing();
    if (standaloneBiffChart(stream)) return 'standalone-chart';
    inspectBiff(stream, config.maxWorkbookSheets);
  } else {
    const stream = file.stream('PowerPoint Document');
    if (!stream) throw missing();
    inspectPptRecords(stream, file.stream('Current User'));
  }
  return format;
}

async function officePayload(data: Buffer, config: DocumentConfig, signal?: AbortSignal): Promise<Payload | 'standalone-chart' | undefined> {
  if (!hasCfbSignature(data)) {
    const packaged = await zipPayload(data, config, signal);
    if (packaged) return { ...packaged, data };
    return;
  }

  const compound = openCfb(data, { maxInputBytes: config.maxInputBytes, maxEntries: config.maxArchiveEntries });
  try {
    try {
      const format = cfbFormat(compound, config);
      return format === 'standalone-chart' ? format : { format, data };
    }
    catch (error) {
      if (!(error instanceof DocumentError) || error.code !== 'DOCUMENT_TYPE_MISMATCH') throw error;
    }
    const content = compoundPackagePayload(compound);
    if (!content?.data.length) return;
    const { data: payload, wrapper } = content;
    if (hasCfbSignature(payload)) {
      const nested = openCfb(payload, { maxInputBytes: config.maxInputBytes, maxEntries: config.maxArchiveEntries });
      try {
        const format = cfbFormat(nested, config);
        return format === 'standalone-chart' ? format : { format, data: payload, wrapper };
      }
      finally { nested.close(); }
    }
    const zip = await zipPayload(payload, config, signal);
    return { ...zip, data: payload, wrapper };
  } finally { compound.close(); }
}

export class PptxOleDocuments {
  private readonly documents: EmbeddedOfficePlacement[] = [];
  private readonly parts = new Map<string, StoredPayload | 'standalone-chart' | { unavailable: string }>();
  private readonly chartSummaries = new Map<string, EmbeddedWorkbookCharts | null>();
  private readonly files = new Set<string>();
  private readonly limits: DocumentConfig;
  private probes = 0;
  private probeBytes = 0;
  private outputBytes = 0;
  private chartBytes = 0;

  constructor(private readonly pkg: PptxPackage, config: DocumentConfig, private readonly outputDir: string,
    private readonly reserve: (bytes: number) => boolean, private readonly depth: number, private readonly signal?: AbortSignal) {
    this.limits = { ...config, maxInputBytes: Math.min(config.maxInputBytes, config.maxArtifactBytes, MAX_EMBEDDED_OFFICE_PART_BYTES),
      maxUncompressedBytes: Math.min(config.maxUncompressedBytes ?? Infinity, MAX_EXPANDED_BYTES) };
  }

  async read(binding: PptxEmbeddedBinding, relationships: ReadonlyMap<string, XlsxRelationship>, page: number,
    sourceObject: string, warnings: Set<string>): Promise<EmbeddedReading | undefined> {
    if (binding.formulaFragment) return binding.formulaFragment;
    if (binding.equation) return;
    const { relationshipId, sourceId } = binding, relation = relationships.get(relationshipId);
    const kind = relation && pptxRelationshipKind(relation);
    if (kind !== 'package' && kind !== 'oleObject' || relation?.target.includes('#')) return;
    const relatedPart = this.pkg.target(relation);
    if (!relatedPart) return;
    return this.probe(relatedPart, this.pkg.archive.size(relatedPart), { page, sourceId, sourceObject, relationshipId, relatedPart },
      warnings, () => this.pkg.archive.readSync(relatedPart, this.limits.maxInputBytes));
  }

  readOriginal({ data, sourceId, relationshipId, relatedPart }: OriginalOleDocument, page: number, sourceObject: string,
    warnings: Set<string>): Promise<EmbeddedReading | undefined> {
    return this.probe(`original:${relationshipId}`, data.length, { page, sourceId, sourceObject, relationshipId, relatedPart },
      warnings, () => data);
  }

  private async probe(key: string, size: number | undefined, placement: Placement, warnings: Set<string>,
    bytes: () => Buffer): Promise<EmbeddedReading | undefined> {
    const { page, sourceId, relatedPart } = placement;
    const unavailable = (reason: string) => warnings.add(`PPTX_EMBEDDED_DOCUMENT_UNAVAILABLE: slide ${page} ${sourceId} (${reason}).`);
    const overallLimit = () => warnings.add('PPTX_EMBEDDED_DOCUMENT_LIMIT: embedded Office extraction reached the presentation budget.');
    const chartResult = () => {
      const result = this.chartSummaries.get(key);
      if (result?.unavailable) unavailable(`unavailable chartsheet sources: ${result.unavailable}`);
      return result?.charts ?? [];
    };
    const cached = this.parts.get(key);
    if (cached === 'standalone-chart') return { unsupportedChart: true, relatedPart };
    if (cached) {
      if ('unavailable' in cached) { unavailable(cached.unavailable); return; }
      const document = { ...cached, ...placement };
      const charts = chartResult();
      if (!this.admit(document)) { overallLimit(); return { relatedPart, charts }; }
      this.documents.push(document);
      return { document, relatedPart, charts };
    }

    if (!size || size > this.limits.maxInputBytes) { unavailable('payload exceeds the byte budget or is empty'); return; }
    if (this.probes >= MAX_PROBES || this.probeBytes + size > MAX_TOTAL_PROBE_BYTES) { overallLimit(); return; }
    this.probes++;
    this.probeBytes += size;
    let original: Buffer, payload: Payload | 'standalone-chart' | undefined;
    try {
      original = bytes();
      payload = await officePayload(original, this.limits, this.signal);
    } catch (error) {
      if (!sourceFailure(error)) throw error;
      this.parts.set(key, { unavailable: error.code });
      unavailable(error.code);
      return;
    }
    this.pkg.check();
    if (payload === 'standalone-chart') {
      this.parts.set(key, payload);
      return { unsupportedChart: true, relatedPart };
    }
    if (!payload?.format) {
      const fragment = await readPptxXmlFragment(payload?.data ?? original, this.limits);
      if (fragment) {
        if (payload?.wrapper) fragment.container = { wrapper: payload.wrapper, packageBytes: size,
          packageSha256: hash('sha256', original, 'hex') };
        return { fragment, relatedPart };
      }
      const reason = 'payload has no supported Office document or XML fragment';
      this.parts.set(key, { unavailable: reason });
      unavailable(reason);
      return;
    }

    const { format, data, wrapper, workbook } = payload;
    const wrappedFacts = wrapper && { wrapper, packageBytes: size, packageSha256: hash('sha256', original, 'hex') };
    if (workbook && !this.chartSummaries.has(key)) {
      const summary = await readEmbeddedWorkbookCharts(workbook.archive, workbook.part, this.limits, bytes => this.reserveChart(bytes), this.signal);
      if (summary && wrappedFacts) for (const chart of summary.charts) chart.fragment.container = wrappedFacts;
      this.chartSummaries.set(key, summary ?? null);
    }
    const charts = chartResult();
    if (this.depth >= MAX_EMBEDDED_OFFICE_DEPTH) { overallLimit(); return { relatedPart, charts }; }
    const sha256 = hash('sha256', data, 'hex'), file = `${EMBEDDED_OFFICE_DIRECTORY}/${sha256}.${format}`;
    const stored: StoredPayload = { format, relatedPart, packageSha256: wrappedFacts ? wrappedFacts.packageSha256 : sha256,
      packageBytes: size, sha256, bytes: data.length, file, ...(wrapper && { wrapper }) };
    const document = { ...stored, ...placement };
    const fresh = !this.files.has(file);
    if (!this.admit(document, fresh ? data.length : 0)) { overallLimit(); return { relatedPart, charts }; }
    if (fresh) {
      if (!this.files.size) await mkdir(join(this.outputDir, EMBEDDED_OFFICE_DIRECTORY), { mode: 0o700 });
      await writeFile(join(this.outputDir, file), data, { flag: 'wx', mode: 0o600, signal: this.signal });
      this.files.add(file);
    }
    this.parts.set(key, stored);
    this.documents.push(document);
    return { document, relatedPart, charts };
  }

  private reserveChart(bytes: number): boolean {
    if (this.chartBytes + bytes > Math.min(this.limits.maxArtifactBytes, MAX_CHART_XML_BYTES)) return false;
    this.chartBytes += bytes;
    return true;
  }

  private admit(document: EmbeddedOfficePlacement, payloadBytes = 0): boolean {
    if (this.documents.length >= MAX_REFERENCES || !isEmbeddedOfficePlacement(document)) return false;
    const recordBytes = Buffer.byteLength(JSON.stringify(document));
    const bytes = recordBytes + payloadBytes + (this.documents.length ? 1 : MANIFEST_OVERHEAD);
    if (this.outputBytes + bytes > Math.min(this.limits.maxArtifactBytes / 4, MAX_TOTAL_PROBE_BYTES)
      || !this.reserve(bytes)) return false;
    this.outputBytes += bytes;
    return true;
  }

  async write(): Promise<string | undefined> {
    if (!this.documents.length) return;
    await writeFile(join(this.outputDir, EMBEDDED_OFFICE_MANIFEST), JSON.stringify({ schema: EMBEDDED_OFFICE_SCHEMA, documents: this.documents }),
      { flag: 'wx', mode: 0o600, signal: this.signal });
    return EMBEDDED_OFFICE_MANIFEST;
  }
}
