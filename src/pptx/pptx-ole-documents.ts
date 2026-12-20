import { createHash, hash } from 'node:crypto';
import { mkdir, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { hasCfbSignature, openCfb } from '../cfb/cfb-file.js';
import { detectEmbeddedDocumentPayload, isStandaloneBiffChart, type DetectedEmbeddedPayload, type DetectedStandaloneBiffChart } from '../office/embedded-document-payload.js';
import { EMBEDDED_OFFICE_DIRECTORY, EMBEDDED_OFFICE_MANIFEST, MAX_EMBEDDED_OFFICE_DEPTH,
  embeddedOfficeFilenameKey, isEmbeddedOfficeFilename, isEmbeddedOfficePlacement,
  type EmbeddedOfficeNameOccurrence, type EmbeddedOfficePlacement } from '../office/embedded-office-artifacts.js';
import { DocumentError, isSourceFailure, memoryFailure } from '../errors.js';
import { embeddedOleTarget, type PptxEmbeddedBinding } from './pptx-compat-objects.js';
import { readEmbeddedWorkbookCharts, type EmbeddedWorkbookChart, type EmbeddedWorkbookCharts } from './pptx-embedded-workbook-charts.js';
import { readPptxOleNameInventory } from './pptx-ole-name-inventory.js';
import { type PptxPackage } from './pptx-package.js';
import type { BoundPptxXmlFragment } from './pptx-ole-math.js';
import { readPptxXmlFragment } from './pptx-xml-fragments.js';
import type { DocumentConfig } from '../service-types.js';
import type { XlsxRelationship } from '../xlsx/xlsx-opc.js';
import type { XlsxZip } from '../xlsx/xlsx-zip.js';

const NO_READING = 'payload has no supported Office document or XML fragment';
const MANIFEST_OVERHEAD = Buffer.byteLength(JSON.stringify({ documents: [] }));

type Payload = DetectedEmbeddedPayload;
type StoredPayload = Omit<EmbeddedOfficePlacement, 'page' | 'sourceId' | 'sourceObject' | 'relationshipId' | 'hostTitle'>;
type Placement = Pick<EmbeddedOfficePlacement, 'page' | 'sourceId' | 'sourceObject' | 'relationshipId' | 'relatedPart' | 'hostTitle'>;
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
  | { unsupportedChart: true; relatedPart: string; chartTitle?: string; seriesLabels?: string[]; document?: never; fragment?: never; charts?: never };

function sourceFailure(error: unknown): error is DocumentError {
  const exhausted = memoryFailure(error);
  if (exhausted) throw exhausted;
  return error instanceof DocumentError && isSourceFailure(error.code, error.reason);
}

export type OriginalEmbeddedOfficeNames = () => Promise<readonly EmbeddedOfficeNameOccurrence[] | undefined>;

export class PptxOleDocuments {
  private readonly documents: EmbeddedOfficePlacement[] = [];
  private readonly parts = new Map<string, StoredPayload | DetectedStandaloneBiffChart | { unavailable: string }>();
  private readonly chartSummaries = new Map<string, EmbeddedWorkbookCharts | null>();
  private readonly files = new Set<string>();
  private readonly nameOrigins = new Map<string, string>();
  private readonly limits: DocumentConfig;
  private probes = 0;
  private probeBytes = 0;
  private addressBytes = 0;
  private outputBytes = 0;
  private chartBytes = 0;

  constructor(private readonly pkg: PptxPackage | undefined, config: DocumentConfig, private readonly outputDir: string,
    private readonly reserve: (bytes: number) => boolean, private readonly depth: number, private readonly signal?: AbortSignal,
    private readonly normalizedPpt = false) {
    this.limits = { ...config, maxInputBytes: Math.min(config.maxInputBytes, config.maxArtifactBytes) };
  }

  async read(binding: PptxEmbeddedBinding, relationships: ReadonlyMap<string, XlsxRelationship>, page: number,
    sourceObject: string, warnings: Set<string>, nameHint?: EmbeddedOfficeNameOccurrence, hostTitle?: string, namedPreview = false): Promise<EmbeddedReading | undefined> {
    if (binding.formulaFragment) return binding.formulaFragment;
    if (binding.equation) return;
    const { relationshipId, sourceId } = binding;
    const pkg = this.pkg;
    if (!pkg) return;
    const relatedPart = embeddedOleTarget(pkg, relationships.get(relationshipId));
    if (!relatedPart) return;
    return this.probe(relatedPart, pkg.archive.size(relatedPart), {
      page, sourceId, sourceObject, relationshipId, relatedPart, ...(hostTitle ? { hostTitle } : {}),
    }, warnings, () => pkg.archive.readSync(relatedPart, this.limits.maxInputBytes), nameHint, false, namedPreview);
  }

  readOriginal({ data, sourceId, relationshipId, relatedPart }: OriginalOleDocument, page: number, sourceObject: string,
    warnings: Set<string>, namedPreview = false): Promise<EmbeddedReading | undefined> {
    return this.probe(`original:${relationshipId}`, data.length, { page, sourceId, sourceObject, relationshipId, relatedPart },
      warnings, () => data, undefined, true, namedPreview);
  }

  private async probe(key: string, size: number | undefined, placement: Placement, warnings: Set<string>,
    bytes: () => Buffer, nameHint?: EmbeddedOfficeNameOccurrence, original = false, namedPreview = false): Promise<EmbeddedReading | undefined> {
    const { page, sourceId, relatedPart } = placement;
    const unavailable = (reason: string) => {
      // The saved preview at this occurrence already describes the boundary.
      // Budget and decoding failures still belong to the reader's warnings.
      if (!namedPreview || reason !== NO_READING) warnings.add(`PPTX_EMBEDDED_DOCUMENT_UNAVAILABLE: slide ${page} ${sourceId} (${reason}).`);
    };
    const overallLimit = () => warnings.add('PPTX_EMBEDDED_DOCUMENT_LIMIT: embedded Office extraction reached the presentation budget.');
    const chartResult = () => {
      const result = this.chartSummaries.get(key);
      if (result?.unavailable) unavailable(`unavailable chartsheet sources: ${result.unavailable}`);
      return result?.charts ?? [];
    };
    const cached = this.parts.get(key);
    if (cached && 'standaloneChart' in cached) {
      return {
        unsupportedChart: true,
        relatedPart,
        ...(cached.chartTitle ? { chartTitle: cached.chartTitle } : {}),
        ...(cached.seriesLabels?.length ? { seriesLabels: cached.seriesLabels } : {}),
      };
    }
    if (cached) {
      if ('unavailable' in cached) { unavailable(cached.unavailable); return; }
      const document = this.namedPlacement(cached, placement, nameHint, original);
      const charts = chartResult();
      if (!this.admit(document)) { overallLimit(); return { relatedPart, charts }; }
      this.documents.push(document);
      return { document, relatedPart, charts };
    }

    const maxProbes = this.limits.maxArchiveEntries;
    const maxTotalProbeBytes = this.limits.maxUncompressedBytes;
    if (!size || size > this.limits.maxInputBytes) { unavailable('payload exceeds the byte budget or is empty'); return; }
    if (this.probes >= maxProbes || this.probeBytes + size > maxTotalProbeBytes) { overallLimit(); return; }
    this.probes++;
    this.probeBytes += size;
    let raw: Buffer, payload: Payload | DetectedStandaloneBiffChart | undefined;
    try {
      raw = bytes();
      payload = await detectEmbeddedDocumentPayload(raw, this.limits, this.signal);
    } catch (error) {
      if (!sourceFailure(error)) throw error;
      this.parts.set(key, { unavailable: error.code });
      unavailable(error.code);
      return;
    }
    this.pkg?.check();
    if (isStandaloneBiffChart(payload)) {
      this.parts.set(key, payload);
      return {
        unsupportedChart: true,
        relatedPart,
        ...(payload.chartTitle ? { chartTitle: payload.chartTitle } : {}),
        ...(payload.seriesLabels?.length ? { seriesLabels: payload.seriesLabels } : {}),
      };
    }
    if (!payload?.format) {
      const fragment = await readPptxXmlFragment(payload?.data ?? raw, this.limits);
      if (fragment) {
        if (payload?.wrapper) fragment.container = { wrapper: payload.wrapper, packageBytes: size,
          packageSha256: hash('sha256', raw, 'hex') };
        return { fragment, relatedPart };
      }
      this.parts.set(key, { unavailable: NO_READING });
      unavailable(NO_READING);
      return;
    }

    const { format, data, wrapper, archive, workbookPart, originalFilename, documentTitle, sheetNames } = payload;
    const wrappedFacts = wrapper && { wrapper, packageBytes: size, packageSha256: hash('sha256', raw, 'hex') };
    if (archive && workbookPart && !this.chartSummaries.has(key)) {
      const summary = await readEmbeddedWorkbookCharts(archive, workbookPart, this.limits, bytes => this.reserveChart(bytes), this.signal);
      if (summary && wrappedFacts) for (const chart of summary.charts) chart.fragment.container = wrappedFacts;
      this.chartSummaries.set(key, summary ?? null);
    }
    const charts = chartResult();
    const maxDepth = this.limits.maxEmbeddedDepth ?? MAX_EMBEDDED_OFFICE_DEPTH;
    if (this.depth >= maxDepth) { overallLimit(); return { relatedPart, charts }; }
    const sha256 = hash('sha256', data, 'hex'), file = `${EMBEDDED_OFFICE_DIRECTORY}/${sha256}.${format}`;
    const addressSha256 = this.normalizedPpt && !original && archive ? await this.packageAddress(archive) : undefined;
    const stored: StoredPayload = { format, relatedPart, packageSha256: wrappedFacts ? wrappedFacts.packageSha256 : sha256,
      packageBytes: size, sha256, bytes: data.length, file, ...(addressSha256 && { addressSha256 }),
      ...(wrapper && { wrapper }), ...(originalFilename && { originalFilename }),
      ...(documentTitle && { documentTitle }), ...(sheetNames?.length && { sheetNames }) };
    const document = this.namedPlacement(stored, placement, nameHint, original);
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

  private async packageAddress(archive: XlsxZip): Promise<string | undefined> {
    const names = archive.physicalNames.filter(name => !name.endsWith('/')).sort();
    const expanded = names.reduce((total, name) => total + archive.size(name)!, 0);
    if (this.addressBytes + expanded > this.limits.maxUncompressedBytes) return;
    this.addressBytes += expanded;
    const digest = createHash('sha256').update('ooxml-members\n');
    try {
      for (const name of names) {
        const member = createHash('sha256');
        for await (const chunk of archive.read(name, archive.size(name)!)) member.update(chunk);
        digest.update(JSON.stringify([name, member.digest('hex')]) + '\n');
      }
      return digest.digest('hex');
    } catch (error) {
      if (!sourceFailure(error)) throw error;
    }
  }

  private reserveChart(bytes: number): boolean {
    if (this.chartBytes + bytes > Math.min(this.limits.maxArtifactBytes, this.limits.maxUncompressedBytes)) return false;
    this.chartBytes += bytes;
    return true;
  }

  private admit(document: EmbeddedOfficePlacement, payloadBytes = 0): boolean {
    if (this.documents.length >= this.limits.maxArchiveEntries || !isEmbeddedOfficePlacement(document, this.limits.maxInputBytes)) return false;
    const recordBytes = Buffer.byteLength(JSON.stringify(document.originalFilename ? { ...document, uniqueOriginalFilename: true } : document));
    const bytes = recordBytes + payloadBytes + (this.documents.length ? 1 : MANIFEST_OVERHEAD);
    if (this.outputBytes + bytes > this.limits.maxArtifactBytes || !this.reserve(bytes)) return false;
    this.outputBytes += bytes;
    return true;
  }

  private namedPlacement(stored: StoredPayload, placement: Placement, hint: EmbeddedOfficeNameOccurrence | undefined, original: boolean): EmbeddedOfficePlacement {
    const document = { ...stored, ...placement };
    if (hint && hint.sha256 === document.sha256 && isEmbeddedOfficeFilename(hint.originalFilename)) {
      document.originalFilename = hint.originalFilename;
      this.nameOrigins.set(placement.sourceId, hint.sourceId);
    } else if (original && document.originalFilename) {
      this.nameOrigins.set(placement.sourceId, placement.sourceId);
    }
    return document;
  }

  private async readNamedPayload(data: Buffer) {
    if (!hasCfbSignature(data)) return;
    const file = openCfb(data, { mode: 'directory', maxInputBytes: this.limits.maxInputBytes, maxEntries: this.limits.maxArchiveEntries });
    try {
      if (file.entry('\x01Ole10Native')?.type !== 'stream') return;
    } finally { file.close(); }
    const payload = await detectEmbeddedDocumentPayload(data, this.limits, this.signal);
    if (payload && !isStandaloneBiffChart(payload) && payload.format && payload.originalFilename) {
      return { originalFilename: payload.originalFilename, sha256: hash('sha256', payload.data, 'hex') };
    }
  }

  async write(originalNames?: OriginalEmbeddedOfficeNames): Promise<string | undefined> {
    if (!this.documents.length) return;
    if (originalNames) for (const document of this.documents) {
      if (!this.nameOrigins.has(document.sourceId)) delete document.originalFilename;
    }
    const names = new Set(this.documents.flatMap(document => document.originalFilename ? [embeddedOfficeFilenameKey(document.originalFilename)] : []));
    if (names.size) {
      let occurrences: readonly EmbeddedOfficeNameOccurrence[] | undefined;
      try {
        occurrences = originalNames ? await originalNames()
          : this.pkg && await readPptxOleNameInventory(this.pkg, this.limits, names, data => this.readNamedPayload(data), this.signal);
      } catch (error) {
        if (!sourceFailure(error) && (!(error instanceof DocumentError) || error.code !== 'DOCUMENT_TIMEOUT')) throw error;
      }
      if (occurrences) {
        const unique = new Map<string, EmbeddedOfficeNameOccurrence | null>();
        for (const occurrence of occurrences) {
          const name = embeddedOfficeFilenameKey(occurrence.originalFilename);
          if (names.has(name)) unique.set(name, unique.has(name) ? null : occurrence);
        }
        for (const document of this.documents) {
          if (!document.originalFilename) continue;
          const evidence = unique.get(embeddedOfficeFilenameKey(document.originalFilename));
          const origin = this.nameOrigins.get(document.sourceId) ?? document.sourceId;
          if (evidence?.sourceId === origin && evidence.sha256 === document.sha256) document.uniqueOriginalFilename = true;
        }
      }
    }
    await writeFile(join(this.outputDir, EMBEDDED_OFFICE_MANIFEST), JSON.stringify({ documents: this.documents }),
      { flag: 'wx', mode: 0o600, signal: this.signal });
    return EMBEDDED_OFFICE_MANIFEST;
  }
}
