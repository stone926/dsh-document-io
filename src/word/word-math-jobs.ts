import { createHash } from 'node:crypto';
import { DEFAULT_CONFIG } from '../config.js';
import { chooseEmbeddedSemanticName, detectEmbeddedDocumentPayload, isStandaloneBiffChart } from '../office/embedded-document-payload.js';
import { equationHash } from './word-equation-stream.js';
import { EMBEDDED_OBJECT_LIMIT, readEmbeddedObject, type EmbeddedResult } from './word-embedded-object.js';
import { DocumentError } from '../errors.js';
import type { EmbeddedJob } from './word-drawings.js';
import { convertEqField } from './word-eq.js';
import { applyWordOmml } from './word-omml.js';
import type { Attributes, WordGraphBuilder } from './word-graph-builder.js';
import type { WordPackage } from './word-package.js';
import type { WordEmbeddedDocumentInfo } from './word-types.js';
import { reportWordSymbolConflicts, type Materialized } from './word-symbols.js';
import { stripWordSpace } from './word-text-space.js';

export function materializeWordEquations(builder: WordGraphBuilder, extra: Materialized): void {
  for (const job of builder.eqJobs) {
    const converted = convertEqField(job), attributes = job.object.attributes;
    const { provenance, diagnostics } = converted;
    converted.sourceText = stripWordSpace(attributes.instruction as string);
    const mappings = attributes.instructionSymbolMappings as { sourceId: string; provenance: Attributes }[] | undefined;
    if (mappings?.length) provenance.instructionSymbolMappings = mappings;
    attributes.eqConversion = converted;
    if (converted.status === 'converted') {
      if (mappings?.length) {
        reportWordSymbolConflicts(extra, job.object, mappings.map(mapping => ({ ...mapping.provenance, sourceId: mapping.sourceId })));
      }
      Object.assign(job.latex, { kind: 'latex', provenance, text: converted.text });
      attributes.disposition = 'represented';
      builder.dropped.add(job.issue);
    } else {
      job.source.sourceCoverage = 'partial';
      job.source.issueIds = [job.issue];
      job.issue.details = { diagnostics, provenance };
      builder.dropped.add(job.latex);
    }
  }
  for (const job of builder.equationJobs) applyWordOmml(job, extra);
}

export async function materializeEmbeddedObjects(builder: WordGraphBuilder, embedded: readonly EmbeddedJob[], pkg: WordPackage, packageSha256: string): Promise<void> {
  const decoded = new Map<string, { item: EmbeddedResult; bytes?: number; sha256?: string; docInfo?: WordEmbeddedDocumentInfo }>();
  const docBudgetBytes = Math.min(DEFAULT_CONFIG.maxInputBytes, 32 * 1024 * 1024);
  for (const job of embedded) {
    const attributes = job.object.attributes;
    const all: Attributes[] = [], math: Attributes[] = [], other: Attributes[] = [], sources: Attributes[] = [], formulas: string[] = [];
    let incomplete = false;
    let detectedDoc: WordEmbeddedDocumentInfo | undefined;
    for (const evidence of job.evidence) {
      const { part, record } = evidence, key = JSON.stringify([part, record.progId, record.target, record.hostTitle]);
      let cached = decoded.get(key);
      if (!cached) {
        let payload: Buffer | undefined, sha256: string | undefined;
        let docPayload: Buffer | undefined;
        const size = part === undefined ? undefined : pkg.partMap.get(part)?.bytes;
        if (part !== undefined && size !== undefined) {
          try {
            if (size > EMBEDDED_OBJECT_LIMIT) {
              sha256 = await pkg.hashPart(part);
              if (size <= docBudgetBytes) docPayload = pkg.bytesSync(part);
            } else {
              payload = pkg.bytesSync(part);
              docPayload = payload;
              sha256 = equationHash(payload);
            }
          } catch (error) { if (!(error instanceof DocumentError) || error.code === 'FS_ABORTED') throw error; }
        }
        const item = readEmbeddedObject(record.progId ?? null, record.target ?? null, sha256 ? size : undefined, payload, sha256,
          builder.origin === 'normalized' ? 'normalized' : 'original');
        let docInfo: WordEmbeddedDocumentInfo | undefined;
        if (!item.isEquation && docPayload && part !== undefined) {
          try {
            const detected = await detectEmbeddedDocumentPayload(docPayload, DEFAULT_CONFIG);
            if (isStandaloneBiffChart(detected)) {
              record.standaloneChart = {
                ...(detected.chartTitle ? { title: detected.chartTitle } : {}),
                ...(detected.seriesLabels?.length ? { seriesLabels: detected.seriesLabels } : {}),
              };
            } else if (detected && detected.format) {
              const docSha256 = createHash('sha256').update(detected.data).digest('hex');
              const hostTitle = typeof record.hostTitle === 'string' ? record.hostTitle : undefined;
              const semanticName = chooseEmbeddedSemanticName({
                format: detected.format,
                digest: docSha256,
                originalFilename: detected.originalFilename,
                documentTitle: detected.documentTitle,
                hostTitle,
                sheetNames: detected.sheetNames,
              });
              docInfo = {
                format: detected.format,
                part,
                sha256: docSha256,
                bytes: detected.data.length,
                ...(detected.wrapper ? { wrapper: detected.wrapper } : {}),
                ...(detected.originalFilename ? { originalFilename: detected.originalFilename } : {}),
                ...(detected.documentTitle ? { documentTitle: detected.documentTitle } : {}),
                ...(hostTitle ? { hostTitle } : {}),
                ...(detected.sheetNames?.length ? { sheetNames: detected.sheetNames } : {}),
                semanticName,
              };
            }
          } catch (error) {
            if (!(error instanceof DocumentError) || error.code === 'FS_ABORTED') throw error;
          }
        }
        cached = { item, bytes: size, sha256, ...(docInfo ? { docInfo } : {}) };
        decoded.set(key, cached);
      }
      const { item, docInfo } = cached, result = item.result;
      if (docInfo && !detectedDoc) {
        detectedDoc = docInfo;
        builder.dropped.add(evidence.issue);
      } else if (item.issue) {
        Object.assign(evidence.issue, item.issue);
      } else {
        builder.dropped.add(evidence.issue);
      }
      if (!docInfo) incomplete ||= item.incomplete;
      formulas.push(item.formula);
      all.push(result);
      (item.isEquation ? math : other).push(result);
      const axmath = String(evidence.record.progId ?? '').toLowerCase() === 'equation.axmath';
      if (cached.sha256 && (axmath || docInfo || (result.diagnostics as unknown[] | undefined)?.length || result.status === 'unavailable')) {
        sources.push({ part: evidence.part, origin: builder.origin, packageSha256: packageSha256, bytes: cached.bytes,
          sha256: cached.sha256, mediaType: 'application/octet-stream', encoding: 'package-part' });
      }
    }
    attributes.embeddedMath = math;
    if (other.length) attributes.embeddedObjects = other;
    if (sources.length) attributes.embeddedSources = sources;
    if (detectedDoc) attributes.embeddedDocument = detectedDoc;
    if (!all.some(result => 'text' in result)) {
      builder.dropped.add(job.representation);
      if (detectedDoc) attributes.disposition = 'represented';
      continue;
    }
    const last = job.evidence[job.evidence.length - 1]!.issue;
    const issues = job.object.issueIds.slice(0, job.object.issueIds.indexOf(last) + 1).filter(issue => !builder.dropped.has(issue));
    Object.assign(job.representation, { kind: 'latex', sourceCoverage: incomplete ? 'partial' : 'accounted', issueIds: issues,
      provenance: { backend: 'embedded-math-static-latex', objects: all.map(result => result.provenance ?? result), activation: 'none',
        correctness: 'not-independently-verified',
        requires: ['amsmath', 'amssymb', 'unicode-math', 'Unicode TeX engine with a Unicode math font and source-language text fonts'] },
      text: formulas.join('\\quad ') });
    attributes.disposition = incomplete ? 'unresolved' : 'represented';
  }
}
