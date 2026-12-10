import { equationHash } from './word-equation-stream.js';
import { EMBEDDED_OBJECT_LIMIT, readEmbeddedObject, type EmbeddedResult } from './word-embedded-object.js';
import { DocumentError } from './errors.js';
import type { EmbeddedJob } from './word-drawings.js';
import { convertEqField } from './word-eq.js';
import { applyWordOmml } from './word-omml.js';
import type { Attributes, WordGraphBuilder } from './word-graph-builder.js';
import type { WordPackage } from './word-package.js';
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
  const decoded = new Map<string, { item: EmbeddedResult; bytes?: number; sha256?: string }>();
  for (const job of embedded) {
    const attributes = job.object.attributes;
    const all: Attributes[] = [], math: Attributes[] = [], other: Attributes[] = [], sources: Attributes[] = [], formulas: string[] = [];
    let incomplete = false;
    for (const evidence of job.evidence) {
      const { part, record } = evidence, key = JSON.stringify([part, record.progId, record.target]);
      let cached = decoded.get(key);
      if (!cached) {
        let payload: Buffer | undefined, sha256: string | undefined;
        const size = part === undefined ? undefined : pkg.partMap.get(part)?.bytes;
        if (part !== undefined && size !== undefined) {
          try {
            if (size > EMBEDDED_OBJECT_LIMIT) sha256 = await pkg.hashPart(part);
            else {
              payload = pkg.bytesSync(part);
              sha256 = equationHash(payload);
            }
          } catch (error) { if (!(error instanceof DocumentError) || error.code === 'FS_ABORTED') throw error; }
        }
        const item = readEmbeddedObject(record.progId ?? null, record.target ?? null, sha256 ? size : undefined, payload, sha256,
          builder.origin === 'normalized' ? 'normalized' : 'original');
        cached = { item, bytes: size, sha256 };
        decoded.set(key, cached);
      }
      const { item } = cached, result = item.result;
      if (item.issue) Object.assign(evidence.issue, item.issue);
      else builder.dropped.add(evidence.issue);
      incomplete ||= item.incomplete;
      formulas.push(item.formula);
      all.push(result);
      (item.isEquation ? math : other).push(result);
      const axmath = String(evidence.record.progId ?? '').toLowerCase() === 'equation.axmath';
      if (cached.sha256 && (axmath || (result.diagnostics as unknown[] | undefined)?.length || result.status === 'unavailable')) {
        sources.push({ part: evidence.part, origin: builder.origin, packageSha256: packageSha256, bytes: cached.bytes,
          sha256: cached.sha256, mediaType: 'application/octet-stream', encoding: 'package-part' });
      }
    }
    attributes.embeddedMath = math;
    if (other.length) attributes.embeddedObjects = other;
    if (sources.length) attributes.embeddedSources = sources;
    if (!all.some(result => 'text' in result)) {
      builder.dropped.add(job.representation);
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
