import { createHash } from 'node:crypto';
import { closeSync, openSync, writeSync } from 'node:fs';
import { readFile, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { DocumentError } from './errors.js';
import type { EmbeddedJob } from './word-drawings.js';
import { convertEqField } from './word-eq.js';
import { applyWordOmml } from './word-omml.js';
import type { Attributes, WordGraphBuilder } from './word-graph-builder.js';
import type { WordPackage } from './word-package.js';
import type { Materialized } from './word-symbols.js';
import { stripWordSpace } from './word-text-space.js';

const JOB_SCHEMA = 'word-embedded-jobs-v1';
const RESULT_SCHEMA = 'word-embedded-results-v1';
const PAYLOAD_FILE = 'math-payloads.bin';
const EMBEDDED_OBJECT_LIMIT = 8 * 1024 * 1024;

export type MathConverter = (request: string) => Promise<string>;

interface Payload { bytes: number; sha256: string; offset?: number }
interface EmbeddedResult { result: Attributes; isEquation: boolean; formula: string; incomplete: boolean; issue: { code: string; message: string; details: Attributes } | null }
interface MathResults { schema: string; embedded: EmbeddedResult[] }

function protocol(message: string): never {
  throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', message, { stage: 'parse' });
}

export function materializeWordEquations(builder: WordGraphBuilder, extra: Materialized): void {
  for (const job of builder.eqJobs) {
    const converted = convertEqField(job), attributes = job.object.attributes;
    const { provenance, diagnostics } = converted;
    converted.sourceText = stripWordSpace(attributes.instruction as string);
    const mappings = attributes.instructionSymbolMappings as unknown[] | undefined;
    if (mappings?.length) provenance.instructionSymbolMappings = mappings;
    attributes.eqConversion = converted;
    if (converted.status === 'converted') {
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

export class EmbeddedMathJobs {
  private readonly payloads = new Map<string, Payload | undefined>();

  constructor(private readonly builder: WordGraphBuilder, private readonly embedded: readonly EmbeddedJob[],
    private readonly pkg: WordPackage, private readonly packageSha256: string) {}

  async write(directory: string): Promise<string> {
    let file: number | undefined, offset = 0;
    const embedded: Attributes[] = [];
    try {
      for (const job of this.embedded) {
        for (const evidence of job.evidence) {
          const request: Attributes = { progId: evidence.record.progId ?? null, target: evidence.record.target ?? null };
          const payload = evidence.part === undefined ? undefined : this.payload(evidence.part, bytes => {
            if (bytes.length > EMBEDDED_OBJECT_LIMIT) return undefined;
            file ??= openSync(join(directory, PAYLOAD_FILE), 'wx', 0o600);
            writeSync(file, bytes);
            const start = offset;
            offset += bytes.length;
            return start;
          });
          if (payload) {
            request.bytes = payload.bytes;
            if (payload.offset !== undefined) request.offset = payload.offset;
          }
          embedded.push(request);
        }
      }
    } finally { if (file !== undefined) closeSync(file); }
    const request = { schema: JOB_SCHEMA, embedded };
    const path = join(directory, 'math-jobs.json');
    await writeFile(path, JSON.stringify(request), { flag: 'wx', mode: 0o600 });
    return path;
  }

  private payload(part: string, store: (bytes: Buffer) => number | undefined): Payload | undefined {
    if (this.payloads.has(part)) return this.payloads.get(part);
    let payload: Payload | undefined;
    try {
      const bytes = this.pkg.bytesSync(part), offset = store(bytes);
      payload = { bytes: bytes.length, sha256: createHash('sha256').update(bytes).digest('hex'), ...(offset !== undefined && { offset }) };
    } catch (error) {
      if (!(error instanceof DocumentError) || error.code === 'FS_ABORTED') throw error;
    }
    this.payloads.set(part, payload);
    return payload;
  }

  async apply(resultFile: string): Promise<void> {
    const results = JSON.parse(await readFile(resultFile, 'utf8')) as MathResults;
    const embeddedCount = this.embedded.reduce((count, job) => count + job.evidence.length, 0);
    if (results?.schema !== RESULT_SCHEMA || !Array.isArray(results.embedded) || results.embedded.length !== embeddedCount) {
      protocol('Word embedded object results do not match the request.');
    }
    const { builder } = this;
    let at = 0;
    for (const job of this.embedded) {
      const attributes = job.object.attributes;
      const all: Attributes[] = [], math: Attributes[] = [], other: Attributes[] = [], sources: Attributes[] = [], formulas: string[] = [];
      let incomplete = false;
      for (const evidence of job.evidence) {
        const item = results.embedded[at++]!, result = item.result;
        if (item.issue) Object.assign(evidence.issue, item.issue);
        else builder.dropped.add(evidence.issue);
        incomplete ||= item.incomplete;
        formulas.push(item.formula);
        all.push(result);
        (item.isEquation ? math : other).push(result);
        const payload = evidence.part === undefined ? undefined : this.payloads.get(evidence.part);
        const axmath = String(evidence.record.progId ?? '').toLowerCase() === 'equation.axmath';
        if (payload && (axmath || (result.diagnostics as unknown[] | undefined)?.length || result.status === 'unavailable')) {
          sources.push({ part: evidence.part, origin: builder.origin, packageSha256: this.packageSha256, bytes: payload.bytes,
            sha256: payload.sha256, mediaType: 'application/octet-stream', encoding: 'package-part' });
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
}
