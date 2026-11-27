import { createHash } from 'node:crypto';
import { closeSync, openSync, writeSync } from 'node:fs';
import { readFile, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { DocumentError } from './errors.js';
import type { EmbeddedJob } from './word-drawings.js';
import { strip } from './word-graph-builder.js';
import type { Attributes, BuildIssue, BuildObject, BuildRepresentation, WordGraphBuilder } from './word-graph-builder.js';
import type { WordPackage } from './word-package.js';
import type { Materialized } from './word-symbols.js';

const JOB_SCHEMA = 'word-math-jobs-v1';
const RESULT_SCHEMA = 'word-math-results-v1';
const PAYLOAD_FILE = 'math-payloads.bin';
const EMBEDDED_OBJECT_LIMIT = 8 * 1024 * 1024;

export type MathConverter = (request: string) => Promise<string>;

interface Payload { bytes: number; sha256: string; offset?: number }
type ReturnedRepresentation = { [Key in keyof BuildRepresentation]: Key extends 'issueIds' ? string[] : BuildRepresentation[Key] };
interface EquationResult { issues: BuildIssue[]; representations: ReturnedRepresentation[]; issueIds: string[]; attributes: Attributes }
interface EmbeddedResult { result: Attributes; isEquation: boolean; formula: string; incomplete: boolean; issue: { code: string; message: string; details: Attributes } | null }
interface MathResults { schema: string; equations: EquationResult[]; eqFields: Attributes[]; embedded: EmbeddedResult[] }

function protocol(message: string): never {
  throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', message, { stage: 'parse' });
}

export class WordMathJobs {
  private readonly payloads = new Map<string, Payload | undefined>();

  constructor(private readonly builder: WordGraphBuilder, private readonly embedded: readonly EmbeddedJob[],
    private readonly pkg: WordPackage, private readonly packageSha256: string) {}

  get empty(): boolean {
    return !this.builder.equationJobs.length && !this.builder.eqJobs.length && !this.embedded.length;
  }

  async write(directory: string): Promise<string> {
    const { builder } = this;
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
    const request = {
      schema: JOB_SCHEMA,
      equations: builder.equationJobs.map(({ object, sourceXml }) => ({ sourceId: object.sourceId, route: object.route,
        locator: object.locator, sourceXml, issueCount: object.issueIds.length })),
      eqFields: builder.eqJobs.map(({ instruction, runs, structureUnresolved }) => ({ instruction, runs, structureUnresolved })),
      embedded,
    };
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

  async apply(resultFile: string, extra: Materialized): Promise<void> {
    const results = JSON.parse(await readFile(resultFile, 'utf8')) as MathResults;
    const { builder } = this;
    const embeddedCount = this.embedded.reduce((count, job) => count + job.evidence.length, 0);
    if (results?.schema !== RESULT_SCHEMA || results.equations?.length !== builder.equationJobs.length
      || results.eqFields?.length !== builder.eqJobs.length || results.embedded?.length !== embeddedCount) {
      protocol('Word mathematics result does not match its request.');
    }
    this.applyEqFields(results.eqFields);
    this.applyEmbedded(results.embedded);
    for (const [index, job] of builder.equationJobs.entries()) this.applyEquation(job.object, results.equations[index]!, extra);
  }

  private applyEqFields(results: Attributes[]): void {
    const { builder } = this;
    for (const [index, job] of builder.eqJobs.entries()) {
      const converted = results[index]!, attributes = job.object.attributes;
      const provenance = converted.provenance as Attributes, diagnostics = converted.diagnostics as Attributes[];
      converted.sourceText = strip(attributes.instruction as string);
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
  }

  private applyEmbedded(results: EmbeddedResult[]): void {
    const { builder } = this;
    let at = 0;
    for (const job of this.embedded) {
      const attributes = job.object.attributes;
      const all: Attributes[] = [], math: Attributes[] = [], other: Attributes[] = [], sources: Attributes[] = [], formulas: string[] = [];
      let incomplete = false;
      for (const evidence of job.evidence) {
        const item = results[at++]!, result = item.result;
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

  private applyEquation(object: BuildObject, result: EquationResult, extra: Materialized): void {
    const prior = object.issueIds, created = new Map(result.issues.map(issue => [issue.id, issue]));
    const resolve = (reference: string): BuildIssue => {
      const issue = reference.startsWith('@') ? prior[Number(reference.slice(1))] : created.get(reference);
      return issue ?? protocol('Word mathematics result names an unknown issue.');
    };
    for (const issue of result.issues) extra.issues.push(issue);
    const representations = result.representations.map((item): BuildRepresentation => ({ ...item, issueIds: item.issueIds.map(resolve) }));
    for (const representation of representations) extra.representations.push(representation);
    object.issueIds = result.issueIds.map(resolve);
    object.representationIds = [...object.representationIds, ...representations];
    Object.assign(object.attributes, result.attributes);
    if (object.attributes.excludedFromDefault) object.attributes.disposition = 'excluded';
  }
}
