import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { zipSync, strToU8 } from 'fflate';
import { DEFAULTS } from '../dist/document-service.js';
import { buildWordGraph } from '../dist/word-graph-build.js';
import { wordWorkerConfig } from '../dist/word-reader.js';
import { WordPackage } from '../dist/word-package.js';
import { readSourceXml } from '../dist/word-source-xml.js';


export const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
export const W_STRICT = 'http://purl.oclc.org/ooxml/wordprocessingml/main';
export const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
export const R_STRICT = 'http://purl.oclc.org/ooxml/officeDocument/relationships/';
export const M = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
export const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
export const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const PACKAGE_RELS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const MAIN_TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml';

export function relationships(values) {
  return `<Relationships xmlns="${PACKAGE_RELS}">${values.map(([id, type, target, external]) =>
    `<Relationship Id="${id}" Type="${type}" Target="${target}"${external ? ' TargetMode="External"' : ''}/>`).join('')}</Relationships>`;
}

export function relationshipsPart(part) {
  const slash = part.lastIndexOf('/');
  return `${part.slice(0, slash + 1)}_rels/${part.slice(slash + 1)}.rels`;
}

export function packageParts(body, { main = 'word/document.xml', w = W, r = R, extra = {}, rels, contentTypes = {}, rawDocument } = {}) {
  const types = { [main]: MAIN_TYPE, ...contentTypes };
  const parts = {
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/>'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="png" ContentType="image/png"/>'
      + Object.entries(types).map(([name, type]) => `<Override PartName="/${name}" ContentType="${type}"/>`).join('') + '</Types>',
    '_rels/.rels': relationships([['main', `${r}officeDocument`, main, false]]),
    [main]: rawDocument ?? `<x:document xmlns:x="${w}" xmlns:w="${w}" xmlns:r="${r.slice(0, -1)}" xmlns:m="${M}" xmlns:mc="${MC}" xmlns:a="${A}" `
      + `xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"><x:body>${body}</x:body></x:document>`,
    ...extra,
  };
  if (rels) parts[relationshipsPart(main)] = relationships(rels);
  return parts;
}

export function zip(parts) {
  return Buffer.from(zipSync(Object.fromEntries(Object.entries(parts).map(([name, value]) =>
    [name, typeof value === 'string' ? strToU8(value) : new Uint8Array(value)]))));
}

export function docx(body, options) {
  return zip(packageParts(body, options));
}

export function buildLimits(config = {}) {
  return wordWorkerConfig({ ...DEFAULTS, ...config }).limits;
}

export function mathStandIn({ requests = [], results } = {}) {
  const convert = async file => {
    const request = JSON.parse(await readFile(file, 'utf8'));
    requests.push(request);
    const defaults = {
      schema: 'word-math-results-v1',
      equations: request.equations.map(job => ({
        issues: [], issueIds: Array.from({ length: job.issueCount }, (_, index) => `@${index}`), attributes: { disposition: 'represented' },
        representations: [{ id: `${job.sourceId}:representation:reading`, ownerId: job.sourceId, sourceId: job.sourceId, role: 'reading', kind: 'latex',
          status: 'ready', origin: 'deterministic-transform', execution: 'ready', admission: 'accepted', sourceCoverage: 'accounted',
          correctness: 'not-independently-verified', visualMatch: 'not-verified',
          issueIds: Array.from({ length: job.issueCount }, (_, index) => `@${index}`), text: `\\mathrm{${job.sourceId}}` }],
      })),
      eqFields: request.eqFields.map(job => ({ status: 'converted', text: `\\text{${job.instruction.trim()}}`, diagnostics: [], provenance: { backend: 'test-eq' } })),
      embedded: request.embedded.map(job => ({ isEquation: false, formula: '\\text{[EMBEDDED_OBJECT_UNINTERPRETED]}', incomplete: true,
        result: { part: job.target, progId: job.progId, status: 'unavailable', code: 'EMBEDDED_OBJECT_UNINTERPRETED', message: 'not interpreted in this test' },
        issue: { code: 'EMBEDDED_OBJECT_UNINTERPRETED', message: 'not interpreted in this test', details: {} } })),
    };
    const output = join(file, '..', 'math-results.json');
    await writeFile(output, JSON.stringify(results ? await results(request, defaults) : defaults));
    return output;
  };
  convert.requests = requests;
  return convert;
}

export async function buildGraph(bytes, { limits = {}, convertMath = mathStandIn(), origin = 'original', metafileRenderer = true, original, signal } = {}) {
  const workDirectory = await mkdtemp(join(tmpdir(), 'word-graph-fixture-'));
  try {
    return await buildWordGraph(Buffer.from(bytes), { origin, limits: buildLimits(limits), metafileRenderer, workDirectory, convertMath,
      ...(original && { original }) }, signal);
  } finally { await rm(workDirectory, { recursive: true, force: true }); }
}

export function build(body, options = {}) {
  return buildGraph(docx(body, options), options);
}

export async function sourceXmlOf(bytes, objects, limits = {}) {
  return readSourceXml(await WordPackage.open(Buffer.from(bytes), buildLimits(limits)), objects);
}

export const objectsOf = (graph, kind) => graph.objects.filter(object => object.kind === kind);
export const textOf = (graph, includeExcluded = false) => objectsOf(graph, 'text')
  .filter(object => includeExcluded || !object.attributes.excludedFromDefault).map(object => object.attributes.text).join('');
export const issueCodes = graph => new Set(graph.issues.map(issue => issue.code));
