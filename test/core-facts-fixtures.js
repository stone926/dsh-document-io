import { mkdtemp, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { DocumentService } from '../dist/document-service.js';
import { hash } from '../dist/resource-registry.js';
import { fixtureWordReader } from './word-fixture-reader.js';
import { selectedSlideFixture } from './pptx-structured-fixture.js';


export const CURSOR = /^c_[0-9a-f]{16}$/;

export function staleMessage(name) {
  return `${name} changed after the earlier lines were read, so their line numbers no longer apply. `
    + 'Read it again from offset=1 without cursor.';
}

export function foreignMessage(name) {
  return `The cursor does not belong to the current reading of ${name}. Either ${name} changed after the earlier `
    + 'lines were read, or the cursor comes from another document, page, sheet or resource. '
    + 'Read again from offset=1 without cursor.';
}

export function memorySource(path, initial) {
  let bytes = Buffer.from(initial);
  let version = 1;
  return {
    path,
    identity: `identity:${path}`,
    world: 'core-facts',
    scope: 'session-1',
    get version() {
      return `v${version}`;
    },
    replace(next) {
      bytes = Buffer.from(next);
      version++;
    },
    stat: async () => ({ kind: 'file', version: `v${version}`, size: bytes.length }),
    open: async function* open() {
      yield bytes;
    },
  };
}

export async function serviceFor(t, worker, config = {}) {
  const workspace = await mkdtemp(join(tmpdir(), 'docio-core-facts-'));
  const service = new DocumentService(config, { workspace, worker, officeWorker: worker, workbookWorker: worker, pdfTextWorker: worker,
    ...(worker.wordReader && { wordReader: worker.wordReader }) });
  t.after(async () => {
    await service.close();
    await rm(workspace, { recursive: true, force: true });
  });
  return { service, workspace, registry: service.resources.registry };
}

export function structuredWorker({ raw, format, lines, blocks, pictureManifest, pageCount = null, warnings = [] }) {
  const calls = [];
  return {
    calls,
    async request(op, data) {
      calls.push(op);
      if (op === 'health') {
        return { parseFingerprint: 'facts-test', workbookFingerprint: 'facts-test', renderFingerprint: 'facts-test' };
      }
      if (op !== 'parse') {
        throw Object.assign(new Error('unsupported in this fixture'), { code: 'DOCUMENT_UNSUPPORTED_REPRESENTATION' });
      }
      const page = format === 'pptx' ? data.page : undefined;
      const fixture = page === undefined ? { raw, lines, blocks } : selectedSlideFixture(raw, lines, blocks, page);
      const artifacts = { document: 'document.json', view: 'view.txt', index: 'line-index.json' };
      await writeFile(join(data.outputDir, artifacts.document), JSON.stringify(fixture.raw));
      await writeFile(join(data.outputDir, 'view.txt'), fixture.lines.length ? `${fixture.lines.join('\n')}\n` : '');
      await writeFile(join(data.outputDir, artifacts.index), JSON.stringify({ totalLines: fixture.lines.length, blocks: fixture.blocks }));
      if (pictureManifest) {
        const manifest = page === undefined ? pictureManifest : pictureManifest.flatMap(item => {
          const pictureIndex = fixture.pictureIndexes.get(item.pictureIndex);
          return pictureIndex === undefined ? [] : [{ ...item, pictureIndex }];
        });
        artifacts.pictures = 'picture-resources.json';
        await writeFile(join(data.outputDir, artifacts.pictures), JSON.stringify(manifest));
      }
      return {
        format,
        pageCount,
        totalLines: fixture.lines.length,
        ...(page !== undefined && { page, pageKind: 'slide' }),
        selection: data.selection ?? {},
        locationKind: format === 'xlsx' ? 'worksheet-cell' : 'structural',
        coverage: {},
        warnings,
        parserFingerprint: 'facts-test',
        serializerVersion: 'test',
        artifacts,
      };
    },
    async dispose() {},
  };
}

export function wordGraph(text) {
  const paragraph = {
    sourceId: 'p',
    kind: 'paragraph',
    storyId: 'body',
    parentId: null,
    route: 'body/paragraphs/1',
    locator: { kind: 'ooxml', part: 'word/document.xml', nodePath: [0, 0] },
    childIds: ['t'],
    attributes: {},
    representationIds: [],
    issueIds: [],
  };
  const run = {
    ...paragraph,
    sourceId: 't',
    kind: 'text',
    parentId: 'p',
    route: 'body/texts/1',
    childIds: [],
    attributes: { text, disposition: 'represented' },
    representationIds: ['r'],
  };
  return {
    schemaVersion: 'word-graph-v1',
    source: { format: 'docx', origin: 'original' },
    stories: [{ id: 'body', route: 'body', kind: 'body', rootIds: ['p'] }],
    objects: [paragraph, run],
    representations: [{ id: 'r', sourceId: 't', kind: 'text', text, status: 'ready', admission: 'accepted' }],
    issues: [],
    inventory: {},
    coverage: { responsibilityCount: 1 },
  };
}

export function wordWorker() {
  const calls = [];
  const wordReader = fixtureWordReader(input => {
    const graph = wordGraph(input.toString());
    graph.source.sha256 = hash(input);
    return graph;
  }, { calls });
  return {
    calls,
    wordReader,
    async request(op) {
      calls.push(op);
      if (op === 'health') {
        return { parseFingerprint: 'facts-word' };
      }
      throw new Error(`unexpected worker operation ${op}`);
    },
    async dispose() {},
  };
}
