import { readFile } from 'node:fs/promises';
import { writeWordBuild } from '../dist/word/word-build-output.js';
import { encodeWordGraphStore } from '../dist/word/word-graph-store.js';

const MAX_BYTES = 256 * 1024 * 1024;

export const fixtureGraphBytes = graph => encodeWordGraphStore(graph, MAX_BYTES);

export const binaryGraphBytes = graph => Buffer.from(JSON.stringify(graph));

export const FIXTURE_FINGERPRINT = 'word-unit';

export function fixtureWordReader(graphOf, { calls = [], sourceXml = () => undefined, part = () => undefined, preview } = {}) {
  return {
    calls,
    fingerprint: async () => FIXTURE_FINGERPRINT,
    async build(request) {
      calls.push('word_build');
      const graph = await graphOf(await readFile(request.source), request);
      return writeWordBuild(graph, request, MAX_BYTES);
    },
    async preview(request) {
      calls.push('word_preview');
      if (!preview) throw new Error('The fixture reader has no preview pixels.');
      return preview(request);
    },
    async parts(_source, names) {
      calls.push('word_parts');
      return names.map(name => part(name));
    },
    async sourceXml(_source, targets) {
      calls.push('word_source_xml');
      return targets.map(target => sourceXml(target));
    },
    async dispose() {},
  };
}

export function storedOnlyWordReader(fail) {
  return fixtureWordReader(() => fail('A stored Word reading must not be built again.'));
}
