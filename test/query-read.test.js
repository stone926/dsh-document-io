import assert from 'node:assert/strict';
import test from 'node:test';
import { isAbsolute, join, resolve, sep } from 'node:path';
import { writeFile } from 'node:fs/promises';
import { createReadDefinition } from '../dist/host/read-tool.js';
import { AdapterRuntime } from '../dist/host/adapter-runtime.js';
import { resolveAdapterCaps } from '../dist/config.js';
import { assertDocioRead } from '../dist/contracts.js';
import { readBaseSchema } from '../dist/contracts.js';
import { validateJsonSchemaValue } from '@deepseek-ai/dsh-tools';
import { renderView } from '../dist/presentation/view.js';
import { queryCursors } from '../dist/query/cursor.js';
import { hostHarness } from './host-document-fixture.js';
import { pdfDocumentBytes } from './pdf-native-fixture.js';

const workspace = resolve('/work');

function harness(files) {
  const version = new Map(Object.keys(files).map(path => [path, 'v1']));
  const targetFor = path => ({ targetKey: path.toLowerCase(), displayPath: path });
  const absolute = (path, cwd) => isAbsolute(path) ? resolve(path) : resolve(cwd ?? workspace, path);
  const fs = {
    async resolve(path, options) {
      const full = absolute(path, options?.cwd);
      return targetFor(full);
    },
    async stat(target) {
      const content = files[target.displayPath];
      if (content !== undefined) return { type: 'file', size: Buffer.byteLength(content), version: version.get(target.displayPath) };
      const prefix = target.displayPath.replace(/[\\/]+$/u, '') + sep;
      if (Object.keys(files).some(file => file.startsWith(prefix))) return { type: 'directory', version: 'dir' };
      return undefined;
    },
    async readText(target) { return files[target.displayPath]; },
    async readByteRange(target, { offset, length }) {
      return Buffer.from(files[target.displayPath]).subarray(offset, offset + length);
    },
    processPath(target) { return target.displayPath; },
    async lstat(path, options) {
      const full = absolute(path, options?.cwd);
      if (files[full] !== undefined) return { type: 'file', version: version.get(full) };
      if (Object.keys(files).some(file => file.startsWith(full + '/'))) return { type: 'directory', version: 'dir' };
      return undefined;
    },
    async listDir(target) {
      const prefix = target.displayPath.replace(/[\\/]+$/u, '') + sep;
      const entries = new Map();
      for (const path of Object.keys(files)) {
        if (!path.startsWith(prefix)) continue;
        const rest = path.slice(prefix.length).split(/[\\/]/u);
        const name = rest[0];
        const child = join(target.displayPath, name);
        if (rest.length === 1) entries.set(name, { name, type: 'file', target: targetFor(child), version: version.get(path), size: Buffer.byteLength(files[path]) });
        else if (!entries.has(name)) entries.set(name, { name, type: 'directory', target: targetFor(child) });
      }
      return [...entries.values()].sort((a, b) => a.name < b.name ? -1 : a.name > b.name ? 1 : 0);
    },
  };
  const ctx = { fs, get: () => undefined, emit: () => {} };
  const caps = resolveAdapterCaps({ readLimit: 40, readMaxBytes: 4096, documentReadBytes: 1024, maxInputBytes: 1024 * 1024 });
  const runtime = new AdapterRuntime({}, caps, assert.fail);
  const original = {
    description: 'Read text', parameters: { type: 'object', properties: {} },
    output: { schema: {}, render: () => [], presentationMeta: () => null },
    async execute() { throw new Error('native read is not used by query reads'); },
  };
  const definition = createReadDefinition(ctx, original, runtime, new Set());
  const agent = { session: { header: { id: 'query-read-session', cwd: workspace } }, options: {} };
  const exec = { agent, signal: new AbortController().signal, callId: 'call-1' };
  return {
    async call(args) {
      const raw = await definition.execute(args, exec);
      const branch = raw?.kind === 'docio-view'
        ? readBaseSchema.oneOf.find(item => item.properties.kind.const === 'docio-view')
        : readBaseSchema.oneOf.find(item => item.properties.kind.const === raw?.kind);
      const errors = branch ? validateJsonSchemaValue(branch, raw) : ['no branch'];
      if (errors.length) throw new Error('schema: ' + errors.slice(0, 8).join(' | '));
      const value = assertDocioRead(raw);
      return { value, text: renderView(value) };
    },
    setFile(path, content) {
      files[path] = content;
      version.set(path, 'v' + (Number(version.get(path)?.slice(1) ?? 1) + 1));
    },
    definition,
  };
}

const files = {
  [join(workspace, 'a.txt')]: 'alpha\nBeta\ngamma\nbeta delta\n',
  [join(workspace, 'b.txt')]: 'one\ntwo\nthree\n',
  [join(workspace, 'raw.txt')]: 'Machine learn\u00AD\ning\n',
  [join(workspace, 'wide.txt')]: '\uFF32\uFF25\uFF36\uFF25\uFF2E\uFF35\uFF25\n',
};

function lines(value) { return value.lines.map(line => line.text); }
function groups(value) { return value.groups.map(group => [group.file_path.split(/[\\/]/u).at(-1), group.query]); }

test('single text query returns one grouped view with local line numbers', async () => {
  const h = harness({ ...files });
  const { value, text } = await h.call({ query: 'a.txt | lines 2-3' });
  assert.equal(value.kind, 'docio-view');
  assert.deepEqual(lines(value), ['Beta', 'gamma']);
  assert.equal(value.window.next, null);
  assert.equal(value.window.stop, 'end');
  assert.deepEqual(value.lines.map(line => line.number), [2, 3]);
  assert.match(text, /<path>/);
  assert.match(text, /2: Beta/);
  assert.match(text, /3: gamma/);
});

test('top-level sources and branches stay in query order', async () => {
  const h = harness({ ...files });
  const { value } = await h.call({ query: 'a.txt | lines 1; b.txt | lines 1' });
  assert.equal(value.groups.length, 2);
  assert.deepEqual(lines(value), ['alpha', 'one']);
  assert.deepEqual(value.lines.map(line => line.group), [0, 1]);
  assert.deepEqual(value.groups.map(group => group.query), ['lines 1', 'lines 1']);
  assert.equal(value.source, undefined);
});

test('a right grouping applies per input and keeps branch order', async () => {
  const h = harness({ ...files });
  const { value } = await h.call({ query: 'a.txt b.txt | (lines 1; lines 2)' });
  assert.deepEqual(lines(value), ['alpha', 'Beta', 'one', 'two']);
  assert.deepEqual(value.groups.map(group => group.query), ['lines 1', 'lines 2', 'lines 1', 'lines 2']);
});

test('glob expansion is sorted and deduplicated within a source list', async () => {
  const h = harness({ ...files });
  const { value } = await h.call({ query: '*.txt | lines 1' });
  assert.ok(value.groups.length >= 4);
  assert.deepEqual(value.groups.slice(0, 2).map(group => group.file_path.split(/[\\/]/u).at(-1)), ['a.txt', 'b.txt']);
  const duplicate = harness({ ...files });
  const single = await duplicate.call({ query: 'a.txt a.txt a.txt | lines 1' });
  assert.equal(single.value.groups.length, 1);
  const explicit = harness({ ...files });
  const arms = await explicit.call({ query: 'a.txt | (lines 1; lines 1)' });
  assert.equal(arms.value.groups.length, 2);
});

test('search modes honour -F, -i and case sensitivity', async () => {
  const h = harness({ ...files });
  const caseSensitive = await h.call({ query: "a.txt | rg '^Beta$'" });
  assert.deepEqual(lines(caseSensitive.value), ['Beta']);
  assert.equal(caseSensitive.value.mode, 'regex');
  assert.equal(caseSensitive.value.find.regex, '^Beta$');

  const insensitive = await h.call({ query: 'a.txt | rg -i beta' });
  assert.deepEqual(lines(insensitive.value), ['Beta', 'beta delta']);

  const literal = await h.call({ query: 'a.txt | rg -F Beta' });
  assert.deepEqual(lines(literal.value), ['Beta']);
  assert.equal(literal.value.mode, 'literal');

  const literalInsensitive = await h.call({ query: 'a.txt | rg -Fi beta' });
  assert.deepEqual(lines(literalInsensitive.value), ['Beta', 'beta delta']);
  assert.equal(literalInsensitive.value.find.ignoreCase, undefined);

  const literalUpper = await h.call({ query: 'a.txt | rg -F BETA' });
  assert.equal(lines(literalUpper.value).length, 0);
  assert.equal(literalUpper.value.window.next, null);
});

test('--raw disables normalization and layout joins', async () => {
  const h = harness({ ...files });
  const enhancedWide = await h.call({ query: 'wide.txt | rg -i revenue' });
  assert.deepEqual(lines(enhancedWide.value), ['\uFF32\uFF25\uFF36\uFF25\uFF2E\uFF35\uFF25']);
  const rawWide = await h.call({ query: 'wide.txt | rg -i --raw revenue' });
  assert.equal(lines(rawWide.value).length, 0);

  const joined = await h.call({ query: "raw.txt | rg -Fi 'Machine learning'" });
  assert.ok(lines(joined.value).length > 0);
  const rawJoined = await h.call({ query: "raw.txt | rg -Fi --raw 'Machine learning'" });
  assert.equal(lines(rawJoined.value).length, 0);
});

test('context expansion is bounded by the selected lines and preserves roles', async () => {
  const h = harness({ ...files });
  const { value } = await h.call({ query: 'a.txt | lines 2-4 | rg -Fi -C 1 beta' });
  assert.equal(value.find.before, 1);
  assert.equal(value.find.after, 1);
  assert.deepEqual(value.lines.map(line => [line.number, line.text, line.role]), [
    [2, 'Beta', 'hit'],
    [3, 'gamma', 'context'],
    [4, 'beta delta', 'hit'],
  ]);
  const asymmetric = await h.call({ query: 'a.txt | lines 1-4 | rg -Fi -A 2 -B 0 beta' });
  assert.equal(asymmetric.value.find.before, 0);
  assert.equal(asymmetric.value.find.after, 2);
});

test('outline for text finds markdown headings and lines filters anchors', async () => {
  const h = harness({
    ...files,
    [join(workspace, 'heads.txt')]: '# One\nbody\n## Two\n# Three\n',
  });
  const { value } = await h.call({ query: 'heads.txt | outline | lines 2-3' });
  assert.deepEqual(value.lines.map(line => [line.number, line.text, line.role]), [[3, '## Two', 'outline']]);
});

test('limit windows resume opaquely and replay does not consume the cursor', async () => {
  const h = harness({ ...files });
  const first = await h.call({ query: 'a.txt | lines 1-4', limit: 2 });
  assert.deepEqual(lines(first.value), ['alpha', 'Beta']);
  assert.equal(first.value.window.stop, 'limit');
  const token = first.value.window.next.resume;
  assert.equal(typeof token, 'string');
  assert.match(first.text, /Next: \{"resume":"[^"]+"\}/);
  assert.equal((first.text.match(/Next:/g) ?? []).length, 1);

  const second = await h.call({ resume: token });
  assert.deepEqual(lines(second.value), ['gamma', 'beta delta']);
  assert.equal(second.value.window.stop, 'end');
  assert.equal(second.value.window.next, null);

  // The same cursor can be replayed in parallel without being consumed.
  const replay = await h.call({ resume: token });
  assert.deepEqual(lines(replay.value), ['gamma', 'beta delta']);

  const smaller = await h.call({ resume: token, limit: 1 });
  assert.deepEqual(lines(smaller.value), ['gamma']);
  const last = await h.call({ resume: smaller.value.window.next.resume });
  assert.deepEqual(lines(last.value), ['beta delta']);
  assert.equal(last.value.window.stop, 'end');
});

test('resume validates workspace, session, expiry and source versions', async () => {
  const h = harness({ ...files });
  const first = await h.call({ query: 'a.txt | lines 1-2', limit: 1 });
  const token = first.value.window.next.resume;
  await assert.rejects(() => h.call({ resume: 'not-a-real-token' }), /resume value is unknown|Resume/i);
  await assert.rejects(() => h.call({ resume: token, query: 'a.txt' }), /either query or resume/);
  h.setFile(join(workspace, 'a.txt'), 'changed\n');
  await assert.rejects(() => h.call({ resume: token }), /source changed|Repeat the original query/i);
  queryCursors.clear();
});

test('no-match queries distinguish globbed sources from search hits', async () => {
  const h = harness({ ...files });
  await assert.rejects(() => h.call({ query: '*.pdf' }), /No files matched/);
  const search = await h.call({ query: "a.txt | rg -Fi 'does-not-exist'" });
  assert.equal(search.value.window.next, null);
  assert.equal(search.value.lines.length, 0);
  assert.match(search.text, /No matches/);
});

test('legacy arguments and invalid syntax are rejected before reading', async () => {
  const h = harness({ ...files });
  await assert.rejects(() => h.call({ file_path: 'a.txt' }), /not a declared argument/);
  await assert.rejects(() => h.call({ query: 'a.txt | pages 1 | all' }), /Invalid query/);
  await assert.rejects(() => h.call({ query: 'a.txt | lines 0' }), /Invalid query/);
  await assert.rejects(() => h.call({ query: "a.txt | rg 'unclosed" }), /Invalid query/);
  await assert.rejects(() => h.call({ query: 'a.txt', limit: 0 }), /limit must be an integer/);
  await assert.rejects(() => h.call({}), /query is required/);
});

test('ordinary text rejects selectors that only documents support as branch failures', async () => {
  const h = harness({ ...files });
  const { value } = await h.call({ query: 'a.txt | pages 1; b.txt | lines 1' });
  assert.equal(value.groups.length, 2);
  assert.equal(value.groups[0].error.code, 'INVALID_ARGS');
  assert.deepEqual(lines(value), ['one']);
  await assert.rejects(() => h.call({ query: 'a.txt | pages 1; b.txt | recalc | lines 1' }), /pages applies only to documents/);
});

test('glob page selection clips each source to its available pages', async t => {
  const h = await hostHarness(t, { prefix: 'query-glob-pages-' });
  await writeFile(join(h.directory, 'one.pdf'), pdfDocumentBytes([['Only page']]));
  await writeFile(join(h.directory, 'two.pdf'), pdfDocumentBytes([['First page'], ['Second page']]));
  const result = await h.call('read', { query: '*.pdf | pages 1-4' });
  assert.equal(result.isError, false, JSON.stringify(result.error));
  assert.equal(result.value.groups.length, 3);
  assert.equal(result.value.groups.some(group => group.error), false);
  assert.match(result.value.lines.map(line => line.text).join('\n'), /Only page[\s\S]*First page[\s\S]*Second page/);
  assert.equal(result.value.source, undefined);
  assert.match(result.value.path, /one\.pdf.*two\.pdf/);
  assert.doesNotMatch(result.content[0].text, /\(Error: /);
});

test('a page range starting past the document still fails', async t => {
  const h = await hostHarness(t, { prefix: 'query-page-range-' });
  await writeFile(join(h.directory, 'three.pdf'), pdfDocumentBytes([['Page one'], ['Page two'], ['Page three']]));
  const clipped = await h.call('read', { query: 'three.pdf | pages 2-9' });
  assert.equal(clipped.isError, false, JSON.stringify(clipped.error));
  assert.match(clipped.value.lines.map(line => line.text).join('\n'), /Page two[\s\S]*Page three/);
  const failed = await h.call('read', { query: 'three.pdf | pages 4-' });
  assert.equal(failed.isError, true);
  assert.match(failed.error.message, /Page must be from 1 to 3/);
});

test('glob page selection keeps a successful source when another match starts past its pages', async t => {
  const h = await hostHarness(t, { prefix: 'query-glob-outside-' });
  await writeFile(join(h.directory, 'two.pdf'), pdfDocumentBytes([['First page'], ['Second page']]));
  await writeFile(join(h.directory, 'three.pdf'), pdfDocumentBytes([['Page one'], ['Page two'], ['Page three']]));
  const result = await h.call('read', { query: '*.pdf | pages 3' });
  assert.equal(result.isError, false, JSON.stringify(result.error));
  assert.equal(result.value.groups.length, 2);
  const failed = result.value.groups.find(group => group.error);
  assert.equal(failed.error.code, 'DOCUMENT_PAGE_OUT_OF_RANGE');
  const succeeded = result.value.groups.filter(group => !group.error);
  assert.equal(succeeded.length, 1);
  assert.match(result.value.lines.map(line => line.text).join('\n'), /Page three/);
  assert.equal(result.value.source, undefined);
  assert.match(result.value.path, /three\.pdf/);
  assert.match(result.value.path, /two\.pdf/);
  assert.match(result.content[0].text, /\(Error: Page must be from 1 to 2\)/);
});

test('read filters excluded matches before creating groups and scopes exclusions to their source list', async () => {
  const h = harness({
    ...files,
    [join(workspace, 'report-a.txt')]: 'report A\n',
    [join(workspace, 'report-b.txt')]: 'report B\n',
    [join(workspace, 'report-draft.txt')]: 'draft\n',
    [join(workspace, 'note.txt')]: 'note\n',
  });
  const { value, text } = await h.call({ query: 'report-*.txt !report-draft.txt | lines 1' });
  assert.equal(value.groups.length, 2);
  assert.deepEqual(groups(value), [['report-a.txt', 'lines 1'], ['report-b.txt', 'lines 1']]);
  assert.deepEqual(lines(value), ['report A', 'report B']);
  assert.doesNotMatch(text, /draft/);

  const scoped = await h.call({ query: '(report-*.txt !report-draft.txt; report-*.txt) | lines 1' });
  assert.equal(scoped.value.groups.length, 5);
  assert.deepEqual(groups(scoped.value), [
    ['report-a.txt', 'lines 1'], ['report-b.txt', 'lines 1'],
    ['report-a.txt', 'lines 1'], ['report-b.txt', 'lines 1'], ['report-draft.txt', 'lines 1'],
  ]);

  await assert.rejects(() => h.call({ query: 'report-*.txt !report-*.txt' }), /No files matched the query expression/);
  await assert.rejects(() => h.call({ query: 'note.txt !note.txt' }), /No files matched the query/);
  await assert.rejects(() => h.call({ query: '!report-*.txt' }), /exclusion needs at least one positive path expression/i);
  await assert.rejects(() => h.call({ query: 'note.txt !' }), /Exclusion path must not be empty/i);
});

test('read supports valid-only brace literals, sequences and literal-leading-! names end to end', async () => {
  const h = harness({
    ...files,
    [join(workspace, '{file}1.txt')]: 'braced\n',
    [join(workspace, '!draft.txt')]: 'bang\n',
    [join(workspace, '!draft-keep.txt')]: 'bang keep\n',
    [join(workspace, 'draft-keep.txt')]: 'keep\n',
    [join(workspace, 'chapter-01.txt')]: 'one\n',
    [join(workspace, 'chapter-02.txt')]: 'two\n',
    [join(workspace, 'chapter-03.txt')]: 'three\n',
  });
  const unquotedBrace = await h.call({ query: '{file}1.txt' });
  assert.deepEqual(lines(unquotedBrace.value), ['braced']);
  const quotedBrace = await h.call({ query: "'{file}1.txt'" });
  assert.deepEqual(lines(quotedBrace.value), ['braced']);

  const quotedBang = await h.call({ query: "'!draft.txt'" });
  assert.deepEqual(lines(quotedBang.value), ['bang']);
  const quotedBangPattern = await h.call({ query: "'!'draft*.txt" });
  assert.deepEqual(lines(quotedBangPattern.value), ['bang keep', 'bang']);
  const excludedBang = await h.call({ query: "'!'draft*.txt !!draft.txt" });
  assert.deepEqual(lines(excludedBang.value), ['bang keep']);

  const sequence = await h.call({ query: 'chapter-{01..03}.txt | lines 1' });
  assert.deepEqual(groups(sequence.value), [
    ['chapter-01.txt', 'lines 1'], ['chapter-02.txt', 'lines 1'], ['chapter-03.txt', 'lines 1'],
  ]);
  assert.deepEqual(lines(sequence.value), ['one', 'two', 'three']);
});

test('read explains fully quoted wildcard misuse without changing successful literal quotes', async () => {
  const h = harness({
    ...files,
    [join(workspace, 'Annual Reports', 'annual.txt')]: 'annual report\n',
    [join(workspace, 'file*.txt')]: 'star name\n',
  });
  await assert.rejects(
    () => h.call({ query: "'Annual Reports/*.txt'" }),
    error => {
      assert.match(error.message, /Quoted wildcard characters are literal/u);
      assert.match(error.message, /Leave glob characters unquoted|leave glob characters unquoted|quote only literal fragments/u);
      return true;
    },
  );
  await assert.rejects(
    () => h.call({ query: "'missing-*.txt'" }),
    /Quoted wildcard characters are literal/u,
  );
  const proper = await h.call({ query: "'Annual Reports'/*.txt" });
  assert.deepEqual(lines(proper.value), ['annual report']);
  // A present literal file containing `*` wins without any diagnostic.
  const existingLiteral = await h.call({ query: "'file*.txt'" });
  assert.deepEqual(lines(existingLiteral.value), ['star name']);
});

test('read applies exclusions before page selection and reports an all-excluded query as no match', async t => {
  const h = await hostHarness(t, { prefix: 'query-read-exclude-pages-' });
  await writeFile(join(h.directory, 'one.pdf'), pdfDocumentBytes([['One first'], ['One second']]));
  await writeFile(join(h.directory, 'two.pdf'), pdfDocumentBytes([['Two first'], ['Two second']]));
  await writeFile(join(h.directory, 'draft.pdf'), pdfDocumentBytes([['Draft first'], ['Draft second']]));

  const selected = await h.call('read', { query: '*.pdf !draft.pdf | pages 2' });
  assert.equal(selected.isError, false, JSON.stringify(selected.error));
  assert.equal(selected.value.groups.length, 2);
  const body = selected.value.lines.map(line => line.text).join('\n');
  assert.match(body, /One second/);
  assert.match(body, /Two second/);
  assert.doesNotMatch(body, /Draft/);
  assert.doesNotMatch(selected.value.path, /draft\.pdf/);
  assert.doesNotMatch(selected.content[0].text, /draft\.pdf/);

  const none = await h.call('read', { query: '*.pdf !*.pdf | pages 1' });
  assert.equal(none.isError, true);
  assert.equal(none.error.info.code, 'DOCUMENT_NO_MATCHING_FILES');
  assert.match(none.error.message, /No files matched/);
  assert.doesNotMatch(none.error.message, /draft\.pdf/);
});
