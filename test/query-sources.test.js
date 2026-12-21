import test from 'node:test';
import assert from 'node:assert/strict';
import path from 'node:path';
import { mkdir, mkdtemp, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { pathToFileURL } from 'node:url';
import { Context } from '@deepseek-ai/cordis';
import { LocalFileSystem } from '@deepseek-ai/dsh-fs-local';
import {
  DEFAULT_MAX_SOURCES,
  DEFAULT_MAX_TRAVERSAL,
  QuerySourceError,
  expandPathExpressions,
} from '../dist/query/sources.js';

const WINDOWS = process.platform === 'win32';
const CWD = WINDOWS ? 'C:\\query-workspace' : '/query-workspace';
const rooted = (...parts) => path.join(CWD, ...parts);

function throwIfAborted(signal) {
  signal?.throwIfAborted();
}

/**
 * Small in-memory QueryFs. Paths are platform-native absolute paths, so the
 * same production path logic (node:path) runs against the fake tree.
 * Links can be created even where the host OS would refuse them (for example
 * file names containing `*`), and lstat is independent from listDir.
 */
function createFakeFs({ statDirectories = true, lstatDirectories = true } = {}) {
  const nodes = new Map();
  const extraEntries = new Map();
  const lstatOverrides = new Map();
  const calls = { resolve: [], stat: [], lstat: [], listDir: [] };

  const normalize = value => path.resolve(CWD, value);
  const ensureDir = value => {
    const absolute = normalize(value);
    if (!nodes.has(absolute)) nodes.set(absolute, { type: 'directory', version: `dir:${absolute}` });
    const parent = path.dirname(absolute);
    if (parent !== absolute) ensureDir(parent);
    return absolute;
  };
  const follow = (absolute, seen = new Set()) => {
    const node = nodes.get(absolute);
    if (!node) return undefined;
    if (node.type !== 'symlink') return node;
    if (seen.has(absolute)) return undefined;
    seen.add(absolute);
    return follow(node.target, seen);
  };
  const infoOf = node => {
    if (!node) return undefined;
    if (node.type === 'file') return { version: node.version, type: 'file', size: node.size ?? 1 };
    if (node.type === 'directory') return { version: node.version, type: 'directory' };
    return { version: node.version, type: 'other' };
  };

  const fs = {
    async resolve(request, opts = {}) {
      calls.resolve.push(request);
      const absolute = path.resolve(opts.cwd ?? CWD, request);
      return { displayPath: absolute, targetKey: absolute };
    },
    async stat(target, signal) {
      throwIfAborted(signal);
      calls.stat.push(target.displayPath);
      const node = follow(String(target.targetKey));
      if (!statDirectories && node?.type === 'directory') return undefined;
      return infoOf(node);
    },
    async lstat(request, opts = {}, signal) {
      throwIfAborted(signal);
      const absolute = path.resolve(opts.cwd ?? CWD, request);
      calls.lstat.push(absolute);
      const override = lstatOverrides.get(absolute);
      if (override) return override;
      const node = nodes.get(absolute);
      if (!node) return undefined;
      if (node.type === 'symlink') return { version: node.version, type: 'symlink' };
      if (!lstatDirectories && node.type === 'directory') return undefined;
      return infoOf(node);
    },
    async listDir(target, signal) {
      throwIfAborted(signal);
      calls.listDir.push(target.displayPath);
      const key = String(target.targetKey);
      const node = nodes.get(key);
      if (!node || node.type !== 'directory') {
        const error = new Error(`not a directory: ${target.displayPath}`);
        error.code = 'FS_NOT_DIRECTORY';
        throw error;
      }
      const names = new Set();
      for (const absolute of nodes.keys()) {
        if (absolute !== key && path.dirname(absolute) === key) names.add(path.basename(absolute));
      }
      const entries = [];
      for (const name of [...names].sort()) {
        const childKey = path.join(key, name);
        const followed = follow(childKey);
        const type = followed?.type === 'file' ? 'file' : followed?.type === 'directory' ? 'directory' : 'other';
        entries.push({
          name,
          type,
          target: { displayPath: path.join(target.displayPath, name), targetKey: childKey },
          ...(followed ? { version: followed.version } : {}),
          ...(type === 'file' ? { size: followed.size ?? 1 } : {}),
        });
      }
      for (const extra of extraEntries.get(key) ?? []) entries.push({ ...extra });
      entries.sort((left, right) => (left.name < right.name ? -1 : left.name > right.name ? 1 : 0));
      return entries;
    },
    processPath(target) {
      return String(target.targetKey);
    },
  };

  const addDir = value => {
    ensureDir(value);
    return fs;
  };
  const addFile = (value, { version, size = 1 } = {}) => {
    const absolute = normalize(value);
    ensureDir(path.dirname(absolute));
    nodes.set(absolute, { type: 'file', version: version ?? `v:${absolute}`, size });
    return fs;
  };
  const addSpecial = value => {
    const absolute = normalize(value);
    ensureDir(path.dirname(absolute));
    nodes.set(absolute, { type: 'special', version: `special:${absolute}` });
    return fs;
  };
  const addSymlink = (value, target, kind = 'directory') => {
    const absolute = normalize(value);
    ensureDir(path.dirname(absolute));
    nodes.set(absolute, { type: 'symlink', target: normalize(target), version: `link:${absolute}`, kind });
    return fs;
  };
  const addExtraEntry = (dir, entry) => {
    const key = normalize(dir);
    if (!extraEntries.has(key)) extraEntries.set(key, []);
    extraEntries.get(key).push(entry);
    return fs;
  };
  const setLstat = (value, info) => {
    lstatOverrides.set(normalize(value), info);
    return fs;
  };

  ensureDir(CWD);
  return { fs, nodes, calls, addDir, addFile, addSpecial, addSymlink, addExtraEntry, setLstat };
}

/** Wrap the fake FS with case-insensitive name lookup while preserving each real entry's spelling. */
function caseInsensitiveLookup(tree) {
  const canonical = absolute => [...tree.nodes.keys()].find(key => key.toLowerCase() === absolute.toLowerCase());
  return {
    ...tree.fs,
    async resolve(request, opts = {}) {
      const absolute = path.resolve(opts.cwd ?? CWD, request);
      return { displayPath: absolute, targetKey: canonical(absolute) ?? absolute };
    },
  };
}

/** Build a QueryWord from unquoted strings and `{ quoted: '...' }` fragments. */
function makeWord(...parts) {
  const fragments = [];
  let text = '';
  let raw = '';
  let cursor = 0;
  for (const part of parts) {
    const quoted = typeof part === 'object' && part !== null && 'quoted' in part;
    const value = quoted ? part.quoted : String(part);
    const spelling = quoted ? `'${value.replaceAll("'", "''")}'` : value;
    fragments.push({ text: value, quoted, raw: spelling, range: { start: cursor, end: cursor + spelling.length } });
    text += value;
    raw += spelling;
    cursor += spelling.length;
  }
  return { text, raw, fragments, range: { start: 0, end: raw.length } };
}

/** Place a word at a non-zero range, as it would appear in a longer query. */
function placeWord(word, start) {
  return {
    ...word,
    range: { start, end: start + word.raw.length },
    fragments: word.fragments.map(fragment => ({
      ...fragment,
      range: { start: fragment.range.start + start, end: fragment.range.end + start },
    })),
  };
}

/** Relative names with '/' separators, for order assertions. */
function relativeNames(sources, base = CWD) {
  return sources.map(source => path.relative(base, source.path).split(path.sep).join('/'));
}

function pathNames(sources) {
  return sources.map(source => source.path);
}

async function expand(fs, words, options = {}) {
  return expandPathExpressions(fs, words, { cwd: CWD, ...options });
}

test('literal paths resolve to display identity, target, key and version', async () => {
  const tree = createFakeFs();
  tree.addFile('docs/report.pdf', { version: 'version-1', size: 12 });
  tree.addFile(rooted('docs', 'other.docx'), { version: 'version-2', size: 34 });

  const relativeWord = makeWord('docs/report.pdf');
  const absoluteWord = makeWord(rooted('docs', 'other.docx'));
  const results = await expand(tree.fs, [relativeWord, absoluteWord]);

  assert.equal(results.length, 2);
  assert.equal(results[0].word, relativeWord);
  assert.equal(results[0].kind, 'literal');
  assert.equal(results[0].empty, false);
  assert.equal(results[0].sources.length, 1);
  const [source] = results[0].sources;
  assert.equal(source.word, relativeWord);
  assert.equal(source.path, rooted('docs', 'report.pdf'));
  assert.equal(source.canonical, rooted('docs', 'report.pdf'));
  assert.equal(source.key, rooted('docs', 'report.pdf'));
  assert.equal(source.isDocio, false);
  assert.equal(source.matchedBy, 'literal');
  assert.equal(source.version, 'version-1');
  assert.deepEqual(source.target, {
    displayPath: rooted('docs', 'report.pdf'),
    targetKey: rooted('docs', 'report.pdf'),
  });

  assert.equal(results[1].kind, 'literal');
  assert.equal(results[1].sources[0].path, rooted('docs', 'other.docx'));
  assert.equal(results[1].sources[0].version, 'version-2');
});

test('missing or non-regular literal paths report QuerySourceError with the word range', async () => {
  const tree = createFakeFs();
  tree.addDir('docs');
  tree.addSpecial('device');
  tree.addFile('plain.pdf');

  const missing = placeWord(makeWord('docs/missing.pdf'), 9);
  await assert.rejects(expand(tree.fs, [missing]), error => {
    assert.ok(error instanceof QuerySourceError);
    assert.equal(error.code, 'QUERY_SOURCE_NOT_FOUND');
    assert.deepEqual(error.range, missing.range);
    assert.match(error.message, /missing\.pdf/);
    assert.equal(error.message.endsWith('.'), false);
    return true;
  });

  const directory = placeWord(makeWord('docs'), 4);
  await assert.rejects(expand(tree.fs, [directory]), error => {
    assert.ok(error instanceof QuerySourceError);
    assert.equal(error.code, 'QUERY_SOURCE_NOT_FILE');
    assert.deepEqual(error.range, directory.range);
    assert.match(error.message, /not a regular file/i);
    assert.equal(error.message.endsWith('.'), false);
    return true;
  });
  // A directory is never expanded implicitly.
  assert.equal(tree.calls.listDir.length, 0);

  const special = makeWord('device');
  await assert.rejects(expand(tree.fs, [special]), error => {
    assert.ok(error instanceof QuerySourceError);
    assert.equal(error.code, 'QUERY_SOURCE_NOT_FILE');
    assert.deepEqual(error.range, special.range);
    return true;
  });

  // The literal directory did not become a source, but a real file still resolves.
  const results = await expand(tree.fs, [makeWord('plain.pdf')]);
  assert.deepEqual(relativeNames(results[0].sources), ['plain.pdf']);
});

test('glob segments skip dot-leading names unless the segment explicitly starts with a dot', async () => {
  const tree = createFakeFs();
  for (const name of ['plain.pdf', 'b.pdf', '.hidden.pdf', '.secret.txt']) tree.addFile(name);
  tree.addFile('.dotdir/inside.pdf');
  tree.addFile('visible/inside.pdf');

  const results = await expand(tree.fs, [
    makeWord('*.pdf'),
    makeWord('.*'),
    makeWord('.hidden*.pdf'),
    makeWord('.dotdir/*.pdf'),
    makeWord('.dotdir/**/*.pdf'),
    makeWord('*/inside.pdf'),
    makeWord('**/*.pdf'),
    makeWord('**/.dotdir/*.pdf'),
    makeWord('./*.pdf'),
  ]);

  assert.deepEqual(relativeNames(results[0].sources), ['b.pdf', 'plain.pdf']);
  assert.deepEqual(relativeNames(results[1].sources), ['.hidden.pdf', '.secret.txt']);
  assert.deepEqual(relativeNames(results[2].sources), ['.hidden.pdf']);
  assert.deepEqual(relativeNames(results[3].sources), ['.dotdir/inside.pdf']);
  assert.deepEqual(relativeNames(results[4].sources), ['.dotdir/inside.pdf']);
  assert.deepEqual(relativeNames(results[5].sources), ['visible/inside.pdf']);
  // `**` does not enter `.dotdir`, and `*.pdf` does not match dot-leading files.
  assert.deepEqual(relativeNames(results[6].sources), ['b.pdf', 'plain.pdf', 'visible/inside.pdf']);
  // A literal dot segment below `**` is explicit and may select a dot directory.
  assert.deepEqual(relativeNames(results[7].sources), ['.dotdir/inside.pdf']);
  // A `.` prefix before a glob is part of the fixed directory prefix.
  assert.deepEqual(relativeNames(results[8].sources), ['b.pdf', 'plain.pdf']);

  for (const result of results) {
    assert.equal(result.kind, 'pattern');
    assert.equal(result.empty, false);
    assert.ok(result.sources.every(source => source.matchedBy === 'pattern'));
  }

  // A literal dot directory is explicit and works as a fixed prefix.
  const literalDot = await expand(tree.fs, [makeWord('.dotdir/inside.pdf')]);
  assert.equal(literalDot[0].kind, 'literal');
  assert.deepEqual(relativeNames(literalDot[0].sources), ['.dotdir/inside.pdf']);
});

test('? matches exactly one Unicode code point', async () => {
  const tree = createFakeFs();
  for (const name of ['a😀.pdf', 'ab.pdf', 'abc.pdf', 'a😀b.pdf']) tree.addFile(name);

  const one = await expand(tree.fs, [makeWord('a?.pdf')]);
  assert.deepEqual(relativeNames(one[0].sources), ['ab.pdf', 'a😀.pdf']);

  const two = await expand(tree.fs, [makeWord('a??.pdf')]);
  assert.deepEqual(relativeNames(two[0].sources), ['abc.pdf', 'a😀b.pdf']);
});

test('matches sort by Unicode code point order rather than UTF-16 code units', async () => {
  const tree = createFakeFs();
  for (const name of ['B.pdf', 'a.pdf', 'z.pdf', '\uE000.pdf', '😀.pdf']) tree.addFile(name);

  const results = await expand(tree.fs, [makeWord('*.pdf')]);
  assert.deepEqual(relativeNames(results[0].sources), ['B.pdf', 'a.pdf', 'z.pdf', '\uE000.pdf', '😀.pdf']);
});

test('** matches zero or more directory levels and trailing ** lists files recursively', async () => {
  const tree = createFakeFs();
  for (const name of [
    'reports/a.pdf', 'reports/z.pdf', 'reports/deep/b.pdf', 'reports/deep/more/c.pdf',
    'reports/deep/note.txt', 'other.pdf',
  ]) tree.addFile(name);

  const results = await expand(tree.fs, [
    makeWord('reports/**/*.pdf'),
    makeWord('reports/**'),
    makeWord('**/*.pdf'),
    makeWord(rooted('reports', '**', '*.pdf')),
    makeWord('**/b.pdf'),
  ]);

  assert.deepEqual(relativeNames(results[0].sources), [
    'reports/a.pdf', 'reports/deep/b.pdf', 'reports/deep/more/c.pdf', 'reports/z.pdf',
  ]);
  assert.deepEqual(relativeNames(results[1].sources), [
    'reports/a.pdf', 'reports/deep/b.pdf', 'reports/deep/more/c.pdf', 'reports/deep/note.txt', 'reports/z.pdf',
  ]);
  assert.deepEqual(relativeNames(results[2].sources), [
    'other.pdf', 'reports/a.pdf', 'reports/deep/b.pdf', 'reports/deep/more/c.pdf', 'reports/z.pdf',
  ]);
  // Absolute patterns walk from their root/prefix exactly like relative ones.
  assert.deepEqual(relativeNames(results[3].sources), relativeNames(results[0].sources));
  // A literal segment after `**` is matched by exact name at every depth.
  assert.deepEqual(relativeNames(results[4].sources), ['reports/deep/b.pdf']);
  assert.equal(results[0].sources[0].version, `v:${rooted('reports', 'a.pdf')}`);
  // Directory entries are traversed, never returned as sources.
  assert.ok(results.every(result => result.sources.every(source => source.key !== rooted('reports'))));
  assert.ok(results.every(result => result.sources.every(source => source.key !== rooted('reports', 'deep'))));
});

test('recursive traversal skips directory links and stops on ancestor target keys', async () => {
  const tree = createFakeFs();
  tree.addFile('work/root.pdf');
  tree.addFile('work/sub/inner.pdf');
  tree.addFile('outside/secret.pdf');
  tree.addSymlink('work/linked-root', rooted('outside'), 'directory');
  tree.addSymlink('work/sub/linked-sub', rooted('outside'), 'directory');

  // A directory whose target identity points back at its own parent: following
  // it without a visited set would recurse forever.
  const sub = rooted('work', 'sub');
  tree.addExtraEntry('work/sub', {
    name: 'loop',
    type: 'directory',
    target: { displayPath: rooted('work', 'sub', 'loop'), targetKey: sub },
    version: 'loop-version',
  });
  tree.setLstat(rooted('work', 'sub', 'loop'), { version: 'loop-version', type: 'directory' });

  const results = await expand(tree.fs, [makeWord('work/**/*.pdf')]);
  assert.equal(results[0].kind, 'pattern');
  assert.deepEqual(relativeNames(results[0].sources, rooted('work')), ['root.pdf', 'sub/inner.pdf']);

  // The link entries were inspected with lstat and never listed or descended.
  assert.ok(tree.calls.lstat.includes(rooted('work', 'linked-root')));
  assert.ok(tree.calls.lstat.includes(rooted('work', 'sub', 'linked-sub')));
  assert.ok(!tree.calls.listDir.includes(rooted('work', 'linked-root')));
  assert.ok(!tree.calls.listDir.includes(rooted('work', 'sub', 'linked-sub')));
  assert.ok(!tree.calls.listDir.includes(rooted('outside')));
  // The loop entry is skipped by target identity before its directory is listed again.
  assert.equal(tree.calls.listDir.filter(dir => dir === sub).length, 1);
  assert.ok(!results[0].sources.some(source => source.path.includes('outside')));
  assert.ok(!results[0].sources.some(source => source.path.includes('loop')));
});

test('brace alternatives expand in enumeration order across multiple groups', async () => {
  const tree = createFakeFs();
  for (const name of ['foo.docx', 'bar.docx', 'baz.docx']) tree.addFile(name);
  for (const name of ['b2.pdf', 'b1.pdf', 'a2.pdf', 'a1.pdf']) tree.addFile(name);

  const results = await expand(tree.fs, [
    makeWord('{foo,bar,baz}.docx'),
    makeWord('{b,a}{2,1}.pdf'),
  ]);

  assert.deepEqual(relativeNames(results[0].sources), ['foo.docx', 'bar.docx', 'baz.docx']);
  assert.deepEqual(relativeNames(results[1].sources), ['b2.pdf', 'b1.pdf', 'a2.pdf', 'a1.pdf']);
  assert.equal(results[0].kind, 'pattern');
  assert.equal(results[0].empty, false);
  assert.ok(results[0].sources.every(source => source.matchedBy === 'pattern'));
});

test('*.{pdf,docx} enumerates brace alternatives before sorting each match set', async () => {
  const tree = createFakeFs();
  for (const name of ['b.pdf', 'a.pdf', 'B.pdf', 'z.docx', 'm.docx']) tree.addFile(name);

  const results = await expand(tree.fs, [makeWord('*.{pdf,docx}')]);
  assert.deepEqual(relativeNames(results[0].sources), [
    'B.pdf', 'a.pdf', 'b.pdf', 'm.docx', 'z.docx',
  ]);
});

test('brace alternatives may span path segments and contain wildcards', async () => {
  const tree = createFakeFs();
  for (const name of ['reports/a.pdf', 'other/b.pdf', 'reports/c.docx', 'alpha1.pdf', 'alpha2.pdf', 'beta1.pdf']) {
    tree.addFile(name);
  }

  const results = await expand(tree.fs, [
    makeWord('{reports/a,other/b}.pdf'),
    makeWord('{reports,other}/**/*.pdf'),
    makeWord('{alpha,beta}?.pdf'),
    makeWord('{reports/**,other/**}'),
    makeWord('{reports,other/b.pdf}'),
  ]);

  // Enumeration order wins over the code-point sort of the expanded paths.
  assert.deepEqual(relativeNames(results[0].sources), ['reports/a.pdf', 'other/b.pdf']);
  assert.deepEqual(relativeNames(results[1].sources), ['reports/a.pdf', 'other/b.pdf']);
  // Wildcards stay active inside each brace alternative and each alternative sorts separately.
  assert.deepEqual(relativeNames(results[2].sources), ['alpha1.pdf', 'alpha2.pdf', 'beta1.pdf']);
  // A brace alternative may itself contain a recursive glob.
  assert.deepEqual(relativeNames(results[3].sources), ['reports/a.pdf', 'reports/c.docx', 'other/b.pdf']);
  // A brace-written directory is skipped (patterns match files only), not treated as an error.
  assert.equal(results[4].empty, false);
  assert.deepEqual(relativeNames(results[4].sources), ['other/b.pdf']);
});

test('quoted wildcard and brace characters are literal path characters', async () => {
  const tree = createFakeFs();
  for (const name of [
    'star*.pdf', 'starX.pdf', '{a,b}.pdf', 'a.pdf', 'b.pdf', 'prefix*.pdf',
    'a?.pdf', 'ab.pdf', 'lit**x.pdf', 'a**b.pdf', '{}', '**',
  ]) tree.addFile(name);

  const results = await expand(tree.fs, [
    makeWord({ quoted: 'star*.pdf' }),
    makeWord('star*.pdf'),
    makeWord({ quoted: '{a,b}.pdf' }),
    makeWord('{a,b}.pdf'),
    makeWord('prefix', { quoted: '*.pdf' }),
    makeWord('a', { quoted: '?' }, '.pdf'),
    makeWord({ quoted: 'lit**x.pdf' }),
    makeWord({ quoted: 'a**b.pdf' }),
    makeWord({ quoted: '{}' }),
    makeWord({ quoted: '**' }),
  ]);

  // A whole quoted word is a literal path, even when it spells glob syntax.
  assert.equal(results[0].kind, 'literal');
  assert.deepEqual(relativeNames(results[0].sources), ['star*.pdf']);
  assert.equal(results[0].sources[0].matchedBy, 'literal');

  // The same spelling unquoted is a pattern and also matches the literal `*` name.
  assert.equal(results[1].kind, 'pattern');
  assert.deepEqual(relativeNames(results[1].sources), ['star*.pdf', 'starX.pdf']);

  assert.equal(results[2].kind, 'literal');
  assert.deepEqual(relativeNames(results[2].sources), ['{a,b}.pdf']);

  // Unquoted braces enumerate instead of naming the literal brace file.
  assert.equal(results[3].kind, 'pattern');
  assert.deepEqual(relativeNames(results[3].sources), ['a.pdf', 'b.pdf']);

  // Quoting only a fragment keeps the rest of the word literal.
  assert.equal(results[4].kind, 'literal');
  assert.deepEqual(relativeNames(results[4].sources), ['prefix*.pdf']);
  assert.equal(results[5].kind, 'literal');
  assert.deepEqual(relativeNames(results[5].sources), ['a?.pdf']);
  assert.equal(results[6].kind, 'literal');
  assert.deepEqual(relativeNames(results[6].sources), ['lit**x.pdf']);
  assert.equal(results[7].kind, 'literal');
  assert.deepEqual(relativeNames(results[7].sources), ['a**b.pdf']);
  assert.equal(results[8].kind, 'literal');
  assert.deepEqual(relativeNames(results[8].sources), ['{}']);
  assert.equal(results[9].kind, 'literal');
  assert.deepEqual(relativeNames(results[9].sources), ['**']);
});

test('quoted names keep spaces, quotes, semicolons, pipes and parentheses as one path', async () => {
  const tree = createFakeFs();
  for (const name of [
    'Annual Reports/Q 1.pdf', 'Annual Reports/Q 2.pdf', 'Annual Reports/appendix.pdf',
    'a;b.pdf', "O'Brien (final).docx", 'a|b.pdf', 'x(y).pdf',
  ]) tree.addFile(name);

  const results = await expand(tree.fs, [
    makeWord({ quoted: 'Annual Reports' }, '/*.pdf'),
    makeWord({ quoted: 'a;b.pdf' }),
    makeWord({ quoted: "O'Brien (final).docx" }),
    makeWord({ quoted: 'a|b.pdf' }),
    makeWord({ quoted: 'x(y).pdf' }),
    makeWord({ quoted: 'Annual Reports' }, '/Q ?.pdf'),
  ]);

  assert.equal(results[0].kind, 'pattern');
  assert.deepEqual(relativeNames(results[0].sources), [
    'Annual Reports/Q 1.pdf', 'Annual Reports/Q 2.pdf', 'Annual Reports/appendix.pdf',
  ]);
  assert.deepEqual(relativeNames(results[1].sources), ['a;b.pdf']);
  assert.deepEqual(relativeNames(results[2].sources), ["O'Brien (final).docx"]);
  assert.deepEqual(relativeNames(results[3].sources), ['a|b.pdf']);
  assert.deepEqual(relativeNames(results[4].sources), ['x(y).pdf']);
  assert.deepEqual(relativeNames(results[5].sources), ['Annual Reports/Q 1.pdf', 'Annual Reports/Q 2.pdf']);

  for (const result of results.slice(1, 5)) {
    assert.equal(result.kind, 'literal');
    assert.equal(result.sources[0].matchedBy, 'literal');
  }
});

test('file:// URIs convert to local paths for literal, glob and brace forms', async () => {
  const tree = createFakeFs();
  for (const name of ['reports/a.pdf', 'reports/b.pdf', 'reports/Q 1.pdf', 'reports/other.txt']) tree.addFile(name);

  const literalUri = pathToFileURL(rooted('reports', 'Q 1.pdf')).href;
  assert.equal(literalUri.includes('%20'), true);
  const globUri = pathToFileURL(rooted('reports')).href + '/*.pdf';
  const braceUri = pathToFileURL(rooted('reports')).href + '/{b,a}.pdf';

  const results = await expand(tree.fs, [
    makeWord(literalUri),
    makeWord(globUri),
    makeWord(braceUri),
    makeWord(pathToFileURL(rooted('reports')).href + '/?.pdf'),
  ]);

  assert.equal(results[0].kind, 'literal');
  assert.deepEqual(relativeNames(results[0].sources), ['reports/Q 1.pdf']);
  assert.equal(results[0].sources[0].path, rooted('reports', 'Q 1.pdf'));
  assert.equal(results[0].sources[0].matchedBy, 'literal');

  assert.equal(results[1].kind, 'pattern');
  assert.deepEqual(relativeNames(results[1].sources), ['reports/Q 1.pdf', 'reports/a.pdf', 'reports/b.pdf']);

  // Brace enumeration order survives URI conversion.
  assert.equal(results[2].kind, 'pattern');
  assert.deepEqual(relativeNames(results[2].sources), ['reports/b.pdf', 'reports/a.pdf']);

  // An unquoted `?` inside a file URI is a one-code-point glob, not a URL query.
  assert.deepEqual(relativeNames(results[3].sources), ['reports/a.pdf', 'reports/b.pdf']);
  assert.ok(results[1].sources.every(source => source.isDocio === false));
});

test('invalid file:// URIs raise QuerySourceError without host traversal', async () => {
  const tree = createFakeFs();
  const word = placeWord(makeWord('file:///C:/query-workspace/bad%zz.pdf'), 6);
  await assert.rejects(expand(tree.fs, [word]), error => {
    assert.ok(error instanceof QuerySourceError);
    assert.equal(error.code, 'QUERY_SOURCE_INVALID_URI');
    assert.deepEqual(error.range, word.range);
    assert.match(error.message, /file URI/i);
    assert.equal(error.message.endsWith('.'), false);
    return true;
  });
  assert.equal(tree.calls.resolve.length, 0);
  assert.equal(tree.calls.listDir.length, 0);
});

test('docio:// URIs canonicalize without touching the host filesystem', async () => {
  const tree = createFakeFs();
  const words = [
    makeWord('docio://deck.pptx'),
    makeWord('docio://deck.pptx/versions/2/slides/3'),
    makeWord('docio://deck.pptx/all/recalculated/reading.txt'),
    makeWord('docio://deck.pptx/versions/2/slides/34/tables/1'),
    makeWord('docio://deck.pptx/embedded/a.pptx/embedded/b.pptx'),
  ];
  const results = await expand(tree.fs, words, { maxEmbeddedDepth: 2 });

  const expected = [
    'docio://deck.pptx',
    'docio://deck.pptx/versions/2/slides/3/reading.txt',
    'docio://deck.pptx/recalculated/all/reading.txt',
    'docio://deck.pptx/versions/2/slides/34/tables/1/reading.txt',
    'docio://deck.pptx/embedded/a.pptx/embedded/b.pptx',
  ];
  for (const [index, result] of results.entries()) {
    assert.equal(result.word, words[index]);
    assert.equal(result.kind, 'docio');
    assert.equal(result.empty, false);
    assert.equal(result.sources.length, 1);
    const [source] = result.sources;
    assert.equal(source.path, expected[index]);
    assert.equal(source.canonical, expected[index]);
    assert.equal(source.key, expected[index]);
    assert.equal(source.isDocio, true);
    assert.equal(source.matchedBy, 'literal');
    assert.equal(source.target, undefined);
    assert.equal(source.version, undefined);
  }
  assert.deepEqual(tree.calls, { resolve: [], stat: [], lstat: [], listDir: [] });
});

test('invalid docio:// URIs and excessive embedded depth raise QuerySourceError', async () => {
  const tree = createFakeFs();
  const cases = [
    ['docio://', {}],
    ['docio://deck.pptx/not-a-route', {}],
    ['docio://deck.pptx/versions/0/reading.txt', {}],
    ['docio://deck.pptx/embedded/a.pptx/embedded/b.pptx', { maxEmbeddedDepth: 1 }],
  ];
  for (const [uri, options] of cases) {
    const word = placeWord(makeWord(uri), 5);
    await assert.rejects(expand(tree.fs, [word], options), error => {
      assert.ok(error instanceof QuerySourceError);
      assert.equal(error.code, 'QUERY_SOURCE_INVALID_URI');
      assert.deepEqual(error.range, word.range);
      assert.ok(error.message.length > 0);
      return true;
    });
  }
  assert.deepEqual(tree.calls, { resolve: [], stat: [], lstat: [], listDir: [] });
});

test('duplicate bindings are removed within one expression, keeping the first occurrence', async () => {
  const tree = createFakeFs();
  for (const name of ['a.pdf', 'b.pdf', 'reports/a.pdf', 'reports/b.pdf']) tree.addFile(name);

  const results = await expand(tree.fs, [
    makeWord('{a.pdf,*.pdf}'),
    makeWord('{b.pdf,*.pdf}'),
    makeWord('{*.pdf,a.pdf}'),
    makeWord('{a.pdf,./a.pdf}'),
    makeWord('**/**/*.pdf'),
  ]);

  assert.deepEqual(relativeNames(results[0].sources), ['a.pdf', 'b.pdf']);
  // The brace-written literal keeps its position even though the glob would sort it later.
  assert.deepEqual(relativeNames(results[1].sources), ['b.pdf', 'a.pdf']);
  assert.deepEqual(relativeNames(results[2].sources), ['a.pdf', 'b.pdf']);
  // Two spellings that resolve to the same host targetKey deduplicate too.
  assert.equal(results[3].sources.length, 1);
  assert.deepEqual(relativeNames(results[3].sources), ['a.pdf']);
  // Overlapping `**` splits reach the same files several times but list each once.
  assert.deepEqual(relativeNames(results[4].sources), [
    'a.pdf', 'b.pdf', 'reports/a.pdf', 'reports/b.pdf',
  ]);
  assert.equal(new Set(results[4].sources.map(source => source.key)).size, results[4].sources.length);
});

test('pattern expressions with no matches return empty results instead of throwing', async () => {
  const tree = createFakeFs();
  tree.addFile('docs/readme.txt');
  tree.addFile('docs/a.pdf');

  const words = [
    makeWord('*.docx'),
    makeWord('missing/**/*.pdf'),
    makeWord('{nope1,nope2}.pdf'),
    makeWord('docs/*.docx'),
    makeWord('nope/**'),
    makeWord('docs/a.pdf/*.pdf'),
  ];
  const results = await expand(tree.fs, words);
  for (const [index, result] of results.entries()) {
    assert.equal(result.word, words[index]);
    assert.equal(result.kind, 'pattern');
    assert.equal(result.empty, true);
    assert.deepEqual(result.sources, []);
  }

  const literal = await expand(tree.fs, [makeWord('docs/readme.txt')]);
  assert.equal(literal[0].kind, 'literal');
  assert.equal(literal[0].empty, false);
  assert.deepEqual(relativeNames(literal[0].sources), ['docs/readme.txt']);
});

test('trailing patterns match files only and literal segments below globs match exact names', async () => {
  const tree = createFakeFs();
  for (const name of ['reports/a.pdf', 'reports/folder/b.pdf', 'reports/folder/data.txt']) tree.addFile(name);

  const results = await expand(tree.fs, [
    makeWord('reports/*'),
    makeWord('reports/**'),
    makeWord('reports/*/b.pdf'),
    makeWord('reports/*/missing.pdf'),
  ]);

  assert.deepEqual(relativeNames(results[0].sources), ['reports/a.pdf']);
  assert.deepEqual(relativeNames(results[1].sources), [
    'reports/a.pdf', 'reports/folder/b.pdf', 'reports/folder/data.txt',
  ]);
  assert.deepEqual(relativeNames(results[2].sources), ['reports/folder/b.pdf']);
  assert.equal(results[3].empty, true);
  assert.deepEqual(results[3].sources, []);
});

test('glob bases fall back to listDir when stat does not report directories', async () => {
  const tree = createFakeFs({ statDirectories: false });
  tree.addFile('a.pdf');
  tree.addFile('reports/b.pdf');
  tree.addFile('reports/deep/c.pdf');

  const results = await expand(tree.fs, [
    makeWord('*.pdf'),
    makeWord('reports/*.pdf'),
    makeWord('reports/**/*.pdf'),
  ]);
  assert.deepEqual(relativeNames(results[0].sources), ['a.pdf']);
  assert.deepEqual(relativeNames(results[1].sources), ['reports/b.pdf']);
  assert.deepEqual(relativeNames(results[2].sources), ['reports/b.pdf', 'reports/deep/c.pdf']);
});

test('recursive traversal falls back to listDir entry types when lstat omits directory metadata', async () => {
  const tree = createFakeFs({ lstatDirectories: false });
  tree.addFile('reports/a.pdf');
  tree.addFile('reports/deep/b.pdf');
  // Loop detection is independent of lstat: this target points at its parent.
  tree.addExtraEntry('reports', {
    name: 'loop',
    type: 'directory',
    target: { displayPath: rooted('reports', 'loop'), targetKey: rooted('reports') },
  });

  const results = await expand(tree.fs, [makeWord('reports/**/*.pdf')]);
  assert.deepEqual(relativeNames(results[0].sources), ['reports/a.pdf', 'reports/deep/b.pdf']);
  assert.ok(tree.calls.lstat.includes(rooted('reports', 'deep')));
  assert.equal(tree.calls.listDir.filter(dir => dir === rooted('reports', 'deep')).length, 1);
});

test('malformed brace expressions raise QuerySourceError', async () => {
  const tree = createFakeFs();
  for (const raw of [
    '{}', '{a,}.pdf', '{,a}.pdf', '{a,,b}.pdf', '{{a,b}}.pdf', '{a,b.pdf', 'a}b.pdf', 'a{b.pdf',
  ]) {
    const word = placeWord(makeWord(raw), 3);
    await assert.rejects(expand(tree.fs, [word]), error => {
      assert.ok(error instanceof QuerySourceError, raw);
      assert.equal(error.code, 'QUERY_SOURCE_INVALID_PATTERN', raw);
      assert.deepEqual(error.range, word.range, raw);
      return true;
    });
  }
  // Rejected before any host access.
  assert.equal(tree.calls.resolve.length, 0);
});

test('"**" must occupy a whole path segment', async () => {
  const tree = createFakeFs();
  for (const raw of ['a**b.pdf', '***', '**a.pdf', 'a**', 'x/***/y.pdf', 'x/a**b/y.pdf']) {
    const word = placeWord(makeWord(raw), 11);
    await assert.rejects(expand(tree.fs, [word]), error => {
      assert.ok(error instanceof QuerySourceError, raw);
      assert.equal(error.code, 'QUERY_SOURCE_INVALID_PATTERN', raw);
      assert.deepEqual(error.range, word.range, raw);
      assert.match(error.message, /\*\*/, raw);
      return true;
    });
  }
  assert.equal(tree.calls.listDir.length, 0);
});

test('maxSources and maxTraversal limits report actionable QuerySourceError', async () => {
  assert.equal(DEFAULT_MAX_SOURCES, 1000);
  assert.equal(DEFAULT_MAX_TRAVERSAL, 20000);

  const tree = createFakeFs();
  for (const name of ['a.pdf', 'b.pdf', 'c.pdf']) tree.addFile(name);

  const atLimit = await expand(tree.fs, [makeWord('*.pdf')], { maxSources: 3 });
  assert.equal(atLimit[0].sources.length, 3);

  const word = placeWord(makeWord('*.pdf'), 13);
  await assert.rejects(expand(tree.fs, [word], { maxSources: 2 }), error => {
    assert.ok(error instanceof QuerySourceError);
    assert.equal(error.code, 'QUERY_TOO_MANY_SOURCES');
    assert.deepEqual(error.range, word.range);
    assert.match(error.message, /narrow the expression/i);
    assert.match(error.message, /2/);
    return true;
  });

  // The source budget is shared by all path words in the call.
  await assert.rejects(
    expand(tree.fs, [makeWord('a.pdf'), makeWord('b.pdf')], { maxSources: 1 }),
    { code: 'QUERY_TOO_MANY_SOURCES' },
  );

  // The traversal budget counts listed entries even when nothing matches.
  await assert.rejects(expand(tree.fs, [makeWord('*.docx')], { maxTraversal: 2 }), error => {
    assert.ok(error instanceof QuerySourceError);
    assert.equal(error.code, 'QUERY_TRAVERSAL_LIMIT');
    assert.match(error.message, /narrow the expression/i);
    assert.match(error.message, /2/);
    return true;
  });
  const traversalLimit = await expand(tree.fs, [makeWord('*.docx')], { maxTraversal: 3 });
  assert.equal(traversalLimit[0].empty, true);

  // Brace enumeration is capped before any host lookup.
  const wide = placeWord(makeWord('{a,b}'.repeat(13)), 17);
  await assert.rejects(expand(tree.fs, [wide]), error => {
    assert.ok(error instanceof QuerySourceError);
    assert.equal(error.code, 'QUERY_TOO_MANY_SOURCES');
    assert.deepEqual(error.range, wide.range);
    assert.match(error.message, /narrow the expression/i);
    return true;
  });
});

test('results keep path-word order and words stay independent for caller-level dedupe', async () => {
  const tree = createFakeFs();
  for (const name of ['b.pdf', 'a.pdf', 'dir1/dup.pdf', 'dir2/dup.pdf']) tree.addFile(name);

  const words = [makeWord('b.pdf'), makeWord('a.pdf'), makeWord('*.pdf')];
  const results = await expand(tree.fs, words);
  assert.equal(results.length, 3);
  for (const [index, result] of results.entries()) assert.equal(result.word, words[index]);
  assert.deepEqual(relativeNames(results[0].sources), ['b.pdf']);
  assert.deepEqual(relativeNames(results[1].sources), ['a.pdf']);
  assert.deepEqual(relativeNames(results[2].sources), ['a.pdf', 'b.pdf']);

  // Same basename in different directories stays distinct: the key is the host target.
  const duplicates = await expand(tree.fs, [makeWord('dir1/dup.pdf'), makeWord('dir2/dup.pdf')]);
  assert.notEqual(duplicates[0].sources[0].key, duplicates[1].sources[0].key);
  assert.deepEqual(relativeNames(duplicates[0].sources), ['dir1/dup.pdf']);
  assert.deepEqual(relativeNames(duplicates[1].sources), ['dir2/dup.pdf']);

  // Two words may name the same target; each expression reports it, and the
  // caller deduplicates across a shared source list by `key`.
  const repeated = await expand(tree.fs, [makeWord('a.pdf'), makeWord('*.pdf')]);
  assert.equal(repeated[0].sources[0].key, repeated[1].sources[0].key);
  assert.deepEqual(await expand(tree.fs, []), []);
});

test('an aborted signal stops expansion before any host access', async () => {
  const tree = createFakeFs();
  tree.addFile('a.pdf');
  const controller = new AbortController();
  controller.abort();
  await assert.rejects(
    expand(tree.fs, [makeWord('a.pdf')], { signal: controller.signal }),
    error => error?.name === 'AbortError',
  );
  assert.deepEqual(tree.calls, { resolve: [], stat: [], lstat: [], listDir: [] });
});

test('expands against a real LocalFileSystem provider', async t => {
  const root = await mkdtemp(path.join(tmpdir(), 'docio-query-sources-'));
  const host = new Context();
  t.after(async () => {
    await host.fiber.dispose();
    await rm(root, { recursive: true, force: true, maxRetries: 3 });
  });
  const fs = new LocalFileSystem(host, LocalFileSystem.Config({ cwd: root }));
  await mkdir(path.join(root, 'reports', 'deep'), { recursive: true });
  await writeFile(path.join(root, 'reports', 'a.pdf'), 'a');
  await writeFile(path.join(root, 'reports', 'deep', 'b.pdf'), 'b');
  await writeFile(path.join(root, 'reports', '.hidden.pdf'), 'h');

  const glob = await expandPathExpressions(fs, [makeWord('reports/**/*.pdf')], { cwd: root });
  assert.equal(glob[0].kind, 'pattern');
  assert.equal(glob[0].empty, false);
  assert.deepEqual(glob[0].sources.map(source => source.path), [
    path.join(root, 'reports', 'a.pdf'),
    path.join(root, 'reports', 'deep', 'b.pdf'),
  ]);
  const first = glob[0].sources[0];
  assert.equal(first.matchedBy, 'pattern');
  assert.equal(first.isDocio, false);
  assert.equal(first.key, String(first.target.targetKey));
  const info = await fs.stat(first.target);
  assert.equal(first.version, String(info.version));

  const literal = await expandPathExpressions(fs, [makeWord('reports/a.pdf')], { cwd: root });
  assert.equal(literal[0].kind, 'literal');
  assert.equal(literal[0].sources[0].path, path.join(root, 'reports', 'a.pdf'));
  assert.equal(literal[0].sources[0].matchedBy, 'literal');
  assert.equal(literal[0].sources[0].version, String((await fs.stat(literal[0].sources[0].target)).version));

  const uri = pathToFileURL(path.join(root, 'reports', 'a.pdf')).href;
  const fromUri = await expandPathExpressions(fs, [makeWord(uri)], { cwd: root });
  assert.equal(fromUri[0].kind, 'literal');
  assert.equal(fromUri[0].sources[0].path, path.join(root, 'reports', 'a.pdf'));

  await assert.rejects(
    expandPathExpressions(fs, [makeWord('reports/nope.pdf')], { cwd: root }),
    { code: 'QUERY_SOURCE_NOT_FOUND' },
  );
  // Entry versions from listDir are the same host version tokens stat reports.
  assert.equal(first.version, String((await fs.stat(first.target)).version));
});

test('glob matching follows a case-insensitive host filesystem', async () => {
  const tree = createFakeFs();
  tree.addFile('reports/REPORT.PDF');
  tree.addFile('reports/Other.pdf');
  tree.addFile('reports/REPORT.txt');
  const fs = caseInsensitiveLookup(tree);

  const mixed = await expand(fs, [makeWord('reports/*.pdf')]);
  assert.deepEqual(relativeNames(mixed[0].sources), ['reports/Other.pdf', 'reports/REPORT.PDF']);

  // Literal path segments use the same host spelling rules as a glob segment.
  const literal = await expand(fs, [makeWord('REPORTS/*.PDF')]);
  assert.deepEqual(relativeNames(literal[0].sources), ['REPORTS/Other.pdf', 'REPORTS/REPORT.PDF']);
});

test('glob matching stays case-sensitive when the host filesystem is case-sensitive', async () => {
  const tree = createFakeFs();
  tree.addFile('reports/REPORT.PDF');
  tree.addFile('reports/Other.pdf');

  const mixed = await expand(tree.fs, [makeWord('reports/*.pdf')]);
  assert.deepEqual(relativeNames(mixed[0].sources), ['reports/Other.pdf']);
  const literal = await expand(tree.fs, [makeWord('Reports/*.pdf')]);
  assert.equal(literal[0].empty, true);
});
