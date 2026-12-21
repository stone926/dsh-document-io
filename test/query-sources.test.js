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

  // file:// URI exclusions use the same URL-to-path conversion as positives.
  const [uriExcluded] = await expand(tree.fs, [
    makeWord(globUri),
    placeWord(makeWord('!' + pathToFileURL(rooted('reports', 'b.pdf')).href), 3),
  ]);
  assert.equal(uriExcluded.kind, 'pattern');
  assert.deepEqual(relativeNames(uriExcluded.sources), ['reports/Q 1.pdf', 'reports/a.pdf']);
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

test('brace text without a valid enumeration or sequence stays literal, never partially expands', async () => {
  const tree = createFakeFs();
  const raws = [
    '{}', '{file}1.pdf', '{a}', '{a,{b}', '{1..a}', '{a..1}', '{1..5..0}', '{1..5..-2}',
    '{1..2..3..4}', '{{1..3}}', '{{a,b}}', '{a,b.pdf', 'a}b.pdf', 'a{b.pdf',
  ];
  for (const raw of raws) tree.addFile(raw);
  for (const raw of raws) {
    const word = placeWord(makeWord(raw), 3);
    const [result] = await expand(tree.fs, [word]);
    assert.equal(result.kind, 'literal', raw);
    assert.deepEqual(relativeNames(result.sources), [raw], raw);
    assert.equal(result.sources[0].matchedBy, 'literal', raw);
  }
});

test('embedded ** is a segment-local star while a whole-segment ** remains globstar', async () => {
  const tree = createFakeFs();
  for (const name of [
    'aXb.pdf', 'a**b.pdf', 'a12b.pdf', 'top.pdf',
    'x/y.pdf', 'x/ab/y.pdf', 'x/ab/yX.pdf', 'x/A/y.pdf', 'x/a**b/y.pdf', 'x/zzz/y.pdf',
  ]) tree.addFile(name);

  const [embedded, inlineLeading, inlineTrailing, globstarPath, inlineDir] = await expand(tree.fs, [
    makeWord('a**b.pdf'),
    makeWord('***'),
    makeWord('a**'),
    makeWord('x/***/y.pdf'),
    makeWord('x/a**b/y.pdf'),
  ]);
  assert.deepEqual(relativeNames(embedded.sources), ['a**b.pdf', 'a12b.pdf', 'aXb.pdf']);
  assert.deepEqual(relativeNames(inlineLeading.sources), ['a**b.pdf', 'a12b.pdf', 'aXb.pdf', 'top.pdf']);
  assert.deepEqual(relativeNames(inlineTrailing.sources), ['a**b.pdf', 'a12b.pdf', 'aXb.pdf']);
  // x/***/y.pdf: a segment of three stars is just `*`, so one directory level only.
  assert.deepEqual(relativeNames(globstarPath.sources), ['x/A/y.pdf', 'x/a**b/y.pdf', 'x/ab/y.pdf', 'x/zzz/y.pdf']);
  // x/a**b/y.pdf: a segment matches the literal prefix/suffix around inline stars.
  assert.deepEqual(relativeNames(inlineDir.sources), ['x/a**b/y.pdf', 'x/ab/y.pdf']);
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

test('bracket classes match members, ranges, negation and POSIX edge literals', async () => {
  const tree = createFakeFs();
  for (const name of [
    'c-a.pdf', 'c-b.pdf', 'c-c.pdf', 'c-5.pdf', 'c-A.pdf', 'c-].pdf', 'c--.pdf', 'c-[x.pdf',
    'c-[ab].pdf', 'c-[z-a].pdf', 'c-[z-a]1.pdf', 'c-[z-*].pdf', 'c-[!].pdf', 'c-[a*.pdf', 'c-[abc.pdf',
    '.dot.pdf', 'x.pdf',
    'x].pdf', 'x,.pdf', '{x}.pdf', 'emoji😀.pdf',
  ]) tree.addFile(name);

  const queries = [
    'c-[ab].pdf', 'c-[a-c].pdf', 'c-[!a-c].pdf', 'c-[^a-c].pdf',
    'c-[]a].pdf', 'c-[-a].pdf', 'c-[a-].pdf', 'c-[[]x.pdf',
  ];
  const [members, range, negated, negatedCaret, edgeClose, edgeHyphenFirst, edgeHyphenLast, literalBracket] =
    await expand(tree.fs, queries.map(query => makeWord(query)));
  assert.deepEqual(relativeNames(members.sources), ['c-a.pdf', 'c-b.pdf']);
  assert.deepEqual(relativeNames(range.sources), ['c-a.pdf', 'c-b.pdf', 'c-c.pdf']);
  // Negation: documents whose single character is not a/b/c (including `]` and `-`).
  assert.deepEqual(relativeNames(negated.sources), ['c--.pdf', 'c-5.pdf', 'c-A.pdf', 'c-].pdf']);
  assert.deepEqual(relativeNames(negatedCaret.sources), relativeNames(negated.sources));
  assert.deepEqual(relativeNames(edgeClose.sources), ['c-].pdf', 'c-a.pdf']);
  assert.deepEqual(relativeNames(edgeHyphenFirst.sources), ['c--.pdf', 'c-a.pdf']);
  assert.deepEqual(relativeNames(edgeHyphenLast.sources), ['c--.pdf', 'c-a.pdf']);
  assert.deepEqual(relativeNames(literalBracket.sources), ['c-[x.pdf']);
  for (const result of [members, range, negated, negatedCaret, edgeClose, edgeHyphenFirst, edgeHyphenLast, literalBracket]) {
    assert.equal(result.kind, 'pattern');
    assert.equal(result.empty, false);
  }

  const [quoted] = await expand(tree.fs, [makeWord({ quoted: 'c-[ab].pdf' })]);
  assert.equal(quoted.kind, 'literal');
  assert.deepEqual(relativeNames(quoted.sources), ['c-[ab].pdf']);

  const [closeOnly, commaOnly, braceOnly, unicodeOnly] = await expand(tree.fs, [
    makeWord('x[]].pdf'), makeWord('x[,].pdf'), makeWord('[{]x[}].pdf'), makeWord('emoji[😀].pdf'),
  ]);
  assert.deepEqual(relativeNames(closeOnly.sources), ['x].pdf']);
  assert.deepEqual(relativeNames(commaOnly.sources), ['x,.pdf']);
  assert.deepEqual(relativeNames(braceOnly.sources), ['{x}.pdf']);
  assert.deepEqual(relativeNames(unicodeOnly.sources), ['emoji😀.pdf']);

  // Dotfiles: a class starting with `[.]` does not opt in; a literal dot does.
  const [classDot, literalDot] = await expand(tree.fs, [makeWord('[.]*'), makeWord('.*.pdf')]);
  assert.equal(classDot.empty, true);
  assert.deepEqual(relativeNames(literalDot.sources), ['.dot.pdf']);
});

test('invalid or unclosed bracket text falls back to literal without reinterpreting internal stars', async () => {
  const tree = createFakeFs();
  for (const name of [
    'c-[z-a].pdf', 'c-[z-a]1.pdf', 'c-[z-*].pdf', 'c-[!].pdf', 'c-[a*.pdf', 'c-[abc.pdf', 'c-[a1.pdf',
    'u1[a*.pdf', 'u1[aX.pdf', 'z{[a,b}.pdf', 'u2/[a*.pdf', 'u2/[a1.pdf',
  ]) tree.addFile(name);

  const literalNames = ['c-[z-a].pdf', 'c-[z-*].pdf', 'c-[!].pdf'];
  for (const name of literalNames) {
    const [result] = await expand(tree.fs, [makeWord(name)]);
    assert.equal(result.kind, 'literal', name);
    assert.deepEqual(relativeNames(result.sources), [name]);
    assert.equal(result.sources[0].matchedBy, 'literal');
  }

  // A closed invalid class is one literal span; a following star still works.
  const [invalidThenStar] = await expand(tree.fs, [makeWord('c-[z-a]*.pdf')]);
  assert.equal(invalidThenStar.kind, 'pattern');
  assert.deepEqual(relativeNames(invalidThenStar.sources), ['c-[z-a].pdf', 'c-[z-a]1.pdf']);

  // An unclosed `[` makes the rest of its path segment literal, including the
  // internal `*`. Active prefix patterns in the same segment still work.
  const [unclosed] = await expand(tree.fs, [makeWord('c-[a*.pdf')]);
  assert.equal(unclosed.kind, 'literal');
  assert.deepEqual(relativeNames(unclosed.sources), ['c-[a*.pdf']);
  const [prefixThenUnclosed] = await expand(tree.fs, [makeWord('u*[a*.pdf')]);
  assert.equal(prefixThenUnclosed.kind, 'pattern');
  assert.deepEqual(relativeNames(prefixThenUnclosed.sources), ['u1[a*.pdf']);
  const [braceInsideUnclosed] = await expand(tree.fs, [makeWord('z{[a,b}.pdf')]);
  assert.equal(braceInsideUnclosed.kind, 'literal');
  assert.deepEqual(relativeNames(braceInsideUnclosed.sources), ['z{[a,b}.pdf']);
  // The next path segment is outside the unfinished bracket text.
  const [acrossSegments] = await expand(tree.fs, [makeWord('u2/[a*.pdf')]);
  assert.equal(acrossSegments.kind, 'literal');
  assert.deepEqual(relativeNames(acrossSegments.sources), ['u2/[a*.pdf']);
});

test('bracket ranges follow the host case-insensitivity decision', async () => {
  const tree = createFakeFs();
  tree.addFile('reports/REPORT-A.PDF');
  tree.addFile('reports/report-b.pdf');
  const fs = caseInsensitiveLookup(tree);
  const [insensitive] = await expand(fs, [makeWord('reports/report-[a-z].pdf')]);
  assert.deepEqual(relativeNames(insensitive.sources), ['reports/REPORT-A.PDF', 'reports/report-b.pdf']);
  const [sensitive] = await expand(tree.fs, [makeWord('reports/report-[a-z].pdf')]);
  assert.deepEqual(relativeNames(sensitive.sources), ['reports/report-b.pdf']);
});

test('numeric and alphabetic brace sequences expand with direction, step and zero padding', async () => {
  const tree = createFakeFs();
  for (let n = 1; n <= 12; n += 1) tree.addFile(`seq/n${n}.txt`);
  for (const name of ['n0.txt', 'n01.txt', 'n02.txt', 'n03.txt', 'n05.txt', 'n07.txt', 'n09.txt',
    'n001.txt', 'n002.txt', 'n003.txt', 'n-04.txt', 'n-03.txt', 'n-02.txt', 'n-01.txt', 'n00.txt']) tree.addFile(`seq/${name}`);
  for (const name of ['a', 'b', 'c', 'd', 'e', 'A', 'B', 'C']) tree.addFile(`seq/${name}.txt`);

  const queries = [
    'seq/n{1..3}.txt', 'seq/n{3..1}.txt', 'seq/n{1..5..2}.txt', 'seq/n{9..1..2}.txt',
    'seq/n{11..8..2}.txt', 'seq/n{1..13..20}.txt',
    'seq/n{01..03}.txt', 'seq/n{001..3}.txt', 'seq/n{1..03}.txt', 'seq/n{01..10..2}.txt',
    'seq/n{-02..2}.txt', 'seq/n{1..-04}.txt', 'seq/n{0..0}.txt',
    'seq/n{1..5..+2}.txt', 'seq/n{1..5..02}.txt', 'seq/n{01..03..002}.txt',
    'seq/{a..e}.txt', 'seq/{e..a..2}.txt', 'seq/{A..C}.txt',
  ];
  const results = await expand(tree.fs, queries.map(query => makeWord(query)));
  const names = results.map(result => relativeNames(result.sources));
  const expected = [
    ['seq/n1.txt', 'seq/n2.txt', 'seq/n3.txt'],
    ['seq/n3.txt', 'seq/n2.txt', 'seq/n1.txt'],
    ['seq/n1.txt', 'seq/n3.txt', 'seq/n5.txt'],
    ['seq/n9.txt', 'seq/n7.txt', 'seq/n5.txt', 'seq/n3.txt', 'seq/n1.txt'],
    ['seq/n11.txt', 'seq/n9.txt'],
    ['seq/n1.txt'],
    ['seq/n01.txt', 'seq/n02.txt', 'seq/n03.txt'],
    ['seq/n001.txt', 'seq/n002.txt', 'seq/n003.txt'],
    ['seq/n01.txt', 'seq/n02.txt', 'seq/n03.txt'],
    ['seq/n01.txt', 'seq/n03.txt', 'seq/n05.txt', 'seq/n07.txt', 'seq/n09.txt'],
    ['seq/n-02.txt', 'seq/n-01.txt', 'seq/n00.txt', 'seq/n01.txt', 'seq/n02.txt'],
    ['seq/n01.txt', 'seq/n00.txt', 'seq/n-01.txt', 'seq/n-02.txt', 'seq/n-03.txt', 'seq/n-04.txt'],
    ['seq/n0.txt'],
    ['seq/n1.txt', 'seq/n3.txt', 'seq/n5.txt'],
    ['seq/n1.txt', 'seq/n3.txt', 'seq/n5.txt'],
    ['seq/n01.txt', 'seq/n03.txt'],
    ['seq/a.txt', 'seq/b.txt', 'seq/c.txt', 'seq/d.txt', 'seq/e.txt'],
    ['seq/e.txt', 'seq/c.txt', 'seq/a.txt'],
    ['seq/A.txt', 'seq/B.txt', 'seq/C.txt'],
  ];
  for (let index = 0; index < results.length; index += 1) {
    assert.deepEqual(names[index], expected[index], queries[index]);
    assert.equal(results[index].kind, 'pattern', queries[index]);
  }
});

test('brace sequences honor comma precedence, nesting, empty alternatives and cartesian order', async () => {
  const tree = createFakeFs();
  for (const name of ['1.txt', '2.txt', '3.txt', '5.txt', '1..3.txt']) tree.addFile(`alt/${name}`);
  for (const name of ['x/a.txt', 'x/1.txt', 'x/2.txt']) tree.addFile(`nest/${name}`);
  tree.addFile('nest/x/{b}.txt');
  tree.addFile('dup/a.txt');
  tree.addFile('dup/b.txt');
  for (const a of ['01', '02', '03']) for (const b of ['a', 'b']) tree.addFile(`csv/file-${a}-${b}.csv`);
  tree.addFile('empty/report.txt');
  tree.addFile('empty/report.bak.txt');
  tree.addFile('literal/{1..3}.txt');
  tree.addFile('literal/1.txt');
  tree.addFile('literal/2.txt');
  tree.addFile('literal/3.txt');
  tree.addFile('bracewild/{x}1.txt');
  tree.addFile('bracewild/{x}2.txt');
  tree.addFile('comma/a,b.txt');
  tree.addFile('comma/c.txt');

  const queries = [
    'alt/{1..3,5}.txt', 'alt/{{1..3},5}.txt',
    'nest/x/{a,{1..2}}.txt', 'nest/x/{a,{b}}.txt', 'dup/{a,,a,b}.txt',
    'csv/file-{01..03}-{a,b}.csv',
    'empty/report{,.bak}.txt',
    "literal/'{1..3}.txt'", 'bracewild/{x}*.txt',
    "comma/{a','b,c}.txt",
    'literal/[{]1..3[}].txt', 'mixed-brace',
  ];
  const results = await expand(tree.fs, queries.map(query => {
    if (query === "literal/'{1..3}.txt'") return makeWord('literal/', { quoted: '{1..3}.txt' });
    if (query === 'mixed-brace') return makeWord('literal/', { quoted: '{' }, '1..3', { quoted: '}' }, '.txt');
    if (query.startsWith('comma/')) return makeWord('comma/{a', { quoted: ',' }, 'b,c}.txt');
    return makeWord(query);
  }));
  assert.deepEqual(relativeNames(results[0].sources), ['alt/1..3.txt', 'alt/5.txt']);
  assert.deepEqual(relativeNames(results[1].sources), ['alt/1.txt', 'alt/2.txt', 'alt/3.txt', 'alt/5.txt']);
  assert.deepEqual(relativeNames(results[2].sources), ['nest/x/a.txt', 'nest/x/1.txt', 'nest/x/2.txt']);
  assert.deepEqual(relativeNames(results[3].sources), ['nest/x/a.txt', 'nest/x/{b}.txt']);
  assert.deepEqual(relativeNames(results[4].sources), ['dup/a.txt', 'dup/b.txt']);
  assert.deepEqual(relativeNames(results[5].sources), [
    'csv/file-01-a.csv', 'csv/file-01-b.csv', 'csv/file-02-a.csv',
    'csv/file-02-b.csv', 'csv/file-03-a.csv', 'csv/file-03-b.csv',
  ]);
  assert.deepEqual(relativeNames(results[6].sources), ['empty/report.txt', 'empty/report.bak.txt']);
  assert.deepEqual(relativeNames(results[7].sources), ['literal/{1..3}.txt']);
  assert.deepEqual(relativeNames(results[8].sources), ['bracewild/{x}1.txt', 'bracewild/{x}2.txt']);
  assert.deepEqual(relativeNames(results[9].sources), ['comma/a,b.txt', 'comma/c.txt']);
  assert.deepEqual(relativeNames(results[10].sources), ['literal/{1..3}.txt']);
  assert.deepEqual(relativeNames(results[11].sources), ['literal/{1..3}.txt']);
  assert.equal(results[7].kind, 'literal');
  assert.equal(results[8].kind, 'pattern');
  assert.equal(results[10].kind, 'pattern');
  assert.equal(results[11].kind, 'literal');

  const [emptyOnly] = await expand(tree.fs, [makeWord('{,}')]);
  assert.equal(emptyOnly.kind, 'pattern');
  assert.equal(emptyOnly.empty, true);
  assert.deepEqual(emptyOnly.sources, []);
});

test('brace sequence expansion has static limits and invalid sequences stay literal', async () => {
  const tree = createFakeFs();
  for (const name of ['s{1..a}.txt', 's{1..5..0}.txt', 's{1..5..-2}.txt', 's{1..2..3..4}.txt', 's{}']) {
    tree.addFile(name);
  }
  for (const name of ['s{1..a}.txt', 's{1..5..0}.txt', 's{1..5..-2}.txt', 's{1..2..3..4}.txt', 's{}']) {
    const [result] = await expand(tree.fs, [makeWord(name)]);
    assert.equal(result.kind, 'literal', name);
    assert.deepEqual(relativeNames(result.sources), [name]);
  }
  const before = { resolve: tree.calls.resolve.length, listDir: tree.calls.listDir.length };
  const huge = placeWord(makeWord('x{1..5000}.txt'), 4);
  await assert.rejects(expand(tree.fs, [huge]), error => {
    assert.ok(error instanceof QuerySourceError);
    assert.equal(error.code, 'QUERY_TOO_MANY_SOURCES');
    assert.deepEqual(error.range, huge.range);
    assert.match(error.message, /narrow the expression/i);
    return true;
  });
  assert.equal(tree.calls.resolve.length, before.resolve);
  assert.equal(tree.calls.listDir.length, before.listDir);

  // Sixteen nested enumerations are allowed; the seventeenth is rejected
  // before any filesystem lookup.
  let atLimit = 'a,b';
  for (let index = 0; index < 16; index += 1) atLimit = '{x,' + atLimit + '}';
  for (const name of ['deep/x.txt', 'deep/a.txt', 'deep/b.txt']) tree.addFile(name);
  const [deepAllowed] = await expand(tree.fs, [makeWord(`deep/${atLimit}.txt`)]);
  assert.deepEqual(relativeNames(deepAllowed.sources), ['deep/x.txt', 'deep/a.txt', 'deep/b.txt']);

  let deep = atLimit;
  for (let index = 0; index < 1; index += 1) deep = '{x,' + deep + '}';
  const deepWord = placeWord(makeWord('d' + deep + '.txt'), 3);
  await assert.rejects(expand(tree.fs, [deepWord]), error => {
    assert.ok(error instanceof QuerySourceError);
    assert.equal(error.code, 'QUERY_TOO_MANY_SOURCES');
    assert.deepEqual(error.range, deepWord.range);
    assert.match(error.message, /narrow the expression/i);
    return true;
  });
});

test('leading-! exclusions filter positive matches and compose with braces, classes and sequences', async () => {
  const tree = createFakeFs();
  for (const name of [
    'reports/a1.pdf', 'reports/a2.pdf', 'reports/one.pdf', 'reports/two.pdf',
    'reports/draft-a1.pdf', 'reports/draft-b2.pdf',
    'reports/drafts/draft-a1.pdf', 'reports/drafts/x.pdf',
    'notes/n1.pdf', 'notes/draft-n.pdf', 'draft-root.pdf', 'top.pdf',
    '.hidden/draft-a.pdf', '.hidden/keep-a.pdf',
  ]) tree.addFile(name);

  const cleanReports = ['reports/a1.pdf', 'reports/a2.pdf', 'reports/one.pdf', 'reports/two.pdf'];
  const [direct] = await expand(tree.fs, [makeWord('reports/*.pdf'), makeWord('!reports/draft-*.pdf')]);
  assert.deepEqual(relativeNames(direct.sources), cleanReports);
  // Exclusion words are order-independent within the same source list.
  const [reordered] = await expand(tree.fs, [makeWord('!reports/draft-*.pdf'), makeWord('reports/*.pdf')]);
  assert.deepEqual(relativeNames(reordered.sources), cleanReports);
  // Multiple exclusions and the original positive order are preserved.
  const [multiple] = await expand(tree.fs, [
    makeWord('reports/*.pdf'), makeWord('!reports/draft-*.pdf'), makeWord('!reports/one.pdf'),
  ]);
  assert.deepEqual(relativeNames(multiple.sources), ['reports/a1.pdf', 'reports/a2.pdf', 'reports/two.pdf']);

  const [brace] = await expand(tree.fs, [makeWord('reports/*.pdf'), makeWord('!reports/{draft-*,one}*.pdf')]);
  assert.deepEqual(relativeNames(brace.sources), ['reports/a1.pdf', 'reports/a2.pdf', 'reports/two.pdf']);
  const [sequence] = await expand(tree.fs, [makeWord('reports/*.pdf'), makeWord('!reports/a{1..2}.pdf')]);
  assert.deepEqual(relativeNames(sequence.sources), ['reports/draft-a1.pdf', 'reports/draft-b2.pdf', 'reports/one.pdf', 'reports/two.pdf']);
  const [klass] = await expand(tree.fs, [makeWord('reports/*.pdf'), makeWord('!reports/draft-[ab]*.pdf')]);
  assert.deepEqual(relativeNames(klass.sources), cleanReports);

  const [nested] = await expand(tree.fs, [makeWord('reports/**/*.pdf'), makeWord('!reports/**/draft-*.pdf')]);
  assert.deepEqual(relativeNames(nested.sources), [
    'reports/a1.pdf', 'reports/a2.pdf', 'reports/drafts/x.pdf', 'reports/one.pdf', 'reports/two.pdf',
  ]);
  const [allNested] = await expand(tree.fs, [makeWord('**/*.pdf'), makeWord('!**/draft-*.pdf')]);
  assert.deepEqual(relativeNames(allNested.sources), [
    'notes/n1.pdf', 'reports/a1.pdf', 'reports/a2.pdf', 'reports/drafts/x.pdf',
    'reports/one.pdf', 'reports/two.pdf', 'top.pdf',
  ]);
  // !*.pdf excludes only direct children of cwd, not nested matches.
  const [topOnly] = await expand(tree.fs, [makeWord('**/*.pdf'), makeWord('!*.pdf')]);
  assert.deepEqual(relativeNames(topOnly.sources), [
    'notes/draft-n.pdf', 'notes/n1.pdf', 'reports/a1.pdf', 'reports/a2.pdf', 'reports/draft-a1.pdf',
    'reports/draft-b2.pdf', 'reports/drafts/draft-a1.pdf', 'reports/drafts/x.pdf',
    'reports/one.pdf', 'reports/two.pdf',
  ]);
  // A directory name alone does not exclude its contents; trailing /** does.
  const [dirOnly] = await expand(tree.fs, [makeWord('reports/**/*.pdf'), makeWord('!reports/drafts')]);
  assert.deepEqual(relativeNames(dirOnly.sources), [
    'reports/a1.pdf', 'reports/a2.pdf', 'reports/draft-a1.pdf', 'reports/draft-b2.pdf',
    'reports/drafts/draft-a1.pdf', 'reports/drafts/x.pdf', 'reports/one.pdf', 'reports/two.pdf',
  ]);
  const [subtree] = await expand(tree.fs, [makeWord('reports/**/*.pdf'), makeWord('!reports/drafts/**')]);
  assert.deepEqual(relativeNames(subtree.sources), [
    'reports/a1.pdf', 'reports/a2.pdf', 'reports/draft-a1.pdf', 'reports/draft-b2.pdf',
    'reports/one.pdf', 'reports/two.pdf',
  ]);
  // Wildcard segments keep the dotfile rule for exclusions: an explicit
  // literal .hidden prefix can exclude, while **/ cannot cross into .hidden.
  const [hiddenLiteral] = await expand(tree.fs, [makeWord('.hidden/*.pdf'), makeWord('!.hidden/draft-*.pdf')]);
  assert.deepEqual(relativeNames(hiddenLiteral.sources), ['.hidden/keep-a.pdf']);
  const [hiddenGlobstar] = await expand(tree.fs, [makeWord('.hidden/*.pdf'), makeWord('!**/draft-*.pdf')]);
  assert.deepEqual(relativeNames(hiddenGlobstar.sources), ['.hidden/draft-a.pdf', '.hidden/keep-a.pdf']);
  // Excluded matches still pay the directory traversal budget.
  await assert.rejects(
    expand(tree.fs, [makeWord('reports/*.pdf'), makeWord('!reports/draft-*.pdf')], { maxTraversal: 2 }),
    { code: 'QUERY_TRAVERSAL_LIMIT' },
  );
  // Relative exclusions are anchored at cwd like positive patterns: `!draft-*.pdf`
  // does not reach into reports/.
  const [anchored] = await expand(tree.fs, [makeWord('reports/*.pdf'), makeWord('!draft-*.pdf')]);
  assert.deepEqual(relativeNames(anchored.sources), [
    'reports/a1.pdf', 'reports/a2.pdf', 'reports/draft-a1.pdf', 'reports/draft-b2.pdf', 'reports/one.pdf', 'reports/two.pdf',
  ]);
  const [dotSlash] = await expand(tree.fs, [makeWord('reports/*.pdf'), makeWord('!./reports/draft-*.pdf')]);
  assert.deepEqual(relativeNames(dotSlash.sources), cleanReports);
  const [absolute] = await expand(tree.fs, [makeWord('reports/*.pdf'), makeWord('!' + rooted('reports', 'draft-*.pdf'))]);
  assert.deepEqual(relativeNames(absolute.sources), cleanReports);
  const [absoluteForward] = await expand(tree.fs, [
    makeWord('reports/*.pdf'),
    makeWord('!' + rooted('reports', 'draft-*.pdf').replaceAll('\\', '/')),
  ]);
  assert.deepEqual(relativeNames(absoluteForward.sources), cleanReports);
});

test('exclusions are scoped to one source list, skip docio sources and do not consume source budget', async () => {
  const tree = createFakeFs();
  for (const name of ['reports/a.pdf', 'reports/b.pdf', 'reports/draft.pdf', 'notes/n.pdf']) tree.addFile(name);
  const reportPattern = makeWord('reports/*.pdf');
  const notePattern = makeWord('notes/*.pdf');
  const draftExclusion = makeWord('!reports/draft*.pdf');

  const [first, second] = await expand(tree.fs, [reportPattern, notePattern], {
    sourceLists: [
      { positive: [reportPattern], exclusions: [draftExclusion] },
      { positive: [notePattern], exclusions: [] },
    ],
  });
  assert.deepEqual(relativeNames(first.sources), ['reports/a.pdf', 'reports/b.pdf']);
  assert.deepEqual(relativeNames(second.sources), ['notes/n.pdf']);

  // Excluded matches are filtered before maxSources is charged.
  for (const name of ['budget-a.pdf', 'budget-b.pdf', 'budget-c.pdf']) tree.addFile(name);
  const [budgeted] = await expand(tree.fs, [makeWord('budget-*.pdf'), makeWord('!budget-a.pdf')], { maxSources: 2 });
  assert.deepEqual(relativeNames(budgeted.sources), ['budget-b.pdf', 'budget-c.pdf']);

  // docio resources are never matched by file path exclusions.
  const [docio] = await expand(tree.fs, [makeWord('docio://report.pdf'), makeWord('!*.pdf')]);
  assert.equal(docio.kind, 'docio');
  assert.deepEqual(docio.sources.map(source => source.path), ['docio://report.pdf']);
});

test('literal ! filenames, quoted fragments and brace-internal ! interact correctly with exclusion syntax', async () => {
  const tree = createFakeFs();
  for (const name of ['!bang1.pdf', '!bang2.pdf', 'bang3.pdf', 'reports/!draft.pdf']) tree.addFile(name);

  const [quotedWhole] = await expand(tree.fs, [makeWord({ quoted: '!bang1.pdf' })]);
  assert.equal(quotedWhole.kind, 'literal');
  assert.deepEqual(relativeNames(quotedWhole.sources), ['!bang1.pdf']);

  const [quotedBangPattern] = await expand(tree.fs, [makeWord({ quoted: '!' }, 'bang*.pdf')]);
  assert.equal(quotedBangPattern.kind, 'pattern');
  assert.deepEqual(relativeNames(quotedBangPattern.sources), ['!bang1.pdf', '!bang2.pdf']);

  const [excludeLiteralBang] = await expand(tree.fs, [makeWord('*.pdf'), makeWord('!!bang1.pdf')]);
  assert.deepEqual(relativeNames(excludeLiteralBang.sources), ['!bang2.pdf', 'bang3.pdf']);

  const [nestedBang] = await expand(tree.fs, [makeWord('reports/!draft.pdf')]);
  assert.equal(nestedBang.kind, 'literal');
  assert.deepEqual(relativeNames(nestedBang.sources), ['reports/!draft.pdf']);

  const [braceBang] = await expand(tree.fs, [makeWord('{!bang1,bang3}.pdf')]);
  assert.equal(braceBang.kind, 'pattern');
  assert.deepEqual(relativeNames(braceBang.sources), ['!bang1.pdf', 'bang3.pdf']);

  await assert.rejects(expand(tree.fs, [makeWord('!*.pdf')]), error => {
    assert.ok(error instanceof QuerySourceError);
    assert.equal(error.code, 'QUERY_SOURCE_INVALID_PATTERN');
    assert.match(error.message, /positive path expression/i);
    return true;
  });
  await assert.rejects(expand(tree.fs, [makeWord('*.pdf'), makeWord('!')]), error => {
    assert.ok(error instanceof QuerySourceError);
    assert.equal(error.code, 'QUERY_SOURCE_INVALID_PATTERN');
    assert.match(error.message, /must not be empty/i);
    return true;
  });
});

test('relative exclusion patterns normalize dot segments against cwd without requiring the pattern to exist', async () => {
  const tree = createFakeFs();
  const sibling = path.resolve(CWD, '..', 'sibling');
  tree.addFile(path.join(sibling, 'a.pdf'));
  tree.addFile(path.join(sibling, 'draft.pdf'));
  tree.addFile(path.join(sibling, 'keep.pdf'));

  const [filtered] = await expand(tree.fs, [
    makeWord(path.join(sibling, '*.pdf')),
    makeWord('!../sibling/draft.pdf'),
    makeWord('!../sibling/does-not-exist-*.pdf'),
  ]);
  assert.deepEqual(relativeNames(filtered.sources), ['../sibling/a.pdf', '../sibling/keep.pdf']);
});

test('exclusion matching respects host case semantics and all-excluded results are ordinary empty patterns', async () => {
  const tree = createFakeFs();
  tree.addFile('reports/Draft-A1.pdf');
  tree.addFile('reports/keep.pdf');
  const insensitive = caseInsensitiveLookup(tree);
  const [insensitiveResult] = await expand(insensitive, [makeWord('reports/*.pdf'), makeWord('!reports/DRAFT-*.pdf')]);
  assert.deepEqual(relativeNames(insensitiveResult.sources), ['reports/keep.pdf']);
  const [sensitiveResult] = await expand(tree.fs, [makeWord('reports/*.pdf'), makeWord('!reports/DRAFT-*.pdf')]);
  assert.deepEqual(relativeNames(sensitiveResult.sources), ['reports/Draft-A1.pdf', 'reports/keep.pdf']);

  const [allGone] = await expand(tree.fs, [makeWord('reports/*.pdf'), makeWord('!reports/*.pdf')]);
  assert.equal(allGone.kind, 'pattern');
  assert.equal(allGone.empty, true);
  assert.deepEqual(allGone.sources, []);
});

test('quoted literal fragments coexist with active patterns and missing whole-quoted globs get a hint', async () => {
  const tree = createFakeFs();
  for (const name of [
    'star*.pdf', 'starX.pdf', 'file*.txt', 'fileX.txt', 'space dir/a.pdf',
    'report[1].pdf', 'report[1]1.pdf', 'literal {1..3}.pdf',
  ]) tree.addFile(name);

  const [quotedStar, activeStar, mixedStar, quotedBracket, literalThenStar, classStar] = await expand(tree.fs, [
    makeWord({ quoted: 'star*.pdf' }),
    makeWord('star*.pdf'),
    makeWord('file', { quoted: '*' }, '.txt'),
    makeWord({ quoted: 'report[1].pdf' }),
    makeWord({ quoted: 'report[1]' }, '*.pdf'),
    makeWord('file[*].txt'),
  ]);
  assert.equal(quotedStar.kind, 'literal');
  assert.deepEqual(relativeNames(quotedStar.sources), ['star*.pdf']);
  assert.equal(activeStar.kind, 'pattern');
  assert.deepEqual(relativeNames(activeStar.sources), ['star*.pdf', 'starX.pdf']);
  assert.equal(mixedStar.kind, 'literal');
  assert.deepEqual(relativeNames(mixedStar.sources), ['file*.txt']);
  assert.equal(quotedBracket.kind, 'literal');
  assert.deepEqual(relativeNames(quotedBracket.sources), ['report[1].pdf']);
  assert.equal(literalThenStar.kind, 'pattern');
  assert.deepEqual(relativeNames(literalThenStar.sources), ['report[1].pdf', 'report[1]1.pdf']);
  assert.equal(classStar.kind, 'pattern');
  assert.deepEqual(relativeNames(classStar.sources), ['file*.txt']);

  // Quote only the directory to keep the wildcard active.
  const [spaced] = await expand(tree.fs, [makeWord({ quoted: 'space dir/' }, '*.pdf')]);
  assert.deepEqual(relativeNames(spaced.sources), ['space dir/a.pdf']);
  // Quoting the whole pattern turns it into a literal path, and the missing
  // literal receives the actionable hint.
  await assert.rejects(expand(tree.fs, [makeWord({ quoted: 'space dir/*.pdf' })]), error => {
    assert.ok(error instanceof QuerySourceError);
    assert.equal(error.code, 'QUERY_SOURCE_NOT_FOUND');
    assert.match(error.message, /Quoted wildcard characters are literal/u);
    assert.match(error.message, /space dir\/\*\.pdf/u);
    return true;
  });
  // A missing quoted brace-like literal gets the same hint; a present literal
  // path is returned without any diagnostic.
  await assert.rejects(expand(tree.fs, [makeWord({ quoted: 'literal {9..12}.pdf' })]), error => {
    assert.equal(error.code, 'QUERY_SOURCE_NOT_FOUND');
    assert.match(error.message, /Quoted wildcard characters are literal/u);
    return true;
  });
  const [quotedBrace] = await expand(tree.fs, [makeWord({ quoted: 'literal {1..3}.pdf' })]);
  assert.equal(quotedBrace.kind, 'literal');
  assert.deepEqual(relativeNames(quotedBrace.sources), ['literal {1..3}.pdf']);
});
