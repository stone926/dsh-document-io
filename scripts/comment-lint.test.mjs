import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join } from 'node:path';
import test from 'node:test';
import { addedCommentAllowances, compareCommentBaseline, readPreviousCommentBaseline, scanPluginComments } from './comment-lint.mjs';

function fixture(t) {
  const root = mkdtempSync(join(tmpdir(), 'docio-comment-lint-'));
  t.after(() => rmSync(root, { recursive: true, force: true }));
  const git = (...args) => execFileSync('git', args, { cwd: root, windowsHide: true, stdio: 'pipe' });
  const write = (file, content) => {
    const path = join(root, file);
    mkdirSync(dirname(path), { recursive: true });
    writeFileSync(path, Array.isArray(content) ? content.join('\n') : content);
  };
  git('init', '--quiet');
  return { root, git, write };
}

function findComments(root) {
  return scanPluginComments(root).map(({ file, text }) => [file, text]);
}

test('finds tracked and new in-scope files and skips ignored output', t => {
  const { root, git, write } = fixture(t);
  write('plugin/.gitignore', 'generated/\n');
  write('plugin/src/tracked.ts', 'const quotient = 6 / 3; // tracked\n');
  write('plugin/src/deleted.ts', '// deleted\n');
  git('add', '--', 'plugin/src/tracked.ts', 'plugin/src/deleted.ts');
  rmSync(join(root, 'plugin/src/deleted.ts'));
  write('plugin/new/untracked.ts', 'const value = 1; /* untracked */\n');
  write('plugin/generated/ignored.ts', '// ignored\n');
  write('out-of-plugin.ts', '// sibling\n');
  assert.deepEqual(findComments(join(root, 'plugin')), [
    ['new/untracked.ts', '/* untracked */'],
    ['src/tracked.ts', '// tracked'],
  ]);
});

test('distinguishes string, regular expression and template text from JS and TS comments', t => {
  const { root, write } = fixture(t);
  write('fixture.tsx', [
    '#!/usr/bin/env node',
    'const url: string = "https://test.example/*path*/";',
    String.raw`const pattern = /[/][*]|https?:\/\//;`,
    'const value = `literal // ${url /* expression */} /* literal */`;',
    'const view = <div>literal // {/* jsx */}</div>;',
    'const quotient = 6 / 3; // trailing',
    '',
  ]);
  assert.deepEqual(findComments(root), [
    ['fixture.tsx', '#!/usr/bin/env node'],
    ['fixture.tsx', '/* expression */'],
    ['fixture.tsx', '/* jsx */'],
    ['fixture.tsx', '// trailing'],
  ]);
});

test('detects Python comments and actual docstrings and preserves string data', t => {
  const { root, write } = fixture(t);
  write('fixture.py', [
    '"""Module docstring"""',
    'data = """first line',
    '# data line',
    '"""',
    'class Example:',
    '    "Class docstring"',
    '    def function(self):',
    '        "Function docstring"',
    '        return f"{(',
    '            1 # nested comment',
    '        )}"',
    'async def run(): "Async docstring"',
    'emoji = "📘 # literal"  # inline comment',
    '',
  ].join('\r\n'));
  const comments = scanPluginComments(root);
  assert.deepEqual(comments.map(({ kind, text }) => [kind, text]), [
    ['Python docstring', '"""Module docstring"""'],
    ['Python docstring', '"Class docstring"'],
    ['Python docstring', '"Function docstring"'],
    ['comment', '# nested comment'],
    ['Python docstring', '"Async docstring"'],
    ['comment', '# inline comment'],
  ]);
  assert.equal(comments.at(-1).before, 'emoji = "📘 # literal"');
});

test('recognizes PowerShell line and block comments and ignores here-string data', t => {
  const { root, write } = fixture(t);
  write('fixture.ps1', [
    "$literal = @'",
    '# literal',
    '<# literal #>',
    "'@",
    '[void] "📘 # literal" # inline',
    '[void] "value $(',
    '  1 # nested',
    ')"',
    '<# block',
    '#>',
    '',
  ]);
  assert.deepEqual(findComments(root), [
    ['fixture.ps1', '# inline'],
    ['fixture.ps1', '# nested'],
    ['fixture.ps1', '<# block\n#>'],
  ]);
});

test('recognizes comments in config and ignores quoted markers, block data and escaped paths', t => {
  const { root, write } = fixture(t);
  write('.gitignore', ['\\#literal', '# ignore file comment', '']);
  write('fixture.json', ['{"url":"https://test.example/*path*/", /* JSON block */', '"key": "value"} // JSON line', '']);
  write('fixture.yaml', [
    'quoted: "# literal" # YAML line',
    'plain: input#literal',
    'block: |',
    '  # literal',
    '',
  ]);
  write('uv.lock', ["value = '''", '# literal', "''' # TOML line", '']);
  assert.deepEqual(findComments(root), [
    ['.gitignore', '# ignore file comment'],
    ['fixture.json', '/* JSON block */'],
    ['fixture.json', '// JSON line'],
    ['fixture.yaml', '# YAML line'],
    ['uv.lock', '# TOML line'],
  ]);
});

test('allows line shifts while rejecting duplicate, relocated and stale exceptions', t => {
  const { root, write } = fixture(t);
  const original = ['const first = 0;', '// @ts-expect-error incompatible assignment', 'const value: string = 1;'];
  const moved = ['const second = 0;', original[1], 'const otherValue: string = 1;'];
  write('example.ts', original);
  const baseline = scanPluginComments(root).map(({ file, text, before, after }) => ({
    file, text, before, after, reason: 'Compiler directive for a negative type test.',
  }));
  const compare = () => compareCommentBaseline(scanPluginComments(root), baseline);

  write('example.ts', ['const unrelated = 1;', '', ...original]);
  assert.deepEqual(compare(), { added: [], stale: [] });

  write('example.ts', ['{', ...original, '}', '{', ...original, '}']);
  assert.equal(compare().added.length, 1);
  assert.deepEqual(compare().stale, []);

  write('example.ts', [...original, '', ...moved]);
  assert.equal(compare().added.length, 1);
  assert.deepEqual(compare().stale, []);

  write('example.ts', moved);
  assert.equal(compare().added.length, 1);
  assert.deepEqual(compare().stale, baseline);

  write('example.ts', original.filter(line => !line.startsWith('//')));
  assert.deepEqual(compare(), { added: [], stale: baseline });

  assert.throws(() => compareCommentBaseline([], [...baseline, ...baseline]), /duplicate comment baseline entry/);
});

test('compares PR allowances against the base tree and permits only existing entries to move', t => {
  const { root, git, write } = fixture(t);
  const commit = () => git('-c', 'user.name=Comment Lint', '-c', 'user.email=lint@example.test',
    'commit-tree', git('write-tree').toString().trim(), '-m', 'Policy fixture').toString().trim();
  const plugin = join(root, 'plugin');
  write('plugin/source.ts', 'const value = 1;\n');
  git('add', '--', 'plugin/source.ts');
  assert.equal(readPreviousCommentBaseline(plugin, commit()), null);

  const old = { file: 'source.ts', text: '// @ts-expect-error', before: '', after: 'value;', reason: 'Compiler directive.' };
  write('plugin/scripts/comment-lint-baseline.json', JSON.stringify([old]));
  git('add', '--', 'plugin/scripts/comment-lint-baseline.json');
  const previous = readPreviousCommentBaseline(plugin, commit());
  assert.deepEqual(previous, [old]);

  const moved = { ...old, after: 'newValue;' };
  const otherFile = { ...old, file: 'other.ts' };
  const newText = { ...old, text: '// New comment' };
  assert.deepEqual(addedCommentAllowances(previous, []), []);
  assert.deepEqual(addedCommentAllowances(previous, [moved]), []);
  assert.deepEqual(addedCommentAllowances(previous, [old, moved, otherFile, newText]), [moved, otherFile, newText]);
});
