import { execFileSync } from 'node:child_process';
import { lstatSync, readFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { commentLanguage, externalComments, sourceComments } from './comment-lint-parsers.mjs';

const utf8 = new TextDecoder('utf-8', { fatal: true });
const baselinePath = 'scripts/comment-lint-baseline.json';

function git(root, args) {
  return execFileSync('git', args, { cwd: root, encoding: 'utf8', windowsHide: true });
}

function pluginSources(root) {
  const listing = git(root, ['ls-files', '--cached', '--others', '--exclude-standard', '-z', '--', '.']);
  const sources = [];
  for (const file of [...new Set(listing.split('\0'))].sort()) {
    const language = commentLanguage(file);
    if (!language) continue;
    const path = join(root, file);
    const stat = lstatSync(path, { throwIfNoEntry: false });
    if (!stat) continue;
    if (!stat.isFile()) throw new Error(`${file}: expected a regular source file.`);
    try {
      const source = utf8.decode(readFileSync(path)).replace(/\r\n?/g, '\n');
      sources.push({ file, language, source });
    } catch (error) {
      throw new Error(`${file}: expected readable UTF-8 source: ${error.message}`, { cause: error });
    }
  }
  return sources;
}

function commentOccurrence(file, source, { start, end, kind = 'comment' }) {
  const head = source.slice(0, start).split('\n');
  const tail = source.slice(end).split('\n');
  return {
    file,
    line: head.length,
    column: head.at(-1).length + 1,
    kind,
    text: source.slice(start, end),
    before: head.findLast(line => line.trim())?.trim() ?? '',
    after: tail.find(line => line.trim())?.trim() ?? '',
  };
}

export function scanPluginComments(root) {
  const sources = pluginSources(root);
  const groups = Object.groupBy(sources, entry => entry.language);
  const external = new Map();
  for (const language of ['python', 'powershell']) {
    if (groups[language]) external.set(language, externalComments(language, root, groups[language]));
  }
  return sources.flatMap(({ file, language, source }) => {
    try {
      const ranges = external.has(language) ? external.get(language).get(file) : sourceComments(language, file, source);
      return ranges.sort((a, b) => a.start - b.start).map(range => commentOccurrence(file, source, range));
    } catch (error) {
      throw new Error(`${file}: comment parser failed: ${error.message}`, { cause: error });
    }
  });
}

function allowanceKey({ file, text, before, after }) {
  return JSON.stringify([file, text, before, after]);
}

function indexBaseline(baseline) {
  if (!Array.isArray(baseline)) throw new Error('The comment baseline must be an array.');
  const pending = new Map();
  for (const entry of baseline) {
    const fields = ['file', 'text', 'before', 'after', 'reason'];
    if (!entry || fields.some(field => typeof entry[field] !== 'string') || !entry.reason.trim() || !entry.text.trim() || !entry.file) {
      throw new Error('A comment baseline entry requires file, text, before, after and a reason.');
    }
    const key = allowanceKey(entry);
    if (pending.has(key)) throw new Error(`${entry.file}: duplicate comment baseline entry for ${entry.text}.`);
    pending.set(key, entry);
  }
  return pending;
}

export function compareCommentBaseline(comments, baseline) {
  const pending = indexBaseline(baseline);
  const added = comments.filter(comment => !pending.delete(allowanceKey(comment)));
  return { added, stale: [...pending.values()] };
}

export function readPreviousCommentBaseline(root, ref) {
  const commit = git(root, ['rev-parse', '--verify', '--end-of-options', `${ref}^{commit}`]).trim();
  const entry = git(root, ['ls-tree', '--name-only', '-z', commit, '--', baselinePath]);
  return entry ? JSON.parse(git(root, ['show', `${commit}:./${baselinePath}`])) : null;
}

export function addedCommentAllowances(previous, current) {
  const identity = ({ file, text }) => JSON.stringify([file, text]);
  const oldEntries = Map.groupBy(indexBaseline(previous).values(), identity);
  return [...indexBaseline(current).values()].filter(entry => !oldEntries.get(identity(entry))?.pop());
}

function main() {
  const root = fileURLToPath(new URL('../', import.meta.url));
  const baseline = JSON.parse(readFileSync(join(root, baselinePath), 'utf8'));
  const { added, stale } = compareCommentBaseline(scanPluginComments(root), baseline);
  const base = process.env.DOCIO_COMMENT_BASE;
  const previous = base ? readPreviousCommentBaseline(root, base) : null;
  const expanded = previous === null ? [] : addedCommentAllowances(previous, baseline);
  for (const { file, line, column, kind, text } of added) {
    console.error(`${file}:${line}:${column}: forbidden ${kind}: ${text.split('\n', 1)[0]}`);
  }
  for (const { file, text } of stale) {
    console.error(`${file}: stale comment baseline entry: ${text.split('\n', 1)[0]}`);
  }
  for (const { file, text } of expanded) {
    console.error(`${file}: pull request expands the comment baseline: ${text.split('\n', 1)[0]}`);
  }
  if (added.length || stale.length || expanded.length) {
    console.error('Remove redundant comments, track known defects in issues, and record design decisions in docs/design.md. Review changed anchors for required directives and remove stale baseline entries.');
    process.exitCode = 1;
  }
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  try {
    main();
  } catch (error) {
    console.error(error.message);
    process.exitCode = 1;
  }
}
