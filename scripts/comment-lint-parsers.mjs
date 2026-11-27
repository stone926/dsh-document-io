import { spawnSync } from 'node:child_process';
import { basename, extname } from 'node:path';
import { fileURLToPath } from 'node:url';
import { parse } from '@babel/parser';
import { createScanner, SyntaxKind } from 'jsonc-parser';
import { parseTOML } from 'toml-eslint-parser';
import { parseYAML } from 'yaml-eslint-parser';

const scriptPath = name => fileURLToPath(new URL(name, import.meta.url));
const javaScript = new Set(['.js', '.mjs', '.cjs', '.jsx']);
const typeScript = new Set(['.ts', '.mts', '.cts', '.tsx']);
const python = new Set(['.py', '.pyi', '.pyw']);
const powerShell = new Set(['.ps1', '.psm1', '.psd1']);

export function commentLanguage(file) {
  const extension = extname(file).toLowerCase();
  if (javaScript.has(extension) || typeScript.has(extension)) return 'javascript';
  if (python.has(extension)) return 'python';
  if (powerShell.has(extension)) return 'powershell';
  if (extension === '.json' || extension === '.jsonc') return 'json';
  if (extension === '.yaml' || extension === '.yml') return 'yaml';
  if (extension === '.toml' || basename(file) === 'uv.lock') return 'toml';
  if (['.gitignore', '.npmignore'].includes(basename(file))) return 'ignore';
}

function javaScriptComments(file, source) {
  const extension = extname(file).toLowerCase();
  const plugins = [];
  if (typeScript.has(extension)) plugins.push(['typescript', { dts: /\.d\.[cm]?ts$/i.test(file) }]);
  if (extension === '.jsx' || extension === '.tsx') plugins.push('jsx');
  const ast = parse(source, { sourceType: 'unambiguous', attachComment: false, plugins });
  const { interpreter } = ast.program;
  const tokens = interpreter ? [interpreter, ...ast.comments] : ast.comments;
  return tokens.map(({ start, end }) => ({ start, end }));
}

function jsonComments(source) {
  const scanner = createScanner(source);
  const ranges = [];
  for (let token = scanner.scan(); token !== SyntaxKind.EOF; token = scanner.scan()) {
    if (token === SyntaxKind.LineCommentTrivia || token === SyntaxKind.BlockCommentTrivia) {
      const start = scanner.getTokenOffset();
      ranges.push({ start, end: start + scanner.getTokenLength() });
    }
  }
  return ranges;
}

export function sourceComments(language, file, source) {
  switch (language) {
    case 'javascript': return javaScriptComments(file, source);
    case 'json': return jsonComments(source);
    case 'yaml': return parseYAML(source).comments.map(({ range: [start, end] }) => ({ start, end }));
    case 'toml': return parseTOML(source).comments.map(({ range: [start, end] }) => ({ start, end }));
    case 'ignore': return [...source.matchAll(/^#[^\n]*/gm)].map(({ index: start, 0: comment }) => ({ start, end: start + comment.length }));
    default: throw new Error(`No inline comment parser for ${language}.`);
  }
}

function runParser(commands, file, cwd, input, missing) {
  for (const [executable, ...args] of commands) {
    const result = spawnSync(executable, [...args, scriptPath(file)], {
      cwd, input: JSON.stringify(input), encoding: 'utf8', windowsHide: true,
    });
    if (result.error?.code === 'ENOENT') continue;
    if (result.error) throw result.error;
    if (result.status !== 0) throw new Error(result.stderr.trim() || `${executable} comment parser failed.`);
    return new Map(JSON.parse(result.stdout));
  }
  throw new Error(missing);
}

export function externalComments(language, cwd, files) {
  if (language === 'python') {
    const commands = process.env.DSH_DOCUMENT_PYTHON
      ? [[process.env.DSH_DOCUMENT_PYTHON, '-I']]
      : [['python', '-I'], ['python3', '-I'], ...(process.platform === 'win32' ? [['py', '-3', '-I']] : [])];
    return runParser(commands, './comment-lint-python.py', cwd, files, 'Install Python 3.12+ or set DSH_DOCUMENT_PYTHON to its executable.');
  }
  if (language === 'powershell') {
    const executables = process.platform === 'win32' ? ['pwsh', 'powershell.exe'] : ['pwsh'];
    const commands = executables.map(executable => [executable, '-NoLogo', '-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File']);
    return runParser(commands, './comment-lint-powershell.ps1', cwd, files, 'Install PowerShell and put pwsh on PATH.');
  }
  throw new Error(`No external comment parser for ${language}.`);
}
