import { formatIntervals } from '../view/intervals.js';
import type {
  BranchArm,
  QueryAst,
  QueryOrigin,
  QueryRootPipe,
  QuerySearchSpec,
  QueryStep,
  QueryWord,
} from './syntax-types.js';

/** Characters that would change tokenization if written unquoted. */
const UNSAFE_UNQUOTED = /[\s|;()'"]/u;

function singleQuote(text: string): string {
  return "'" + text.replaceAll("'", "''") + "'";
}

/**
 * Spell one word canonically. Quoted fragments stay quoted (single-quote style,
 * embedded quotes doubled) so wildcard/literal intent survives a round trip;
 * unquoted fragments stay as written unless they contain characters that
 * would otherwise tokenize differently, in which case they are quoted
 * defensively. Backslashes are never escapes and are kept verbatim.
 */
export function formatWord(word: QueryWord): string {
  if (word.fragments.length === 0) {
    return word.text.length > 0 && !UNSAFE_UNQUOTED.test(word.text) ? word.text : singleQuote(word.text);
  }
  let out = '';
  for (const fragment of word.fragments) {
    if (fragment.quoted) {
      out += singleQuote(fragment.text);
    } else if (fragment.text.length > 0 && !UNSAFE_UNQUOTED.test(fragment.text)) {
      out += fragment.text;
    } else {
      out += singleQuote(fragment.text);
    }
  }
  return out;
}

/**
 * Quote a decoded rg pattern only when needed: empty patterns, whitespace,
 * operators, quotes and a leading '-' are expressed inside single quotes
 * (embedded single quotes doubled). A quoted pattern never reads as a flag,
 * so a leading '-' pattern round-trips without `--`.
 */
export function formatSearchPattern(pattern: string): string {
  if (pattern.length === 0 || UNSAFE_UNQUOTED.test(pattern) || pattern.startsWith('-')) {
    return singleQuote(pattern);
  }
  return pattern;
}

function formatSearch(spec: QuerySearchSpec): string {
  const parts = ['rg'];
  if (spec.literal && spec.ignoreCase) parts.push('-Fi');
  else if (spec.literal) parts.push('-F');
  else if (spec.ignoreCase) parts.push('-i');
  if (spec.raw) parts.push('--raw');
  if (spec.before > 0 && spec.before === spec.after) {
    parts.push('-C', String(spec.before));
  } else {
    if (spec.after > 0) parts.push('-A', String(spec.after));
    if (spec.before > 0) parts.push('-B', String(spec.before));
  }
  if (spec.field !== undefined) parts.push('--field', spec.field);
  parts.push(formatSearchPattern(spec.pattern));
  return parts.join(' ');
}

function formatArm(arm: BranchArm): string {
  return arm.steps.map(formatStep).join(' | ');
}

function formatStep(step: QueryStep): string {
  switch (step.kind) {
    case 'recalc':
    case 'visible':
    case 'hidden':
    case 'all':
    case 'outline':
      return step.kind;
    case 'pages':
    case 'lines':
      return step.kind + ' ' + formatIntervals(step.intervals);
    case 'range':
      return 'range ' + step.areas.map(formatWord).join(' ');
    case 'search':
      return formatSearch(step.spec);
    case 'group':
      return '(' + step.arms.map(formatArm).join('; ') + ')';
  }
}

function formatOrigin(origin: QueryOrigin): string {
  if (origin.kind === 'paths') return origin.paths.map(formatWord).join(' ');
  return '(' + formatQuery(origin.query) + ')';
}

function formatRootPipe(root: QueryRootPipe): string {
  const origin = formatOrigin(root.origin);
  return root.steps.length === 0 ? origin : origin + ' | ' + root.steps.map(formatStep).join(' | ');
}

/**
 * Canonical query spelling: single spaces between paths, ` | ` between stages,
 * `; ` between top-level roots and between grouped alternatives, `(arm; arm)`
 * for groups. `parseQuery(formatQuery(ast))` preserves the decoded structure,
 * path word spelling (quoted vs unquoted), patterns and search options.
 */
export function formatQuery(ast: QueryAst): string {
  return ast.roots.map(formatRootPipe).join('; ');
}
