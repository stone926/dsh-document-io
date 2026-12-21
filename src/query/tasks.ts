import type { CompiledBranch, CompiledQuery } from './compile.js';
import type { ExpandedSource, ExpressionResult } from './sources.js';
import type { QueryWord } from './syntax-types.js';

/** One concrete (branch, source) pair in frozen query order. */
export interface QueryTask {
  branch: CompiledBranch;
  source: ExpandedSource;
}

/**
 * Expand compiled branches against their path expansions. Branches are emitted
 * in query order; within one source list duplicate host bindings are dropped in
 * favour of their first occurrence. Separate explicit source lists keep their
 * own occurrences.
 */
export function flattenQueryTasks(
  compiled: CompiledQuery,
  expanded: readonly ExpressionResult[],
): { tasks: QueryTask[]; empty: QueryWord[] } {
  const byStart = new Map<number, ExpressionResult>();
  for (const [index, word] of compiled.pathWords.entries()) {
    const result = expanded[index];
    if (result) byStart.set(word.range.start, result);
  }
  // Deduplicate candidate bindings of one source list: a later path word that
  // resolves to the same host target as an earlier word is skipped for the
  // same stage sequence. Branches written explicitly on the same path word
  // (e.g. `a | (rg x; rg x)`) are kept.
  const seen = new Map<number, Map<string, number>>();
  const tasks: QueryTask[] = [];
  const empty: QueryWord[] = [];
  for (const branch of compiled.branches) {
    const expression = byStart.get(branch.path.range.start);
    if (!expression) continue;
    if (expression.sources.length === 0) {
      if (expression.kind === 'pattern') empty.push(branch.path);
      continue;
    }
    const seenInList = seen.get(branch.sourceList) ?? new Map<string, number>();
    seen.set(branch.sourceList, seenInList);
    for (const source of expression.sources) {
      const dedupeKey = branchStages(branch) + '\u0000' + source.key;
      const owner = seenInList.get(dedupeKey);
      const wordStart = branch.path.range.start;
      if (owner !== undefined && owner !== wordStart) continue;
      if (owner === undefined) seenInList.set(dedupeKey, wordStart);
      tasks.push({ branch, source });
    }
  }
  return { tasks, empty };
}

/** Stage-only signature used for semantic source deduplication within a source list. */
function branchStages(branch: CompiledBranch): string {
  return branch.steps.map(step => {
    switch (step.kind) {
      case 'pages': case 'lines': return step.kind + ' ' + step.spelling;
      case 'range': return 'range ' + step.areas.map(area => area.raw).join(' ');
      case 'search': {
        const { pattern, literal, ignoreCase, raw, before, after, field } = step.spec;
        return JSON.stringify(['rg', pattern, literal, ignoreCase, raw, before, after, field ?? null]);
      }
      case 'group': return 'group';
      default: return step.kind;
    }
  }).join('|');
}
