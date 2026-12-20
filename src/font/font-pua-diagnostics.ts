import type { FontPuaCandidateDescription, FontPuaConflict } from './font-pua-policy.js';

export function describeFontPuaConflict({ selected, alternatives, omittedAlternatives = 0 }: FontPuaConflict) {
  return { selected: JSON.stringify(selected.text), alternatives: list(alternatives, omittedAlternatives, selected.text) };
}

function list(alternatives: readonly FontPuaCandidateDescription[], omitted: number, selected?: string) {
  const unique = [...new Set(alternatives.map(value => value.text).filter(value => value !== selected))];
  const visible = unique.slice(0, 3).map(value => JSON.stringify(value));
  const more = unique.length - visible.length + omitted;
  if (more) visible.push(more + ' more');
  return visible.join(', ');
}

// Keep the ledger short. The source map retains each occurrence.
export class PuaIssueSamples {
  private readonly examples = new Map<string, string>();

  add(location: string, candidates: readonly FontPuaCandidateDescription[], omitted = 0) {
    if (this.examples.size >= 8) return;
    const detail = 'Possible readings · ' + list(candidates, omitted);
    if (!this.examples.has(detail)) this.examples.set(detail, '- ' + location + ' | ' + detail);
  }

  lines() { return [...this.examples.values()]; }
}
