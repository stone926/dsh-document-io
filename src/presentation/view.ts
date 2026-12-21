import { cellLabels } from '../view/cell-matches.js';
import { escapeLine, quote } from './escape.js';
import { numberedLine } from './text.js';
import { hiddenNotice, sourceChangeNotes } from './header.js';
import { parseResourceUri } from '../resource-uri.js';
import { nextHint } from './footer.js';
import { viewAddress } from './view-address.js';
import { diagnosticHint } from './disclosed.js';
import { groupLines, type ViewGroup, type ViewResult } from '../view/result.js';
import { formatIntervals, intervalsOf } from '../view/intervals.js';
import { selectionCell } from '../selection.js';
import { describeFind, type Find, type Operation } from '../view/find.js';

// A rectangular label would imply extra matches for gaps, diagonals or
// reordered cells. Only compress a verified one-to-one run of hit lines.
function cellRun(hits: ViewGroup['lines'], field?: string): string | undefined {
  const first = hits[0];
  if (hits.length < 2 || !first?.cell || !first.field) return;
  if (hits.some((hit, i) => !hit.cell || hit.field !== first.field || hit.number !== first.number + i
    || hit.matchStart !== undefined || hit.matches !== undefined)) return;
  try {
    const start = selectionCell(first.cell);
    const next = selectionCell(hits[1]!.cell!);
    const down = next.row - start.row, across = next.column - start.column;
    if (down < 0 || across < 0 || down + across !== 1) return;
    for (let i = 2; i < hits.length; i++) {
      const cell = selectionCell(hits[i]!.cell!);
      if (cell.row !== start.row + down * i || cell.column !== start.column + across * i) return;
    }
    return first.cell + ':' + hits.at(-1)!.cell + (field === first.field ? '' : ' ' + first.field);
  } catch {
    // Other cell labels, e.g. merged areas, keep their individual locators.
    return;
  }
}

function body(group: ViewGroup, search: boolean, field?: string): string[] {
  const out: string[] = [];
  const { lines } = group;
  const mixed = search && lines.some(row => row.role === 'context');
  for (let index = 0; index < lines.length;) {
    const first = lines[index]!;
    const unit = first.unit;
    let last = index + 1;
    while (last < lines.length && lines[last]!.unit?.index === unit?.index
      && lines[last]!.number === lines[last - 1]!.number + 1) last++;
    const block = lines.slice(index, last);
    const details: string[] = [];
    const previous = lines[index - 1]?.unit;
    if (unit && first.role !== 'outline' && (previous?.kind !== unit.kind || previous.index !== unit.index)) {
      const marked = unit.kind === 'page' && first.text === '[page ' + unit.index + ']'
        || unit.kind === 'slide' && first.text === '[Slide ' + unit.index + ']'
        || unit.kind === 'sheet' && first.text.startsWith('[Sheet ' + unit.index + '/');
      const heading = unit.kind === 'section' && first.text.replace(/^#{1,6}\s+/u, '').trim() === unit.label?.trim();
      if (!marked) details.push(unit.kind + ' ' + unit.index + (unit.label && !heading ? ' ' + quote(unit.label, 60) : ''));
    }
    if (search) {
      const hits = block.filter(row => row.role === 'hit');
      const span = hits[0]?.matchStart && hits[0].matchStart === hits[0].number && hits[0].matchEnd === hits.at(-1)?.number;
      if (!hits.length) details.push(first.forHit ? 'Context for hit at line ' + first.forHit : 'Context');
      else if (!span && (mixed || hits.length > 1)) {
        details.push((hits.length === 1 ? 'Hit ' : 'Hits ') + formatIntervals(intervalsOf(hits.map(hit => hit.number))));
      }
      const cells = cellRun(hits, field);
      if (cells) details.push(cells);
      for (const hit of hits) {
        if (hit.cell && !cells && !((hit.field === field || !field && hit.field === 'value' && !hit.text.includes('{=')) && !hit.matches && hit.text.startsWith(hit.cell + '=') && !/\s[A-Z]+[1-9]\d*(?::[A-Z]+[1-9]\d*)?=/u.test(hit.text))) {
          const prefix = hits.length === 1 ? '' : 'L' + hit.number + ' ';
          details.push(prefix + cellLabels(hit, field));
        }
        if (hit.matchStart && (hit.number === hit.matchStart || hit.number === first.number)) {
          details.push((span ? 'Match spans ' : 'match spans ') + hit.matchStart + '-' + hit.matchEnd);
        }
      }
    }
    if (details.length) out.push('(' + details.join(', ') + ')');
    else if (!search && index && first.role !== 'outline' && first.number > lines[index - 1]!.number + 1) out.push('(…)');
    out.push(...block.map(numberedLine));
    index = last;
  }
  return out;
}

function emptyMessage(group: ViewGroup, mode: Operation['kind']): string {
  if (group.outside || mode === 'text') return 'No selected lines';
  return mode === 'outline' ? 'No headings' : 'No matches';
}

// Only combine whole units. Range selections keep their local addresses.
function emptyUnits(groups: readonly ViewGroup[], start: number, mode: Operation['kind'], common = false) {
  const first = groups[start]!;
  const part = first.part;
  const sheet = part?.kind === 'sheet' && !part.range && (mode === 'literal' || mode === 'regex');
  if (first.lines.length || !part || (!sheet && part.kind !== 'page' && part.kind !== 'slide')) return;
  let end = start;
  while (end + 1 < groups.length) {
    const next = groups[end + 1]!;
    if (next.lines.length || next.outside !== first.outside || next.part?.kind !== part.kind
      || next.part.range || next.part.total !== part.total || next.part.index <= groups[end]!.part!.index
      || (next.mode ?? mode) !== mode) break;
    end++;
  }
  if (groups.length === 1) return;
  const numbers = groups.slice(start, end + 1).map(group => group.part!.index);
  const where = part.kind + (numbers.length > 1 ? 's ' : ' ') + formatIntervals(intervalsOf(numbers))
    + (!common && part.total ? ' of ' + part.total : '');
  return { end, text: '(' + emptyMessage(first, mode) + ' on ' + where + ')' };
}

function groupMode(value: ViewResult, group: ViewGroup): Operation['kind'] {
  return group.mode ?? value.mode;
}

function groupFind(value: ViewResult, group: ViewGroup): Find | undefined {
  const mode = groupMode(value, group);
  if (mode !== 'literal' && mode !== 'regex') return undefined;
  return group.find ?? value.find;
}

function sameFind(a: Find | undefined, b: Find | undefined): boolean {
  return JSON.stringify(a ?? null) === JSON.stringify(b ?? null);
}

function sourceName(group: ViewGroup): string {
  const full = group.source?.displayPath ?? group.file_path;
  return full;
}

function shortSourceNames(groups: readonly ViewGroup[]): Map<ViewGroup, string> {
  const full = groups.map(group => sourceName(group));
  const base = (path: string) => path.split(/[\\/]/u).filter(Boolean).at(-1) ?? path;
  const unique = [...new Set(full)];
  const bases = unique.map(base);
  const counts = new Map<string, number>();
  for (const name of bases) counts.set(name, (counts.get(name) ?? 0) + 1);
  const chosen = new Map(unique.map((path, index) => [path, counts.get(bases[index]!) === 1 ? bases[index]! : path]));
  const result = new Map<ViewGroup, string>();
  groups.forEach((group, index) => result.set(group, chosen.get(full[index]!) ?? full[index]!));
  return result;
}

function partLabel(group: ViewGroup): string {
  const part = group.part;
  if (!part) return '';
  if (part.kind === 'page' || part.kind === 'slide') return part.kind + ' ' + part.index;
  if (part.kind === 'sheet') {
    return 'sheet ' + part.index + (part.label ? ' ' + quote(part.label, 60) : '') + (part.range ? '!' + part.range : '');
  }
  return part.kind + ' ' + part.index;
}

/** Root visible readings name their hidden layers in the first window, like the single-leaf envelope. */
function rootHiddenHint(group: ViewGroup, compact: boolean): string | undefined {
  if (compact) return undefined;
  if (!group.facts?.hiddenSummary) return undefined;
  if (group.hints.some(hint => hint.includes('Hidden:'))) return undefined;
  let route: string;
  try {
    route = parseResourceUri(group.file_path).route;
  } catch {
    return undefined;
  }
  return hiddenNotice({ route, facts: group.facts, documentDisclosure: undefined });
}

export function renderView(value: ViewResult): string {
  const { source, window } = value;
  const groups = groupLines(value);
  const out = ['<path>' + escapeLine(value.path, { embedded: true }) + '</path>', '<type>file</type>', '<content>'];
  const queries = groups.map(group => group.query ?? '');
  const uniformQuery = queries.every(query => query === queries[0]);
  const labelGroups = groups.length > 1 && (!source || !uniformQuery);
  const modes = groups.map(group => groupMode(value, group));
  const uniformMode = modes.every(mode => mode === modes[0]);
  const firstFind = groupFind(value, groups[0]!);
  const uniformFind = uniformMode && groups.every(group => sameFind(groupFind(value, group), firstFind));
  const search = (uniformMode ? modes[0]! : 'text') === 'literal' || (uniformMode ? modes[0]! : 'text') === 'regex';
  const spec = uniformFind && firstFind ? describeFind(firstFind) : undefined;
  const address = source && !labelGroups ? viewAddress(source, groups) : undefined;
  if (source) {
    out.push(...sourceChangeNotes({ ...value, source }));
    const title = uniformMode && search && spec ? modes[0] + ' ' + quote(spec.pattern, 120)
      + (spec.normalize ? ' (normalized)' : '') + (spec.field ? ' in ' + spec.field : '')
      + (groups[0]?.outline ? ' in outline' : '')
      : uniformMode && !search ? modes[0]! : 'query';
    if (address && value.documentDisclosure !== 'compact') out.push(address.header(title));
    if (value.hints) out.push(...value.hints);
  } else if (value.hints) {
    out.push(...value.hints);
  }
  if (!source && !labelGroups && uniformMode && modes[0] !== 'text') {
    const title = search && spec ? modes[0] + ' ' + quote(spec.pattern, 120)
      + (spec.normalize ? ' (normalized)' : '') + (spec.field ? ' in ' + spec.field : '') : modes[0]!;
    out.push('(' + title + ' view)');
  }
  const names = labelGroups ? shortSourceNames(groups) : undefined;
  let count = 0, hits = 0;
  for (let i = 0; i < groups.length; i++) {
    const group = groups[i]!;
    const mode = groupMode(value, group);
    const groupIsSearch = mode === 'literal' || mode === 'regex';
    const groupFindSpec = groupFind(value, group);
    const groupSpec = groupFindSpec ? describeFind(groupFindSpec) : undefined;
    if (labelGroups) {
      const label = [names?.get(group) ?? sourceName(group), group.query || mode, partLabel(group)].filter(Boolean).join(' · ');
      out.push(label);
    }
    if (group.error) {
      out.push('(Error: ' + escapeLine(group.error.message, { embedded: true }) + ')');
      continue;
    }
    const empty = emptyUnits(groups, i, mode, address?.common);
    if (empty) {
      for (let j = i; j <= empty.end; j++) {
        const leaf = groups[j]!;
        if (!leaf.hints.length) continue;
        const marker = address?.marker(leaf);
        if (marker && !leaf.hints.every(diagnosticHint)) out.push(marker);
        out.push(...leaf.hints);
      }
      out.push(empty.text);
      i = empty.end;
      continue;
    }
    const marker = address?.marker(group);
    if (marker) out.push(marker);
    out.push(...group.hints);
    const hidden = rootHiddenHint(group, value.documentDisclosure === 'compact');
    if (hidden) out.push(hidden);
    if (!group.lines.length) {
      if (source || value.groups.length > 1 || mode !== 'text' || group.totalLines) {
        const scope = group.outside || mode === 'text' ? '' : ' in selection';
        out.push('(' + emptyMessage(group, mode) + scope + ', ' + group.totalLines
          + (group.totalLines === 1 ? ' source line)' : ' source lines)'));
      }
    } else {
      count += group.lines.length;
      hits += group.lines.filter(row => row.role === 'hit').length;
      out.push(...body(group, groupIsSearch, groupSpec?.field));
    }
  }
  const amount = (n: number, label: string) => n + ' ' + label + (n === 1 ? '' : 's');
  const detail = hits || (value.mode === 'regex' || value.mode === 'literal')
    ? [hits || !count ? amount(hits, 'matching line') : '', count > hits ? amount(count - hits, 'context line') : ''].filter(Boolean).join(', ')
    : amount(count, 'line');
  if (window.next) {
    const prefix = window.stop === 'cap' ? 'Output capped. ' : '';
    const progress = !source ? detail + ' of ' + value.totalLines : detail;
    if (count) out.push('');
    out.push('(' + prefix + progress + '. ' + nextHint(window.next) + ')');
  } else if (!source && !search && count === value.totalLines && groups.length === 1) {
    if (count) out.push('');
    out.push('(End of file - total ' + count + ' lines)');
  } else if (search && (hits > 1 || count > hits)) {
    out.push('(' + detail + ')');
  }
  out.push('</content>');
  return out.join('\n');
}
