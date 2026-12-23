import { cellLabels } from '../view/cell-matches.js';
import { quote } from './escape.js';
import { numberedLine } from './text.js';
import { sourceChangeNotes } from './header.js';
import { nextHint } from './footer.js';
import { viewAddress } from './view-address.js';
import { diagnosticHint } from './disclosed.js';
import { groupLines, type ViewGroup, type ViewResult } from '../view/result.js';
import { formatIntervals, intervalsOf } from '../view/intervals.js';
import { selectionCell } from '../selection.js';
import { describeFind } from '../view/find.js';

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

function body(group: ViewGroup, search: boolean, field: string | undefined, spaced: boolean): string[] {
  const out: string[] = [];
  const { lines } = group;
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
    else if (index && first.role !== 'outline' && first.number > lines[index - 1]!.number + 1 && (!search || spaced)) out.push('--');
    out.push(...block.map(row => numberedLine(row, search ? row.role === 'hit' : row.role !== 'context')));
    index = last;
  }
  return out;
}

function emptyMessage(group: ViewGroup, mode: ViewResult['mode']): string {
  if (group.outside || mode === 'text') return 'No selected lines';
  return mode === 'outline' ? 'No headings' : 'No matches';
}

// Only combine whole units. Range selections keep their local addresses.
function emptyUnits(groups: readonly ViewGroup[], start: number, mode: ViewResult['mode'], common = false) {
  const first = groups[start]!;
  const part = first.part;
  const sheet = part?.kind === 'sheet' && !part.range && (mode === 'literal' || mode === 'regex');
  if (first.lines.length || !part || (!sheet && part.kind !== 'page' && part.kind !== 'slide')) return;
  let end = start;
  while (end + 1 < groups.length) {
    const next = groups[end + 1]!;
    if (next.lines.length || next.outside !== first.outside || next.part?.kind !== part.kind
      || next.part.range || next.part.total !== part.total || next.part.index <= groups[end]!.part!.index) break;
    end++;
  }
  if (groups.length === 1) return;
  const numbers = groups.slice(start, end + 1).map(group => group.part!.index);
  const where = part.kind + (numbers.length > 1 ? 's ' : ' ') + formatIntervals(intervalsOf(numbers))
    + (!common && part.total ? ' of ' + part.total : '');
  return { end, text: '(' + emptyMessage(first, mode) + ' on ' + where + ')' };
}

function rowNumber(line: string): number | undefined {
  return Number(/^([1-9]\d*)[:\-] /u.exec(line)?.[1]) || undefined;
}

export function renderView(value: ViewResult): string {
  const { source, mode, find, window } = value;
  const groups = groupLines(value);
  const out: string[] = [];
  const search = mode === 'literal' || mode === 'regex';
  const spaced = groups.some(group => group.lines.some(row => row.role === 'context')
    || group.hints.some(hint => rowNumber(hint) !== undefined));
  const spec = find ? describeFind(find) : undefined;
  const title = spec ? mode + ' ' + quote(spec.pattern, 120) + (spec.normalize ? ' (normalized)' : '')
    + (spec.field ? ' in ' + spec.field : '') : mode;
  const address = source && viewAddress(source, groups);
  if (source && address) {
    out.push(...sourceChangeNotes({ ...value, source }));
    out.push(address.header(title), ...(value.hints ?? []));
  } else if (mode !== 'text') out.push('(' + title + ' view)');
  let count = 0, hits = 0;
  for (let i = 0; i < groups.length; i++) {
    const group = groups[i]!;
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
    if (!group.lines.length) {
      if (source || mode !== 'text' || group.totalLines) {
        const scope = group.outside || mode === 'text' ? '' : ' in selection';
        out.push('(' + emptyMessage(group, mode) + scope + ', ' + group.totalLines
          + (group.totalLines === 1 ? ' source line)' : ' source lines)'));
      }
    } else {
      count += group.lines.length;
      hits += group.lines.filter(row => row.role === 'hit').length;
      const leads = group.hints.map(rowNumber).filter((number): number is number => number !== undefined);
      const lead = leads.at(-1);
      if (spaced && lead !== undefined && group.lines[0]!.number > lead + 1) out.push('--');
      out.push(...body(group, search, spec?.field, spaced));
    }
  }
  const amount = (n: number, label: string) => n + ' ' + label + (n === 1 ? ' line' : ' lines');
  const detail = search ? [hits || !count ? amount(hits, 'matching') : '', count > hits ? amount(count - hits, 'context') : '']
    .filter(Boolean).join(', ') : count + (count === 1 ? ' line' : ' lines');
  if (window.next) {
    const prefix = window.stop === 'cap' ? 'Output capped. ' : '';
    const progress = !source && !search ? detail + ' of ' + groups[0]!.totalLines : detail;
    if (count) out.push('');
    out.push('(' + prefix + progress + '. ' + nextHint(window.next) + ')');
  } else if (!source && mode === 'text' && count === groups[0]?.totalLines) {
    if (count) out.push('');
    out.push('(End of file - total ' + count + ' lines)');
  } else if (search && (hits > 1 || count > hits)) {
    out.push('(' + detail + ')');
  }
  return out.join('\n');
}
