import { escapeLine, quote } from './escape.js';
import { numberedLine } from './text.js';
import { sourceChangeNotes } from './header.js';
import { resourceUri } from '../resource-uri.js';
import type { ViewLine } from '../view/project.js';
import type { ViewGroup, ViewResult } from '../view/result.js';
import { formatIntervals, type Interval } from '../view/intervals.js';
import { describeFind } from '../view/find.js';

export function rangesOf(lines: readonly ViewLine[]): Interval[] {
  const spans: Interval[] = [];
  for (const { number } of lines) {
    const last = spans.at(-1);
    if (last?.end === number - 1) last.end = number;
    else spans.push({ start: number, end: number });
  }
  return spans;
}

function body(group: ViewGroup, search: boolean): string[] {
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
    if (unit && first.role !== 'outline') details.push(unit.kind + ' ' + unit.index + (unit.label ? ' ' + quote(unit.label, 60) : ''));
    if (search) {
      const hits = block.filter(row => row.role === 'hit');
      details.push(hits.length ? (hits.length === 1 ? 'Hit ' : 'Hits ') + formatIntervals(rangesOf(hits))
        : first.forHit ? 'Context for hit at line ' + first.forHit : 'Context');
      for (const hit of hits) {
        if (hit.cell) details.push('L' + hit.number + ' ' + hit.cell + ' ' + hit.field);
        if (hit.matchStart && (hit.number === hit.matchStart || hit.number === first.number)) {
          details.push('match spans ' + hit.matchStart + '-' + hit.matchEnd);
        }
      }
    }
    if (details.length) out.push('(' + details.join(', ') + ')');
    else if (index && first.role !== 'outline') out.push('(…)');
    out.push(...block.map(numberedLine));
    index = last;
  }
  return out;
}

export function renderView(value: ViewResult): string {
  const { source, mode, find, groups, window } = value;
  const out = ['<path>' + escapeLine(value.path, { embedded: true }) + '</path>', '<type>file</type>', '<content>'];
  const search = mode === 'literal' || mode === 'regex';
  const spec = find && describeFind(find);
  const title = spec ? mode + ' ' + quote(spec.pattern, 120) + (spec.normalize ? ' (normalized)' : '')
    + (spec.field ? ' in ' + spec.field : '') : mode;
  if (source) {
    out.push(...sourceChangeNotes({ ...value, source }));
    out.push('(' + source.format + ' ' + title + ' view; root ' + resourceUri(source.mount, '', source.version) + ')');
  } else if (mode !== 'text') out.push('(' + title + ' view)');
  let count = 0, hits = 0;
  for (const group of groups) {
    if (source) out.push('(Source file_path=' + quote(group.file_path) + (group.label ? ', ' + group.label : '') + ')');
    out.push(...group.notes);
    if (!group.lines.length) {
      const empty = group.outside ? 'No selected lines' : search ? 'No matches' : mode === 'outline' ? 'No headings' : 'No selected lines';
      if (source || mode !== 'text' || group.totalLines) out.push('(' + empty + ' in selection, ' + group.totalLines + ' source lines)');
    } else {
      count += group.lines.length;
      hits += group.lines.filter(row => row.role === 'hit').length;
      out.push(...body(group, search));
    }
  }
  if (count) out.push('');
  const amount = (n: number, label: string) => n + ' ' + label + (n === 1 ? ' line' : ' lines');
  const detail = search ? [hits || !count ? amount(hits, 'matching') : '', count > hits ? amount(count - hits, 'context') : '']
    .filter(Boolean).join(', ') : count + (count === 1 ? ' line' : ' lines');
  if (window.next) {
    const prefix = window.stop === 'cap' ? 'Output capped. ' : '';
    const progress = !source && !search ? detail + ' of ' + groups[0]!.totalLines : detail;
    out.push('(' + prefix + progress + '. Next: ' + escapeLine(JSON.stringify(window.next)) + ')');
  } else if (!source && mode === 'text' && count === groups[0]?.totalLines) {
    out.push('(End of file - total ' + count + ' lines)');
  } else {
    out.push('(' + detail + '. End of selection.)');
  }
  out.push('</content>');
  return out.join('\n');
}
