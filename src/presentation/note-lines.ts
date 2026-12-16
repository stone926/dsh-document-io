import type { OutputTargetKind } from '../export/types.js';
import type { ReadingNote } from '../read-window-types.js';
import { imageBatch, pageRanges } from './image-guidance.js';
import { POLICIES, numberParam, textParam, type NoteAction } from './note-policy.js';
import { quote } from './escape.js';

export interface NoteOutput {
  target?: OutputTargetKind;
  evidence?: boolean;
  image?: boolean;
}

function location(note: ReadingNote): string {
  if (note.units) return note.units.kind + 's ' + pageRanges(note.units.indices);
  if (note.unit) return note.unit.kind + ' ' + note.unit.index;
  const pages = textParam(note, 'pages');
  if (!pages) return '';
  const total = numberParam(note, 'pageTotal');
  const count = note.count && total && note.count !== total ? ' (' + note.count + ' of ' + total + ')' : '';
  return (note.count === 1 ? 'page ' : 'pages ') + quote(pages, 160).slice(1, -1) + count;
}

interface Notice {
  reasons: Set<string>;
  sources: ReadingNote[];
  where: string;
  action?: NoteAction;
  details: Set<string>;
}

// Group by semantic location, never by a shortened display string.
function notices(notes: readonly ReadingNote[]): Notice[] {
  const groups = new Map<string, Notice>();
  for (const note of notes) {
    const item = POLICIES.get(note.code)?.text?.(note);
    if (!item) continue;
    const action = typeof item === 'string' ? undefined : item.action;
    const reason = typeof item === 'string' ? item : item.text;
    const where = location(note);
    const scope = note.units ?? note.unit ?? note.params?.pages;
    const key = action === 'image' ? JSON.stringify([action, scope ?? note.code, note.params?.imageVisible, note.params?.imageHidden])
      : action ? action : JSON.stringify([scope, reason]);
    const group: Notice = groups.get(key) ?? { action, reasons: new Set<string>(), sources: [], where, details: new Set<string>() };
    group.reasons.add(reason);
    group.sources.push(note);
    if (typeof item !== 'string' && item.detail) group.details.add(item.detail);
    groups.set(key, group);
  }
  return [...groups.values()];
}

function exportHint(group: Notice, output: NoteOutput) {
  if (group.action === 'assets') {
    return output.target === 'file' ? 'Set assets to a new directory path' : 'Set assets=true';
  }
  const files = [...group.details].join(', ');
  if (output.evidence) return 'See ' + files + ' in evidence';
  return (output.target === 'file' ? 'Set evidence to a new directory path' : 'Set evidence=true') + ' for ' + files;
}

function messages(notes: readonly ReadingNote[], output: NoteOutput) {
  const groups = notices(notes);
  const visual = groups.filter(g => g.action === 'image' && g.where && !output.image && g.sources[0]!.params?.imageHidden !== true);
  const targets = visual.filter(g => g.sources[0]!.params?.imageVisible !== true);
  const batch = output.image ? undefined : imageBatch(targets.flatMap(group => group.sources));
  const action = batch && (targets.length < visual.length ? 'Unseen: ' : '')
    + 'read_image(pages="' + batch.pages + '")' + (batch.truncated ? ' (first batch)' : '');
  const messages: string[] = [];
  for (const group of groups) {
    const { where, reasons, sources } = group;
    const first = sources[0]!;
    const reason = [...reasons].join(group.action === 'image' ? ', ' : '. ');
    const located = !where ? reason : first.code === 'PDF_NO_NATIVE_TEXT' && reasons.size === 1
      ? 'No extractable text on ' + where : where + ': ' + reason;
    if (group.action === 'assets' || group.action === 'evidence') {
      messages.push(located + '. ' + exportHint(group, output));
    } else if (group.action !== 'image' || !where || output.image || first.params?.imageHidden === true || visual.length > 1) {
      messages.push(located);
    } else if (first.params?.imageVisible === true) {
      const noun = first.units?.kind ?? first.unit?.kind ?? 'page';
      const plural = first.units || !first.unit && first.count !== 1;
      messages.push(located + ' - ' + noun + ' image' + (plural ? 's' : '') + ' already in context');
    } else if (action) {
      // A complete selector already names the affected units.
      const brief = !batch.partial && (first.units || first.unit);
      const detail = brief ? reason : located;
      messages.push(detail + ' - ' + action);
    } else {
      messages.push(located);
    }
  }
  if (visual.length > 1) {
    if (action) messages.push(action);
    else if (!targets.length) {
      const first = visual[0]!.sources[0]!;
      const kind = first.units?.kind ?? first.unit?.kind ?? 'page';
      messages.push(kind + ' images already in context');
    }
  }
  return messages;
}

export function noteText(note: ReadingNote): string | undefined {
  return messages([note], {})[0];
}

export function noteLine(note: ReadingNote): string | undefined {
  const text = noteText(note);
  return text && '(Note: ' + text + ')';
}

export function formatNoteLines(notes: readonly ReadingNote[], output: NoteOutput = {}): string[] {
  return messages(notes, output).map(text => '(Note: ' + text + ')');
}
