import { formatNumber } from '../office/office-numbering.js';
import type { BinaryDirectory } from './ppt-binary-directory.js';
import { pptTagRecords, type PptRecord } from './legacy-ppt.js';
import type { PptTextRunEvidence } from './legacy-ppt-text-style.js';

interface Scheme { code: number; start: number; offset: number }
export interface PptNumberRecord extends Scheme { value: number }

const styles = [
  ['lowerLetter', '.'], ['upperLetter', '.'], ['decimal', ')'], ['decimal', '.'],
  ['lowerRoman', '()'], ['lowerRoman', ')'], ['lowerRoman', '.'], ['upperRoman', '.'],
  ['lowerLetter', '()'], ['lowerLetter', ')'], ['upperLetter', '()'], ['upperLetter', ')'],
  ['decimal', '()'], ['decimal', ''], ['upperRoman', '()'], ['upperRoman', ')'],
  ['chineseCounting', ''], ['chineseCounting', '.'], ['decimalEnclosedCircle', ''],
] as const;

function marker(code: number, number: number) {
  const style = styles[code];
  if (!style || number > 32767) return;
  const [format, punctuation] = style;
  const digits = formatNumber(number, format);
  if (digits) return punctuation === '()' ? '(' + digits + ')' : digits + punctuation;
}

// StyleTextProp9 is a sequence of TextPFException9, TextCFException9 and
// TextSIException structures. Preserve empty entries: they consume a run group.
function schemes(data: Buffer, streamOffset: number) {
  const result: (Scheme | undefined)[] = [];
  for (let pos = 0; pos < data.length;) {
    if (pos + 12 > data.length) return;
    const offset = pos, pf = data.readUInt32LE(pos);
    if (pf & ~0x03800000) return;
    pos += 4;
    if (pf & 0x00800000) pos += 2;
    const enabled = !!(pf & 0x02000000) && data.readUInt16LE(pos) === 1;
    if (pf & 0x02000000) pos += 2;
    let entry;
    if (pf & 0x01000000) {
      const code = data.readUInt16LE(pos), start = data.readInt16LE(pos + 2);
      if (enabled && start > 0) entry = { code, start, offset: streamOffset + offset };
      pos += 4;
    }
    if (pos + 8 > data.length) return;
    const cf = data.readUInt32LE(pos);
    if (cf & ~0x00100000) return;
    pos += cf ? 8 : 4;
    if (pos + 4 > data.length) return;
    const si = data.readUInt32LE(pos);
    if (si & ~0x60) return;
    pos += 4 + (si & 0x40 ? 2 : 0) + (si & 0x20 ? 4 : 0);
    if (pos > data.length) return;
    result.push(entry);
  }
  return result;
}

export function pptNumbering(data: Buffer, offset: number, runs: readonly PptTextRunEvidence[]) {
  const entries = schemes(data, offset);
  if (!entries?.some(Boolean)) return;
  const byRun = new Map<PptTextRunEvidence, Scheme>();
  let group = -1, previous = -1;
  for (const run of runs) {
    const index = run.pp9rt ?? 0;
    if (index !== previous) group++;
    previous = index;
    const entry = entries[group];
    if (entry && group % 16 === index) byRun.set(run, entry);
  }
  const stack: (PptNumberRecord | undefined)[] = [];
  return (run: PptTextRunEvidence | undefined, level: number, bullet: boolean) => {
    if (level < 0 || level > 8) return;
    const scheme = bullet && run && byRun.get(run);
    const current = stack[level];
    stack.length = level;
    if (!scheme) return;
    const value = current && current.code === scheme.code && current.start === scheme.start
      ? current.value + 1 : scheme.start;
    const record = { ...scheme, value };
    stack.push(record);
    const label = marker(record.code, value);
    if (label) return { label, record };
  };
}

export function shapeNumbering({ stream, children }: BinaryDirectory, shape: PptRecord, runs?: PptTextRunEvidence[]) {
  if (!runs?.length) return;
  let atom;
  for (const client of children(shape)) {
    if (client.kind !== 0xf011 || client.flags !== 15) continue;
    for (const record of pptTagRecords(stream, client, children, '___PPT9')) {
      if (record.kind !== 0xfac) continue;
      if (atom || record.flags || record.end - record.body > 65536) return;
      atom = record;
    }
  }
  if (atom) return pptNumbering(stream.read(atom.body, atom.end - atom.body), atom.body, runs);
}
