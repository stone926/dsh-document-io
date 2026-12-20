import type { CfbStream } from '../cfb/cfb-file.js';
import { pptTagRecords, type PptRecord, type PptChildren } from './legacy-ppt.js';
import type { SlideTiming, TimingNode } from './pptx-timing.js';

const actions = ['anim', 'animClr', 'animEffect', 'animMotion', 'animRot', 'animScale', 'set', 'cmd'];
const triggers = new Map([[1, 'onBegin'], [3, 'begin'], [4, 'end'], [5, 'onClick'], [7, 'onMouseOver'],
  [9, 'onNext'], [10, 'onPrev'], [11, 'onStopAudio']]);

function shapeTarget(stream: CfbStream, parent: PptRecord, children: PptChildren, effect?: (id: number) => void, depth = 0): string | undefined {
  if (depth > 3) return;
  for (const r of children(parent)) {
    if (r.kind === 0x2afb && r.end - r.body === 20) {
      const bytes = stream.read(r.body, 12);
      if (bytes.readUInt32LE(4) === 1) return String(bytes.readUInt32LE(8));
      if (bytes.readUInt32LE(4) === 2) effect?.(bytes.readUInt32LE(8));
    }
    if (r.kind === 0xf12a || r.kind === 0xf13c) {
      const target = shapeTarget(stream, r, children, effect, depth + 1);
      if (target) return target;
    }
  }
}

// MS-PPT TimePropertyList4TimeNodeContainer. recInstance distinguishes
// the node role and effect class. The value is a typed TimeVariantInt.
const roles = ['', 'clickEffect', 'withEffect', 'afterEffect', 'mainSeq', 'interactiveSeq',
  'clickPar', 'withGroup', 'afterGroup', 'tmRoot'];
const classes = ['', 'entr', 'exit', 'emph', 'path', 'verb', 'mediacall'];

function nodeProperties(stream: CfbStream, data: PptRecord[], children: PptChildren) {
  const lists = data.filter(r => r.kind === 0xf13d);
  if (lists.length !== 1) return;
  const values = new Map<number, number | null>();
  for (const entry of children(lists[0]!)) {
    const key = entry.flags >>> 4;
    if (entry.kind !== 0xf142 || (key !== 20 && key !== 11) || entry.end - entry.body !== 5) continue;
    const record = stream.read(entry.body, 5);
    if (record[0] === 1) values.set(key, values.has(key) ? null : record.readUInt32LE(1));
  }
  return { role: roles[values.get(20) ?? -1], presetClass: classes[values.get(11) ?? -1] };
}

function variantString(stream: CfbStream, entries: Iterable<PptRecord>, instance?: number) {
  const fields = [...entries].filter(r => r.kind === 0xf142 && (instance === undefined || r.flags >>> 4 === instance));
  const field = fields[0];
  if (!field || fields.length !== 1 || field.end - field.body < 3 || field.end - field.body > 1024) return;
  const value = stream.read(field.body, field.end - field.body);
  if (value[0] === 3) return value.toString('utf16le', 1).replace(/[\x00-\x1f]+/gu, ' ').trim();
}

function behavior(stream: CfbStream, node: TimingNode, action: PptRecord, children: PptChildren) {
  const fields = [...children(action)];
  if (node.kind === 'animEffect' || node.kind === 'cmd') node.effect = variantString(stream, fields, 1);
  if (node.kind === 'set') node.setTo = variantString(stream, fields, 1);
  const common = fields.find(r => r.kind === 0xf12a);
  const names = common && [...children(common)].find(r => r.kind === 0xf13e);
  if (names) node.property = variantString(stream, children(names));
}

// The tag identifies a framed binary record sequence. Other client extension
// payloads are opaque and may contain unrelated private application data.
export function binaryTiming(stream: CfbStream, page: PptRecord, children: PptChildren,
  ids: ReadonlySet<number>, maxDepth: number, effect?: (id: number) => string | undefined): SlideTiming | undefined {
  const output: SlideTiming = { nodes: [], effects: 0 };
  type Node = SlideTiming['nodes'][number];
  const visit = (container: PptRecord, depth: number, parent?: number) => {
    if (depth > Math.min(maxDepth, 128) || output.nodes.length >= 32768) return;
    const data = [...children(container)];
    const head = data.find(r => r.kind === 0xf127 && r.end - r.body === 32);
    if (!head) return;
    const bytes = stream.read(head.body, 32);
    const type = bytes.readUInt32LE(8), flags = bytes.readUInt32LE(28), duration = bytes.readInt32LE(24);
    const action = data.find(r => r.kind >= 0xf12b && r.kind <= 0xf132);
    let mediaRoute: string | undefined;
    const target = shapeTarget(stream, action ?? container, children, id => { mediaRoute = effect?.(id); });
    const kind = action ? actions[action.kind - 0xf12b]! : type === 0 ? 'par' : type === 1 ? 'seq'
      : type === 4 ? 'media' : 'behavior';
    const node: Node = { ordinal: output.nodes.length + 1, kind, parent, mediaRoute,
      ...nodeProperties(stream, data, children),
      ...(container.kind === 0xf145 && { branch: 'sub' as const }),
      ...(flags & 16 && { duration: duration === -1 ? 'indefinite' : String(duration) }),
      ...(target && { target, ...(!ids.has(Number(target)) && { unresolved: true }) }) };
    output.nodes.push(node);
    if (action || type === 4) output.effects++;
    if (action) behavior(stream, node, action, children);
    for (const r of data) {
      if (r.kind === 0xf125) {
        const phase = (['', 'start', 'end', 'next', 'previous'] as const)[r.flags >>> 4];
        const condition = [...children(r)].find(a => a.kind === 0xf128 && a.end - a.body === 16);
        if (!phase || !condition) continue;
        const record = stream.read(condition.body, 16), delay = record.readInt32LE(12);
        const id = record.readUInt32LE(8);
        (node.conditions ??= []).push({ phase, event: triggers.get(record.readUInt32LE(4)),
          ...(record.readUInt32LE(0) === 2 && { node: String(id) }), shape: shapeTarget(stream, r, children),
          delay: delay === -1 ? 'indefinite' : String(delay) });
      } else if (r.kind === 0xf144 || r.kind === 0xf145) visit(r, depth + 1, node.ordinal);
    }
  };
  for (const entry of pptTagRecords(stream, page, children, '___PPT10')) {
    if (entry.kind === 0xf144) visit(entry, 1);
  }
  return output.effects ? output : undefined;
}
