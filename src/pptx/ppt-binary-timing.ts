import type { CfbStream } from '../cfb/cfb-file.js';
import type { PptRecord, PptChildren } from './legacy-ppt.js';
import type { SlideTiming } from './pptx-timing.js';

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
      ...(container.kind === 0xf145 && { branch: 'sub' as const }),
      ...(flags & 16 && { duration: duration === -1 ? 'indefinite' : String(duration) }),
      ...(target && { target, ...(!ids.has(Number(target)) && { unresolved: true }) }) };
    output.nodes.push(node);
    if (action || type === 4) output.effects++;
    if (action?.kind === 0xf12d) {
      const effect = [...children(action)].find(r => r.kind === 0xf142 && r.end - r.body >= 3 && r.end - r.body < 1024);
      if (effect) {
        const value = stream.read(effect.body, effect.end - effect.body);
        if (value[0] === 3) node.effect = value.toString('utf16le', 1).replace(/[\x00-\x1f]+/gu, ' ').trim();
      }
    }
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
  for (const item of children(page)) {
    if (item.kind !== 0x1388) continue;
    for (const tag of children(item)) {
      if (tag.kind !== 0x138a) continue;
      const props = [...children(tag)], name = props.find(r => r.kind === 0xfba && r.end - r.body === 16);
      if (!name || stream.read(name.body, 16).toString('utf16le') !== '___PPT10') continue;
      for (const blob of props) if (blob.kind === 0x138b) {
        for (const entry of children(blob)) if (entry.kind === 0xf144) visit(entry, 1);
      }
    }
  }
  return output.effects ? output : undefined;
}
