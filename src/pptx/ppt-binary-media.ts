import { createHash } from 'node:crypto';
import type { CfbStream } from '../cfb/cfb-file.js';
import { mediaPath, matchesMediaContainer, type MediaPart } from '../image/media-containers.js';
import { fixedPptAtom, pptSingletonRecord } from './legacy-ppt-text.js';
import type { PptChildren, PptRecord } from './legacy-ppt.js';
import type { PptxPage, PptxText } from './pptx-types.js';

type Marker = NonNullable<PptxText['media']>;
interface Sound { name?: string; data: PptRecord; loaded?: MediaPart }
interface External { kind: Marker['kind']; sound?: number; linked: boolean }

function fixed(record: PptRecord | null | undefined, size: number) {
  return record && !record.flags && fixedPptAtom(record, size) ? record : undefined;
}

function unique<T>(map: Map<number, T | null>, id: number, value: T) {
  if (id) map.set(id, map.has(id) ? null : value);
}

// MS-PPT 2.4.16 and 2.10. Sound IDs, external object IDs and shape IDs
// occupy different namespaces. Only live references can publish an asset.
export class BinaryMedia {
  private readonly objects = new Map<number, External | null>();
  private readonly sounds = new Map<number, Sound | null>();

  constructor(private readonly stream: CfbStream, private readonly limit: number) {}

  collect(entry: PptRecord, children: PptChildren) {
    if (entry.kind === 0x7e4 && entry.flags === 0x5f) {
      for (const sound of children(entry)) {
        if (sound.kind !== 0x7e6 || sound.flags !== 15) continue;
        const parts = [...children(sound)];
        const string = (instance: number, max: number) => {
          const atom = pptSingletonRecord(parts.filter(p => p.flags === instance << 4), 0xfba);
          if (!atom || (atom.end - atom.body) % 2 || atom.end - atom.body > max * 2) return;
          return this.stream.read(atom.body, atom.end - atom.body).toString('utf16le').replace(/\0+$/u, '');
        };
        const number = string(2, 10), data = pptSingletonRecord(parts, 0x7e7);
        if (!number || !/^\d+$/u.test(number) || +number > 0xffffffff || !data || data.flags) continue;
        const name = string(0, 1024)?.split(/[\\/]/u).at(-1)?.replace(/[\0-\x1f:]/gu, '');
        unique(this.sounds, Number(number), { data, name });
      }
    } else if (entry.kind === 0x409 && entry.flags === 15) {
      for (const item of children(entry)) {
        const video = item.kind === 0x1006 || item.kind === 0x1007;
        if (item.flags !== 15 || !video && ![0x100d, 0x100e, 0x100f, 0x1010].includes(item.kind)) continue;
        const parent = video ? pptSingletonRecord(children(item), 0x1005) : item;
        if (!parent || parent.flags !== 15) continue;
        const atom = fixed(pptSingletonRecord(children(parent), 0x1004), 8);
        if (!atom) continue;
        const id = this.stream.read(atom.body, 4).readUInt32LE();
        const linked = item.kind !== 0x100f;
        const ref = linked ? undefined : pptSingletonRecord(children(parent), 0x1013);
        const sound = ref?.flags === 0x11 && fixedPptAtom(ref, 8, 1) ? this.stream.read(ref.body, 4).readUInt32LE() : undefined;
        unique(this.objects, id, { kind: video ? 'video' : 'audio', linked, sound });
      }
    }
  }

  private load(id: number, sound: Sound) {
    if (sound.loaded) return sound.loaded;
    const { body, end } = sound.data, bytes = end - body;
    const header = this.stream.read(body, Math.min(12, bytes));
    const extension = header.toString('latin1', 0, 4) === 'FORM' ? 'aiff' : 'wav';
    const name = (sound.name || 'sound-' + id).replace(/\.(?:wav|aif[fc]?)$/iu, '');
    const item: MediaPart = { kind: 'audio', part: 'SoundCollection/' + id + '/' + name + '.' + extension,
      extension, bytes, soundRecord: { offset: body - 8, id } };
    if (bytes > this.limit) item.unavailable = 'byte limit exceeded';
    else if (!matchesMediaContainer(header, extension, bytes)) item.unavailable = 'invalid container';
    else {
      const hash = createHash('sha256');
      for (let p = body; p < end; p += 65536) hash.update(this.stream.read(p, Math.min(65536, end - p)));
      item.sha256 = hash.digest('hex');
    }
    return sound.loaded = item;
  }

  slide(page: PptxPage, children: PptChildren) {
    const bound = new Map<number, Marker>();
    const sound = (id: number): Marker => {
      const prior = bound.get(id);
      if (prior) return prior;
      const entry = this.sounds.get(id);
      if (!entry) return { kind: 'audio' };
      const item = this.load(id, entry);
      const index = (page.media ??= []).push(item);
      const marker: Marker = { kind: item.kind, sourcePart: item.part,
        ...(item.unavailable ? { unavailable: item.unavailable } : { route: mediaPath(item, index, page.page_no) }) };
      bound.set(id, marker);
      return marker;
    };
    const effects = new Set<number>(), placed = new Set<number>();
    const shape = (record: PptRecord, hidden: boolean): Marker | undefined => {
      if (!this.objects.size && !this.sounds.size) return;
      const client = pptSingletonRecord(children(record), 0xf011);
      if (client?.flags !== 15) return;
      const entries = [...children(client)];
      if (!hidden) for (const item of entries) {
        if (item.kind === 0x1014) {
          const info = pptSingletonRecord(children(item), 0xff1);
          if (!info || !fixedPptAtom(info, 28, 1)) continue;
          const bytes = this.stream.read(info.body + 4, 8);
          if ((bytes.readUInt32LE(0) & 0x30) === 0x10) effects.add(bytes.readUInt32LE(4));
        } else if (item.kind === 0xff2) {
          const action = fixed(pptSingletonRecord(children(item), 0xff3), 16);
          if (action) effects.add(this.stream.read(action.body, 4).readUInt32LE());
        }
      }
      const ref = fixed(pptSingletonRecord(entries, 0xbc1), 4);
      const object = ref && this.objects.get(this.stream.read(ref.body, 4).readUInt32LE());
      if (object?.sound) {
        if (!hidden) placed.add(object.sound);
        return sound(object.sound);
      }
      if (object) return { kind: object.kind, external: object.linked };
    };
    const additional = (record: PptRecord) => {
      const transition = fixed(pptSingletonRecord(children(record), 0x3f9), 16);
      if (transition && this.stream.read(transition.body + 10, 1)[0]! & 0x10) {
        effects.add(this.stream.read(transition.body + 4, 4).readUInt32LE());
      }
      return [...effects].flatMap(id => id && !placed.has(id) ? [sound(id)] : []);
    };
    const effect = (id: number) => {
      effects.add(id);
      return sound(id).route;
    };
    return { shape, additional, effect };
  }
}
