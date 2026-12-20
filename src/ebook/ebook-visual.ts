import { posix } from 'node:path';
import type { DefaultTreeAdapterMap } from 'parse5';
import { captionedMarker, mediaMarker, pictureCaption, shortCaption } from '../office/object-caption.js';
import { displayRoute } from '../resource-uri.js';
import { ebookVisualMarker, type EbookReadingPiece } from './ebook-reading.js';

type Element = DefaultTreeAdapterMap['element'];
type Node = DefaultTreeAdapterMap['node'];
type Visual = {
  kind: string; href: string; source: string; alt: string; symbolOf?: number;
  inlineImage?: boolean; mediaRoute?: string; mediaCaption?: string; sources?: string[];
};

const generic = /^(?:comic book images?|img[\s_#-]*\d+|illustration[\s_#-]*\d+|插[画圖图][\s_#-]*\d+)$/iu;
export const ebookOrnament = /^[◇◆❖◊✽✼✻✿✷●○★☆※＊*·•]{2,24}$/u;
const normalized = (value: string) => value.replace(/\s+/gu, ' ').trim();

function caption(alt: string, title: string, source: string) {
  const name = posix.basename(source.split(/[?#]/u, 1)[0]!).replace(/\.[a-z0-9]{2,5}$/iu, '');
  const automatic = (s: string) => generic.test(s) || name && name.toLowerCase() === s.toLowerCase()
    && /^(?:[a-z_-]{0,12}\d+[\d_-]*|[a-z\d_-]{16,})$/iu.test(s);
  const clean = normalized(alt);
  const value = pictureCaption({ title: automatic(title) ? '' : title, altText: automatic(clean) ? '' : clean }, 160);
  // A short numeric alternative can itself be the value of a glyph.
  if (!value && /^\d{1,4}$/u.test(clean) && !automatic(clean)) return { kind: 'alt' as const, text: clean };
  return value;
}

function graphicText(svg: Element, hidden: (node: Element) => unknown) {
  const pending = [...svg.childNodes].reverse(), labels: string[] = [];
  let length = 0;
  function excluded(node: Element) {
    return /^(?:defs|symbol|title|desc|script|style|mask|clipPath|marker|pattern|foreignObject)$/iu.test(node.tagName)
      || hidden(node) || node.attrs.some(a => a.name === 'display' && a.value === 'none'
        || a.name === 'visibility' && a.value === 'hidden' || a.name === 'opacity' && Number(a.value) === 0);
  }
  function visible(node: Element): string {
    return node.childNodes.map(part => 'value' in part ? part.value
      : 'tagName' in part && !excluded(part) ? visible(part) : '').join('');
  }
  while (pending.length) {
    const node = pending.pop()!;
    if (!('tagName' in node) || excluded(node)) continue;
    if (node.tagName === 'text') {
      const label = normalized(visible(node));
      if (!label) continue;
      if (labels.length >= 12 || length + label.length > 160) { labels.push('…'); break; }
      labels.push(label);
      length += label.length;
    } else for (let i = node.childNodes.length - 1; i >= 0; i--) pending.push(node.childNodes[i]!);
  }
  return labels.join(' · ');
}

export function smallInlineGraphic(style: Record<string, string>, running: boolean) {
  if (!running || /^(?:block|none|table|flex|grid)$/iu.test(style.display ?? '')) return false;
  const lengths = [style.height, style.width].filter((s): s is string => !!s && s !== 'auto');
  return lengths.length > 0 && lengths.every(s => /^(?:\d*\.)?\d+em$/iu.test(s) && parseFloat(s) > 0 && parseFloat(s) <= 1.5);
}

function adjacentAlternative(node: Element, label: string, text: (n: Node) => string, hidden: (node: Element) => unknown) {
  const parent = node.parentNode;
  if (!parent || !('tagName' in parent)) return false;
  if (parent.tagName === 'figure' && parent.childNodes.length < 12) {
    const captions = parent.childNodes.filter(n => 'tagName' in n && n.tagName === 'figcaption' && !hidden(n));
    if (captions.length === 1 && normalized(text(captions[0]!)) === label) return true;
  }
  if (parent.childNodes.length > 256) return false;
  const next = parent.childNodes[parent.childNodes.indexOf(node) + 1];
  if (!next || !('value' in next)) return false;
  const body = next.value.trimStart();
  return /^[（(]/u.test(body) && body.startsWith(label, 1) && /^[)）。；，]/u.test(body.slice(label.length + 1));
}

export class EbookVisuals {
  private readonly symbols = new Map<string, number>();
  private readonly emitted = new WeakMap<Element, EbookReadingPiece>();

  marker(node: Element, item: Visual, index: number, title: string, text: (n: Node) => string,
    hidden: (node: Element) => unknown, width: number) {
    const known = this.emitted.get(node);
    if (known) return known;
    const result = this.reading(node, item, index, title, text, hidden, width);
    this.emitted.set(node, result);
    return result;
  }

  private reading(node: Element, item: Visual, index: number, title: string, text: (n: Node) => string,
    hidden: (node: Element) => unknown, width: number) {
    const { kind, alt, source, href } = item;
    const description = caption(alt, title, source);
    // Tiny display limits may wrap around a whole marker. Its address,
    // quotes and short caption must still travel as one unit.
    width = Math.max(64, width);
    const label = description?.text;
    const duplicate = label && adjacentAlternative(node, label, text, hidden);
    if (kind === 'audio' || kind === 'video') {
      if (label) item.mediaCaption = label;
      const external = (item.sources ?? [source]).every(s => /^(?:https?:)?\/\//iu.test(s.trim()));
      return ebookVisualMarker(mediaMarker({ kind, route: item.mediaRoute, external, caption: duplicate ? undefined : description }, width), index);
    }
    // A one-em replacement with an explicit readable alternative can
    // recur thousands of times. Keep its first address and every reading.
    if (label && !label.endsWith('…') && (item.inlineImage && /^[\p{L}\p{N}\p{M}]{1,10}$/u.test(label)
      || ebookOrnament.test(label)) && source && source.length <= 512 && !/^[a-z][a-z\d+.-]*:|^[\\/]/iu.test(source)) {
      const key = JSON.stringify([posix.dirname(href), source, label]);
      const first = this.symbols.get(key);
      if (!first) this.symbols.set(key, index);
      else if (!duplicate) {
        item.symbolOf = first;
        return ebookVisualMarker(ebookOrnament.test(label) ? label : '〔' + label + '〕', index);
      }
    }
    const route = displayRoute('figures/' + index + '/image.png', 'read_image');
    const labels = kind === 'svg' ? graphicText(node, hidden) : '';
    const visible = labels && !label?.includes(labels) && labels !== '…' ? labels : undefined;
    const main = duplicate ? undefined : description;
    const withLabels = !main && visible ? { kind: 'labels' as const, text: visible } : main;
    const value = captionedMarker('figure ' + route, withLabels, width);
    const extra = main && visible ? ' [labels] ' + JSON.stringify(shortCaption(visible, 160)) : '';
    return ebookVisualMarker(value + extra, index);
  }
}
