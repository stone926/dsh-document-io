// Names created by Office identify a shape in the selection pane. They do
// not describe its content. Apply this only to metadata, never body text.
const automatic = /^(?:picture|image|source image|figure|shape|object|embedded object|ole object|equation|textbox|text box|text|auto\s*shape|placeholder|3d\s*(?:模型|model)|sound|(?:left|right)\s*(?:brace|bracket)|(?:straight|elbow|curved)\s*(?:arrow\s*)?connector|(?:down|up|left|right)\s*arrow|line arrow|title|subtitle|rectangle|rounded rectangle|oval|group|line|freeform|connector|chart|table|smartart|diagram|graphic|audio|video|media|content placeholder|slide number placeholder|图片|图像|图形|文本框|标题|副标题|矩形|圆角矩形|椭圆|直线|组合|组|自选图形|[左右](?:大括号|括号|方括号)|[上下左右]箭头|肘形连接符|直线连接符|声音|对象|图表|图示|表格|占位符|内容占位符|幻灯片编号占位符|媒体|音频|视频)[\s_#-]*\d+(?:\.[A-Za-z0-9]{2,5})?$/iu;

const filename = /^[^\\/\n]+\.(?:png|jpe?g|gif|bmp|tiff?|emf|wmf|svg|webp|avif|ico|eps|jfif)$/iu;
const placeholder = /^(?:image|picture|logo|figure|photo|object|embedded object|ole object|equation|嵌入对象|对象|公式|see (?:the )?source image|wps|文本|图片|图像|背景图案|图片占位符|(?:微信图片|截图|WeChatIMG)[\s_-]*\d+[\d_副本-]*)$/iu;
const internal = /^(?:[a-z]:[\\/]|\\\\|\/(?:\w+\/)+|(?:file|data|https?):|www\.|(?:word|xl|ppt)\/media\/|(?:\.\.?\/)+|KSO_WM_|id:\s*\d+;|\w+=(?:https?%|http:|https:)|(?:%[a-f\d]{2}){2})/iu;
const automaticAlt = /(?:描述已自动生成|自动生成的描述|description (?:has been )?automatically generated|ai-generated content may be incorrect|AI\s*生成的内容可能不正确)[.。]?\s*$/iu;

function metadata(value: string) {
  const text = value.replace(/^(?:说明|描述|description)\s*[:：]\s*/iu, '')
    .replace(/[\s\u0000-\u001f\u007f-\u009f\u061c\u200e\u200f\u202a-\u202e\u2066-\u2069]+/gu, ' ').trim();
  if (!text || automatic.test(text) || /^(?:#?\d+|\{?[0-9a-f-]{32,38}\}?|rId\d+|_x0000_\w+)$/iu.test(text)) return;
  if (/^(?:屏幕录制\s*|screen recording\s*)?\d{4}[-_.]\d{2}[-_.]\d{2}[\s_-]+\d{2}[-_:]?\d{2}[-_:]?\d{2}(?:\.\w{2,4})?$/iu.test(text)) return;
  if (internal.test(text) || placeholder.test(text) || filename.test(text)) return;
  if (/^[A-Z\d_@\]\[{}!$%()`^~]{20,32}$/u.test(text) && /\d/u.test(text) && /[^\w].*[^\w]/u.test(text)) return;
  return text;
}

export function objectCaption(...choices: (string | undefined)[]): string | undefined {
  for (const candidate of choices) {
    const text = candidate && metadata(candidate.replace(automaticAlt, ''));
    if (text) return text;
  }
}

export function shortCaption(text: string, max: number) {
  if (text.length <= max) return text;
  if (max <= 1) return '…'.slice(0, max);
  return text.slice(0, max - 1).replace(/[\uD800-\uDBFF]$/u, '').trimEnd() + '…';
}

export interface PictureCaption {
  kind: 'alt' | 'auto alt' | 'name' | 'labels';
  text: string;
}

// Some saved formula descriptions use old TeX font switches around
// single symbols. Unwrap only that closed grammar. Complex descriptions
// remain literal, including commands and brace grouping.
function readableAlt(text: string) {
  if (!text.includes('{\\rm ')) return text;
  const plain = text.replace(/\{\\rm ([\p{L}\p{N}\p{Sm}*])\}/gu, '$1');
  if (!/^(?:[\p{L}\p{N}\p{Sm}* ]|\{[\p{L}\p{N}]\}|[_^]\{[\p{L}\p{N}*]\})+$/u.test(plain)) return text;
  return plain.replace(/(?<![_^])\{([\p{L}\p{N}])\}/gu, '$1');
}

export function pictureCaption(properties: {
  title?: unknown; description?: unknown; altText?: unknown; shapeName?: unknown; name?: unknown;
} | undefined, max = 240): PictureCaption | undefined {
  if (!properties) return;
  const value = (field: unknown) => typeof field === 'string' ? field : undefined;
  const title = value(properties.title), description = value(properties.description) ?? value(properties.altText);
  const summary = objectCaption(title), alt = objectCaption(description);
  if (summary || alt) {
    const text = !summary || alt?.includes(summary) ? alt! : !alt || summary.includes(alt) ? summary : summary + ' — ' + alt;
    return { kind: automaticAlt.test(description ?? '') ? 'auto alt' : 'alt', text: shortCaption(readableAlt(text), max) };
  }
  const label = objectCaption(value(properties.shapeName), value(properties.name));
  if (label) return { kind: 'name', text: shortCaption(label, max) };
}

// Keep addresses intact, including for very narrow windows. Display text
// is quoted separately from the marker's own delimiters.
export function captionedMarker(head: string, caption?: PictureCaption, width = Infinity) {
  const plain = '[' + head + ']';
  if (!caption) return plain;
  const start = '[' + head + ' · ' + caption.kind + ' ';
  let max = Math.min(caption.text.length, width - start.length - 3);
  while (max >= Math.min(4, caption.text.length)) {
    const value = JSON.stringify(shortCaption(caption.text, max));
    const overflow = start.length + value.length + 1 - width;
    if (overflow <= 0) return start + value + ']';
    max -= Math.max(1, Math.ceil(overflow / 2));
  }
  return plain;
}

export interface CaptionedMedia {
  kind: 'audio' | 'video';
  route?: string;
  caption?: PictureCaption;
  external?: boolean;
  unavailable?: string;
}

export function mediaMarker(media: CaptionedMedia, width?: number): string {
  const head = media.route ? `${media.kind} ${media.route} · export only`
    : `${media.kind} · ${media.external ? 'external' : media.unavailable ?? 'original unavailable'}`;
  return captionedMarker(head, media.caption, width);
}

export const CAPTION_SUFFIX = String.raw` · (?:alt|auto alt|name|labels) "(?:[^"\\\r\n]|\\.)*"`;
