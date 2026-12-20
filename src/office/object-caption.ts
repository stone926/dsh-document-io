// Names created by Office identify a shape in the selection pane. They do
// not describe its content. Apply this only to metadata, never body text.
const english = /^(?:picture|image|source image|figure|shape|object|embedded object|ole object|equation|text ?box|text|auto\s*shape|customshape|3d\s*(?:模型|model)|sound|(?:left|right)\s*(?:brace|bracket)|(?:straight|elbow|curved)\s*(?:arrow\s*)?connector|(?:down|up|left|right)\s*arrow|arrow:\s*(?:right|down|up|left)|line arrow|title|subtitle|(?:rounded )?rectangle|rectangle:\s*rounded corners|oval|isosceles triangle|hexagon|arc|group|line|freeform(?::\s*shape)?|connector|chart|table|smartart|diagram|graphic|audio|video|media|wordart|ink|frame|(?:(?:title|content|slide number|text|picture|date|footer) )?placeholder)$/iu;
const chinese = /^(?:图片|图像|图形|形状|文本框|文字方塊|标题|標題|副标题|矩形|圆角矩形|椭圆|直线|组合|组|自选图形|[左右](?:大括号|中括号|括号|方括号)|[上下左右]{1,2}(?:弧形)?箭头|(?:肘形|直线|直接|曲线)(?:箭头)?连接符|声音|对象|图表|图示|表格|內容版面配置區|(?:内容|幻?灯片编号|页脚|图片|文本|竖排文字|日期)?占位符|媒体|音频|视频|画布|资源|任意多边形|墨迹|平行四边形|菱形|梯形|等腰三角形|直角三角形|五边形|圆柱[体形]|立方体|正方形|弧形?|空心弧|半闭框|剪去(?:同侧角|对角)的矩形|任意形状|(?:圆角矩形|矩形|椭圆形|云形)标注)$/u;
const subtype = /^(?:任意多边形:\s*形状|矩形:\s*(?:圆角|圆顶角|剪去左右顶角|一个圆顶角，剪去另一个顶角)|箭头:\s*(?:圆角)?(?:[上下左右]{1,2}(?:弧形)?|五边形|V 形)|连接符:\s*(?:肘形|曲线|直线)|流程图:\s*(?:联系|接点|决策|过程|文档|多文档|可选过程|延期|终止|数据|准备|手动输入)|对话气泡:\s*(?:圆角矩形|矩形|椭圆形)|星形:\s*五角|爆炸形:\s*\d+ pt|圆:\s*空心)$/u;

function officeName(text: string) {
  if (text.length > 128) return false;
  const name = text.replace(/^PA-/u, '').replace(/[\u200b\ufeff]/gu, '').replaceAll('：', ':');
  const suffix = /[\s_#-]*\d+(?:\.[A-Za-z0-9]{2,5}|_SpCnt[\s_#-]*\d+)?$/u.exec(name);
  if (!suffix) return false;
  const stem = name.slice(0, suffix.index);
  return english.test(stem) || chinese.test(stem) || subtype.test(stem);
}

const filename = /^[^\\/\n]+\.(?:png|jpe?g|gif|bmp|tiff?|emf|wmf|svg|webp|avif|ico|eps|jfif)$/iu;
const placeholder = /^(?:image|picture|logo|figure|photo|preview|object|embedded object|ole object|equation|嵌入对象|对象|公式|see (?:the )?source image|wps|文本|图片|图像|背景图案|图片占位符|(?:微信图片|截图|WeChatIMG)[\s_-]*\d+[\d_副本-]*)$/iu;
const internal = /^(?:[a-z]:[\\/]|\\\\|\/(?:\w+\/)+|(?:file|data|https?):|www\.|(?:word|xl|ppt)\/media\/|(?:\.\.?\/)+|KSO_WM_|id:\s*\d+;|\w+=(?:https?%|http:|https:)|(?:%[a-f\d]{2}){2})/iu;
const automaticAlt = /(?:(?:(?:低|中|高)度可信度)?描述已自动生成|自动生成的描述|description (?:has been )?automatically generated|ai-generated content may be incorrect|AI\s*生成的内容可能不正确)[.。]?\s*$/iu;

// Some clipboard images store just the query portion of a thumbnail
// address. Require both parameter syntax and image-service evidence.
function imageQuery(text: string) {
  if (!text.includes('&') || !/^\??[a-z][\w.-]*=[^&\s]+(?:&(?:amp;)?[a-z][\w.-]*=[^&\s]+)+$/iu.test(text)) return false;
  return /(?:^|\?|&(?:amp;)?)(?:(?:f|format|fmt)=(?:jpe?g|webp|png|gif|avif)|u=\d{6,},\d{6,})(?:&|$)/iu.test(text);
}

function metadata(value: string) {
  // C1 controls inside multibyte sequences indicate a misdecoded
  // description. Keep its original bytes in metadata, omit the bad label.
  if (/[\u0080-\u009f]/u.test(value) && /[\u00c2-\u00f4][\u0080-\u00bf]/u.test(value)) return;
  const text = value.replace(/^(?:说明|描述|description)\s*[:：]\s*/iu, '')
    .replace(/[\s\u0000-\u001f\u007f-\u009f\u061c\u200e\u200f\u202a-\u202e\u2066-\u2069]+/gu, ' ').trim();
  if (!text || officeName(text) || /^(?:#?\d+|\d{10,17}\s*\(\d+\)|(?:eqId)?\{?[0-9a-f-]{32,38}\}?|rId\d+|_x0000_\w+)$/iu.test(text)) return;
  if (/^(?:屏幕录制\s*|screen recording\s*)?\d{4}[-_.]\d{2}[-_.]\d{2}[\s_-]+\d{2}[-_:]?\d{2}[-_:]?\d{2}(?:\.\w{2,4})?$/iu.test(text)) return;
  if (/^(?:[\p{L}\d. ·_-]{1,40}\s+版权所有[。！]?|[\p{L}\d. ·_-]{1,40}[（(] *www\.[\w.-]+ *[）)].{0,24}(?:资源门户|最大的.{0,8}网站).*)$/iu.test(text)) return;
  if (internal.test(text) || imageQuery(text) || placeholder.test(text) || filename.test(text)) return;
  if (/^(?:[a-f0-9]{32,}|(?:img|dsc|未标题|未命名|untitled)[_ -]?\d+|屏幕剪辑|screen clipping|line arrow straight|IguanaTex (?:Bitmap|Vector) Display|(?:screenshot|屏幕快照) \d{4}[-./]\d{2}[-./]\d{2} .+)$/iu.test(text)
    || /^\\documentclass\b/u.test(text)) return;
  if (/^[A-Z\d_@\]\[{}!$%()`^~]{20,32}$/u.test(text) && /\d/u.test(text) && /[^\w].*[^\w]/u.test(text)) return;
  return text;
}

export function objectCaption(...choices: (string | undefined)[]): string | undefined {
  for (const candidate of choices) {
    if (!candidate) continue;
    const generated = automaticAlt.test(candidate);
    const text = metadata(candidate.replace(automaticAlt, ''));
    if (generated && text && /^(?:图片包含\s*)?(?:图示|图形|形状|图表|示意图|图片)(?:[,，]\s*(?:图示|示意图|图片))*$/u.test(text)) continue;
    if (text) return text;
  }
}

export function shortCaption(text: string, max: number) {
  if (text.length <= max) return text;
  if (max <= 1) return '…'.slice(0, max);
  return text.slice(0, max - 1).replace(/[\uD800-\uDBFF]$/u, '').trimEnd() + '…';
}

// These names describe the owner of a saved preview. The raw OLE
// program and version remain source metadata, including for unknown types.
const previewPrograms = {
  'visio.drawing': 'Visio', 'chemdraw.document': 'ChemDraw', 'chemwindow.document': 'ChemWindow',
  'word.picture': 'Word drawing', pbrush: 'Paint', msphotoed: 'Photo Editor',
  ms_clipart_gallery: 'clip art', 'photoshop.image': 'Photoshop',
} as const;
export type PreviewName = typeof previewPrograms[keyof typeof previewPrograms];
const previewNames = new Map<string, PreviewName>(Object.entries(previewPrograms));
const knownNames = new Set<string>(previewNames.values());

export function previewName(program: unknown) {
  return typeof program === 'string' && program.length <= 96
    ? previewNames.get(program.trim().toLowerCase().replace(/(?:\.\d+)+$/u, '')) : undefined;
}

export const PREVIEW_SUFFIX = ' · (?:' + [...knownNames].join('|') + ') preview';
export function previewLabel(name: unknown) {
  return typeof name === 'string' && knownNames.has(name) ? name + ' preview' : undefined;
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
