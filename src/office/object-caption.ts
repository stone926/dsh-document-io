// Names created by Office identify a shape in the selection pane. They do
// not describe its content. Apply this only to metadata, never body text.
const automatic = /^(?:picture|image|figure|shape|object|textbox|text box|title|subtitle|rectangle|rounded rectangle|oval|group|line|freeform|connector|chart|table|smartart|diagram|graphic|audio|video|media|content placeholder|slide number placeholder|图片|图像|图形|文本框|标题|副标题|矩形|圆角矩形|椭圆|直线|组合|组|自选图形|对象|图表|图示|表格|占位符|内容占位符|幻灯片编号占位符|媒体|音频|视频)[\s_-]*\d+(?:\.[A-Za-z0-9]{2,5})?$/iu;

export function objectCaption(...choices: (string | undefined)[]): string | undefined {
  for (const candidate of choices) {
    const text = candidate?.replace(/[\s\u0000-\u001f\u007f-\u009f\u061c\u200e\u200f\u202a-\u202e\u2066-\u2069]+/gu, ' ').trim();
    if (!text || automatic.test(text) || /^(?:#?\d+|\{?[0-9a-f-]{32,38}\}?|rId\d+)$/iu.test(text)) continue;
    if (/^(?:[a-z]:[\\/]|\\\\|file:|data:|https?:\/\/)/iu.test(text)) continue;
    return text;
  }
}

export function shortCaption(text: string, max: number) {
  if (text.length <= max) return text;
  if (max <= 1) return '…'.slice(0, max);
  return text.slice(0, max - 1).replace(/[\uD800-\uDBFF]$/u, '').trimEnd() + '…';
}
