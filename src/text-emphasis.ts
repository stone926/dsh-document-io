const MARKS: Readonly<Record<string, string>> = {
  dot: 'filled dot', underDot: 'filled dot', circle: 'open circle',
};

export function emphasisCss(style: string, language = ''): string[] {
  const below = style === 'underDot' || style === 'dot' && /^(ja|zh-(?:CN|SG|Hans))/i.test(language);
  const mark = style === 'comma' ? /^(ko|zh-(?:TW|HK|MO|Hant))/i.test(language) ? 'open circle' : "'、'"
    : Object.hasOwn(MARKS, style) ? MARKS[style] : undefined;
  return mark ? [`text-emphasis-style:${mark}`, `text-emphasis-position:${below ? 'under' : 'over'} right`] : [];
}
