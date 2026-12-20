import { CONTINUATION_PREFIX, INLINE_TAG_SOURCE } from '../inline-markup.js';
import { escapePdfControls } from './pdf-native-diagnostics.js';
import type { PdfProjectionPolicy } from './pdf-native-policy.js';
import { expandPdfTabs } from './pdf-native-source.js';

const reservedPageMarker = /^[\s\u0085\u001c-\u001f]*\[page [0-9]+\][\s\u0085\u001c-\u001f]*$/u;
const reservedPanelMarker = /^\s*\[panel [0-9]+\]\s*$/u;
const reservedFigureMarker = /^\s*\[(?:figure labels · pages\/[0-9]+|end figure labels|(?:left|right) column)\]\s*$/u;
const wrapUnits = new RegExp(INLINE_TAG_SOURCE + String.raw`|\\frac\{|\[(?:unknown symbol|\d+ unknown symbols|blank|graphic)\]|[^\p{M}\u200d]\p{M}*(?:\u200d[^\p{M}\u200d]\p{M}*)*|[\p{M}\u200d]+`, 'gu');

function* pdfWrapUnits(text: string, capacity: number): Generator<string> {
  for (const [unit] of text.matchAll(wrapUnits)) {
    if (unit.length <= capacity) yield unit;
    else yield* unit;
  }
}

function* wrap(text: string, width: number, continuationPrefix: string): Generator<string> {
  let capacity = width - 1, start = 0, end = 0;
  const table = text.startsWith('| '), preferWords = table || text.includes('\\frac{');
  let pipe = 0, space = 0;
  for (const character of pdfWrapUnits(text, width - continuationPrefix.length - 1)) {
    if (end - start + character.length > capacity) {
      const cut = pipe - start >= capacity * .45 ? pipe : space - start >= capacity * .68 ? space : end;
      yield text.slice(start, cut);
      start = cut;
      capacity = width - continuationPrefix.length - 1;
      if (end - start + character.length > capacity) {
        yield text.slice(start, end);
        start = end;
      }
    }
    end += character.length;
    if (preferWords && character === ' ') space = end;
    if (table && character === '|' && text[end - 2] === ' ') pipe = end;
  }
  yield text.slice(start);
}

export function* projectPdfLineText(text: string, policy: PdfProjectionPolicy, panelMarkers: boolean) {
  const markerRule = (value: string) => value.startsWith(CONTINUATION_PREFIX) ? 'reserved-continuation-marker'
    : reservedPageMarker.test(value) ? 'reserved-page-marker'
    : panelMarkers && reservedPanelMarker.test(value) ? 'reserved-panel-marker'
      : reservedFigureMarker.test(value) ? 'reserved-figure-marker' : undefined;
  const width = Math.min(policy.lineWidth, policy.maxLineChars);
  const rules: string[] = [];
  const expanded = expandPdfTabs(text);
  if (expanded !== text) rules.push('expand-tabs');
  const escaped = escapePdfControls(expanded);
  if (escaped !== expanded) rules.push('visible-control-escape');
  const wrapped = escaped.length + Number(markerRule(escaped) !== undefined) > width;
  if (wrapped) rules.push('line-wrap');
  let continued = false;
  for (let value of wrapped ? wrap(escaped, width, policy.continuationPrefix) : [escaped]) {
    const partRules = [...rules];
    const marker = markerRule(value);
    if (marker) {
      value = value.replace('[', '\\[');
      partRules.push(marker);
    }
    if (continued) {
      value = policy.continuationPrefix + value;
      partRules.push('generated-continuation-prefix');
    }
    yield { value, rules: partRules, continued };
    continued = true;
  }
}
