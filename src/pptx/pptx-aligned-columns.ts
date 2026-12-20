import type { AlignedColumns } from '../grid-types.js';
import type { XmlNode } from '../word/word-xml.js';
import { inlineFormula } from '../office/formula-reading.js';
import { MATH_GAP_LABEL } from '../office/office-math-gaps.js';
import { formulaTokens } from '../office/office-math-latex.js';
import { commandArgumentCount, LatexLexicalError } from '../office/office-math-latex-tokens.js';
import { markdownTableRow, markdownTableSeparator } from '../table-semantics.js';
import { pipeReadingCell } from '../table-records.js';
import type { PptxParagraph } from './pptx-text.js';

const wide = /[ \u00a0\u3000]{10,}|\t+/u;
const alternatives = new WeakMap<XmlNode, string>();

// Keep the original run in the paragraph. An alternate split is usable
// only inside an otherwise corroborated block of aligned columns.
export function recordMathAlignment(run: XmlNode, text: string, source: string) {
  if (!wide.test(source) || !text.includes('\\quad') || text.length > 4096
    || /\\(?:begin|end|left|right|middle)\b/u.test(text) || MATH_GAP_LABEL.test(text)) return;
  const body = text.trim();
  if (!body.startsWith('$') || !body.endsWith('$') || body.slice(1, -1).includes('$')) return;
  const math = body.slice(1, -1), gap = math.indexOf('\\quad');
  if (gap !== math.lastIndexOf('\\quad')) return;
  const open = math[gap - 1] === '{';
  const left = math.slice(0, open ? gap - 1 : gap).trim();
  const right = (open ? '{' : '') + math.slice(gap + 5).trim();
  if (!left || !right || /[=+\-*/^_]$/u.test(left) || /^[=+\-*/^_]/u.test(right)) return;
  try {
    const before = formulaTokens(left).at(-1);
    if (before?.kind === 'command' && commandArgumentCount(before.text)) return;
    formulaTokens(right);
  } catch (error) {
    if (error instanceof LatexLexicalError) return;
    throw error;
  }
  alternatives.set(run, text.slice(0, text.indexOf('$')) + inlineFormula(left) + '\t' + inlineFormula(right));
}

export const alignedRun = (node: XmlNode) => alternatives.get(node);

function columns(text: string) {
  if (/[\r\n|]/u.test(text) || text.length > 8192) return;
  const parts = text.trim().split(wide);
  if (parts.length === 2 && parts.every(value => value.trim() && (value.match(/(?<!\\)\$/gu)?.length ?? 0) % 2 === 0)) {
    return parts.map(value => value.trim());
  }
}

export function alignedColumnRow({ cells, heading }: AlignedColumns) {
  return markdownTableRow(cells.map(part => pipeReadingCell(part))) + (heading ? '\n' + markdownTableSeparator(cells.length) : '');
}

export function alignParagraphs(paragraphs: PptxParagraph[], alternative: (element: XmlNode) => string) {
  for (let i = 0; i + 2 < paragraphs.length; i++) {
    const title = paragraphs[i]!;
    if (title.isList || !wide.test(title.text)) continue;
    const labels = columns(title.text);
    if (!labels?.every(label => /^[\p{L}\p{N}][\p{L}\p{N} .()/、-]{0,32}[:：]$/u.test(label))) continue;
    const pairs: { paragraph: PptxParagraph; cells: string[] }[] = [];
    for (let j = i + 1; j < paragraphs.length; j++) {
      const paragraph = paragraphs[j]!;
      if (paragraph.isList || paragraph.number !== paragraphs[j - 1]!.number + 1) break;
      const text = paragraph.element.children.some(c => alternatives.has(c)) ? alternative(paragraph.element) : paragraph.text;
      const cells = columns(text);
      if (!cells) break;
      pairs.push({ paragraph, cells });
    }
    if (pairs.length < 2) continue;
    title.alignedColumns = { cells: labels.map(label => label.slice(0, -1)), heading: true };
    for (const { paragraph, cells } of pairs) paragraph.alignedColumns = { cells };
    i += pairs.length;
  }
}
