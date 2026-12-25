import type { DefaultTreeAdapterMap } from 'parse5';

type Element = DefaultTreeAdapterMap['element'];
const attr = (node: Element, key: string) => node.attrs.find(a => a.name === key)?.value.trim();
const has = (node: Element, names: RegExp) => node.attrs.some(({ name }) => names.test(name));

// Qualify the complete layout container before flattening it. A caption,
// scoped heading, row span, or annotated grid retains table semantics.
function contents(node: Element, allowed: string[]) {
  const elements: Element[] = [];
  for (const child of node.childNodes) {
    if (child.nodeName === '#comment' || 'value' in child && !child.value.trim()) continue;
    if (!('tagName' in child) || !allowed.includes(child.tagName)
      || has(child, /^(?:rowspan|colspan|scope|headers|role|hidden|aria-)/u)) return;
    elements.push(child);
  }
  return elements;
}

function text(node: Element): string {
  return node.childNodes.map(child => 'value' in child ? child.value : 'tagName' in child ? text(child) : '').join('').trim();
}

export function ebookLayout(table: Element, hidden: (n: Element) => unknown):
  { kind: 'container'; cell: Element } | { kind: 'equations'; cells: Element[][] } | undefined {
  const role = attr(table, 'role');
  const presentation = role === 'presentation' || role === 'none';
  if (role && !presentation || has(table, /^(?:summary|aria-)/u) || attr(table, 'border') && attr(table, 'border') !== '0') return;
  const outer = contents(table, ['tbody', 'tr']);
  if (!outer?.length) return;
  const body = outer.length === 1 && outer[0]!.tagName === 'tbody' ? outer[0]! : table;
  const rows = contents(body, ['tr']);
  if (!rows?.length || rows.length > 16 || hidden(body)) return;
  const cells: Element[][] = [];
  for (const row of rows) {
    const items = contents(row, ['td']);
    if (!items?.length || hidden(row) || items.some(hidden)) return;
    cells.push(items);
  }
  if (cells.length === 1 && cells[0]!.length === 1) {
    const cell = cells[0]![0]!;
    const blockChildren = cell.childNodes.filter(c => 'tagName' in c && /^(?:div|p|section|aside|table|figure|blockquote|pre|ol|ul|h[1-6])$/u.test(c.tagName));
    const hasNestedTable = blockChildren.some(c => 'tagName' in c && c.tagName === 'table');
    const explicitLayout = presentation || (blockChildren.length > 0 && (attr(table, 'border') === '0' || has(table, /^(?:cellpadding|cellspacing)$/u)));
    if (explicitLayout || (!hasNestedTable && blockChildren.length >= 2)) {
      return { kind: 'container', cell } as const;
    }
  }
  if (!presentation && attr(table, 'border') !== '0' || cells.some(row => row.length !== 3)) return;
  for (const [i, row] of cells.entries()) {
    const pending = [...row];
    while (pending.length) {
      const element = pending.pop()!;
      if (hidden(element) || !/^(?:td|p|span|i|em|strong|b|small|sup|sub|code|var|font)$/u.test(element.tagName)) return;
      for (const child of element.childNodes) if ('tagName' in child) pending.push(child);
    }
    const [lhs, sign, rhs] = row.map(text);
    if (!/^(?:=|≈|≃|≡|≔|:=|≤|≥|≠|≅)$/u.test(sign!) || !rhs || !lhs && !i
      || lhs!.length + rhs.length > 240 || row.some(c => c.childNodes.filter(n => 'tagName' in n && n.tagName === 'p').length > 1)) return;
  }
  return { kind: 'equations', cells } as const;
}
