// A narrow Office shape often uses one short CJK run per paragraph.
// Keep a boundary between words in scripts that normally require one.
export function shapeParagraphs(parts: readonly string[]) {
  const short = parts.length <= 12 && parts.every(s => /^[\p{Script=Han}]{1,5}$/u.test(s));
  return parts.join(short ? '' : ' ').replace(/\s+/gu, ' ').trim();
}

export function slideFieldRoute(page: number, field: import('../grid-types.js').SlideDetail['field']) {
  return `slides/${page}/${field}.txt`;
}

// Preserve the destination and the most important trailing facts when
// the host requests a narrow line. Each optional clause is indivisible.
export function detailMarker(head: string, route: string, details: string[], width: number) {
  const core = head + ' · ' + route;
  if (core.length + 2 > width) return '[' + route + ']';
  let extra = '';
  for (const item of details.slice().reverse()) {
    if (core.length + extra.length + item.length + 5 <= width) extra = ' · ' + item + extra;
  }
  return '[' + head + extra + ' · ' + route + ']';
}

export function quoted(value: string) {
  return '"' + value.replace(/[\r\n\t]+/gu, ' ').replaceAll('"', '\\"') + '"';
}

export function packed(lines: string[], prefix: string, parts: Iterable<string>, width: number, separator = ' · ') {
  let line = prefix;
  for (const part of parts) {
    if (line !== prefix && line.length + separator.length + part.length > width) {
      lines.push(line);
      line = prefix;
    }
    line += (line === prefix ? '' : separator) + part;
  }
  if (line !== prefix) lines.push(line);
}

export function counted(entries: Iterable<string>) {
  const counts = new Map<string, number>();
  for (const entry of entries) counts.set(entry, (counts.get(entry) ?? 0) + 1);
  return Array.from(counts, ([text, n]) => text + (n > 1 ? ' ×' + n : ''));
}
