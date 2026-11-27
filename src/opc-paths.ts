export function relationshipPart(part: string): string {
  const separator = part.lastIndexOf('/') + 1;
  return `${part.slice(0, separator)}_rels/${part.slice(separator)}.rels`;
}

export function relationshipOwner(name: string): string | undefined {
  if (name === '_rels/.rels') return '';
  const separator = name.lastIndexOf('/');
  const folder = name.slice(0, separator), file = name.slice(separator + 1);
  if (!file.endsWith('.rels') || file.length === 5 || folder !== '_rels' && !folder.endsWith('/_rels')) return undefined;
  return `${folder.slice(0, -5)}${file.slice(0, -5)}`;
}

export function resolvePart(owner: string, target: string): string | undefined {
  const raw = target.split('#', 1)[0]!;
  if (!raw || raw.startsWith('//') || raw.endsWith('/') || /[?\\:\u0000-\u001f\u007f]|%(?:2f|5c)/i.test(raw)) return undefined;
  let path: string;
  try { path = decodeURIComponent(raw); } catch { return undefined; }
  if (/[\\:\u0000-\u001f\u007f]/u.test(path)) return undefined;
  const parts = raw.startsWith('/') || !owner.includes('/') ? [] : owner.slice(0, owner.lastIndexOf('/')).split('/');
  for (const segment of path.replace(/^\//, '').split('/')) {
    if (!segment) return undefined;
    if (segment === '.') continue;
    if (segment === '..') {
      if (!parts.length) return undefined;
      parts.pop();
    } else parts.push(segment);
  }
  return parts.length ? parts.join('/') : undefined;
}
