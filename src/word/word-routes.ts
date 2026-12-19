const PLURALS: Record<string, string> = {
  text: 'texts', drawing: 'drawings', unresolved: 'unresolved', link: 'links', symbol: 'symbols', textbox: 'textboxes', object: 'objects', 'content-control': 'controls', picture: 'figures',
};

export function wordGroup(kind: string) {
  return PLURALS[kind] ?? kind + 's';
}

// Graph keys identify source occurrences. Only reading objects have a short public address.
export function wordStoryPath(story: string): string {
  return story === 'body' ? '' : 'stories/' + story + '/';
}

export function wordObjectPath(key: string): string {
  const slash = key.lastIndexOf('/', key.lastIndexOf('/') - 1);
  return wordStoryPath(key.slice(0, slash)) + key.slice(slash + 1);
}

export function wordEvidencePath(key: string, leaf = 'record.json'): string {
  if (leaf !== 'source.xml' && leaf !== 'payload.bin' && /\/(?:figures|tables)\/[^/]+$/u.test(key)) {
    return 'meta/' + wordObjectPath(key) + '/' + leaf;
  }
  return 'meta/objects/' + key + '/' + leaf;
}

export function wordSourceOwner(route: string): string {
  const slash = route.lastIndexOf('/');
  if (slash < 0) return '';
  const base = route.slice(0, slash);
  const path = base.replace(/^meta\//u, '');
  if (path.startsWith('objects/')) return path.slice(8);
  if (path.startsWith('stories/')) return path.slice(8);
  return 'body/' + path;
}
