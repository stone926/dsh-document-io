// Graph keys identify source occurrences. Only reading objects have a short public address.
export function wordStoryPath(story: string): string {
  if (story.startsWith('binary/')) return 'binary/' + wordStoryPath(story.slice(7));
  return story === 'body' ? '' : 'stories/' + story + '/';
}

export function wordObjectPath(key: string): string {
  const slash = key.lastIndexOf('/', key.lastIndexOf('/') - 1);
  return wordStoryPath(key.slice(0, slash)) + key.slice(slash + 1);
}

export function wordEvidencePath(key: string, leaf = 'record.json'): string {
  if (key.startsWith('binary/body/')) return 'binary/' + wordEvidencePath(key.slice(7), leaf);
  if (leaf !== 'source.xml' && leaf !== 'payload.bin' && /\/(?:figures|tables)\/[^/]+$/u.test(key)) {
    return 'meta/' + wordObjectPath(key) + '/' + leaf;
  }
  return 'meta/objects/' + key + '/' + leaf;
}

export function wordSourceOwner(route: string): string {
  const slash = route.lastIndexOf('/');
  if (slash < 0) return '';
  const base = route.slice(0, slash);
  const binary = base.startsWith('binary/') ? 'binary/' : '';
  const path = base.slice(binary.length).replace(/^meta\//u, '');
  if (path.startsWith('objects/')) return binary + path.slice(8);
  if (path.startsWith('stories/')) return binary + path.slice(8);
  return binary + 'body/' + path;
}
