export const PDF_DOCUMENT_SIDECARS: ReadonlyMap<string, string> = new Map([
  ['source-map.json', 'source-map.json'], ['data.json', 'raw.json'], ['page-index.json', 'page-index.json'],
  ['manifest.json', 'manifest.json'], ['diagnostics.json', 'diagnostics.json'], ['diagnostics.txt', 'diagnostics.json'],
]);

export const PDF_PAGE_SIDECARS: readonly string[] = ['data.json', 'source-map.json', 'diagnostics.txt'];

export function pdfPageTextLeaf(route: string): { page: number; name: string } | undefined {
  const match = /^pages\/([1-9]\d*)\/([^/]+)$/.exec(route);
  if (!match || match[2] !== 'reading.txt' && !PDF_PAGE_SIDECARS.includes(match[2]!)) return undefined;
  return { page: Number(match[1]), name: match[2]! };
}

export function isPdfDocumentLeaf(route: string): boolean {
  return route === 'reading.txt' || PDF_DOCUMENT_SIDECARS.has(route);
}
