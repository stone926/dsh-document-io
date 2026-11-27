import { strToU8, zipSync } from 'fflate';

export const officeRelationships = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const contentTypes = 'http://schemas.openxmlformats.org/package/2006/content-types';
const packageRelationships = 'http://schemas.openxmlformats.org/package/2006/relationships';
const escape = { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&apos;' };

export function xmlText(value) {
  return String(value).replace(/[&<>"']/g, character => escape[character]);
}

export function relationships(entries) {
  return `<Relationships xmlns="${packageRelationships}">${entries.map(([id, type, target]) =>
    `<Relationship Id="${id}" Type="${officeRelationships}/${type}" Target="${xmlText(target)}"/>`).join('')}</Relationships>`;
}

export function officePackage(main, parts, overrides) {
  const types = `<Types xmlns="${contentTypes}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>`
    + '<Default Extension="xml" ContentType="application/xml"/>'
    + Object.entries(overrides).map(([name, type]) => `<Override PartName="/${name}" ContentType="${type}"/>`).join('') + '</Types>';
  return zipSync(Object.fromEntries(Object.entries({
    '[Content_Types].xml': types,
    '_rels/.rels': relationships([['rId1', 'officeDocument', main]]),
    ...parts,
  }).map(([name, value]) => [name, strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${value}`)])),
  { mtime: new Date(2000, 0, 1) });
}
