import type { Hash } from 'node:crypto';
import { createHash } from 'node:crypto';
import { glob, readFile } from 'node:fs/promises';
import { join, sep } from 'node:path';
import { pathToFileURL } from 'node:url';
import { distRoot } from './package-root.js';

// Development builds split worker implementations across domain and shared modules.
// Production builds carry their code in the worker entries at the root.
const imageContainers = [
  'image/{gif,jpeg,original,png,webp}-image', 'image/image-{delivery,exif}', 'image/png-animation', 'image/png-top',
  'image/media-containers',
];
const images = [...imageContainers, 'image/sharp-{installation,runtime}', 'package-identity'];
const readingRoutes = ['inline-markup', 'resource-uri', 'xlsx/workbook-routes'];
const officeGrid = [
  ...readingRoutes, 'resource-projection-utils', 'office/office-highlights', 'office/inline-flow', 'grid', 'merge-sweep', 'cell-records', 'table-semantics', 'table-records',
  'xlsx/{workbook-hidden,worksheet-annotations,worksheet-drawings,worksheet-images,worksheet-reveal}',
];
const officeContainers = [
  ...officeGrid,
  'cfb/cfb-*', 'office/{legacy-*,ooxml-*,embedded-office-artifacts,embedded-document-payload}',
  'pptx/legacy-*', 'xlsx/legacy-*', 'office/{binary-art,binary-hyperlink,chart-*,diagram-reading,shape-*,formula-*,latex-picture,object-caption,object-coverage}', 'mermaid-projection', 'zip-inflate', 'xml-feed', 'opc-paths',
];
const wordAndOffice = [
  ...officeContainers, ...images, 'recovery-policy', 'view/{outline,search-projection}', 'resource-issues', 'word-worker', 'office-worker', 'word/word-*', 'doc/doc-*',
  'font/{font-*,symbol-maps}', 'office/office-{math-*,image-*,static-*,bitmap,gdiplus,gdi-fonts,metafile*,reading-order,wmf-*}',
  'office/ink', 'office/office-{numbering,field-readings,chart-grid}', 'media-resources',
];
const pdfium = [
  'pdf-worker', 'pdf/pdfium-{engine,engine-*,wasm-fonts,linux-fonts,system-font-files}',
  'font/{font-sfnt,font-cmap,font-charset,font-catalog,symbol-maps}',
];
const modules = {
  word: [
    ...wordAndOffice, 'xlsx-worker', 'xlsx/{xlsx-*,biff-*}', 'value-interner',
    'pptx/pptx-{ole-native,package,xml,timing*}',
  ],
  office: [
    ...wordAndOffice, 'office/office-{parse-identity,emf-*,scripts,row-colors}', 'pptx/{pptx-*,ppt-binary-*}', 'xlsx/xlsx-{zip*,xml*,budget,opc*,cell*,drawings}',
    'image/picture-resources', 'line-escape', 'config', 'digest-file',
  ],
  xlsx: [
    ...officeContainers, ...imageContainers, 'office/office-{image-crop,reading-order,math-latex*,math-gaps}', 'recovery-policy', 'xlsx-worker', 'xlsx/{xlsx-*,biff-*}', 'pptx/pptx-{ole-native,xml}', 'font/{font-pua-policy,font-theme,font-cmap,symbol-maps}',
  ],
  ebook: [
    ...images, ...readingRoutes, 'office/{object-caption,formula-weight,formula-wrapping,office-math-*}', 'image/attachment-image-encoder', 'resource-projection-utils', 'document-formats', 'value-interner', 'recovery-policy',
    'ebook/ebook-{packing,parser,reading,layout,visual,figure-marks,mathml,format,mobi,kf8-text,archive,styles,images,package,xml,fonts,media}',
    'ebook/ebook-{kindle-resources,css-resources,warning-policy,text-encoding,character-recovery}',
    'font/font-{sfnt,cmap,pua,pua-policy,pua-diagnostics,glyph-names,post}', 'font/symbol-maps',
  ],
  pdfText: [
    ...pdfium, 'recovery-policy', 'inline-markup', 'image/{png-image,image-exif}', 'office/{object-caption,office-reading-order}', 'pdf/pdf-structure', 'pdf/pdfium-figure', 'pdf/pdf-native-*',
    'font/font-{pua,pua-*,post,glyph-names}', 'font/unicode-text',
  ],
  pdfRaster: [...pdfium, 'inline-markup', 'pdf/pdf-native-{policy,cff,mark-contour,encoding-tables}', 'pdf/pdfium-{raster,raster-*}', 'image/sharp-runtime'],
};

const buildFingerprints = new Map<string, Promise<string>>();

async function computeBuildFingerprint(root: string): Promise<string> {
  const hash = createHash('sha256');
  const candidates = new Set<string>();
  for await (const file of glob(['**/*.js', 'assets/*.json'], { cwd: root })) {
    const normalized = file.split(sep).join('/');
    if (normalized === 'client.js') continue;
    candidates.add(normalized);
  }
  const ordered = [...candidates].sort();
  for (let at = 0; at < ordered.length; at += 12) {
    const batch = ordered.slice(at, at + 12);
    const buffers = await Promise.all(batch.map(relative => readFile(pathToFileURL(join(root, relative)))));
    batch.forEach((relative, index) => hash.update(`${relative}\0`).update(buffers[index]!));
  }
  return hash.digest('hex');
}

export function readingBuildFingerprint(root = distRoot): Promise<string> {
  let pending = buildFingerprints.get(root);
  if (!pending) {
    pending = computeBuildFingerprint(root).catch(error => {
      buildFingerprints.delete(root);
      throw error;
    });
    buildFingerprints.set(root, pending);
  }
  return pending;
}

export async function hashDistModules(hash: Hash, backend: keyof typeof modules, root = distRoot): Promise<void> {
  // Ebook health requires a readable worker even when there are no separate modules.
  const candidates = new Set<string>(backend === 'ebook' ? ['ebook-worker.js'] : []);
  const patterns = [...modules[backend].map(pattern => pattern + '.js'), 'chunks/*.js'];
  for await (const file of glob(patterns, { cwd: root })) {
    candidates.add(file.split(sep).join('/'));
  }
  const ordered = [...candidates].sort();
  for (let at = 0; at < ordered.length; at += 12) {
    const batch = ordered.slice(at, at + 12);
    const buffers = await Promise.all(batch.map(relative => readFile(pathToFileURL(join(root, relative)))));
    batch.forEach((relative, index) => hash.update(`${relative}\0`).update(buffers[index]!));
  }
}
