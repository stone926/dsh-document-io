import type { Hash } from 'node:crypto';
import { createHash } from 'node:crypto';
import { readdir, readFile } from 'node:fs/promises';
import { join, relative, sep } from 'node:path';
import { pathToFileURL } from 'node:url';
import { distRoot } from './package-root.js';

// Development builds split worker implementations across domain and shared modules.
// Production builds carry their code in the worker entries at the root.
const imageContainers = [
  'image/{gif,jpeg,original,png,webp}-image', 'image/image-{delivery,exif}', 'image/png-animation', 'image/png-top',
  'image/media-containers',
];
const images = [...imageContainers, 'image/sharp-{installation,runtime}', 'package-identity'];
const readingRoutes = ['inline-markup', 'line-marker', 'resource-uri', 'xlsx/workbook-routes'];
const officeGrid = [
  ...readingRoutes, 'resource-projection-utils', 'office/office-highlights', 'office/inline-flow', 'grid', 'merge-sweep', 'cell-records', 'table-semantics', 'table-records',
  'xlsx/{workbook-hidden,worksheet-annotations,worksheet-drawings,worksheet-images,worksheet-reveal}',
];
const officeContainers = [
  ...officeGrid,
  'cfb/cfb-*', 'office/{legacy-*,ooxml-*,embedded-office-artifacts,embedded-document-payload}',
  'pptx/legacy-*', 'xlsx/legacy-*', 'office/{binary-art,binary-hyperlink,chart-*,diagram-reading,shape-*,formula-*,latex-picture,object-caption,object-coverage}', 'mermaid-projection', 'zip-inflate', 'zip-eocd', 'xml-feed', 'opc-paths',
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
    ...images, ...readingRoutes, 'zip-eocd', 'office/{object-caption,formula-weight,formula-wrapping,office-math-*}', 'image/attachment-image-encoder', 'resource-projection-utils', 'document-formats', 'value-interner', 'recovery-policy',
    'ebook/ebook-{packing,parser,epub,paths,reading,layout,visual,figure-marks,mathml,format,mobi,kf8-text,archive,styles,images,package,xml,fonts,media}',
    'ebook/ebook-{kindle-resources,css-resources,warning-policy,text-encoding,character-recovery}',
    'font/font-{sfnt,cmap,pua,pua-policy,pua-diagnostics,glyph-names,post}', 'font/symbol-maps',
  ],
  pdfText: [
    ...pdfium, 'recovery-policy', 'inline-markup', 'line-marker', 'image/{png-image,image-exif}', 'office/{object-caption,office-reading-order}', 'pdf/pdf-structure', 'pdf/pdfium-figure', 'pdf/pdf-native-*',
    'font/font-{pua,pua-*,post,glyph-names}', 'font/unicode-text',
  ],
  pdfRaster: [...pdfium, 'inline-markup', 'pdf/pdf-native-{policy,cff,mark-contour,encoding-tables}', 'pdf/pdfium-{raster,raster-*}', 'image/sharp-runtime'],
};

const buildFingerprints = new Map<string, Promise<string>>();
const backendMatchers = new Map<keyof typeof modules, readonly RegExp[]>();

function patternToRegExp(pattern: string): RegExp {
  let source = '^';
  for (let i = 0; i < pattern.length; i++) {
    const ch = pattern[i]!;
    if (ch === '{') {
      const end = pattern.indexOf('}', i + 1);
      if (end > i) {
        const alternatives = pattern.slice(i + 1, end).split(',').map(part =>
          part.replace(/[.+^$|()[\]\\]/g, '\\$&').replaceAll('*', '[^/]*'));
        source += `(?:${alternatives.join('|')})`;
        i = end;
        continue;
      }
    }
    if (ch === '*') source += '[^/]*';
    else source += ch.replace(/[.+^$|()[\]\\]/g, '\\$&');
  }
  return new RegExp(source + '$');
}

function matchersFor(backend: keyof typeof modules): readonly RegExp[] {
  let compiled = backendMatchers.get(backend);
  if (!compiled) {
    compiled = [...modules[backend].map(pattern => patternToRegExp(pattern + '.js')), patternToRegExp('chunks/*.js')];
    backendMatchers.set(backend, compiled);
  }
  return compiled;
}

async function listDistFiles(root: string): Promise<string[]> {
  const entries = await readdir(root, { recursive: true, withFileTypes: true });
  const files: string[] = [];
  for (const entry of entries) {
    if (!entry.isFile()) continue;
    const parent = relative(root, entry.parentPath);
    const normalized = parent ? `${parent.split(sep).join('/')}/${entry.name}` : entry.name;
    files.push(normalized);
  }
  return files;
}

async function computeBuildFingerprint(root: string): Promise<string> {
  const hash = createHash('sha256');
  const candidates = new Set<string>();
  for (const normalized of await listDistFiles(root)) {
    if (normalized === 'client.js') continue;
    if (normalized.endsWith('.js') || /^assets\/[^/]+\.json$/.test(normalized)) {
      candidates.add(normalized);
    }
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
  const matchers = matchersFor(backend);
  for (const file of await listDistFiles(root)) {
    if (matchers.some(matcher => matcher.test(file))) {
      candidates.add(file);
    }
  }
  const ordered = [...candidates].sort();
  for (let at = 0; at < ordered.length; at += 12) {
    const batch = ordered.slice(at, at + 12);
    const buffers = await Promise.all(batch.map(relative => readFile(pathToFileURL(join(root, relative)))));
    batch.forEach((relative, index) => hash.update(`${relative}\0`).update(buffers[index]!));
  }
}
