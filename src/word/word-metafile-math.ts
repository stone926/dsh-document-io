import { DocumentError } from '../errors.js';
import { MAX_MATH_WMF_BYTES, wmfPictureFormula } from '../office/office-wmf-reading.js';
import type { ImageJob } from './word-drawings.js';
import type { EmbeddedResult } from './word-embedded-object.js';
import { equationHash } from './word-equation-stream.js';
import type { WordGraphBuilder } from './word-graph-builder.js';
import type { WordPackage } from './word-package.js';

// Missing OLE streams can share the same failure key even when their
// previews differ. Decode each saved image by part, then apply the frame
// of the particular occurrence. Keep the image representation available.
export function savedEquations(pkg: WordPackage, builder: WordGraphBuilder, images: readonly ImageJob[]) {
  const cache = new Map<string, ReturnType<typeof extract>>();
  function extract(part: string) {
    const entry = pkg.partMap.get(part);
    if (!entry?.bytes || entry.bytes > MAX_MATH_WMF_BYTES || !/\.wmf$/iu.test(part) && !/\/(?:x-)?wmf$/iu.test(entry.contentType ?? '')) return;
    let image: Buffer;
    try { image = pkg.bytesSync(part); }
    catch (error) {
      if (!(error instanceof DocumentError) || error.code !== 'DOCUMENT_CORRUPT') throw error;
      return;
    }
    const math = wmfPictureFormula(image, builder.origin === 'normalized' ? 'normalized' : 'original');
    if (math) return { text: math.text, provenance: { ...math.provenance, part, imageSha256: equationHash(image) } };
  }
  function get(part: string) {
    if (!cache.has(part)) cache.set(part, extract(part));
    return cache.get(part);
  }
  for (const { object, part, key, frame, issue } of images) {
    const attrs = object.attributes;
    if (!frame || key !== 'image' || attrs.excludedFromDefault || attrs.ink) continue;
    const value = get(part);
    if (!value) continue;
    const turned = frame === 'quarter-turn';
    let text = value.text;
    if (turned) {
      if (!attrs.diagramOwner || !/^\\begin\{gathered\}\\vdots(?:\\\\\\vdots){1,7}\\end\{gathered\}$/u.test(text)) continue;
      text = text.split('\\\\').map(() => '…').join(' ');
    }
    const reading = builder.representation(object, text);
    reading.kind = turned || value.provenance.backend === 'wmf-mathml-glyph' ? 'text' : 'latex';
    reading.provenance = turned ? { ...value.provenance, orientation: frame, formula: value.text } : value.provenance;
    attrs.pictureText = true;
    attrs.disposition = 'represented';
    if (issue.code === 'STATIC_IMAGE_UNAVAILABLE') builder.dropped.add(issue);
  }
  return (preview: ImageJob, missing: EmbeddedResult): EmbeddedResult => {
    if (!missing.isEquation || missing.result.code !== 'MTEF_SOURCE_UNAVAILABLE') return missing;
    const value = get(preview.part);
    if (value?.provenance.backend !== 'wmf-mtef') return missing;
    if (preview.issue.code === 'STATIC_IMAGE_UNAVAILABLE') builder.dropped.add(preview.issue);
    return { isEquation: true, incomplete: false, issue: null, formula: value.text,
      result: { ...value, part: preview.part, sourceCoverage: 'accounted', diagnostics: [], progId: missing.result.progId, objectSource: missing.result } };
  };
}
