import { latexPictureText, MAX_TEX_PICTURE } from '../office/latex-picture.js';
import type { XmlNode } from '../word/word-xml.js';
import type { XlsxRelationship } from '../xlsx/xlsx-opc.js';
import type { PptxPictures } from './pptx-pictures.js';
import { pptxRelationshipKind } from './pptx-package.js';
import { A, P, R, child, children, get, qattr, relativeRectangle } from './pptx-xml.js';

function intactList(rows: Uint8Array | undefined, text: string) {
  if (!rows || rows.at(-1) || !text.includes('\n• ')) return false;
  const expected = text.split('\n');
  if (expected.length < 3 || !expected.slice(1).every(s => s.startsWith('• '))) return false;
  let bands = 0;
  for (let i = 0; i < rows.length; i++) if (rows[i] && !rows[i - 1]) bands++;
  return bands === expected.length;
}

export async function pictureLatex(element: XmlNode, relations: ReadonlyMap<string, XlsxRelationship>,
  pictures: Pick<PptxPictures, 'croppedRows'>, readTags: (relation: XlsxRelationship) => Promise<XmlNode | undefined>) {
  const nonvisual = child(element, P, 'nvPicPr'), metadata = child(nonvisual, P, 'cNvPr');
  if (get(metadata, 'title') !== 'IguanaTex Bitmap Display') return;
  const description = get(metadata, 'descr');
  if (!description || description.length > MAX_TEX_PICTURE) return;
  const fill = child(element, P, 'blipFill'), blip = child(fill, A, 'blip');
  const imageId = qattr(blip, R, 'embed'), image = imageId && relations.get(imageId);
  if (!image || image.external || !image.part || pptxRelationshipKind(image) !== 'image'
    || qattr(blip, R, 'link') || child(fill, A, 'tile')
    || relativeRectangle(child(child(fill, A, 'stretch'), A, 'fillRect')) !== undefined) return;
  const list = child(child(nonvisual, P, 'nvPr'), P, 'custDataLst');
  const [entry, duplicate] = children(list, P, 'tags');
  const id = qattr(entry, R, 'id'), relation = id && relations.get(id);
  if (duplicate || !relation || relation.external || !relation.part || pptxRelationshipKind(relation) !== 'tags') return;
  const tags = await readTags(relation);
  const [source, extra] = children(tags, P, 'tag').filter(n => get(n, 'name')?.toUpperCase() === 'LATEXADDIN');
  const value = get(source, 'val');
  if (extra || !value || value.length > MAX_TEX_PICTURE
      || value.trim().replace(/\r\n?/gu, '\n') !== description.trim().replace(/\r\n?/gu, '\n')) return;
  const text = latexPictureText(value);
  if (!text) return;
  const crop = relativeRectangle(child(fill, A, 'srcRect'));
  if (crop === null || crop && !intactList(pictures.croppedRows(imageId!, relations, crop), text)) return;
  return { text, part: relation.part, cropped: !!crop };
}
