import { staticWordHyperlink } from '../word/word-hyperlink.js';
import { pageFieldName } from '../word/word-page-fields.js';
import { decodeDocCompressedByte } from './doc-binary-pieces.js';
import { docUpperBound, needDocRange, type DocFieldStructures } from './doc-fields-structures.js';
import type { WordObject } from '../word/word-types.js';
import type { DocFieldAssets } from './doc-fields-assets.js';
import type { DocFieldEntry } from './doc-fields-types.js';

// MS-DOC 2.9.90 (flt). The stored discriminator labels the source even
// when the document has no result or carries a nonliteral instruction.
const types = new Map<number, string>([
  [2, 'REF'], [3, 'REF'], [5, 'FTNREF'], [6, 'SET'], [7, 'IF'], [8, 'INDEX'], [10, 'STYLEREF'], [12, 'SEQ'],
  [13, 'TOC'], [14, 'INFO'], [15, 'TITLE'], [16, 'SUBJECT'], [17, 'AUTHOR'], [18, 'KEYWORDS'], [19, 'COMMENTS'],
  [20, 'LASTSAVEDBY'], [21, 'CREATEDATE'], [22, 'SAVEDATE'], [23, 'PRINTDATE'], [24, 'REVNUM'], [25, 'EDITTIME'],
  [26, 'NUMPAGES'], [27, 'NUMWORDS'], [28, 'NUMCHARS'], [29, 'FILENAME'], [30, 'TEMPLATE'], [31, 'DATE'], [32, 'TIME'],
  [33, 'PAGE'], [34, '='], [36, 'INCLUDE'], [37, 'PAGEREF'], [38, 'ASK'], [39, 'FILLIN'], [40, 'DATA'], [41, 'NEXT'],
  [42, 'NEXTIF'], [43, 'SKIPIF'], [44, 'MERGEREC'], [45, 'DDE'], [46, 'DDEAUTO'], [47, 'GLOSSARY'], [48, 'PRINT'],
  [50, 'GOTOBUTTON'], [51, 'MACROBUTTON'], [52, 'AUTONUMOUT'], [53, 'AUTONUMLGL'], [54, 'AUTONUM'], [55, 'IMPORT'],
  [57, 'SYMBOL'], [59, 'MERGEFIELD'], [60, 'USERNAME'], [61, 'USERINITIALS'], [62, 'USERADDRESS'], [63, 'BARCODE'],
  [64, 'DOCVARIABLE'], [65, 'SECTION'], [66, 'SECTIONPAGES'], [67, 'INCLUDEPICTURE'], [68, 'INCLUDETEXT'], [69, 'FILESIZE'],
  [70, 'FORMTEXT'], [71, 'FORMCHECKBOX'], [72, 'NOTEREF'], [73, 'TOA'], [75, 'MERGESEQ'], [79, 'AUTOTEXT'], [80, 'COMPARE'],
  [81, 'ADDIN'], [83, 'FORMDROPDOWN'], [84, 'ADVANCE'], [85, 'DOCPROPERTY'], [88, 'HYPERLINK'], [89, 'AUTOTEXTLIST'],
  [90, 'LISTNUM'], [91, 'HTMLCONTROL'], [92, 'BIDIOUTLINE'], [93, 'ADDRESSBLOCK'], [94, 'GREETINGLINE'], [95, 'SHAPE'],
]);

// Keep long, formatted and nested results in the story. Only copy complete,
// bounded literal runs into the field inventory. Never invoke a field.
function literal(structures: DocFieldStructures, begin: number, end: number, visit: () => void) {
  if (end <= begin || end - begin > 4096) return;
  const result: number[] = [];
  for (let cp = begin; cp < end; cp++) {
    visit();
    const { piece, fc } = structures.piece(cp);
    needDocRange(structures.document, fc, piece.width, structures.fail);
    const code = piece.width === 1 ? decodeDocCompressedByte(structures.document[fc]!) : structures.document.readUInt16LE(fc);
    if (code === undefined || code < 32 && code !== 9 || code >= 0x7f && code < 0xa0 || code >= 0xe000 && code < 0xf900) return;
    result.push(code);
  }
  const text = String.fromCharCode(...result);
  return /[\uD800-\uDFFF]/u.test(text) ? undefined : text;
}

export function bindSavedField(entry: DocFieldEntry, structures: DocFieldStructures, visit: () => void,
  lookup: (cp: number) => ReturnType<DocFieldAssets['hyperlink']>) {
  const name = types.get(entry.fieldType);
  if (!name || entry.endCp === null) return false;
  entry.sourceKind = 'saved-field';
  entry.fieldTypeName = name;
  entry.resultStatus = entry.separatorCp === null ? 'missing'
    : entry.separatorCp + 1 === entry.endCp ? 'empty' : 'saved';
  entry.provenance.identity = 'source-field-control-range';
  const { beginCp, separatorCp, endCp } = entry;
  if (separatorCp !== null && !(entry.endFlags! & 0x22)) {
    entry.mappingStatus = 'mapped';
    if (name === 'HYPERLINK') {
      const suffix = separatorCp - 1;
      const binary = suffix > beginCp && structures.code(suffix) === 1;
      const instruction = literal(structures, beginCp + 1, binary ? suffix : separatorCp, visit);
      if (instruction) {
        entry.instruction = instruction;
        const link = staticWordHyperlink(instruction);
        if (!binary) entry.hyperlink = link;
        else if (link) {
          const stored = lookup(suffix);
          if (stored) {
            const { address, source } = stored;
            const literal = address.target ?? '';
            // A serialized HTTP origin can contain the root slash
            // omitted in the field. Keep both source spellings.
            const rootPath = /^https?:\/\/[a-z0-9.-]+(?::\d{1,5})?$/iu.test(link.target) && literal === link.target + '/';
            const matched = (literal === link.target || rootPath) && address.location === link.anchor;
            entry.provenance.hyperlink = { source, matched, cp: suffix,
              ...(rootPath && { storedTarget: literal, match: 'http-root' }) };
            if (matched) entry.hyperlink = link;
          }
        }
      }
    }
    if (!entry.containsNestedField) entry.savedText = literal(structures, separatorCp + 1, endCp, visit);
  }
  return true;
}

// Only the complete, single saved object of a top-level hyperlink is
// eligible. No bind across instructions, adjacent results or other parents.
export function hyperlinkResult(entry: DocFieldEntry, parent?: DocFieldEntry) {
  return entry.fieldType === 58 && entry.depth === 1 && !entry.containsNestedField && entry.endCp !== null
    && parent?.fieldType === 88 && parent.depth === 0 && parent.beginCp === entry.parentBeginCp
    && parent.separatorCp === entry.beginCp - 1 && parent.endCp === entry.endCp + 1
    && parent.mappingStatus === 'mapped' && parent.sourceKind === 'saved-field'
    && (parent.endFlags! & ~0x1c) === 0x80;
}

// Title and TOC runs can use character styles beyond the static OLE proof
// profile. Bind an address to a real result run in the reading graph, never
// to text that exists solely inside a field instruction or hidden revision.
export function bindVisibleResults(entries: readonly DocFieldEntry[], objects: readonly WordObject[]) {
  const results = entries.filter(entry => (entry.fieldType === 88 || pageFieldName(entry.fieldTypeName) && !entry.depth
      && !entry.containsNestedField && entry.resultStatus === 'saved' && entry.currentViewAdmission === 'accepted'
      && typeof entry.storyRoute === 'string' && /^(?:headers|footers)\/\d+$/u.test(entry.storyRoute))
    && entry.sourceKind === 'saved-field'
    && entry.mappingStatus === 'mapped' && entry.currentViewAdmission !== 'excluded' && entry.cachedResultCpRange);
  if (!results.length) return;
  const visible = objects.filter(object => object.locator.kind === 'doc-binary' && !object.attributes.excludedFromDefault
    && object.attributes.disposition === 'represented' && (object.kind === 'text' || object.kind === 'equation' || object.kind === 'picture'))
    .sort((a, b) => Number(a.locator.cpStart) - Number(b.locator.cpStart));
  const positions = visible.map(object => Number(object.locator.cpStart));
  for (const field of results) {
    const [start, end] = field.cachedResultCpRange!;
    const first = visible[docUpperBound(positions, start - 1)];
    if (first && Number(first.locator.cpStart) < end && Number(first.locator.cpEnd) <= end) {
      if (field.fieldType === 88) field.resultSourceId = first.sourceId;
      else if (first.kind === 'text' && first.locator.cpStart === start && first.route.startsWith(field.storyRoute + '/')) {
        first.attributes.savedPageField = field.fieldTypeName;
      }
    }
  }
}
