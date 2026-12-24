import { WORD_NAMESPACES } from '../word/word-package.js';
import { hasNonspace } from '../word/word-text-space.js';
import type { XmlNode } from '../word/word-xml.js';

export const OMML_NAMESPACES: ReadonlySet<string> = new Set([
  'http://schemas.openxmlformats.org/officeDocument/2006/math', 'http://purl.oclc.org/ooxml/officeDocument/math',
]);

const WORD_2010_NAMESPACE = 'http://schemas.microsoft.com/office/word/2010/wordml';

function childSets(entries: Record<string, string>): ReadonlyMap<string, ReadonlySet<string>> {
  return new Map(Object.entries(entries).map(([name, children]) => [name, new Set(children ? children.split(' ') : [])]));
}

export const OMML_PROPERTIES = childSets({
  oMathParaPr: 'jc', rPr: 'sty scr nor lit aln brk', argPr: 'argSz', fPr: 'type',
  sSubPr: 'subHide', sSupPr: 'supHide', sSubSupPr: 'alnScr subHide supHide', sPrePr: 'subHide supHide', radPr: 'degHide',
  dPr: 'begChr endChr sepChr grow shp', naryPr: 'chr limLoc grow subHide supHide',
  limLowPr: '', limUppPr: '', funcPr: '', accPr: 'chr', barPr: 'pos', groupChrPr: 'chr pos vertJc',
  boxPr: 'opEmu noBreak diff brk aln', borderBoxPr: 'hideTop hideBot hideLeft hideRight strikeH strikeV strikeBLTR strikeTLBR',
  mPr: 'baseJc plcHide rSp rSpRule cGp cGpRule cSp mcs', mcPr: 'count mcJc',
  eqArrPr: 'baseJc maxDist objDist rSp rSpRule', phantPr: 'show transp zeroAsc zeroDesc zeroWid', ctrlPr: '',
});

export const OMML_SLOTS = childSets({
  f: 'num den', sSub: 'e sub', sSup: 'e sup', sSubSup: 'e sub sup', sPre: 'e sub sup', rad: 'e deg',
  d: 'e', nary: 'e sub sup', limLow: 'e lim', limUpp: 'e lim', func: 'fName e', acc: 'e', bar: 'e',
  groupChr: 'e', box: 'e', borderBox: 'e', phant: 'e', m: 'mr', mr: 'e', eqArr: 'e',
});

export const OMML_BOOLEAN_PROPERTIES: ReadonlySet<string> = new Set('nor lit aln alnScr degHide grow subHide supHide opEmu noBreak diff plcHide maxDist objDist hideTop hideBot hideLeft hideRight strikeH strikeV strikeBLTR strikeTLBR show transp zeroAsc zeroDesc zeroWid'.split(' '));
export const OMML_PROPERTY_VALUES = childSets({
  sty: 'p b i bi', scr: 'roman script fraktur double-struck sans-serif monospace', type: 'bar skw lin noBar nobar',
  pos: 'top bot', vertJc: 'top bot', limLoc: 'subSup undOvr', shp: 'centered match',
});
export const OMML_LAYOUT_PROPERTIES: ReadonlySet<string> = new Set('jc argSz alnScr grow shp vertJc limLoc baseJc plcHide rSp rSpRule cGp cGpRule cSp count mcJc maxDist objDist opEmu noBreak diff lit brk aln transp zeroAsc zeroDesc zeroWid'.split(' '));
export const OMML_WORD_PROPERTIES: ReadonlySet<string> = new Set('rPr rFonts b bCs i iCs color sz szCs lang spacing position kern highlight vertAlign u shd'.split(' '));
const WORD_FILL_CHILDREN = childSets({ textFill: 'solidFill', solidFill: 'schemeClr srgbClr', schemeClr: '', srgbClr: '' });
const WORD_SCHEME_COLORS: ReadonlySet<string> = new Set('bg1 tx1 bg2 tx2 accent1 accent2 accent3 accent4 accent5 accent6 hlink folHlink dk1 lt1 dk2 lt2 phClr'.split(' '));
const COMMENT_RANGE_PARENTS: ReadonlySet<string> = new Set('oMathPara oMath e num den sub sup deg lim fName'.split(' '));
const BOOKMARK_RANGE_PARENTS: ReadonlySet<string> = new Set(
  'oMathPara oMath e num den sub sup deg lim fName r m mr eqArr d func rad nary sSub sSup sSubSup sPre bar acc groupChr box borderBox phant limLow limUpp'.split(' '),
);
const BOOKMARK_START_ATTRS: ReadonlySet<string> = new Set(['id', 'name', 'colFirst', 'colLast', 'displacedByCustomXml']);
const BOOKMARK_END_ATTRS: ReadonlySet<string> = new Set(['id', 'displacedByCustomXml']);
const PROOF_ERR_TYPES: ReadonlySet<string> = new Set(['spellStart', 'spellEnd', 'gramStart', 'gramEnd']);

function wordAttributeMap(node: XmlNode, allowed: ReadonlySet<string>): Map<string, string> | undefined {
  const result = new Map<string, string>();
  for (let at = 0; at < node.attrs.length; at += 2) {
    const qualifiedName = node.attrs[at]!;
    const separator = qualifiedName.indexOf(':');
    if (separator < 1 || node.scope.get(qualifiedName.slice(0, separator)) !== node.ns) return undefined;
    const local = qualifiedName.slice(separator + 1);
    if (!allowed.has(local) || result.has(local)) return undefined;
    result.set(local, node.attrs[at + 1]!);
  }
  return result;
}

function singleWordAttribute(node: XmlNode, name: string): string | undefined {
  if (node.attrs.length !== 2) return undefined;
  const [qualifiedName, value] = node.attrs;
  const separator = qualifiedName!.indexOf(':');
  if (separator < 1 || qualifiedName!.slice(separator + 1) !== name
      || node.scope.get(qualifiedName!.slice(0, separator)) !== node.ns) return undefined;
  return value;
}

export function isWordOmmlMetadata(node: XmlNode): boolean {
  const parent = node.parent;
  if (!WORD_NAMESPACES.has(node.ns) || !parent || node.children.length || hasNonspace(node.text)) return false;
  const mathParent = OMML_NAMESPACES.has(parent.ns);
  switch (node.local) {
    case 'br': {
      const equation = parent.parent;
      return mathParent && parent.local === 'r' && parent.children.at(-1) === node
        && equation?.local === 'oMath' && OMML_NAMESPACES.has(equation.ns) && equation.children.at(-1) === parent
        && (!node.attrs.length || singleWordAttribute(node, 'type') === 'textWrapping');
    }
    case 'lastRenderedPageBreak':
      return mathParent && parent.local === 'r' && !node.attrs.length;
    case 'commentRangeStart': case 'commentRangeEnd':
      return mathParent && COMMENT_RANGE_PARENTS.has(parent.local) && /^-?\d+$/.test(singleWordAttribute(node, 'id') ?? '');
    case 'commentReference':
      return mathParent && parent.local === 'r' && /^-?\d+$/.test(singleWordAttribute(node, 'id') ?? '');
    case 'bookmarkStart': {
      if (!mathParent || !BOOKMARK_RANGE_PARENTS.has(parent.local)) return false;
      const attrs = wordAttributeMap(node, BOOKMARK_START_ATTRS);
      return attrs !== undefined && /^-?\d+$/.test(attrs.get('id') ?? '') && Boolean(attrs.get('name'))
        && ['colFirst', 'colLast'].every(key => !attrs.has(key) || /^\d+$/.test(attrs.get(key)!))
        && (!attrs.has('displacedByCustomXml') || ['next', 'prev'].includes(attrs.get('displacedByCustomXml')!));
    }
    case 'bookmarkEnd': {
      if (!mathParent || !BOOKMARK_RANGE_PARENTS.has(parent.local)) return false;
      const attrs = wordAttributeMap(node, BOOKMARK_END_ATTRS);
      return attrs !== undefined && /^-?\d+$/.test(attrs.get('id') ?? '')
        && (!attrs.has('displacedByCustomXml') || ['next', 'prev'].includes(attrs.get('displacedByCustomXml')!));
    }
    case 'proofErr':
      return mathParent && BOOKMARK_RANGE_PARENTS.has(parent.local) && PROOF_ERR_TYPES.has(singleWordAttribute(node, 'type') ?? '');
    case 'rStyle': {
      const run = parent.parent;
      return WORD_NAMESPACES.has(parent.ns) && parent.local === 'rPr' && run !== undefined
        && OMML_NAMESPACES.has(run.ns) && (run.local === 'r' || run.local === 'ctrlPr')
        && hasNonspace(singleWordAttribute(node, 'val') ?? '');
    }
    default: return false;
  }
}

export function isWordRunTextFill(node: XmlNode): boolean {
  const properties = node.parent, run = properties?.parent;
  return node.ns === WORD_2010_NAMESPACE && node.local === 'textFill' && properties !== undefined
    && WORD_NAMESPACES.has(properties.ns) && properties.local === 'rPr' && run !== undefined
    && OMML_NAMESPACES.has(run.ns) && (run.local === 'r' || run.local === 'ctrlPr');
}

export function wordFillAttributes(node: XmlNode): { kind: 'fill'; supported: boolean }
  | { kind: 'color'; supported: boolean; value: string | undefined } {
  const tag = node.local;
  if (tag !== 'schemeClr' && tag !== 'srgbClr') return { kind: 'fill', supported: !node.attrs.length };
  let value: string | undefined;
  for (let at = 0; at < node.attrs.length; at += 2) {
    const written = node.attrs[at]!;
    if (written.endsWith(':val') && node.scope.get(written.slice(0, -4)) === WORD_2010_NAMESPACE) {
      value = node.attrs[at + 1];
      break;
    }
  }
  const supported = node.attrs.length === 2 && value !== undefined
    && (tag === 'schemeClr' ? WORD_SCHEME_COLORS.has(value) : /^[0-9a-fA-F]{6}$/.test(value));
  return { kind: 'color', value, supported };
}

export function hasDuplicateWordFillChoice(node: XmlNode): boolean {
  return node.children.length > 1 && !!WORD_FILL_CHILDREN.get(node.local)?.size;
}

export function isWordFillChild(parent: XmlNode, node: XmlNode): boolean {
  return node.ns === WORD_2010_NAMESPACE && WORD_FILL_CHILDREN.get(parent.local)?.has(node.local) === true;
}

export function isSupportedWordFill(node: XmlNode): boolean {
  return !hasNonspace(node.text) && wordFillAttributes(node).supported && !hasDuplicateWordFillChoice(node)
    && node.children.every(child => isWordFillChild(node, child) && !hasNonspace(child.tail) && isSupportedWordFill(child));
}
