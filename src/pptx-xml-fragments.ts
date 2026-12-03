import { hash } from 'node:crypto';
import { DEFAULT_CONFIG } from './config.js';
import { DocumentError, isSourceFailure, memoryFailure } from './errors.js';
import type { OlePackageWrapper } from './pptx-ole-native.js';
import { pptxFailures } from './pptx-package.js';
import { A, C, M, children, get, isNamespace, isXml } from './pptx-xml.js';
import type { DocumentConfig } from './service-types.js';
import { isWord } from './word-package.js';
import { readXml, stopXml, XmlBudget } from './word-xml.js';
import type { XmlNode } from './word-xml.js';

export interface PptxFragmentContainer { wrapper: OlePackageWrapper; packageSha256: string; packageBytes: number }
export interface PptxXmlFragment { kind: 'chart' | 'word-table' | 'omml'; root: XmlNode; sha256?: string; container?: PptxFragmentContainer }

function fragmentKind(root: XmlNode): PptxXmlFragment['kind'] | undefined {
  if (isXml(root, C, 'chartSpace')) return 'chart';
  if (isWord(root, 'tbl')) return 'word-table';
  if (isNamespace(root.ns, M) && (root.local === 'oMath' || root.local === 'oMathPara')) return 'omml';
}

function knownFragment(root: XmlNode, kind: PptxXmlFragment['kind'] | undefined): PptxXmlFragment | undefined {
  if (!kind || kind === 'chart' && children(root, C, 'chart').length !== 1) return;
  return { kind, root };
}

export function inlinePptxXmlFragment(graphic: XmlNode | undefined): PptxXmlFragment | undefined {
  if (!isXml(graphic, A, 'graphicData')) return;
  const [root, extra] = graphic.children;
  if (!root || extra || graphic.text.trim() || root.tail.trim() || get(graphic, 'uri') !== root.ns) return;
  return knownFragment(root, fragmentKind(root));
}

export async function readPptxXmlFragment(bytes: Buffer, config: DocumentConfig): Promise<PptxXmlFragment | undefined> {
  const maxBytes = Math.min(config.maxInputBytes, config.maxArtifactBytes, config.maxXmlBytes ?? DEFAULT_CONFIG.maxXmlBytes, 8 * 1024 ** 2);
  if (bytes.length > maxBytes) return;
  const budget = new XmlBudget(pptxFailures, Math.min(config.maxXmlNodes ?? DEFAULT_CONFIG.maxXmlNodes, 200_000),
    config.maxXmlDepth, config.maxXmlTextChars ?? DEFAULT_CONFIG.maxXmlTextChars);
  async function* source() {
    for (let at = 0; at < bytes.length; at += 64 * 1024) yield bytes.subarray(at, at + 64 * 1024);
  }
  let kind: PptxXmlFragment['kind'] | undefined, fragment: PptxXmlFragment | undefined;
  try {
    await readXml(source(), budget, {
      open(root) {
        kind = fragmentKind(root);
        return kind ? 'keep' : stopXml();
      },
      element(root) { fragment = knownFragment(root, kind); },
    });
    return fragment && { ...fragment, sha256: hash('sha256', bytes, 'hex') };
  } catch (error) {
    const exhausted = memoryFailure(error);
    if (exhausted) throw exhausted;
    if (!(error instanceof DocumentError) || !isSourceFailure(error.code, error.reason)) throw error;
    return undefined;
  }
}
