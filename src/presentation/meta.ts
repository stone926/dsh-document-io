import type { JsonValue } from '@deepseek-ai/dsh-util-values';
import type { DocioNavigationValue, DocioTextValue } from '../read-window-types.js';
import type { ImageReadResult } from '../resource-types.js';
import { escapeReadingLine } from './text.js';
import { disclosureRecord } from './disclosure.js';

export function presentationMeta(value: DocioTextValue | DocioNavigationValue | ImageReadResult): JsonValue {
  const path = value.source.displayPath;
  const disclosure = disclosureRecord(value);
  const notice = {
    ...(value.sourceChanged && { sourceChanged: value.sourceChanged }),
    ...(value.versionHistoryHelp && { versionHistoryHelp: value.versionHistoryHelp }),
  };
  if (value.kind === 'docio-image') {
    const singleUri = value.images.length === 1 ? value.images[0]!.resourceUri : value.root;
    return {
      path,
      docio: {
        kind: value.kind,
        root: value.root,
        resourceUri: singleUri,
        imageCount: value.images.length,
        ...(value.dpi !== undefined ? { dpi: value.dpi } : {}),
        ...(disclosure ? { disclosure: disclosure as unknown as JsonValue } : {}),
        ...notice,
      },
    };
  }
  const units = value.kind === 'docio-text' ? value.units : undefined;
  return {
    path,
    offset: value.kind === 'docio-text' ? value.offset : value.scanned.from,
    lines: value.lines.map(line => {
      const { number, text } = escapeReadingLine(line);
      return { number, text };
    }),
    totalLines: value.totalLines,
    docio: {
      kind: value.kind,
      resourceUri: value.resourceUri,
      format: value.source.format,
      ...(value.source.version !== undefined && { version: value.source.version }),
      ...(disclosure ? { disclosure: disclosure as unknown as JsonValue } : {}),
      ...notice,
      ...(units ? { units: { ...units, spans: units.spans.map(span => ({ ...span })) } } : {}),
      nextOffset: value.window.next ? Number.parseInt(value.window.next.lines, 10) : null,
    },
  };
}
