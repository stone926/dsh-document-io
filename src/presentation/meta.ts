import type { JsonValue } from '@deepseek-ai/dsh-util-values';
import type { DocioNavigationValue, DocioTextValue } from '../read-window-types.js';
import type { SourceChangeNotice } from '../resource-types.js';
import { escapeReadingLine } from './text.js';

interface ImageMetaValue extends SourceChangeNotice {
  kind: 'docio-image';
  root: string;
  source: { displayPath: string };
  dpi?: number;
  images: readonly { resourceUri: string }[];
}

export function presentationMeta(value: DocioTextValue | DocioNavigationValue | ImageMetaValue): JsonValue {
  const path = value.source.displayPath;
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
        ...notice,
      },
    };
  }
  const units = value.kind === 'docio-text' ? value.units : undefined;
  return {
    path,
    offset: value.kind === 'docio-text' ? value.offset : value.scanned.from,
    lines: value.lines.map(line => ({ ...escapeReadingLine(line) })),
    totalLines: value.totalLines,
    docio: {
      kind: value.kind,
      resourceUri: value.resourceUri,
      format: value.source.format,
      ...(value.source.version !== undefined && { version: value.source.version }),
      ...notice,
      ...(units ? { units: { ...units, spans: units.spans.map(span => ({ ...span })) } } : {}),
      nextOffset: value.kind === 'docio-text' ? value.window.next ? value.offset + value.lines.length : null : value.more ? value.scanned.to + 1 : null,
    },
  };
}
