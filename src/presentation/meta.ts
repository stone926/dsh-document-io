import type { JsonValue } from '@deepseek-ai/dsh-util-values';
import type { DocioNavigationValue, DocioTextValue } from '../read-window-types.js';
import type { SourceChangeNotice } from '../resource-types.js';
import { escapeReadingLine } from './text.js';

interface ImageMetaValue extends SourceChangeNotice {
  kind: 'docio-image';
  source: { displayPath: string };
  resourceUri: string;
}

export function presentationMeta(value: DocioTextValue | DocioNavigationValue | ImageMetaValue): JsonValue {
  const path = value.source.displayPath;
  const notice = {
    ...(value.sourceChanged && { sourceChanged: value.sourceChanged }),
    ...(value.versionHistoryHelp && { versionHistoryHelp: value.versionHistoryHelp }),
  };
  if (value.kind === 'docio-image') {
    return { path, docio: { kind: value.kind, resourceUri: value.resourceUri, ...notice } };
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
      nextOffset: value.kind === 'docio-text' ? value.window.next?.offset ?? null : value.more?.offset ?? null,
    },
  };
}
