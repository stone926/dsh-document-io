import type { BundleExportResult } from '../resource-types.js';
import { escapeLine } from './escape.js';
import { noteText } from './notes.js';

export function renderExportText(value: BundleExportResult): string {
  const { bundle } = value;
  const paths = bundle.files.slice(0, 8).map(file => escapeLine(file.relativePath));
  if (bundle.files.length > paths.length) paths.push(`+${bundle.files.length - paths.length} more`);
  return [
    `Exported ${escapeLine(value.format)} to ${escapeLine(bundle.directory)}`,
    ...(bundle.mainFile ? [`Main file: ${escapeLine(bundle.mainFile)}`] : []),
    `Files: ${bundle.files.length} (${paths.join(', ')})`,
    `Manifest: ${escapeLine(bundle.manifestPath)}`,
    ...(value.source.revisionRoot ? [`Revision root ${escapeLine(value.source.revisionRoot)}`] : []),
    ...value.notes.flatMap(note => {
      const text = noteText(note);
      return text ? [`(Note: ${escapeLine(text)})`] : [];
    }),
  ].join('\n');
}
