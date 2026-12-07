import type { ExportResult } from '../export/types.js';
import { escapeLine } from './escape.js';
import { noteText } from './notes.js';

function formatBytes(bytes: number): string {
  return `${bytes.toLocaleString('en-US')} byte${bytes === 1 ? '' : 's'}`;
}

function summaryStats(value: ExportResult, bytes: number, fileCount?: number): string {
  const parts: string[] = [];
  if (fileCount !== undefined) {
    parts.push(`${fileCount} file${fileCount === 1 ? '' : 's'}`);
  }
  if (value.pageCount !== undefined && value.category === 'convert') {
    parts.push(`${value.pageCount} page${value.pageCount === 1 ? '' : 's'}`);
  }
  if (value.dpi !== undefined) {
    parts.push(`${value.dpi} DPI`);
  }
  parts.push(formatBytes(bytes));
  return `(${parts.join(', ')})`;
}

export function renderExportText(value: ExportResult): string {
  const label = `${value.recalculated ? 'recalculated ' : ''}${escapeLine(value.format)}`;
  const lines: string[] = [];

  if (value.delivery === 'file') {
    lines.push(`Exported ${label} ${summaryStats(value, value.file.bytes)} to ${escapeLine(value.file.path)}`);
  } else {
    const { directory } = value;
    const paths = directory.files.slice(0, 8).map(file => escapeLine(file.relativePath));
    if (directory.files.length > paths.length) paths.push(`+${directory.files.length - paths.length} more`);
    lines.push(`Exported ${label} to ${escapeLine(directory.path)} ${summaryStats(value, directory.payloadBytes, directory.fileCount)}`);
    if (directory.mainFile) {
      lines.push(`Main file: ${escapeLine(directory.mainFile)}`);
    }
    if (directory.files.length > 1 || !directory.mainFile) {
      lines.push(`Files: ${directory.files.length} (${paths.join(', ')})`);
    }
  }

  if (value.assets) {
    lines.push(`Assets: ${escapeLine(value.assets.directory)} (${value.assets.fileCount} file${value.assets.fileCount === 1 ? '' : 's'}, ${formatBytes(value.assets.bytes)})`);
  }
  if (value.evidence) {
    lines.push(`Evidence: ${escapeLine(value.evidence.directory)} (manifest: ${escapeLine(value.evidence.manifestPath)}, ${value.evidence.fileCount} file${value.evidence.fileCount === 1 ? '' : 's'})`);
  }
  for (const note of value.notes) {
    const text = noteText(note);
    if (text) lines.push(`(Note: ${escapeLine(text)})`);
  }
  return lines.join('\n');
}
