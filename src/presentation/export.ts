import { isAbsolute, relative } from 'node:path';
import type { ExportResult, OutputTargetKind } from '../export/types.js';
import { escapeLine } from './escape.js';
import { formatNoteLines } from './note-lines.js';

function formatBytes(bytes: number): string {
  return `${bytes.toLocaleString('en-US')} byte${bytes === 1 ? '' : 's'}`;
}

function relativeInside(rootDir: string, targetPath: string): string | undefined {
  const rel = relative(rootDir, targetPath).replaceAll('\\', '/');
  if (!rel || rel === '.' || rel === '..' || rel.startsWith('../') || isAbsolute(rel)) {
    return undefined;
  }
  return rel;
}

function displayPath(targetPath: string, rootDir?: string): string {
  const rel = rootDir ? relativeInside(rootDir, targetPath) : undefined;
  return escapeLine(rel ?? targetPath);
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

export function renderExportText(value: ExportResult, target: OutputTargetKind = value.delivery): string {
  const label = `${value.recalculated ? 'recalculated ' : ''}${escapeLine(value.format)}`;
  const lines: string[] = [];
  const rootDir = value.delivery === 'directory' ? value.directory.path : undefined;

  if (value.delivery === 'file') {
    lines.push(`Exported ${label} ${summaryStats(value, value.file.bytes)} to ${escapeLine(value.file.path)}`);
  } else {
    const { directory } = value;
    lines.push(`Exported ${label} to ${escapeLine(directory.path)} ${summaryStats(value, directory.payloadBytes, directory.fileCount)}`);
    const mainRel = directory.mainFilePath ? relativeInside(directory.path, directory.mainFilePath) : undefined;
    if (directory.mainFilePath) {
      lines.push(`Main file: ${escapeLine(mainRel ?? directory.mainFilePath)}`);
    }
    const listedFiles = mainRel
      ? directory.files.filter(file => file.relativePath.replaceAll('\\', '/') !== mainRel)
      : directory.files;
    if (listedFiles.length > 0) {
      const paths = listedFiles.slice(0, 8).map(file => escapeLine(file.relativePath));
      if (listedFiles.length > paths.length) paths.push(`+${listedFiles.length - paths.length} more`);
      const prefix = mainRel ? 'Other files' : 'Files';
      lines.push(`${prefix}: ${listedFiles.length} (${paths.join(', ')})`);
    }
  }

  if (value.assets) {
    lines.push(`Assets: ${displayPath(value.assets.directory, rootDir)} (${value.assets.fileCount} file${value.assets.fileCount === 1 ? '' : 's'}, ${formatBytes(value.assets.bytes)})`);
  }
  if (value.evidence) {
    lines.push(`Evidence: ${displayPath(value.evidence.directory, rootDir)} (manifest: ${displayPath(value.evidence.manifestPath, rootDir)}, ${value.evidence.fileCount} file${value.evidence.fileCount === 1 ? '' : 's'})`);
  }
  lines.push(...formatNoteLines(value.notes, { target, evidence: !!value.evidence }).map(line => escapeLine(line)));
  return lines.join('\n');
}
