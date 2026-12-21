import { isAbsolute, join, relative } from 'node:path';
import type { DirectoryExportResult, ExportResult, FileExportResult, OutputTargetKind } from '../export/types.js';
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

function summaryStats(value: FileExportResult | DirectoryExportResult, bytes: number, fileCount?: number): string {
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

export function renderExportText(value: ExportResult, target: OutputTargetKind = value.delivery === 'file' ? 'file' : 'directory'): string {
  const lines: string[] = [];
  if (value.delivery === 'batch') {
    const { directory, manifestPath, count, tasks } = value.batch;
    lines.push('Exported ' + escapeLine(value.format) + ' batch · ' + count + ' task' + (count === 1 ? '' : 's') + ' · ' + escapeLine(directory));
    lines.push('Manifest: ' + escapeLine(manifestPath));
    const names = tasks.slice(0, 8).map(task => escapeLine(task.entry));
    if (tasks.length > names.length) names.push(`+${tasks.length - names.length} more`);
    if (names.length) lines.push('Tasks: ' + names.join(', '));
    lines.push(...formatNoteLines(value.notes, { target, evidence: false }).map(line => escapeLine(line)));
    return lines.join('\n');
  }
  const label = `${value.recalculated ? 'recalculated ' : ''}${escapeLine(value.format)}`;
  const rootDir = value.delivery === 'directory' ? value.directory.path : undefined;

  if (value.delivery === 'file') {
    lines.push(`Exported ${label} ${summaryStats(value, value.file.bytes)} to ${escapeLine(value.file.path)}`);
  } else {
    const { directory } = value;
    lines.push('Exported ' + label + ' · ' + escapeLine(directory.path));
    const mainRel = directory.mainFilePath ? relativeInside(directory.path, directory.mainFilePath) : undefined;
    if (directory.mainFilePath) {
      const main = directory.files.find(file => file.relativePath === mainRel);
      lines.push('Main ' + escapeLine(mainRel ?? directory.mainFilePath) + (main ? ' · ' + formatBytes(main.bytes) : ''));
    }
    const listedFiles = mainRel
      ? directory.files.filter(file => file.relativePath.replaceAll('\\', '/') !== mainRel)
      : directory.files;
    if (listedFiles.length > 0) {
      const paths = listedFiles.slice(0, 8).map(file => escapeLine(file.relativePath));
      if (listedFiles.length > paths.length) paths.push(`+${listedFiles.length - paths.length} more`);
      const prefix = mainRel ? 'Other files' : 'Files';
      const bytes = listedFiles.reduce((total, file) => total + file.bytes, 0);
      lines.push(`${prefix}: ${listedFiles.length} (${paths.join(', ')}) · ${formatBytes(bytes)}`);
    }
  }

  const coverage = value.assetCoverage;
  const assetIndex = value.evidence?.files?.some(f => f.relativePath === 'assets.json')
    ? displayPath(join(value.evidence.directory, 'assets.json'), rootDir) : undefined;
  if (value.assets || coverage) {
    const parts: string[] = [];
    if (coverage) {
      parts.push(coverage.available + '/' + (coverage.available + coverage.unavailable));
      if (coverage.unavailable) parts.push(coverage.unavailable + ' unavailable');
    }
    if (value.assets) {
      const { directory, bytes, fileCount } = value.assets;
      if (fileCount !== coverage?.available) parts.push(fileCount + (fileCount === 1 ? ' file' : ' files'));
      parts.push(displayPath(directory, rootDir), formatBytes(bytes));
    }
    if (coverage?.unavailable && assetIndex) parts.push(assetIndex);
    lines.push('Assets ' + parts.join(' · '));
  }
  if (value.evidence) {
    const count = value.evidence.fileCount;
    lines.push('Evidence ' + count + (count === 1 ? ' file' : ' files') + ' · ' + displayPath(value.evidence.manifestPath, rootDir));
  }
  const notes = value.notes.filter(note => !(coverage?.unavailable && assetIndex
    && (note.code === 'WORD_PREVIEW_EXPORT_FAILED' || note.code === 'OPTIONAL_ASSET_UNAVAILABLE')));
  lines.push(...formatNoteLines(notes, { target, evidence: !!value.evidence }).map(line => escapeLine(line)));
  return lines.join('\n');
}
