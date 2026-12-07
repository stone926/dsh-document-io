import { createHash } from 'node:crypto';
import { dirname, posix, relative, sep } from 'node:path';
import { imageExtension, type ImageMediaType } from '../image-delivery.js';
import type { ExportFile } from '../resource-types.js';
import { checkedExportBytes } from '../export-options.js';
import type { ExportAssetRecord, ExportAssetsManifest } from './types.js';

function sha256Hex(data: Buffer): string {
  return createHash('sha256').update(data).digest('hex');
}

export function normalizeLinkPrefix(prefix: string | undefined): string {
  if (!prefix) return '';
  const cleaned = prefix.replaceAll('\\', '/').replace(/\/+$/g, '');
  if (!cleaned || cleaned === '.') return '';
  return cleaned;
}

export function joinAssetLink(prefix: string | undefined, relativeName: string): string {
  const cleanPrefix = normalizeLinkPrefix(prefix);
  const cleanName = relativeName.replace(/^\/+/, '');
  return cleanPrefix ? `${cleanPrefix}/${cleanName}` : cleanName;
}

export function computeAssetLinkPrefix(mainFileAbsPath: string, assetsDirAbsPath: string): string {
  const rel = relative(dirname(mainFileAbsPath), assetsDirAbsPath).split(sep).join('/');
  return normalizeLinkPrefix(rel);
}

export function joinPosixAssetPath(baseDir: string, relativeName: string): string {
  return posix.normalize(joinAssetLink(baseDir, relativeName));
}

export class ExportAssetCollector {
  private readonly files: ExportFile[] = [];
  private readonly records: ExportAssetRecord[] = [];
  private readonly byDigest = new Map<string, { name: string; bytes: number; mediaType: string }>();
  private nextIndex = 1;
  private totalBytes = 0;

  constructor(
    private readonly maxBytes: number,
    private readonly linkPrefix: string = 'assets',
  ) {}

  addBinary(
    data: Buffer,
    mediaType: ImageMediaType | string,
    meta: {
      sourceUri?: string;
      sourceRoute?: string;
      label?: string;
      evidenceKind?: string;
      preferredName?: string;
    } = {},
  ): { relativeName: string; linkPath: string; digest: string } {
    const digest = sha256Hex(data);
    const existing = this.byDigest.get(digest);
    if (existing) {
      this.records.push({
        status: 'available',
        relativePath: existing.name,
        mediaType: existing.mediaType,
        bytes: existing.bytes,
        sha256: digest,
        ...(meta.sourceUri ? { sourceUri: meta.sourceUri } : {}),
        ...(meta.sourceRoute ? { sourceRoute: meta.sourceRoute } : {}),
        ...(meta.label ? { label: meta.label } : {}),
        ...(meta.evidenceKind ? { evidenceKind: meta.evidenceKind } : {}),
      });
      return {
        relativeName: existing.name,
        linkPath: joinAssetLink(this.linkPrefix, existing.name),
        digest,
      };
    }
    const ext = mediaType.startsWith('image/')
      ? imageExtension(mediaType as ImageMediaType)
      : 'bin';
    const relativeName = meta.preferredName ?? `image-${String(this.nextIndex++).padStart(3, '0')}.${ext}`;
    this.totalBytes = checkedExportBytes(this.totalBytes + data.length, this.maxBytes);
    this.files.push({ name: relativeName, data, encoding: 'binary' });
    this.byDigest.set(digest, { name: relativeName, bytes: data.length, mediaType });
    this.records.push({
      status: 'available',
      relativePath: relativeName,
      mediaType,
      bytes: data.length,
      sha256: digest,
      ...(meta.sourceUri ? { sourceUri: meta.sourceUri } : {}),
      ...(meta.sourceRoute ? { sourceRoute: meta.sourceRoute } : {}),
      ...(meta.label ? { label: meta.label } : {}),
      ...(meta.evidenceKind ? { evidenceKind: meta.evidenceKind } : {}),
    });
    return {
      relativeName,
      linkPath: joinAssetLink(this.linkPrefix, relativeName),
      digest,
    };
  }

  addUnavailable(meta: {
    sourceUri?: string;
    sourceRoute?: string;
    label?: string;
    reason?: string;
    message?: string;
  }): void {
    this.records.push({
      status: 'unavailable',
      relativePath: null,
      ...(meta.sourceUri ? { sourceUri: meta.sourceUri } : {}),
      ...(meta.sourceRoute ? { sourceRoute: meta.sourceRoute } : {}),
      ...(meta.label ? { label: meta.label } : {}),
      ...(meta.reason ? { reason: meta.reason } : {}),
      ...(meta.message ? { message: meta.message } : {}),
    });
  }

  getFiles(): ExportFile[] {
    return this.files;
  }

  getRecords(): ExportAssetRecord[] {
    return this.records;
  }

  getBytes(): number {
    return this.totalBytes;
  }
}

export function buildAssetsManifest(records: readonly ExportAssetRecord[]): ExportAssetsManifest {
  return {
    schemaVersion: 6,
    items: [...records],
  };
}
