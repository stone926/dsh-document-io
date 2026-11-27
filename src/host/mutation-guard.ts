import type { Context } from '@deepseek-ai/cordis';
import type { ToolExecution } from '@deepseek-ai/dsh-tools';
import type { FsTarget } from '@deepseek-ai/dsh-fs';
import type {} from '@deepseek-ai/dsh-agent';
import { HostDocumentError } from './errors.js';
import type { ToolArgs } from './request.js';
import { documentFormat, looksLikeDocioPath } from './source.js';

const MUTATIONS = new Set(['write', 'edit', 'str_replace_editor']);
const PREFIX_BYTES = 1024;
const PDF_SIGNATURE = Buffer.from('%PDF-');
const ZIP_SIGNATURES = [
  Buffer.from([0x50, 0x4b, 3, 4]),
  Buffer.from([0x50, 0x4b, 5, 6]),
  Buffer.from([0x50, 0x4b, 7, 8]),
];
const OLE_SIGNATURE = Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);

export type TextChange = 'modified' | 'deleted';

function forbidden(message: string): HostDocumentError {
  return new HostDocumentError('DOCUMENT_TEXT_WRITE_FORBIDDEN', message);
}

function refused(subject: string, change: TextChange): HostDocumentError {
  const other = change === 'deleted' ? '; remove the file by other means if that is intended' : '';
  return forbidden(`${subject} cannot be ${change} with ordinary text tools${other}`);
}

function isBinaryDocumentPrefix(prefix: Buffer): boolean {
  const pdf = prefix.subarray(0, 5).equals(PDF_SIGNATURE);
  const zip = ZIP_SIGNATURES.some(signature => prefix.subarray(0, 4).equals(signature));
  const ole = prefix.subarray(0, 8).equals(OLE_SIGNATURE);
  const mobi = prefix.subarray(60, 68).toString('ascii') === 'BOOKMOBI';
  return pdf || zip || ole || mobi;
}

export async function assertTextMutationAllowed(
  ctx: Context,
  target: FsTarget,
  protectedTargets: Set<string>,
  signal?: AbortSignal,
  change: TextChange = 'modified',
): Promise<void> {
  if (looksLikeDocioPath(target?.displayPath)) {
    throw forbidden(`docio resources are read-only and cannot be ${change} with ordinary text tools`);
  }
  if (protectedTargets.has(target.targetKey) || documentFormat(target.displayPath)) {
    throw refused('Binary documents', change);
  }
  const info = await ctx.fs.stat(target, signal);
  if (!info || info.type !== 'file') {
    return;
  }
  const prefix = Buffer.from(await ctx.fs.readByteRange(target, { offset: 0, length: PREFIX_BYTES }, signal));
  if (isBinaryDocumentPrefix(prefix)) {
    throw refused('Binary document/archive content', change);
  }
}

export async function guardMutation(ctx: Context, exec: ToolExecution, protectedTargets: Set<string>): Promise<void> {
  if (!MUTATIONS.has(exec.name)) {
    return;
  }
  const args = exec.arguments as ToolArgs;
  if (exec.name === 'str_replace_editor' && args.command === 'view') {
    return;
  }
  const path = exec.name === 'str_replace_editor' ? args.path : args.file_path;
  if (typeof path !== 'string') {
    return;
  }
  if (looksLikeDocioPath(path)) {
    throw forbidden('docio resources are read-only and cannot be modified with ordinary text tools');
  }
  if (documentFormat(path)) {
    throw forbidden('Ordinary text tools cannot create or modify PDF, Office or ebook document files');
  }
  const target = await ctx.fs.resolve(path, { cwd: exec.agent?.session.header.cwd, signal: exec.signal });
  await assertTextMutationAllowed(ctx, target, protectedTargets, exec.signal);
}
