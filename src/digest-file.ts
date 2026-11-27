import { createHash } from 'node:crypto';
import { closeSync, openSync, rmSync, writeSync } from 'node:fs';

export class DigestFile {
  private readonly handle: number;
  private readonly digest = createHash('sha256');
  private pending: Buffer[] = [];
  private pendingBytes = 0;
  private bytes = 0;

  constructor(file: string, private readonly maxBytes: number, private readonly tooLarge: () => never) {
    this.handle = openSync(file, 'wx', 0o600);
  }

  write(value: string | Buffer): void {
    const data = typeof value === 'string' ? Buffer.from(value) : value;
    this.bytes += data.length;
    if (this.bytes > this.maxBytes) this.tooLarge();
    this.digest.update(data);
    this.pending.push(data);
    this.pendingBytes += data.length;
    if (this.pendingBytes >= 1 << 20) this.flush();
  }

  private flush(): void {
    const data = this.pending.length === 1 ? this.pending[0]! : Buffer.concat(this.pending, this.pendingBytes);
    this.pending = [];
    this.pendingBytes = 0;
    for (let offset = 0; offset < data.length;) offset += writeSync(this.handle, data, offset, data.length - offset);
  }

  finish(): { bytes: number; sha256: string } {
    this.flush();
    return { bytes: this.bytes, sha256: this.digest.digest('hex') };
  }

  close(): void {
    closeSync(this.handle);
  }
}

export function writeDigestFile(file: string, maxBytes: number, tooLarge: () => never, write: (output: DigestFile) => void): { bytes: number; sha256: string } {
  const output = new DigestFile(file, maxBytes, tooLarge);
  let complete = false;
  try {
    write(output);
    const result = output.finish();
    complete = true;
    return result;
  } finally {
    output.close();
    if (!complete) rmSync(file, { force: true });
  }
}
