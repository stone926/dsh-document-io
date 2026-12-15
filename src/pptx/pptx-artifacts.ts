import { createReadStream } from 'node:fs';
import { mkdtemp, open, rm, rmdir, writeFile } from 'node:fs/promises';
import type { FileHandle } from 'node:fs/promises';
import { join } from 'node:path';
import { pptxFailures } from './pptx-package.js';
import { PPTX_SERIALIZER_VERSION, slideView, viewLines } from './pptx-serializer.js';
import type { PptxItem, PptxPage, PptxSection, PptxStructure } from './pptx-types.js';
import type { DocumentConfig } from '../service-types.js';

const BUFFER_BYTES = 64 * 1024;
const DOCUMENT = 'document.json', VIEW = 'view.txt', INDEX = 'line-index.json', AUDIT = 'compatibility-audit.json';

class PayloadFile {
  private chunks: string[] = [];
  private bufferedBytes = 0;
  private handle?: FileHandle;

  constructor(readonly path: string, private readonly charge: (bytes: number) => void) {}

  add(text: string): Promise<void> | undefined {
    const bytes = Buffer.byteLength(text);
    this.charge(bytes);
    this.chunks.push(text);
    this.bufferedBytes += bytes;
    if (this.bufferedBytes >= BUFFER_BYTES) return this.flush();
  }

  private async flush(): Promise<void> {
    if (!this.chunks.length) return;
    const buffer = this.chunks.join('');
    this.chunks = [];
    this.bufferedBytes = 0;
    this.handle ??= await open(this.path, 'wx', 0o600);
    await this.handle.writeFile(buffer, 'utf8');
  }

  async copy(source: PayloadFile): Promise<void> {
    await source.close();
    await this.flush();
    for await (const chunk of createReadStream(source.path)) await this.handle!.writeFile(chunk);
  }

  async close(): Promise<void> {
    try { await this.flush(); }
    finally {
      const handle = this.handle;
      this.handle = undefined;
      await handle?.close();
    }
  }
}

export class PptxArtifacts {
  readonly names: Record<string, string> = { document: DOCUMENT, view: VIEW, index: INDEX };
  private readonly doc: PayloadFile;
  private readonly view: PayloadFile;
  private readonly index: PayloadFile;
  private readonly tables: PayloadFile;
  private readonly pictures: PayloadFile;
  private readonly pages: Record<string, PptxPage> = {};
  private textCount = 0;
  private tableCount = 0;
  private pictureCount = 0;
  private blockCount = 0;
  private documentBytes = 0;
  private viewBytes = 0;
  private artifactBytes = 0;
  totalLines = 0;
  hasSourceReadings = false;

  private constructor(private readonly outputDir: string, private readonly scratch: string, private readonly config: DocumentConfig) {
    const document = (bytes: number) => {
      this.documentBytes += bytes;
      if (this.documentBytes > config.maxArtifactBytes) pptxFailures.tooLarge('Structured presentation exceeds its artifact byte limit.');
      this.charge(bytes);
    };
    this.doc = new PayloadFile(join(outputDir, DOCUMENT), document);
    this.tables = new PayloadFile(join(scratch, 'tables'), document);
    this.pictures = new PayloadFile(join(scratch, 'pictures'), document);
    this.view = new PayloadFile(join(outputDir, VIEW), bytes => {
      this.viewBytes += bytes;
      if (this.viewBytes > config.maxArtifactBytes) pptxFailures.tooLarge('Complete presentation text view exceeds its byte limit.');
      this.charge(bytes);
    });
    this.index = new PayloadFile(join(outputDir, INDEX), bytes => this.charge(bytes));
  }

  static async open(outputDir: string, config: DocumentConfig): Promise<PptxArtifacts> {
    const scratch = await mkdtemp(join(outputDir, '.pptx-'));
    const artifacts = new PptxArtifacts(outputDir, scratch, config);
    try {
      await artifacts.doc.add('{"schema":"presentation-structure-v1","texts":[');
      await artifacts.index.add('{"serializerVersion":' + JSON.stringify(PPTX_SERIALIZER_VERSION) + ',"blocks":[');
      return artifacts;
    } catch (error) {
      await artifacts.close();
      throw error;
    }
  }

  private charge(bytes: number): void {
    this.artifactBytes += bytes;
    if (this.artifactBytes > this.config.maxArtifactBytes) pptxFailures.tooLarge('Presentation artifacts exceed the total artifact byte budget.');
  }

  reserveEmbedded(bytes: number): boolean {
    if (bytes > this.config.maxArtifactBytes - this.artifactBytes) return false;
    this.charge(bytes);
    return true;
  }

  async append(page: PptxPage, structure: PptxStructure, items: PptxItem[], suppressed: ReadonlySet<string>): Promise<void> {
    this.pages[page.page_no] = page;
    for (const text of structure.texts) {
      const written = this.doc.add((this.textCount++ ? ',' : '') + JSON.stringify(text));
      if (written) await written;
    }
    for (const table of structure.tables) {
      const written = this.tables.add((this.tableCount++ ? ',' : '') + JSON.stringify(table));
      if (written) await written;
    }
    for (const picture of structure.pictures) {
      const written = this.pictures.add((this.pictureCount++ ? ',' : '') + JSON.stringify(picture));
      if (written) await written;
    }
    for (const { text, block } of slideView(page.page_no, items, suppressed)) {
      this.hasSourceReadings ||= !block.generated;
      const startLine = this.totalLines + 1;
      for (const line of viewLines(text, this.config.readMaxLineLength)) {
        this.totalLines++;
        const written = this.view.add(line + '\n');
        if (written) await written;
      }
      const written = this.index.add((this.blockCount++ ? ',' : '') + JSON.stringify({ startLine, endLine: this.totalLines, ...block }));
      if (written) await written;
    }
  }

  async finish(audit?: object, sections?: readonly PptxSection[]): Promise<number> {
    await this.doc.add('],"tables":[');
    if (this.tableCount) await this.doc.copy(this.tables);
    await this.doc.add('],"pictures":[');
    if (this.pictureCount) await this.doc.copy(this.pictures);
    const sectionsJson = sections?.length ? ',"sections":' + JSON.stringify(sections) : '';
    await this.doc.add('],"pages":' + JSON.stringify(this.pages) + sectionsJson + '}');
    await this.index.add('],"totalLines":' + this.totalLines + '}');
    if (audit && Object.keys(audit).length) {
      const text = JSON.stringify(audit);
      this.charge(Buffer.byteLength(text));
      await writeFile(join(this.outputDir, AUDIT), text, { flag: 'wx', mode: 0o600 });
      this.names.compatibilityAudit = AUDIT;
    }
    return this.config.maxArtifactBytes - this.artifactBytes;
  }

  async close(): Promise<void> {
    try {
      const closed = await Promise.allSettled([this.doc.close(), this.view.close(), this.index.close(), this.tables.close(), this.pictures.close()]);
      for (const result of closed) if (result.status === 'rejected') throw result.reason;
    } finally {
      await Promise.all([rm(this.tables.path, { force: true }), rm(this.pictures.path, { force: true })]);
      await rmdir(this.scratch);
    }
  }
}
