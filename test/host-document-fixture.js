import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { strToU8, zipSync } from 'fflate';
import { Context, Service } from '@deepseek-ai/cordis';
import { LocalAttachmentStore } from '@deepseek-ai/dsh-attachment-local';
import { LocalFileSystem } from '@deepseek-ai/dsh-fs-local';
import { apply as applyObservations } from '@deepseek-ai/dsh-fs-observation-policy';
import { createScope } from '@deepseek-ai/dsh-scope';
import { SystemPrompt } from '@deepseek-ai/dsh-system-prompt';
import { apply as applyNativeRegistry } from '@deepseek-ai/dsh-tool-registry-native';
import { apply as applyFs, Config as FsConfig } from '@deepseek-ai/dsh-tool-fs';
import { apply as applyEditor } from '@deepseek-ai/dsh-tool-str-replace-editor';
import { ToolRuntime } from '@deepseek-ai/dsh-tools';
import { mountAdapters } from '../dist/host/mount.js';
import { WorkspaceServices } from '../dist/workspace-services.js';

export function makeXlsx({ cachedB1 = '10', hiddenSheet = false } = {}) {
  const sheets = [
    '<sheet name="Sheet1" sheetId="1" r:id="rId1"/>',
    ...(hiddenSheet ? ['<sheet name="Hidden" sheetId="2" state="hidden" r:id="rId2"/>'] : ['<sheet name="Sheet2" sheetId="2" r:id="rId2"/>']),
  ].join('');
  return Buffer.from(zipSync({
    '[Content_Types].xml': strToU8(
      '<?xml version="1.0" encoding="UTF-8"?>'
      + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Default Extension="xml" ContentType="application/xml"/>'
      + '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
      + '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
      + '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
      + '</Types>',
    ),
    '_rels/.rels': strToU8(
      '<?xml version="1.0" encoding="UTF-8"?>'
      + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
      + '</Relationships>',
    ),
    'xl/workbook.xml': strToU8(
      '<?xml version="1.0" encoding="UTF-8"?>'
      + '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
      + `<sheets>${sheets}</sheets></workbook>`,
    ),
    'xl/_rels/workbook.xml.rels': strToU8(
      '<?xml version="1.0" encoding="UTF-8"?>'
      + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
      + '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>'
      + '</Relationships>',
    ),
    'xl/worksheets/sheet1.xml': strToU8(
      '<?xml version="1.0" encoding="UTF-8"?>'
      + '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'
      + `<row r="1"><c r="A1"><v>5</v></c><c r="B1"><f>A1*4</f><v>${cachedB1}</v></c></row>`
      + '</sheetData></worksheet>',
    ),
    'xl/worksheets/sheet2.xml': strToU8(
      '<?xml version="1.0" encoding="UTF-8"?>'
      + '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'
      + '<row r="1" hidden="1"><c r="A1"><v>99</v></c></row>'
      + '</sheetData></worksheet>',
    ),
  }));
}

export function makePptx(slides) {
  const files = {
    '[Content_Types].xml': strToU8(
      '<?xml version="1.0" encoding="UTF-8"?>'
      + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Default Extension="xml" ContentType="application/xml"/>'
      + '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>'
      + slides.map((_, i) => `<Override PartName="/ppt/slides/slide${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`).join('')
      + '</Types>',
    ),
    '_rels/.rels': strToU8(
      '<?xml version="1.0" encoding="UTF-8"?>'
      + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>'
      + '</Relationships>',
    ),
    'ppt/presentation.xml': strToU8(
      '<?xml version="1.0" encoding="UTF-8"?>'
      + '<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
      + '<p:sldIdLst>'
      + slides.map((_, i) => `<p:sldId id="${256 + i}" r:id="rId${i + 1}"/>`).join('')
      + '</p:sldIdLst></p:presentation>',
    ),
    'ppt/_rels/presentation.xml.rels': strToU8(
      '<?xml version="1.0" encoding="UTF-8"?>'
      + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + slides.map((_, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${i + 1}.xml"/>`).join('')
      + '</Relationships>',
    ),
  };
  slides.forEach((slide, i) => {
    const show = slide.hidden ? ' show="0"' : '';
    files[`ppt/slides/slide${i + 1}.xml`] = strToU8(
      '<?xml version="1.0" encoding="UTF-8"?>'
      + `<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"${show}>`
      + `<p:cSld><p:spTree><p:sp><p:txBody><a:p><a:r><a:t>${slide.text}</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>`,
    );
  });
  return Buffer.from(zipSync(files));
}

export async function hostHarness(t, { config = {}, provider } = {}) {
  const directory = await mkdtemp(join(tmpdir(), 'dsh-phase1-host-'));
  const ctx = new Context();
  const service = new WorkspaceServices(config, { getOfficeProvider: () => provider });
  t.after(async () => {
    await ctx.fiber.dispose();
    await service.close();
    await rm(directory, { recursive: true, force: true });
  });
  new SystemPrompt(ctx, SystemPrompt.Config({}));
  new ToolRuntime(ctx);
  applyNativeRegistry(ctx);
  new LocalFileSystem(ctx, LocalFileSystem.Config({ cwd: directory }));
  const attachments = new LocalAttachmentStore(ctx, LocalAttachmentStore.Config({ dshHome: directory }));
  const llm = new Service(ctx, 'llm');
  llm.resolveModelInfo = async () => ({ inputModalities: ['text', 'image'] });
  const agents = new Service(ctx, 'agents');
  const live = [];
  agents.list = () => [...live];
  const presetKey = {};
  const workingDirectory = new Service(ctx, 'workingDirectory');
  workingDirectory.ensure = async agent => agent.session.header.cwd;
  workingDirectory.get = session => session.header.cwd;
  const preset = createScope(ctx, presetKey);
  preset.ctx.inject(['workingDirectory'], toolCtx => {
    applyFs(toolCtx, FsConfig({}));
    applyEditor(toolCtx, {});
  });
  applyObservations(ctx);
  await ctx.fiber.await();
  const owner = ctx.plugin({ name: 'phase1-host-owner', apply(pluginCtx) { mountAdapters(pluginCtx, service, config); } });
  await owner.await();
  const agent = {
    session: { header: { id: 'session-phase1', cwd: directory }, requestHeader: () => ({ config: { provider: 'test', model: 'vision' } }) },
    options: {},
  };
  agent.ctx = createScope(ctx, agent, { parent: presetKey }).ctx;
  live.push(agent);
  await ctx.serial('agent/created', { agent });
  let id = 0;
  const call = async (name, arguments_) => {
    const batch = await ctx.tools.execute({
      calls: [{ type: 'tool-call', id: `p1-${++id}`, name, arguments: JSON.stringify(arguments_) }],
      signal: new AbortController().signal,
      agent,
    });
    return batch.results[0].result;
  };
  return { ctx, directory, attachments, agent, call, service };
}
