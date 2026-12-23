import { mkdir } from 'node:fs/promises';
import { join } from 'node:path';
import { PDFDocument, StandardFonts } from '@cantoo/pdf-lib';
import { strToU8, zipSync } from 'fflate';
import { Context, Service } from '@deepseek-ai/cordis';
import { LocalAttachmentStore } from '@deepseek-ai/dsh-attachment-local';
import { LocalFileSystem } from '@deepseek-ai/dsh-fs-local';
import { apply as applyObservations } from '@deepseek-ai/dsh-fs-observation-policy';
import { createAssistantMessage, createUserMessage } from '@deepseek-ai/dsh-llm';
import { createScope } from '@deepseek-ai/dsh-scope';
import { SystemPrompt } from '@deepseek-ai/dsh-system-prompt';
import { apply as applyNativeRegistry } from '@deepseek-ai/dsh-tool-registry-native';
import { apply as applyFs, Config as FsConfig } from '@deepseek-ai/dsh-tool-fs';
import { apply as applyEditor } from '@deepseek-ai/dsh-tool-str-replace-editor';
import { ToolRuntime } from '@deepseek-ai/dsh-tools';
import { ToolExecutionPipeline } from '@deepseek-ai/dsh-tools/pipeline';
import { DocumentSchema } from '../dist/index.js';
import { mountAdapters } from '../dist/host/mount.js';
import { WorkspaceServices } from '../dist/workspace-services.js';
import { createSession } from './session-fixture.js';
import { sharedWorkers } from './helpers/worker-pool.js';
import { removeTemporaryWorkspace } from './workspace-temporary.js';

export async function makePdf(pages, { width = 360, height = 200, x = 24, y = 120, size = 16 } = {}) {
  const doc = await PDFDocument.create();
  const font = await doc.embedFont(StandardFonts.Helvetica);
  for (const label of pages) {
    const page = doc.addPage([width, height]);
    page.drawText(label, { x, y, size, font });
  }
  return Buffer.from(await doc.save());
}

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
      + `<p:cSld><p:spTree>${slide.shapeTree ?? `<p:sp><p:txBody><a:p><a:r><a:t>${slide.text}</a:t></a:r></a:p></p:txBody></p:sp>`}</p:spTree></p:cSld></p:sld>`,
    );
  });
  return Buffer.from(zipSync(files));
}

export async function hostHarness(t, { config = {}, attachmentConfig = {}, provider, modalities = ['text', 'image'], subagents, sessionId = 'session-phase1', prefix = 'dsh-host-' } = {}) {
  const directory = await sharedWorkers.workspace(prefix);
  const ctx = new Context();
  const pooled = await sharedWorkers.dependencies(config);
  const service = new WorkspaceServices(config, { ...pooled, getOfficeProvider: () => provider });
  t.after(async () => {
    await ctx.fiber.dispose();
    await service.close();
    await removeTemporaryWorkspace(directory);
  });
  new SystemPrompt(ctx, SystemPrompt.Config({}));
  new ToolRuntime(ctx);
  applyNativeRegistry(ctx);
  const fs = new LocalFileSystem(ctx, LocalFileSystem.Config({ cwd: directory }));
  const attachments = new LocalAttachmentStore(ctx, LocalAttachmentStore.Config({ dshHome: directory, ...attachmentConfig }));
  const llm = new Service(ctx, 'llm');
  llm.resolveModelInfo = async () => ({ inputModalities: modalities });
  if (subagents) {
    const sub = new Service(ctx, 'subagents');
    sub.rootOf = subagents.rootOf;
  }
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
  const owner = ctx.plugin({ name: 'host-fixture-owner', apply(pluginCtx) { mountAdapters(pluginCtx, service, config); } });
  await owner.await();
  const agent = {
    session: { id: sessionId, header: { id: sessionId, cwd: directory }, requestHeader: () => ({ config: { provider: 'test', model: 'vision' } }) },
    options: {},
  };
  agent.ctx = createScope(ctx, agent, { parent: presetKey }).ctx;
  live.push(agent);
  await ctx.serial('agent/created', { agent });
  let id = 0;
  const call = async (name, arguments_) => {
    const batch = await ctx.tools.execute({
      calls: [{ type: 'tool-call', id: `host-${++id}`, name, arguments: JSON.stringify(arguments_) }],
      signal: new AbortController().signal,
      agent,
    });
    return batch.results[0].result;
  };
  // Model-direct ToolRuntime.execute intentionally doesn't accept parent calls.
  const nested = new ToolExecutionPipeline(ctx, { get: name => ctx.tools.get(name, agent) });
  const programCall = async (name, args) => {
    const prepared = await nested.prepare({
      name, arguments: args, agent, callId: `program:ptc:${++id}`, rootCallId: 'program',
      parent: { token: {}, host: undefined }, signal: new AbortController().signal,
    });
    const outcome = prepared.kind === 'dispatch' ? await nested.dispatch(prepared.exec) : prepared;
    return nested.complete(prepared.exec, outcome);
  };
  return { ctx, fs, directory, attachments, agent, call, programCall, service };
}

export async function sessionHostHarness(t, { configOverrides = {}, attachmentConfig = {}, prefix = 'docio-session-', logged = false } = {}) {
  const dir = await sharedWorkers.workspace(prefix);
  const workspace = join(dir, 'workspace');
  const dshHome = join(dir, 'home');
  await mkdir(workspace, { recursive: true });
  await mkdir(dshHome, { recursive: true });

  const ctx = new Context();
  new SystemPrompt(ctx, SystemPrompt.Config({}));
  new ToolRuntime(ctx);
  applyNativeRegistry(ctx);
  new LocalFileSystem(ctx, LocalFileSystem.Config({ cwd: workspace }));
  new LocalAttachmentStore(ctx, LocalAttachmentStore.Config({ dshHome, ...attachmentConfig }));

  const llm = new Service(ctx, 'llm');
  llm.resolveModelInfo = async () => ({ inputModalities: ['text', 'image'] });
  const agents = new Service(ctx, 'agents');
  const agentList = [];
  agents.list = () => agentList;
  const workingDirectory = new Service(ctx, 'workingDirectory');
  workingDirectory.ensure = async agent => agent.session.header.cwd;
  workingDirectory.get = session => session.header.cwd;

  const presetKey = {};
  const preset = createScope(ctx, presetKey);
  applyFs(preset.ctx, FsConfig({}));
  applyObservations(ctx);

  await ctx.fiber.await();
  const config = DocumentSchema(configOverrides);
  const pooled = await sharedWorkers.dependencies(configOverrides);
  const services = new WorkspaceServices(config, pooled);
  await ctx.plugin({ name: 'docio-session-fixture', apply: scope => mountAdapters(scope, services, config) }).await();

  const intercept = new Map();
  if (logged) {
    ctx.on('tools/post-execute', (exec, _result, next) => (
      intercept.has(exec.callId) ? intercept.get(exec.callId) : next()
    ), true);
  }

  t.after(async () => {
    await ctx.fiber.dispose();
    await services.close();
    await removeTemporaryWorkspace(dir);
  });

  let turnCounter = 0;
  const makeAgent = (id, second) => {
    const agent = logged
      ? {
          session: second ?? createSession(id, { cwd: workspace }),
          options: { provider: 'test', model: 'vision' },
        }
      : {
          session: { header: { id, cwd: workspace }, requestHeader: () => ({ config: { provider: 'test', model: 'vision' } }) },
          options: {},
        };
    const parent = logged ? presetKey : (second ?? presetKey);
    agent.ctx = createScope(ctx, agent, { parent }).ctx;
    agentList.push(agent);
    ctx.emit('agent/created', { agent, source: 'startup' });
    return agent;
  };

  const execute = async (agent, name, args) => {
    const batch = await ctx.tools.execute({
      calls: [{ type: 'tool-call', id: `call-${Math.random().toString(36).slice(2)}`, name, arguments: JSON.stringify(args) }],
      agent,
      signal: new AbortController().signal,
    });
    const res = batch.results[0].result;
    const text = res.content?.find(block => block.type === 'text')?.text ?? '';
    return { res, text };
  };

  const callTool = async (agent, name, args, { callId, logged: recordLog = true, parent } = {}) => {
    const id = callId ?? `call-${++turnCounter}-${Math.random().toString(36).slice(2, 7)}`;
    const turn = ++turnCounter;
    const step = 1;
    const call = { type: 'tool-call', id, name, arguments: JSON.stringify(args) };
    if (recordLog) {
      agent.session.append('turn/start', { turn });
      agent.session.append('user/message', createUserMessage({ source: { kind: 'user' }, content: [{ type: 'text', text: `turn ${turn}` }] }), { surfaceOp: 'append' });
      agent.session.append('step/start', { turn, step });
      agent.session.append('assistant/message', {
        turn,
        step,
        stream: [],
        message: createAssistantMessage({ source: { provider: 'test', model: 'vision' }, content: [call] }),
      }, { surfaceOp: 'append' });
    }
    const batch = await ctx.tools.execute({
      agent,
      calls: [call],
      signal: AbortSignal.timeout(30000),
      ...(recordLog ? { log: { turn, step } } : {}),
      ...(parent ? { parent } : {}),
    });
    if (recordLog) {
      agent.session.append('step/end', { turn, step });
      agent.session.append('turn/end', { turn, reason: { kind: 'completed' } });
    }
    const res = batch.results[0].result;
    const text = (res.content ?? []).filter(b => b.type === 'text').map(b => b.text).join('\n');
    return { res, text, callId: id };
  };

  return { ctx, workspace, makeAgent, execute, callTool, intercept };
}
