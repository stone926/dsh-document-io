import test from 'node:test';
import assert from 'node:assert/strict';
import {mkdtemp, rm} from 'node:fs/promises';
import {join, resolve, relative} from 'node:path';
import {tmpdir} from 'node:os';
import {DocumentService} from '../dist/document-service.js';
import {hash, parseResourceUri} from '../dist/resource-registry.js';
import {planWindow} from '../dist/presentation/window.js';
import {renderText} from '../dist/presentation/text.js';
import {fixtureWordReader} from './word-fixture-reader.js';

function graph() {
  return {schemaVersion:'word-graph-v1',stories:[{id:'body',kind:'body',route:'body',rootIds:[]}],objects:[],representations:[],issues:[],coverage:{}};
}
function object(g,id,kind,parent,attributes={},route=`body/${kind}s/${g.objects.length+1}`) {
  const o={sourceId:id,kind,storyId:'body',parentId:parent,route,locator:{kind:'ooxml',part:'word/document.xml',nodePath:[0,g.objects.length]},childIds:[],attributes,representationIds:[],issueIds:[]};
  g.objects.push(o);
  if(parent)g.objects.find(x=>x.sourceId===parent).childIds.push(id);else g.stories[0].rootIds.push(id);
  return o;
}
function text(g,id,parent,value) {
  const o=object(g,id,'text',parent,{text:value,disposition:'represented'});
  const r={id:`rep-${id}`,sourceId:id,kind:'text',status:'ready',admission:'accepted',text:value};
  o.representationIds.push(r.id);g.representations.push(r);return o;
}
function plain(value) {
  const g=graph();object(g,'p','paragraph',null,{},'body/paragraphs/1');text(g,'t','p',value);return g;
}
function sourceFactory(name='fixture.docx') {
  let revision='1',body='old first\nold second';
  return {set(v,b){revision=v;body=b;},source(){return {path:name,identity:'stable-source',world:'unit',scope:'test',version:revision,size:Buffer.byteLength(body),stat:async()=>({kind:'file',version:revision,size:Buffer.byteLength(body)}),open:async function*(){yield Buffer.from(body)}}}};
}
async function setup(t,makeGraph=plain,config={}) {
  const workspace=await mkdtemp(join(tmpdir(),'word-review-regression-'));
  const calls=[];
  const worker={async request(op){calls.push(op);if(op==='health')return{parseFingerprint:'word-review'};
    assert.fail(`Unexpected worker operation ${op}`);
  },async dispose(){}};
  const wordReader=fixtureWordReader(input=>{const g=makeGraph(input.toString());g.source={...(g.source??{}),sha256:hash(input)};return g;},{calls});
  const service=new DocumentService(config, {workspace,officeWorker:worker,wordReader});
  t.after(async()=>{await service.close();const rel=relative(resolve(tmpdir()),resolve(workspace));assert.ok(rel && !rel.startsWith('..'));await rm(workspace,{recursive:true,force:true});});
  return {service,calls,wordReader};
}

test('a late stale bind cannot replace the new version alias or invalidate its URI',async t=>{
  const {service}=await setup(t),f=sourceFactory();
  let release,arrived;const gate=new Promise(r=>release=r),enter=new Promise(r=>arrived=r);
  const original=service.resources.registry.findOrCreate.bind(service.resources.registry);let first=true;
  service.resources.registry.findOrCreate=async(...args)=>{if(first){first=false;arrived();await gate;}return original(...args)};
  const stale=service.readResource({source:f.source(),format:'docx',limit:1}).catch(e=>e);
  await enter;f.set('2','new first\nnew second');const input=f.source();
  const current=await service.readResource({source:input,format:'docx',limit:1});release();
  assert.equal((await stale).code,'DOCUMENT_SOURCE_CHANGED');
  const next=await service.readResource({source:input,format:'docx',resourceUri:current.resourceUri,offset:2,limit:1});
  assert.equal(next.resourceUri,current.resourceUri);
  assert.equal(next.lines[0].text,'new second');
});

test('cancellation before the alias commit preserves the previous public pointer',async t=>{
  const {service}=await setup(t),f=sourceFactory();
  const old=await service.readResource({source:f.source(),format:'docx'});
  const before=await service.resources.registry.load(parseResourceUri(old.resourceUri).mount);
  f.set('2','new content');const controller=new AbortController();
  const locked=service.resources.registry.locked.bind(service.resources.registry);let fired=false;
  service.resources.registry.locked=async(...args)=>{const result=await locked(...args);if(!fired && result?.source?.sourceHash!==before.source.sourceHash && result?.alias){fired=true;controller.abort();}return result;};
  await assert.rejects(service.readResource({source:f.source(),format:'docx',signal:controller.signal}));
  assert.ok(fired);const after=await service.resources.registry.load(parseResourceUri(old.resourceUri).mount);
  assert.equal(after.mount,before.mount);
});

test('table previews retain complete reference tokens and can be followed',async t=>{
  const g=graph();object(g,'table','table',null,{},'body/tables/1');
  for(let i=1;i<=2;i++){object(g,`cell${i}`,'cell','table',{row:1,column:i,rowSpan:1,columnSpan:1},`body/tables/1/cells/${i}`);text(g,`t${i}`,`cell${i}`,i===1?'x'.repeat(2100):'B');}
  const {service}=await setup(t,()=>g),f=sourceFactory('long-filename-contract.docx'),input=f.source();
  const read=await service.readResource({source:input,format:'docx'});
  const reference=read.references.find(r=>r.label==='Full rich cell');assert.ok(reference);
  assert.ok(read.lines.some(line=>line.text.includes('meta/objects/body/tables/1/cells/1/record.json]')), 'a relative recovery path remains complete on one line');
  const full=await service.readResource({source:input,format:'docx',resourceUri:reference.uri});
  assert.equal(JSON.parse(full.lines.map(l=>l.text).join('\n')).reading.join(''),'x'.repeat(2100));
  const out=await service.exportResource({source:input,format:'docx',exportFormat:'text'});
  assert.deepEqual(out.mainFiles.find(f=>f.name===out.main).data.toString().match(/x{2,}/g),['x'.repeat(2100)]);
});

test('selected export omits outside source text from inventory and sidecars',async t=>{
  const g=graph();object(g,'public','paragraph',null,{},'body/paragraphs/1');text(g,'publicText','public','PUBLIC');
  const p=object(g,'private','paragraph',null,{},'body/paragraphs/2');text(g,'privateText','private','SECRET_TEXT');p.attributes.sourceXmlKind='reserialized-fragment';
  g.issues=[{id:'i',sourceId:'private',code:'MATH_SOURCE_UNSUPPORTED',message:'unsupported',details:{profile:{sourceText:'SECRET_FORMULA'}}}];p.issueIds=['i'];
  g.inventory={branches:[{locator:{part:'word/document.xml',nodePath:[0,1]},alternatives:[{text:'SECRET_BRANCH'}]}]};
  const {service,calls,wordReader}=await setup(t,()=>g),input=sourceFactory().source();const bound=await service.resources.bind({source:input,format:'docx'});
  wordReader.sourceXml=async(_stored,targets)=>{calls.push('word_source_xml');return targets.map(()=>'<w:t>SECRET_SOURCE</w:t>');};
  const resourceUri=service.resources.registry.uri(bound.state.mount,'meta/objects/body/paragraphs/1/record.json');
  const exported=await service.exportResource({source:input,format:'docx',resourceUri,exportFormat:'json',includeEvidence:true});
  const allFiles=[...exported.mainFiles,...exported.evidenceFiles];
  assert.equal(allFiles.map(f=>f.data.toString()).join('\n').includes('SECRET_'),false);
  assert.ok(!calls.includes('word_source_xml'),'XML of objects outside the selection is not read');
  const raw=JSON.parse(exported.mainFiles.find(f=>f.name===exported.main).data.toString());assert.equal(raw.schemaVersion,'word-object-v1');assert.deepEqual(raw.reading,['PUBLIC']);
});

test('one admitted latex resource export cannot copy other objects issue source text',async t=>{
  const g=graph();object(g,'p','paragraph',null,{},'body/paragraphs/1');
  const e=object(g,'publicEquation','equation','p',{},'body/equations/1');e.representationIds=['latex'];
  g.representations=[{id:'latex',sourceId:e.sourceId,kind:'latex',role:'reading',status:'ready',admission:'accepted',text:'x'}];
  const hidden=object(g,'privateEquation','equation','p',{},'body/equations/2');hidden.issueIds=['i'];
  g.issues=[{id:'i',sourceId:hidden.sourceId,code:'MATH_SOURCE_UNSUPPORTED',message:'unsupported',details:{profile:{sourceText:'SECRET_FORMULA'}}}];
  const {service}=await setup(t,()=>g),input=sourceFactory().source();const bound=await service.resources.bind({source:input,format:'docx'});
  const resourceUri=service.resources.registry.uri(bound.state.mount,'equations/1/latex.txt');
  const exported=await service.exportResource({source:input,format:'docx',resourceUri,exportFormat:'text',includeEvidence:true});
  assert.equal([...exported.mainFiles,...exported.evidenceFiles].map(f=>f.data.toString()).join('\n').includes('SECRET_FORMULA'),false);
});

test('first source graph publication preserves pre-existing layout text projection pointers',async t=>{
  const {service}=await setup(t),input=sourceFactory().source();const bound=await service.resources.bind({source:input,format:'docx'});
  await service.resources.registry.locked(bound.state.mount,current=>{current.word={generation:'review',projections:{'meta/layout/pages/1/native.txt':'existing-published-layout-text'}};});
  await service.readResource({source:input,format:'docx'});
  const state=await service.resources.registry.load(bound.state.mount);
  assert.equal(state.word.projections['meta/layout/pages/1/native.txt'],'existing-published-layout-text');
});

test('byte planning preserves Word links in retained text and binds continuation to the source revision',async t=>{
  const g=graph();object(g,'table','table',null,{},'body/tables/1');
  for(let i=1;i<=2;i++){object(g,`header${i}`,'cell','table',{row:1,column:i,rowSpan:1,columnSpan:1},`body/tables/1/cells/h${i}`);text(g,`h${i}`,`header${i}`,`Header ${i}`);}
  for(let i=1;i<=2;i++){object(g,`cell${i}`,'cell','table',{row:2,column:i,rowSpan:1,columnSpan:1},`body/tables/1/cells/${i}`);text(g,`t${i}`,`cell${i}`,i===1?'x'.repeat(2100):'B');}
  object(g, 'p', 'paragraph', null, {}, 'body/paragraphs/1');
  text(g, 'tail', 'p', Array.from({ length: 30 }, (_, i) => `Line ${i}: ${'z'.repeat(400)}`).join('\n'));
  const { service } = await setup(t, () => g);
  const source = sourceFactory('long-filename-contract.docx');
  const args = { source: source.source(), format: 'docx' };
  const candidate = await service.readResource(args);
  assert.equal(candidate.lines.length, candidate.totalLines);
  const richCell = candidate.references.find(reference => reference.label === 'Full rich cell');
  const throughMarker = candidate.lines.findIndex(line => line.text.includes('meta/objects/body/tables/1/cells/1/record.json]')) + 1;
  assert.ok(richCell); assert.ok(throughMarker > 0);
  const options = { targetBytes: 16384, maxBytes: 51200 };
  const opening = planWindow(candidate, { ...options, explicitLimit: throughMarker });
  const maxBytes = Buffer.byteLength(renderText(opening)) + 100;
  const value = planWindow(candidate, { ...options, explicitLimit: candidate.totalLines, maxBytes });
  assert.equal(value.window.stop, 'cap');
  assert.ok(value.lines.some(line => line.text.includes('meta/objects/body/tables/1/cells/1/record.json]')));
  assert.ok(Buffer.byteLength(renderText(value)) <= maxBytes);
  assert.equal(value.window.next.file_path, candidate.resourceUri);

  source.set('2', 'changed source');
  const next = value.window.next;
  const archived = await service.readResource({
    ...args, source: source.source(), resourceUri: next.file_path, offset: Number.parseInt(next.lines, 10), limit: 1,
  });
  assert.equal(archived.resourceUri, candidate.resourceUri);
  assert.deepEqual(archived.lines, candidate.lines.slice(Number.parseInt(next.lines, 10) - 1, Number.parseInt(next.lines, 10)));
});

test('matching candidate and presentation byte caps preserve continuation when the envelope adds bytes', async t => {
  const name = '字'.repeat(120) + '.docx';
  const maxBytes = 8000;
  const { service } = await setup(t, () => plain(Array.from({ length: 40 }, (_, i) => `${i} ${'字'.repeat(200)}`).join('\n')),
    { maxOutputBytes: maxBytes });
  const args = { source: sourceFactory(name).source(), format: 'docx', limit: 40 };
  const candidate = await service.readResource(args);
  const value = planWindow(candidate, { explicitLimit: args.limit, targetBytes: 16384, maxBytes });
  assert.equal(value.window.stop, 'cap');
  assert.ok(value.lines.length < candidate.lines.length);
  const next = value.window.next;
  const following = await service.readResource({ ...args, resourceUri: next.file_path, offset: Number.parseInt(next.lines, 10) });
  assert.equal(following.lines[0].number, value.lines.at(-1).number + 1);
  assert.ok(Buffer.byteLength(renderText(value)) <= maxBytes);
});

async function envelopeSetup(t,pictures,config={}) {
  const preview=Buffer.from('envelope regression preview pixels');
  const makeGraph=()=>{
    const g=graph();object(g,'p','paragraph',null,{},'body/paragraphs/1');text(g,'t','p','BODY LINE SURVIVES');
    for(let i=1;i<=pictures;i++){
      const picture=object(g,`pic${i}`,'picture','p',{},`body/figures/${i}`);
      const id=`preview${i}`;picture.representationIds.push(id);
      g.representations.push({id,sourceId:picture.sourceId,kind:'static-image',role:'preview',status:'ready',admission:'accepted',
        artifact:{source:{part:'word/media/image1.png',backend:'sharp'},sourceBytes:preview.length,sourceSha256:hash(preview),width:20,height:10}});
    }
    return g;
  };
  const workspace=await mkdtemp(join(tmpdir(),'word-envelope-regression-'));
  const worker={async request(op){
    if(op==='health')return{parseFingerprint:'word-envelope'};
    assert.fail(`Unexpected worker operation ${op}`);
  },async dispose(){}};
  const wordReader=fixtureWordReader(input=>{const g=makeGraph();g.source={...(g.source??{}),sha256:hash(input)};return g;});
  const service=new DocumentService(config,{workspace,officeWorker:worker,wordReader});
  t.after(async()=>{await service.close();const rel=relative(resolve(tmpdir()),resolve(workspace));assert.ok(rel&&!rel.startsWith('..'));await rm(workspace,{recursive:true,force:true});});
  return{service};
}

test('Word candidates keep every marker and its reference even under a long Unicode alias', async t => {
  const { service } = await envelopeSetup(t, 40);
  const source = sourceFactory('字'.repeat(120) + '.docx').source();
  const result = await service.readResource({ source, format: 'docx' });
  const body = result.lines.map(line => line.text).join('\n');
  assert.ok(body.includes('BODY LINE SURVIVES'));
  for (let i = 1; i <= 40; i++) assert.ok(body.includes(`[image figures/${i}/image.png]`));
  const previews = result.references.filter(reference => reference.kind === 'image');
  assert.equal(previews.length, 40);
  assert.equal(result.references.filter(reference => !reference.scope).length, 80);
  assert.ok(previews.every((reference, i) => reference.uri.endsWith(`/figures/${i + 1}/image.png`)));
});

test('Word candidate returns an oversized first line for the planner to truncate', async t => {
  const { service } = await setup(t, () => plain('Source line of 100 characters ' + 'x'.repeat(70)), { maxOutputBytes: 8 });
  const candidate = await service.readResource({ source: sourceFactory().source(), format: 'docx' });
  assert.equal(candidate.lines.length, 1);
  assert.equal(candidate.lines[0].number, 1);
  assert.ok(Buffer.byteLength(candidate.lines[0].text) > 8);
});
