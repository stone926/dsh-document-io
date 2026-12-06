import test from 'node:test';
import assert from 'node:assert/strict';
import {mkdtemp, rm} from 'node:fs/promises';
import {join} from 'node:path';
import {tmpdir} from 'node:os';
import {DocumentService} from '../dist/document-service.js';
import {hash, jsonBytes} from '../dist/resource-registry.js';
import {resourceUri} from '../dist/resource-uri.js';

async function legacyMount(t, format) {
  const workspace=await mkdtemp(join(tmpdir(),'docio-office-policy-'));
  const bytes=Buffer.from('synthetic unchanged Office content');
  const source={path:`sample.${format}`,identity:`sample.${format}`,version:'v1',scope:'unit',world:'unit',
    stat:async()=>({kind:'file',version:'v1',size:bytes.length}),open:async function*(){yield bytes;}};
  const worker={request:async op=>{assert.equal(op,'health');return{parseFingerprint:'unit'};},dispose:async()=>{}};
  const service=new DocumentService({}, {workspace, officeWorker: worker});
  t.after(async()=>{await service.close();await rm(workspace,{recursive:true,force:true});});
  const args={source,format}, initial=await service.resources.bind(args), registry=service.resources.registry;
  const recipe={...initial.state.recipe};delete recipe.officeInputPolicy;
  const {scope,...wordSource}=initial.state.source;
  const key=hash(jsonBytes({source:format==='docx'?wordSource:initial.state.source,recipe}));
  let state=await registry.findOrCreate(key,initial.state.source,format,recipe,bytes);
  state=await registry.assignAlias(state,async()=>{});
  return{service,args,state,registry};
}

test('old Word image aliases refresh their mount and preserve the selected page route',async t=>{
  const {service,args,state,registry}=await legacyMount(t,'docx');
  const route='layout/pages/2/image.png',uri=registry.uri(state.mount,route);
  const fresh=await service.resources.bind({...args,resourceUri:uri,intent:'image'});
  assert.notEqual(fresh.state.mount,state.mount);
  assert.equal(fresh.state.recipe.officeInputPolicy,'source-content-1');
  assert.equal(fresh.args.resourceUri,registry.uri(fresh.state.mount,route));
  assert.equal(fresh.state.word?.layout,undefined);
});

test('old Office versions and guarded image exports require a compatible representation',async t=>{
  const word=await legacyMount(t,'docx');
  const version=await word.registry.version(word.state.alias);
  await assert.rejects(word.service.resources.bind({...word.args,resourceUri:resourceUri(word.state.alias,'reading.txt',version)}),{code:'DOCUMENT_RESOURCE_RECIPE_CHANGED'});
  const slides=await legacyMount(t,'pptx');
  await assert.rejects(slides.service.resources.bind({...slides.args,resourceUri:slides.registry.uri(slides.state.mount,'index.txt'),
    expectedResourceMount:slides.state.mount,intent:'image'}),{code:'DOCUMENT_RESOURCE_RECIPE_CHANGED'});
});
