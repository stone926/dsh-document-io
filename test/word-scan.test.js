import test from 'node:test';
import assert from 'node:assert/strict';
import {mkdtemp,mkdir,writeFile,readFile,rm} from 'node:fs/promises';
import {join} from 'node:path';
import {tmpdir} from 'node:os';
import {scanWord} from '../dist/word/word-scan.js';
import {decodeWordGraphStore} from '../dist/word/word-graph-store.js';
import {hash,jsonBytes} from '../dist/resource-registry.js';
import {DocumentError} from '../dist/errors.js';
import {fixtureGraphBytes,fixtureWordReader} from './word-fixture-reader.js';

const limits={lineWidth:2000,maxOutputBytes:1024*1024,maxTableRowBytes:64*1024,grid:{}};
const emptyGraph=source=>({schemaVersion:'word-graph',source,objects:[],stories:[],representations:[],issues:[]});

function mount(directory,format,word){
 const stored=new Map(),state={mount:`r_${'0'.repeat(24)}`,format,word,recipe:{}};
 const registry={
  async putBytes(_state,bytes,extension='bin'){const name=`${hash(bytes)}.${extension}`;stored.set(name,Buffer.from(bytes));return name;},
  async putFile(_state,from,filename,sha256,extension){
   const bytes=await readFile(join(from,filename));assert.equal(hash(bytes),sha256);
   const name=`${sha256}.${extension}`;stored.set(name,bytes);return name;
  },
  async storedFile(_state,name){return{file:join(directory,name),sha256:name.slice(0,64)};},
 };
 return{registry,state,reading:{alias:`source.${format}`,format,limits},stored,graph:scan=>decodeWordGraphStore(stored.get(scan.graphArtifact))};
}

async function workspace(t,prefix,name,input){
 const directory=await mkdtemp(join(tmpdir(),prefix)),file=join(directory,name),output=join(directory,'output');
 await writeFile(file,input);await mkdir(output);t.after(()=>rm(directory,{recursive:true,force:true}));
 return{directory,file,output,source:{stat:async()=>({kind:'file',version:'v1'})},
  snapshot:async()=>({file,directory,outputDir:output,hash:hash(input),version:'v1'})};
}

async function binaryFixture(t, alter = () => {}) {
 const input = Buffer.from('original bytes');
 const {directory,file,output,source,snapshot}=await workspace(t,'doc-native-','source.doc',input);
 const calls=[];
 const service={snapshot,config:{maxArtifactBytes:1024*1024,totalTimeoutMs:5000},
  officeFiles:{health:async()=>assert.fail('DOC does not probe an Office provider')},
  wordReader:fixtureWordReader(()=>assert.fail('Binary input cannot go through the XML builder')),
  officeWorker:{request:async(op,args)=>{
   calls.push(op);assert.equal(op,'word_binary');assert.equal(args.source,file);
   assert.equal(args.failure,undefined);
   const graph=emptyGraph({format:'doc',origin:'original-binary',sha256:hash(input),originalSha256:hash(input)});
   const files=[];
   alter(graph,files);
   const data=fixtureGraphBytes(graph);
   await writeFile(join(output,'word-graph.jsonl'),data);
   files.push({path:'word-graph.jsonl',bytes:data.length,sha256:hash(data)});
   await writeFile(join(output,'manifest.json'),jsonBytes({files}));
   return {artifacts:{manifest:'manifest.json'}};
  }}};
 return {service,source,calls,mount:mount(directory,'doc')};
}

test('DOC builds directly from the original snapshot in one worker request', async t=>{
 const f=await binaryFixture(t);
 const scan=await scanWord(f.service,f.mount,{source:f.source,format:'doc'});
 assert.deepEqual(f.calls,['word_binary']);
 assert.deepEqual(scan,{graphArtifact:scan.graphArtifact,origin:'original-binary'});
 assert.match(scan.graphArtifact,/^[0-9a-f]{64}\.jsonl$/);
 const graph=f.mount.graph(scan);
 assert.equal(graph.normalization,undefined);
 assert.equal(graph.source.sha256,graph.source.originalSha256);
});

for (const code of ['DOCUMENT_SOURCE_CHANGED','DOCUMENT_WORKER_PROTOCOL','FS_ACCESS_DENIED','FS_ABORTED','DOCUMENT_ENCRYPTED',
 'DOCUMENT_BACKEND_UNAVAILABLE','DOCUMENT_TIMEOUT','DOCUMENT_TOO_LARGE']) test(`DOC native scan propagates ${code} without retry`,async t=>{
 const failure=new DocumentError(code,'must propagate');
 const f=await binaryFixture(t,()=>{throw failure;});
 await assert.rejects(scanWord(f.service,f.mount,{source:f.source,format:'doc'}),error=>error===failure);
 assert.deepEqual(f.calls,['word_binary']);
 assert.equal(f.mount.stored.size,0);
});

for(const [name,mutate] of [
 ['foreign original',g=>{g.source.originalSha256='e'.repeat(64);}],
 ['foreign snapshot',g=>{g.source.sha256='e'.repeat(64);}],
 ['converted origin',g=>{g.source.origin='normalized';}],
 ['foreign document kind',g=>{g.source.format='docx';}],
 ['dangling reference',g=>{g.stories.push({id:'story1',rootIds:['missing']});}],
 ['missing picture',g=>{g.representations.push({id:'p',artifact:{source:{part:'a'.repeat(64)+'.bin'}}});}],
 ['duplicate graph',(_,files)=>files.push({path:'word-graph.jsonl',bytes:1,sha256:'a'.repeat(64)})],
 ['unbound payload',(_,files)=>files.push({path:'a'.repeat(64)+'.bin',bytes:1,sha256:'a'.repeat(64)})],
]) test(`DOC refuses ${name} before publishing a graph`,async t=>{
 const f=await binaryFixture(t,mutate);
 await assert.rejects(scanWord(f.service,f.mount,{source:f.source,format:'doc'}),{code:'DOCUMENT_WORKER_PROTOCOL'});
 assert.equal(f.mount.stored.size,0);
});

test('native DOC checks the live source version before committing any reading',async t=>{
 const f=await binaryFixture(t);
 f.source.stat=async()=>({kind:'file',version:'v2'});
 await assert.rejects(scanWord(f.service,f.mount,{source:f.source,format:'doc'}),{code:'DOCUMENT_SOURCE_CHANGED'});
});

async function packageFixture(t,graphOf){
 const input=Buffer.from('package bytes'),{directory,file,output,source,snapshot}=await workspace(t,'docx-scan-','source.docx',input);
 const builds=[];
 const service={snapshot,normalize:async()=>assert.fail('A package is not normalized'),officeFiles:{health:async()=>({generation:"fixture"})},config:{maxArtifactBytes:1024*1024,parseTimeoutMs:5000},
  officeWorker:{request:async op=>assert.fail(`A package scan requested ${op}`)},
  wordReader:fixtureWordReader((bytes,request)=>{builds.push(request);return graphOf(bytes);})};
 return{service,source,builds,file,output,input,mount:mount(directory,'docx')};
}

test('a package is built from its snapshot and both of its files are stored by content',async t=>{
 const f=await packageFixture(t,bytes=>emptyGraph({format:'docx',origin:'original',sha256:hash(bytes)}));
 const scan=await scanWord(f.service,f.mount,{source:f.source,format:'docx'});
 assert.deepEqual(f.builds,[{source:f.file,outputDir:f.output,origin:'original',reading:f.mount.reading}]);
 assert.deepEqual(Object.keys(scan),['graphArtifact','origin','metadataKnownLoss','readingArtifact']);
 assert.equal(scan.metadataKnownLoss,false);
 assert.equal(scan.origin,'original');
 assert.deepEqual([...f.mount.stored.keys()].sort(),[scan.graphArtifact,scan.readingArtifact].sort());
 assert.equal(f.mount.graph(scan).source.sha256,hash(f.input));
 assert.equal(JSON.parse(f.mount.stored.get(scan.readingArtifact)).wordReadSummary.sourceHash,hash(f.input));
});

test('a graph of other bytes than the snapshot is refused before anything is stored',async t=>{
 const f=await packageFixture(t,()=>emptyGraph({format:'docx',origin:'original',sha256:'e'.repeat(64)}));
 await assert.rejects(scanWord(f.service,f.mount,{source:f.source,format:'docx'}),{code:'DOCUMENT_WORKER_PROTOCOL'});
 assert.equal(f.mount.stored.size,0);
});

test('a source that changes while it is scanned is reported after the scan',async t=>{
 const f=await packageFixture(t,bytes=>emptyGraph({format:'docx',origin:'original',sha256:hash(bytes)}));
 f.source.stat=async()=>({kind:'file',version:'v2'});
 await assert.rejects(scanWord(f.service,f.mount,{source:f.source,format:'docx'}),{code:'DOCUMENT_SOURCE_CHANGED'});
});
