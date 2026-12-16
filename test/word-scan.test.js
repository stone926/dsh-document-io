import test from 'node:test';
import assert from 'node:assert/strict';
import {mkdtemp,mkdir,writeFile,readFile,rm} from 'node:fs/promises';
import {join} from 'node:path';
import {tmpdir} from 'node:os';
import {scanWord} from '../dist/word/word-scan.js';
import {decodeWordGraphStore} from '../dist/word/word-graph-store.js';
import {hash,jsonBytes} from '../dist/resource-registry.js';
import {DocumentError} from '../dist/errors.js';
import {binaryGraphBytes,fixtureWordReader} from './word-fixture-reader.js';

const limits={lineWidth:2000,maxOutputBytes:1024*1024,maxTableRowBytes:64*1024,grid:{}};
const legacyArtifact=`${'a'.repeat(64)}.json`;
const emptyGraph=source=>({schemaVersion:'word-graph-v1',source,objects:[],stories:[],representations:[],issues:[]});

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

async function binaryFixture(t,error){
 const input=Buffer.from('test-owned original bytes'),{directory,file,output,source,snapshot}=await workspace(t,'doc-binary-fallback-','source.doc',input);
 const calls=[];
 const service={snapshot,normalize:async()=>{throw error;},officeFiles:{health:async()=>({generation:"fixture"})},config:{maxArtifactBytes:1024*1024,parseTimeoutMs:5000},
  wordReader:fixtureWordReader(()=>assert.fail('The Word reader does not build a binary reading')),
  officeWorker:{request:async(op,args)=>{
   calls.push({op,args});assert.equal(op,'word_binary');assert.equal(args.source,file);
   const data=binaryGraphBytes({...emptyGraph({format:'doc',origin:'original-binary',sha256:hash(input),originalSha256:hash(input)}),coverage:{sourceCoverage:'partial'}});
   await writeFile(join(output,'word-graph.json'),data);
   await writeFile(join(output,'manifest.json'),jsonBytes({schemaVersion:'word-manifest-v1',files:[{path:'word-graph.json',bytes:data.length,sha256:hash(data)}]}));
   return{artifacts:{manifest:'manifest.json'}};
  }}};
 return{service,source,calls,mount:mount(directory,'doc',{legacyArtifact})};
}

test('DOC importer refusal recovers original text through a source-bound static worker operation',async t=>{
 const failure=new DocumentError('DOCUMENT_UNSUPPORTED_FORMAT','Unsupported control',{stage:'inspect',reason:'active-or-embedded-content'});
 const f=await binaryFixture(t,failure),scan=await scanWord(f.service,f.mount,{source:f.source,format:'doc'}),graph=f.mount.graph(scan);
 assert.equal(f.calls.length,1);assert.equal(f.calls[0].args.failure.code,failure.code);
 assert.deepEqual(scan,{graphArtifact:scan.graphArtifact,origin:'original-binary'});
 assert.match(scan.graphArtifact,/^[0-9a-f]{64}\.jsonl$/);
 assert.equal(graph.normalization.execution,'blocked-or-failed');
 assert.equal(graph.normalization.fallback,'original-binary-static');
 assert.equal(graph.normalization.failure.message,'Unsupported control');
 assert.equal(graph.source.sha256,graph.source.originalSha256);
});

test('a binary reading left by a retryable conversion failure is marked for another attempt',async t=>{
 const f=await binaryFixture(t,new DocumentError('DOCUMENT_TIMEOUT','Conversion timed out'));
 const scan=await scanWord(f.service,f.mount,{source:f.source,format:'doc'});
 assert.equal(scan.retryNormalization,true);
 assert.equal(f.mount.graph(scan).normalization.failure.retryable,true);
});

for(const code of ['DOCUMENT_SOURCE_CHANGED','DOCUMENT_WORKER_PROTOCOL','FS_ACCESS_DENIED','FS_ABORTED'])test(`DOC fallback does not swallow ${code}`,async t=>{
 const f=await binaryFixture(t,new DocumentError(code,'must propagate'));
 await assert.rejects(scanWord(f.service,f.mount,{source:f.source,format:'doc'}),{code});assert.equal(f.calls.length,0);
 assert.equal(f.mount.stored.size,0);
});

async function preparedFixture(t,mode='prepared'){
 const original=Buffer.concat([Buffer.from('d0cf11e0a1b11ae1','hex'),Buffer.alloc(504)]),prepared=Buffer.concat([original,Buffer.from('synthetic annotation')]);
 const {directory,file,source,snapshot}=await workspace(t,'doc-field-bridge-','source.doc',original);
 const calls=[],inputs=[],builds=[];
 const service={snapshot,officeFiles:{health:async()=>({generation:"fixture"})},config:{maxArtifactBytes:1024*1024,maxInputBytes:1024*1024,parseTimeoutMs:5000},
  normalize:async input=>{
   inputs.push({file:input.file,hash:input.hash});
   assert.equal(hash(await readFile(input.file)),input.hash);
   if(mode==='conversion-refused'&&inputs.length===1)throw new DocumentError('DOCUMENT_CONVERSION_FAILED','Prepared conversion refused');
   const normalized=Buffer.from('normalized source'),target=join(directory,'normalized.docx');await writeFile(target,normalized);
   return{file:target,hash:hash(normalized),manifest:{sourceSha256:mode==='wrong-normalized-input'?'f'.repeat(64):input.hash}};
  },
  wordReader:fixtureWordReader((input,request)=>{
   builds.push(request);
   return emptyGraph({format:'docx',origin:'normalized',sha256:mode==='foreign-graph'?'e'.repeat(64):hash(input),originalSha256:hash(original)});
  }),
  officeWorker:{request:async(op,args)=>{
   calls.push({op,args});assert.equal(op,'word_prepare_doc');
   if(mode==='preparation-oom')throw new DocumentError('DOCUMENT_TOO_LARGE','Preparation ran out of memory',{reason:'memory-exhausted',retryable:true});
   if(mode==='preparation-budget')throw new DocumentError('DOCUMENT_TOO_LARGE','Preparation budget');
   if(mode==='source-changed')throw new DocumentError('DOCUMENT_SOURCE_CHANGED','Must not retry');
   const changed=mode!=='not-needed';
   const metadata={schema:'doc-field-bookmarks-v1',status:changed?'prepared':'not-needed',changed,originalSha256:hash(original),preparedSha256:hash(prepared),mapping:[],preparedPath:'internal/path',normalizationPath:'internal/input'};
   await writeFile(join(args.outputDir,'preparation.json'),jsonBytes(metadata));
   if(changed)await writeFile(join(args.outputDir,'prepared.doc'),prepared);
   return{modified:changed,sourceSha256:hash(original),preparedSha256:mode==='wrong-prepared-hash'?'f'.repeat(64):hash(prepared),artifacts:{preparation:'preparation.json',...(changed?{source:'prepared.doc'}:{})}};
  }}};
 return{service,source,calls,inputs,builds,file,original,prepared,mount:mount(directory,'doc',mode==='no-inventory'?undefined:{legacyArtifact})};
}

test('normalization uses the annotated copy while graph and public provenance retain the original source',async t=>{
 const f=await preparedFixture(t),scan=await scanWord(f.service,f.mount,{source:f.source,format:'doc'}),graph=f.mount.graph(scan);
 assert.equal(f.inputs[0].hash,hash(f.prepared));
 const [build]=f.builds;
 assert.equal(build.origin,'normalized');assert.equal(build.reading,f.mount.reading);
 assert.deepEqual(build.original.legacy,{file:join(f.file,'..',legacyArtifact),sha256:'a'.repeat(64)});
 assert.equal(build.original.preparation.preparedSha256,hash(f.prepared));
 assert.equal(graph.normalization.sourceSha256,hash(f.original));
 assert.equal(graph.normalization.fieldPreparation.preparedSha256,hash(f.prepared));
 assert.equal(graph.normalization.fieldPreparation.preparedPath,undefined);
 assert.equal(scan.origin,'normalized');assert.equal(scan.retryNormalization,undefined);
 assert.deepEqual(f.mount.stored.get(graph.normalization.sourceArtifact),Buffer.from('normalized source'));
 const reading=JSON.parse(f.mount.stored.get(scan.readingArtifact));
 assert.equal(reading.wordReadSummary.graphArtifact,scan.graphArtifact);
 assert.equal(reading.wordReadSummary.sourceHash,hash(f.original));
 assert.equal(reading.alerts[0].code,'WORD_NORMALIZED_SOURCE');
});

test('an evidence deadline leaves the normalized DOC graph and its provenance available',async t=>{
 const f=await preparedFixture(t),reader=f.service.wordReader,build=reader.build.bind(reader);
 const error=new DocumentError('DOCUMENT_TIMEOUT','Evidence timed out',{stage:'evidence',retryable:true});
 reader.evidence=async()=>assert.fail('The scan should return the eager sidecar failure.');
 reader.build=async request=>({...await build(request),evidenceError:error});
 f.mount.evidence='meta/ir.json';
 const scan=await scanWord(f.service,f.mount,{source:f.source,format:'doc'}),graph=f.mount.graph(scan);
 assert.equal(scan.origin,'normalized');assert.equal(scan.retryNormalization,undefined);
 assert.equal(scan.evidence,undefined);assert.deepEqual(scan.evidenceFailure,{route:'meta/ir.json',error});
 assert.equal(graph.normalization.sourceSha256,hash(f.original));
 assert.equal(graph.source.originalSha256,hash(f.original));
});

for(const mode of ['not-needed','preparation-budget','conversion-refused'])test(`original conversion remains available after ${mode}`,async t=>{
 const f=await preparedFixture(t,mode),scan=await scanWord(f.service,f.mount,{source:f.source,format:'doc'}),graph=f.mount.graph(scan);
 assert.equal(f.inputs.at(-1).hash,hash(f.original));
 assert.equal(graph.normalization.sourceSha256,hash(f.original));
 if(mode==='not-needed')assert.equal(f.builds[0].original.preparation.status,'not-needed');
 else{
  assert.equal(f.builds[0].original.preparation,undefined);
  assert.equal(graph.normalization.fieldPreparation.status,mode==='preparation-budget'?'preparation-failed':'normalization-failed');
 }
 assert.equal(f.inputs.length,mode==='conversion-refused'?2:1);
});

for(const [mode,code] of [['wrong-prepared-hash','DOCUMENT_WORKER_PROTOCOL'],['wrong-normalized-input','DOCUMENT_WORKER_PROTOCOL'],['source-changed','DOCUMENT_SOURCE_CHANGED'],
 ['foreign-graph','DOCUMENT_WORKER_PROTOCOL'],['no-inventory','DOCUMENT_WORKER_PROTOCOL']])test(`bridge cannot ignore ${mode}`,async t=>{
 const f=await preparedFixture(t,mode);
 await assert.rejects(scanWord(f.service,f.mount,{source:f.source,format:'doc'}),{code});
 if(['wrong-prepared-hash','source-changed'].includes(mode))assert.equal(f.inputs.length,0);
 assert.equal(f.mount.stored.size,0,'nothing is stored for a scan that is refused');
});

test('预处理的内存耗尽不按字段预算降级，也不启动 Office 或二进制兜底',async t=>{
 const f=await preparedFixture(t,'preparation-oom');
 await assert.rejects(scanWord(f.service,f.mount,{source:f.source,format:'doc'}),{code:'DOCUMENT_TOO_LARGE',reason:'memory-exhausted',retryable:true});
 assert.deepEqual(f.calls.map(call=>call.op),['word_prepare_doc']);assert.equal(f.inputs.length,0);assert.equal(f.mount.stored.size,0);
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
