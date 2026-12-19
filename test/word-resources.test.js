import { wordEvidencePath } from '../dist/word/word-routes.js';
import { resolvePages } from '../dist/view/pages.js';
import test from 'node:test';
import assert from 'node:assert/strict';
import { zipSync, unzipSync, strToU8 } from 'fflate';

function documentPackage() {
 const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument';
 return Buffer.from(zipSync({
  '[Content_Types].xml': strToU8('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'),
  '_rels/.rels': strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="'+rel+'" Target="word/document.xml"/></Relationships>'),
  'word/document.xml': strToU8('<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body/></w:document>'),
 }));
}
import {mkdtemp, mkdir, writeFile, rm} from 'node:fs/promises';
import {join} from 'node:path';
import {tmpdir} from 'node:os';
import {DocumentService} from '../dist/document-service.js';
import {PdfWorker} from '../dist/pdf/pdf-worker-client.js';
import {hash,jsonBytes,parseResourceUri} from '../dist/resource-registry.js';
import {resourceUri} from '../dist/resource-uri.js';
import {windowCandidate} from '../dist/resource-window.js';
import {DocumentError} from '../dist/errors.js';
import {redWmf} from './office-image-fixtures.js';
import { pdfDocumentBytes } from './pdf-native-fixture.js';
import { nativePdfHealth, writePdfNativeFixture } from './pdf-native-worker-fixture.js';
import {binaryGraphBytes,fixtureGraphBytes,fixtureWordReader,storedOnlyWordReader} from './word-fixture-reader.js';
import {docx, R} from './word-docx-fixture.js';
import {docCachedPictureFixture,docPicfPngFixture} from './doc-fields-fixture.js';
import { projectWordResource, wordResourceProjector } from '../dist/word/word-projector.js';
import { memorySource } from './core-facts-fixtures.js';
import { workspaceTemporary } from './workspace-temporary.js';
import sharp from 'sharp';
const putGraph=(registry,state,value)=>registry.putBytes(state,fixtureGraphBytes(value),'jsonl');
const place=object=>JSON.stringify(object.locator);

function graph(value='A ⊆ B') {
 const p={sourceId:'p',kind:'paragraph',storyId:'body',parentId:null,route:'body/paragraphs/1',locator:{kind:'ooxml',part:'word/document.xml',nodePath:[0,0]},childIds:['t'],attributes:{},representationIds:[],issueIds:[]};
 const t={...p,sourceId:'t',kind:'text',parentId:'p',route:'body/texts/1',childIds:[],attributes:{text:value,disposition:'represented'},representationIds:['r']};
 return {schemaVersion:'word-graph',source:{format:'docx',origin:'original'},stories:[{id:'body',route:'body',kind:'body',rootIds:['p']}],objects:[p,t],representations:[{id:'r',sourceId:'t',kind:'text',text:value,status:'ready',admission:'accepted'}],issues:[],inventory:{},coverage:{responsibilityCount:1}};
}
function source(name='a #%.docx') {
 let value='first', content='A ⊆ B\nsecond\nthird';
 return {path:name,identity:name,world:'unit',scope:'test',get version(){return value},set(value_,text){value=value_;content=text},
 stat:async()=>({kind:'file',version:value,size:Buffer.byteLength(content)}),open:async function*(){yield Buffer.from(content)}};
}

test('Word serves the original JPEG and materializes separate PNGs for cropped occurrences and PNG export', async t => {
 const workspace=await mkdtemp(join(tmpdir(),'word-preview-delivery-'));
 const service=new DocumentService({}, {workspace});
 t.after(async()=>{await service.close(); await rm(workspace,{recursive:true,force:true});});
 const pixels=Buffer.from(Array.from({length:12*8}, (_, at)=>at%12<6?[230,10,20]:[5,20,240]).flat());
 const jpeg=await sharp(pixels,{raw:{width:12,height:8,channels:3}}).jpeg({chromaSubsampling:'4:4:4',quality:100}).withMetadata({orientation:6}).toBuffer();
 const png=await sharp(pixels,{raw:{width:12,height:8,channels:3}}).png().toBuffer();
 const drawing=(id,rect='')=>`<w:r><w:drawing><a:blipFill><a:blip r:embed="${id}"/>${rect}</a:blipFill></w:drawing></w:r>`;
 const vml='<w:r><w:pict><v:shape><v:imagedata r:id="jpeg" cropbottom="32768f"/></v:shape></w:pict></w:r>';
 const stretch='<a:stretch><mc:AlternateContent><mc:Choice Requires="a"><a:fillRect t="-100000"/></mc:Choice>'
  +'<mc:Fallback><a:fillRect b="-100000"/></mc:Fallback></mc:AlternateContent></a:stretch>';
 const part='word/media/source.jpg', pngPart='word/media/source.png';
 const bytes=docx(`<w:p>${drawing('jpeg')}${drawing('jpeg','<a:srcRect t="50%"/>')}${vml}${drawing('png','<a:srcRect l="0"/>')}${drawing('jpeg',stretch)}</w:p>`,
  {extra:{[part]:jpeg,[pngPart]:png},contentTypes:{[part]:'image/jpeg'},rels:[['jpeg',R+'image','media/source.jpg'],['png',R+'image','media/source.png']]});
 const input={path:'source.docx',identity:'source.docx',world:'unit',scope:'test',version:'1',
  stat:async()=>({kind:'file',version:'1',size:bytes.length}),open:async function*(){yield bytes;}};
 const args={source:input,format:'docx'}, reading=await service.readResource(args);
 const routes=reading.references.filter(ref=>ref.kind==='image').map(ref=>ref.uri);
 assert.equal(routes.length,5);
 assert.ok(routes.every(route=>/^docio:\/\/source\.docx\/versions\/1\/figures\/[1-9]\d*\/image\.png$/.test(route)));
 const readImage=(index,extra={})=>service.renderResource({...args,resourceUri:routes[index],imageOutput:'attachment',...extra});
 const original=await readImage(0), warm=await readImage(0), originalPng=await readImage(3);
 assert.equal(original.resourceUri,routes[0]);
 assert.equal(original.mimeType,'image/jpeg');
 assert.deepEqual([original.width,original.height],[8,12]);
 assert.deepEqual(original.image,jpeg);
 assert.deepEqual(warm.image,jpeg);
 assert.deepEqual(originalPng.image,png);
 const state=await service.resources.registry.load(original.mount);
 assert.equal(state.word.previews,undefined,'original attachments only materialize source bytes');
 const { mainFiles: files }=await service.exportResource({...args,resourceUri:routes[0],exportFormat:'png'});
 assert.equal(files[0].name,'image.png');
 const pngInfo=await sharp(files[0].data).metadata();
 assert.deepEqual([pngInfo.format,pngInfo.width,pngInfo.height],['png',8,12]);
 const oriented=await sharp(jpeg).autoOrient().toColourspace('srgb').png().toBuffer();
 assert.deepEqual(await sharp(files[0].data).raw().toBuffer(),await sharp(oriented).raw().toBuffer());
 for(const [index,top] of [[1,6],[2,0],[4,6]]) {
  const crop=await readImage(index);
  assert.equal(crop.mimeType,'image/png');
  assert.deepEqual([crop.width,crop.height],[8,6]);
  assert.deepEqual(await sharp(crop.image).raw().toBuffer(),
   await sharp(oriented).extract({left:0,top,width:8,height:6}).raw().toBuffer());
 }
 const portable=await service.exportResource({...args,exportFormat:'html'});
 assert.deepEqual(portable.assetFiles.find(file=>file.name==='image-001.jpg').data,jpeg);
 assert.match(portable.mainFiles[0].data.toString(),/assets\/image-001\.jpg/);
});

test('DOC serves the original admitted PICF image and applies a source crop recorded in OfficeArt', async t => {
 const workspace=await mkdtemp(join(tmpdir(),'doc-picf-delivery-'));
 const service=new DocumentService({}, {workspace});
 t.after(async()=>{await service.close(); await rm(workspace,{recursive:true,force:true});});
 for(const cropped of [false,true]) {
  const raw=Buffer.from([0,255,0,0,0,0,255]);
  const picture=docPicfPngFixture({width:2,height:1,raw,blipProperties:cropped?[[0x102,32768],0x104]:[0x104]});
  const {bytes}=docCachedPictureFixture({picture}),path=`source-${cropped}.doc`;
  const source={path,identity:path,world:'unit',scope:'test',version:'1',
   stat:async()=>({kind:'file',version:'1',size:bytes.length}),open:async function*(){yield bytes;}};
  const args={source,format:'doc'},bound=await service.resources.bind(args);
  const resourceUri=service.resources.registry.uri(bound.state.mount,'binary/figures/1/image.png');
  const result=await service.renderResource({...args,resourceUri,imageOutput:'attachment'});
  assert.equal(result.mimeType,'image/png');
  assert.deepEqual([result.width,result.height],[cropped?1:2,1]);
  if(cropped) assert.deepEqual(await sharp(result.image).raw().toBuffer(),Buffer.from([0,0,255]));
  else assert.deepEqual(result.image,picture.payload);
 }
});
const fixtureOffice = () => ({ generation: 'word-layout-test', convert: () => assert.fail('Unexpected Host conversion') });
async function setup(t,pdfTextWorker,getOfficeProvider,{nativeOffice=false}={}) {
 const workspace=await mkdtemp(join(tmpdir(),'word-graph-test-'));
 const calls=[];
 const worker={async request(op){calls.push(op); if(op==='health')return{parseFingerprint:'word-unit'};
  assert.fail(`Unexpected expensive operation ${op}`);},async dispose(){}};
 const evidence={xml:new Map(),parts:new Map()};
 const wordReader=fixtureWordReader(input=>{const value=graph(input.toString());value.source.sha256=hash(input);return value;},
  {calls,sourceXml:target=>evidence.xml.get(place(target)),part:name=>evidence.parts.get(name)});
 const service=new DocumentService({}, {workspace,...(!nativeOffice&&{officeWorker:worker}),rendererWorker:worker,pdfTextWorker,wordReader,getOfficeProvider});
 t.after(async()=>{await service.close();await rm(workspace,{recursive:true,force:true})});return{service,workspace,worker,officeWorker:worker,wordReader,calls,evidence};
}
function reopened(t,workspace,request=async op=>assert.fail(`A stored Word resource requested ${op}`)) {
 const service=new DocumentService({}, {workspace,officeWorker:{request,async dispose(){}},wordReader:storedOnlyWordReader(assert.fail)});
 t.after(()=>service.close());return service;
}
test('Word semantic aliases resolve local objects before full reading, source mapping and export share admitted text',async t=>{
 const {service,calls}=await setup(t),input=source();
 const bound=await service.resources.bind({source:input,format:'docx',intent:'text'});
 const uri=service.resources.registry.uri(bound.state.mount,'meta/objects/body/paragraphs/1/record.json');
 assert.match(uri,/a%20%23%25\.docx/);
 const result=await service.readResource({source:input,format:'docx',resourceUri:uri});
 assert.deepEqual(JSON.parse(result.lines.map(l=>l.text).join('\n')).reading,['A ⊆ B','second','third']);
 assert.equal(calls.filter(c=>c==='word_build').length,1);assert.ok(!calls.includes('parse'));
 const exported=await service.exportResource({source:input,format:'docx',resourceUri:uri,exportFormat:'text'});
 assert.equal(exported.mainFiles[0].data.toString(),result.lines.map(x=>x.text).join('\n')+'\n');
 const original=await service.exportResource({source:input,format:'docx',resourceUri:service.resources.registry.uri(bound.state.mount,'original.docx'),exportFormat:'original'});
 assert.equal(original.mainFiles[0].data.toString(),'A ⊆ B\nsecond\nthird');
 await assert.rejects(service.resolveResource({uri:`docio://${bound.state.mount}/reading.txt`}),{code:'DOCUMENT_INVALID_URI'});
});

test('original DOC body and field resources work independently of Office normalization',async t=>{
 const {service,worker,calls}=await setup(t),input=source('original.doc');
 const previous=worker.request.bind(worker);
 const fields={entries:[{sourceId:'legacy-field-11',route:'binary/fields/1',beginCp:11,separatorCp:20,endCp:22,
  mappingStatus:'mapped',currentViewVisibility:'visible',currentViewAdmission:'accepted',equation:{text:'1\\leq x_i\\leq9',status:'ready',diagnostics:[]}}]};
 worker.request=async(op,args)=>{
  if(op==='word_binary'||op==='word_legacy'){
   calls.push(op);const {readFile}=await import('node:fs/promises');const bytes=await readFile(args.source),digest=hash(bytes);
   await mkdir(args.outputDir,{recursive:true});
   if(op==='word_legacy'){
    await writeFile(join(args.outputDir,'legacy.json'),jsonBytes({originalSha256:digest,objects:[],fieldEvidence:fields}));
    return{sourceSha256:digest,artifacts:{inventory:'legacy.json'}};
   }
   const native=graph();native.source={format:'doc',origin:'original-binary',sha256:digest,originalSha256:digest};
   native.objects[0].route='binary/body/paragraphs/1';native.objects[1].route='binary/body/objects/1';
   native.objects[1].kind='object';native.representations[0].kind='latex';native.representations[0].text='1\\leq x_i\\leq9';
   native.legacy={objects:[],fieldEvidence:fields};const data=binaryGraphBytes(native);
   await writeFile(join(args.outputDir,'word-graph.json'),data);
   await writeFile(join(args.outputDir,'manifest.json'),jsonBytes({schemaVersion:'word-manifest',files:[{path:'word-graph.json',bytes:data.length,sha256:hash(data)}]}));
   return{artifacts:{manifest:'manifest.json'}};
  }
  return previous(op,args);
 };
 service.normalize=async()=>assert.fail('Explicit original reading must not invoke Office normalization');
 const bound=await service.resources.bind({source:input,format:'doc',intent:'text'});
 const uri=path=>service.resources.registry.uri(bound.state.mount,path);
 const result=await service.readResource({source:input,format:'doc',resourceUri:uri('binary/reading.txt')});
 assert.equal(result.lines[0].text,'$1\\leq x_i\\leq9$');
 assert.equal(result.route,'binary/reading.txt');
 assert.equal(result.diagnosticsRoute,'binary/issues.txt');
 assert.equal(`${result.root}/${result.diagnosticsRoute}`,resourceUri(bound.state.alias,'binary/issues.txt',bound.version));
 assert.ok(result.alerts.some(alert=>alert.code==='WORD_ORIGINAL_BINARY_SOURCE'));
 assert.ok(result.explore.some(item=>item.route==='binary/index.txt'));
 assert.ok(!result.explore.some(item=>['issues.txt','index.txt','review/reading.txt'].includes(item.route)));
 const originalLeaf=route=>service.readResource({source:input,format:'doc',resourceUri:uri('binary/'+route)});
 const index=await originalLeaf('index.txt');
 const indexText=index.lines.map(line=>line.text).join('\n');
 assert.ok(indexText.includes('binary/issues.txt')); assert.doesNotMatch(indexText,/\.json/);
 const ledger=await originalLeaf('meta/objects/index.txt');
 assert.ok(ledger.lines.some(line=>line.text.includes('binary/reading.txt')));
 assert.ok(!ledger.alerts.some(alert=>alert.code==='WORD_ORIGINAL_BINARY_SOURCE'));
 const field=await service.readResource({source:input,format:'doc',resourceUri:uri('binary/fields/1/latex.txt')});
 assert.ok(field.lines.some(line=>line.text==='1\\leq x_i\\leq9'));
 assert.equal(field.facts.converted,undefined);
 assert.ok(field.references.some(ref=>ref.uri===field.root+'/meta/objects/binary/fields/record.json'));
 assert.ok(!field.references.some(ref=>ref.uri===field.root+'/issues.txt'||ref.uri===field.root+'/meta/source-map.json'));
 const report=await service.readResource({source:input,format:'doc',resourceUri:uri('meta/report.json'),limit:18});
 assert.ok(report.lines.some(line=>line.text.includes('"execution": "not-requested"')));
 const fieldWindow=await service.readResource({source:input,format:'doc',resourceUri:uri('binary/fields/reading.txt'),offset:5,limit:1});
 assert.ok(fieldWindow.lines[0].text.includes('1\\leq x_i\\leq9'));
 assert.ok(fieldWindow.references.some(ref=>ref.uri===fieldWindow.root+'/meta/objects/binary/fields/1/record.json'));
 assert.ok(fieldWindow.references.some(ref=>ref.uri===fieldWindow.root+'/binary/fields/1/latex.txt'));
 const data=await service.readResource({source:input,format:'doc',resourceUri:uri('binary/meta/objects/body/objects/1/record.json')});
 assert.ok(data.lines.some(line=>line.text.includes('binary/body/objects/1')));
 const portable=await service.exportResource({source:input,format:'doc',resourceUri:uri('binary/reading.txt'),exportFormat:'text',includeEvidence:true});
 assert.ok(portable.mainFiles[0].data.toString().includes('$1\\leq x_i\\leq9$'));
 assert.ok(portable.evidenceFiles.some(file=>file.name==='legacy-field-evidence.json'));
 const fieldExport=await service.exportResource({source:input,format:'doc',resourceUri:uri('binary/fields/reading.txt'),exportFormat:'text',includeEvidence:true});
 assert.ok(fieldExport.evidenceFiles.some(file=>file.name==='objects/binary/fields/1/record.json'));
 assert.ok(fieldExport.evidenceFiles.some(file=>file.name==='objects/binary/fields/1/latex.txt'));
 assert.equal(calls.filter(op=>op==='word_binary').length,1);
 assert.ok(!calls.includes('word_build'));
 for (const route of ['binary/reading.txt','binary/fields/reading.txt']) {
  input.set(`read-${route}`,`changed for read ${route}`);
  const fresh=await service.readResource({source:input,format:'doc',resourceUri:uri(route)});
  assert.ok(fresh.resourceUri.endsWith(`/${route}`));
  assert.ok(fresh.lines.some(line=>line.text.includes('1\\leq x_i\\leq9')));
  input.set(`export-${route}`,`changed for export ${route}`);
  const revised=await service.exportResource({source:input,format:'doc',resourceUri:uri(route),exportFormat:'text'});
  assert.ok(revised.mainFiles[0].data.toString().includes('1\\leq x_i\\leq9'));
  if(route.startsWith('legacy/'))assert.match(revised.mainFiles[0].data.toString(),/Original DOC main-story fields/);
 }
});

const nativePicturePng=Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGPgEpEDAABoAD1UCKP3AAAAAElFTkSuQmCC','base64');
const fixturePng=(width=20,height=10)=>sharp({create:{width,height,channels:3,background:'#234567'}}).png().toBuffer();
async function setupNativePicture(t,mutate=()=>{}) {
 const context=await setup(t),{worker,calls}=context,input=source('native-picture.doc'),request=worker.request.bind(worker);
 worker.request=async(op,args)=>{
  if(op!=='word_binary')return request(op,args);
  calls.push(op);
  const {readFile}=await import('node:fs/promises'),bytes=await readFile(args.source),digest=hash(bytes),native=graph('NATIVE ');
  native.source={format:'doc',origin:'original-binary',sha256:digest,originalSha256:digest};
  native.stories[0].route='binary/body';native.objects[0].route='binary/body/paragraphs/1';native.objects[1].route='binary/body/texts/1';
  const artifact={path:'word-assets/native.png',sha256:hash(nativePicturePng),bytes:nativePicturePng.length,width:1,height:1};
  native.objects[0].childIds.push('picture');
  native.objects.push({sourceId:'picture',kind:'picture',storyId:'body',parentId:'p',route:'binary/body/figures/1',locator:{kind:'doc-binary-field',cpStart:10,cpEnd:20},childIds:[],
   attributes:{disposition:'represented',image:{...artifact},preview:{...artifact}},representationIds:['native-preview'],issueIds:['layout']});
  native.representations.push({id:'native-preview',sourceId:'picture',ownerId:'picture',kind:'static-image',role:'preview',status:'ready',admission:'accepted',artifact,
   provenance:{backend:'original-doc-cached-picture',activation:'none'}});
  native.issues.push({id:'layout',code:'DRAWING_LAYOUT_UNRESOLVED',severity:'warning',sourceId:'picture',knownLoss:false,message:'Saved pixels do not establish page layout.'});
  const assets={'word-assets/native.png':nativePicturePng};
  await mutate(native,assets);
  const artifacts={'word-graph.json':binaryGraphBytes(native),...assets};
  await mkdir(args.outputDir,{recursive:true});
  for(const [path,data] of Object.entries(artifacts)) {
   const target=join(args.outputDir,path);await mkdir(join(target,'..'),{recursive:true});await writeFile(target,data);
  }
  await writeFile(join(args.outputDir,'manifest.json'),jsonBytes({schemaVersion:'word-manifest',files:Object.entries(artifacts).map(([path,data])=>({path,bytes:data.length,sha256:hash(data)}))}));
  return{artifacts:{manifest:'manifest.json'}};
 };
 context.service.normalize=async()=>assert.fail('Native previews must not invoke Office normalization');
 const bound=await context.service.resources.bind({source:input,format:'doc',intent:'text'});
 return{...context,input,bound,uri:path=>context.service.resources.registry.uri(bound.state.mount,path)};
}

test('original binary previews persist verified pixels and survive reading, render, portable exports and service restart',async t=>{
 const {service,workspace,calls,input,bound,uri}=await setupNativePicture(t);
 const route='binary/figures/1/image.png',args={source:input,format:'doc',resourceUri:uri(route)};
 const read=await service.readResource({...args,resourceUri:uri('binary/reading.txt')});
 assert.match(read.lines.map(line=>line.text).join('\n'),/NATIVE \[image binary\/figures\/1\/image\.png\]/);
 assert.doesNotMatch(read.lines.map(line=>line.text).join('\n'),/unresolved/);
 assert.ok(read.references.some(ref=>ref.uri===`${read.root}/${route}`&&ref.kind==='image'));
 assert.equal(read.facts.quality,'not-verified');
 assert.equal(read.facts.visualOnlyObjectCount,1);
 const state=await service.resources.registry.load(bound.state.mount),native=await service.resources.word.graph(state,state.word.binaryGraphArtifact);
 assert.equal(state.word.graphArtifact,undefined);
 const artifact=native.representations.find(rep=>rep.id==='native-preview').artifact;
 assert.match(artifact.path,/^[a-f0-9]{64}\.png$/);
 assert.equal(native.objects.find(obj=>obj.sourceId==='picture').attributes.image.path,artifact.path);
 assert.equal(native.objects.find(obj=>obj.sourceId==='picture').attributes.preview.path,artifact.path);
 assert.deepEqual(await service.resources.registry.bytes(state,artifact.path),nativePicturePng);
 const rendered=await service.renderResource(args);
 assert.deepEqual(rendered.image,nativePicturePng);assert.equal(rendered.evidenceKind,'saved-preview');assert.equal(rendered.resourceUri,`${read.root}/${route}`);
 assert.deepEqual(rendered.label,{format:'doc',evidence:'saved preview'});
 for(const leaf of ['image','preview.png','preview.jpg']) {
  const legacy=await service.renderResource({...args,resourceUri:args.resourceUri.replace(/image\.png$/,leaf)});
  assert.equal(legacy.resourceUri,rendered.resourceUri);
  assert.deepEqual(legacy.image,rendered.image);
 }
 for(const format of ['markdown','html','json']) {
  const exported=await service.exportResource({...args,resourceUri:uri('binary/reading.txt'),exportFormat:format,include_assets:true});
  const payload=exported.mainFiles.find(file=>file.name===exported.main).data.toString();
  assert.equal(exported.coverage.assets,'complete');
  assert.deepEqual(exported.assetFiles.find(file=>file.name==='image-001.png').data,nativePicturePng);
  assert.match(payload,/assets\/image-001\.png/);assert.doesNotMatch(payload,/unresolved|NORMALIZED/);
  const mapping=exported.assetRecords[0];
  assert.equal(mapping.sourceRoute,route);assert.equal(mapping.status,'available');
 }
 await service.close();
 const replay=reopened(t,workspace,async op=>op==='health'?{parseFingerprint:'word-unit'}:assert.fail(`Persisted native preview requested ${op}`));
 replay.normalize=async()=>assert.fail('Persisted native preview must not normalize');
 assert.deepEqual((await replay.renderResource(args)).image,nativePicturePng);
 assert.equal(calls.filter(op=>op==='word_binary').length,1);
 assert.ok(!calls.includes('word_build'));
});

for(const mutation of ['digest','length','omitted','origin','identity'])test(`native asset publication rejects ${mutation} before committing a binary graph`,async t=>{
 const {service,input,bound,uri}=await setupNativePicture(t,(native,assets)=>{
  const artifact=native.representations.find(rep=>rep.id==='native-preview').artifact;
  if(mutation==='digest')artifact.sha256='a'.repeat(64);
  if(mutation==='length')artifact.bytes++;
  if(mutation==='omitted')delete assets[artifact.path];
  if(mutation==='origin')native.source.origin='normalized';
  if(mutation==='identity')native.source.originalSha256='b'.repeat(64);
 });
 await assert.rejects(service.readResource({source:input,format:'doc',resourceUri:uri('binary/reading.txt')}),{code:'DOCUMENT_WORKER_PROTOCOL'});
 assert.equal((await service.resources.registry.load(bound.state.mount)).word?.binaryGraphArtifact,undefined);
});

test('native preview bytes fail closed after registry corruption and portable exports preserve explicit failure evidence',async t=>{
 const {service,input,bound,uri}=await setupNativePicture(t),args={source:input,format:'doc',resourceUri:uri('binary/figures/1/image.png')};
 await service.renderResource(args);
 const state=await service.resources.registry.load(bound.state.mount),native=await service.resources.word.graph(state,state.word.binaryGraphArtifact);
 const artifact=native.representations.find(rep=>rep.id==='native-preview').artifact.path;
 await writeFile(join(await service.resources.registry.directory(state.mount),artifact),Buffer.from('tampered image'));
 await assert.rejects(service.renderResource(args),{code:'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH'});
 const exported=await service.exportResource({...args,resourceUri:uri('binary/reading.txt'),exportFormat:'html',include_assets:true});
 assert.equal(exported.coverage.assets,'partial');
 assert.ok(exported.alerts.some(alert=>alert.code==='WORD_PREVIEW_EXPORT_FAILED'));
 assert.equal(exported.assetFiles.length,0);
 assert.equal(exported.assetRecords[0].status,'unavailable');
 assert.doesNotMatch(exported.mainFiles[0].data.toString(),/<img[^>]*unavailable\.txt/);
});

test('native publication checks source version after importing its assets',async t=>{
 const {service,bound}=await setupNativePicture(t),registry=service.resources.registry,put=registry.putBytes.bind(registry),stat=bound.source.stat.bind(bound.source);
 let changed=false;
 bound.source.stat=async()=>({...await stat(),...(changed?{version:'changed-during-publish'}:{})});
 registry.putBytes=async(state,bytes,extension)=>{const artifact=await put(state,bytes,extension);if(extension==='png')changed=true;return artifact;};
 await assert.rejects(service.resources.word.ensureBinaryGraph(bound),{code:'DOCUMENT_SOURCE_CHANGED'});
 assert.equal(changed,true,'the asset import hook must run before the source-version checkpoint');
 assert.equal((await registry.load(bound.state.mount)).word?.binaryGraphArtifact,undefined);
});

test('native rendering selects its own graph beside normalized previews and rejects an incorrect binary graph pointer',async t=>{
 const {service,input,bound,uri}=await setupNativePicture(t),registry=service.resources.registry;
 await service.resources.word.ensureBinaryGraph(bound);
 let state=await registry.load(bound.state.mount),normalized=graph('NORMALIZED '),normalizedPixels=await fixturePng(1,1);
 normalized.source={format:'docx',origin:'normalized',sha256:'c'.repeat(64),originalSha256:state.source.sourceHash};
 const artifact=await registry.putBytes(state,normalizedPixels,'png');
 normalized.objects[0].childIds.push('normalized-picture');
 normalized.objects.push({sourceId:'normalized-picture',kind:'picture',storyId:'body',parentId:'p',route:'body/figures/1',locator:{part:'word/document.xml',nodePath:[0,1]},childIds:[],attributes:{disposition:'represented'},representationIds:['normalized-preview'],issueIds:[]});
 normalized.representations.push({id:'normalized-preview',sourceId:'normalized-picture',kind:'static-image',role:'preview',status:'ready',admission:'accepted',artifact:{path:artifact,bytes:normalizedPixels.length,sha256:hash(normalizedPixels),width:1,height:1}});
 const normalizedArtifact=await putGraph(registry,state,normalized);
 await registry.locked(state.mount,current=>{current.word.graphArtifact=normalizedArtifact;});
 service.resources.word.ensureLegacy=async()=>registry.load(state.mount);
 assert.deepEqual((await service.renderResource({source:input,format:'doc',resourceUri:uri('figures/1/image.png')})).image,normalizedPixels);
 assert.deepEqual((await service.renderResource({source:input,format:'doc',resourceUri:uri('binary/figures/1/image.png')})).image,nativePicturePng);
 state=await registry.load(state.mount);const binaryArtifact=state.word.binaryGraphArtifact;
 assert.notEqual(binaryArtifact,normalizedArtifact);assert.equal(state.word.graphArtifact,normalizedArtifact);
 await registry.locked(state.mount,current=>{current.word.binaryGraphArtifact=normalizedArtifact;});
 await assert.rejects(service.renderResource({source:input,format:'doc',resourceUri:uri('binary/figures/1/image.png')}),{code:'DOCUMENT_WORKER_PROTOCOL'});
 assert.equal((await registry.load(state.mount)).word.graphArtifact,normalizedArtifact);
 await registry.locked(state.mount,current=>{current.word.graphArtifact=binaryArtifact;delete current.word.binaryGraphArtifact;});
 assert.deepEqual((await service.renderResource({source:input,format:'doc',resourceUri:uri('binary/figures/1/image.png')})).image,nativePicturePng);
});

const savedImage=Buffer.from('bytes of a saved image');
function plannedPictures(g,backend,count=1,plan={}) {
 for(let index=1;index<=count;index++){
  g.objects[0].childIds.push(`picture${index}`);
  g.objects.push({sourceId:`picture${index}`,kind:'picture',storyId:'body',parentId:'p',route:`body/figures/${index}`,locator:{kind:'ooxml',origin:'original',part:'word/document.xml',nodePath:[0,index]},
   childIds:[],attributes:{disposition:'represented'},representationIds:[`preview${index}`],issueIds:[]});
  g.representations.push({id:`preview${index}`,sourceId:`picture${index}`,kind:'static-image',role:'preview',status:'ready',admission:'accepted',
   artifact:{source:{part:'word/media/image1.bin',backend},sourceBytes:savedImage.length,sourceSha256:hash(savedImage),width:1,height:1,...plan}});
 }
}

test('a planned preview is made once from the saved image and stored for every object and service that shows it',async t=>{
 const {service,workspace,calls,wordReader}=await setup(t),input=source(),requests=[];
 wordReader.preview=async request=>{calls.push('word_preview');requests.push(request);return nativePicturePng;};
 const bound=await changedGraph(service,input,g=>plannedPictures(g,'sharp',2)),registry=service.resources.registry;
 const render=(owner,index)=>owner.renderResource({source:input,format:'docx',resourceUri:registry.uri(bound.state.mount,`figures/${index}/image.png`)});
 const read=await service.readResource({source:input,format:'docx'});
 assert.match(read.lines.map(line=>line.text).join('\n'),/\[image figures\/1\/image\.png\]/);
 assert.equal(requests.length,0,'a reading names a planned preview without making its pixels');
 const first=await render(service,1);
 assert.deepEqual(first.image,nativePicturePng);assert.equal(first.evidenceKind,'saved-preview');assert.equal(first.width,1);assert.equal(first.height,1);
 const state=await registry.load(bound.state.mount);
 assert.deepEqual(requests,[{image:{package:{file:join(await registry.directory(state.mount),'source.bin'),sha256:state.source.sourceHash},part:'word/media/image1.bin'},
  bytes:savedImage.length,sha256:hash(savedImage),width:1,height:1,backend:'sharp'}]);
 assert.deepEqual(Object.values(state.word.previews),[`${hash(nativePicturePng)}.png`]);
 assert.deepEqual((await render(service,2)).image,nativePicturePng);
 assert.equal(calls.filter(op=>op==='word_preview').length,1,'objects that show one saved image share its pixels');
 const exported=await service.exportResource({source:input,format:'docx',exportFormat:'markdown',include_assets:true});
 assert.equal(exported.coverage.assets,'complete');assert.deepEqual(exported.assetFiles.find(file=>file.name==='image-001.png').data,nativePicturePng);
 await service.close();
 assert.deepEqual((await render(reopened(t,workspace),1)).image,nativePicturePng);
 assert.equal(calls.filter(op=>op==='word_preview').length,1);
});

test('concurrent readers of one planned preview make its pixels once',async t=>{
 const {service,calls,wordReader}=await setup(t),input=source();
 let release;const gate=new Promise(resolve=>release=resolve);
 wordReader.preview=async()=>{calls.push('word_preview');await gate;return nativePicturePng;};
 const bound=await changedGraph(service,input,g=>plannedPictures(g,'sharp',2));
 const render=index=>service.renderResource({source:input,format:'docx',resourceUri:service.resources.registry.uri(bound.state.mount,`figures/${index}/image.png`)});
 const pending=[render(1),render(2),render(1)];
 await new Promise(resolve=>setTimeout(resolve,50));release();
 for(const rendered of await Promise.all(pending))assert.deepEqual(rendered.image,nativePicturePng);
 assert.equal(calls.filter(op=>op==='word_preview').length,1);
});

test('a planned metafile preview uses the verified package part and shares its native PNG', {skip:process.platform!=='win32'}, async t=>{
 const {service,calls,evidence}=await setup(t,undefined,undefined,{nativeOffice:true}),input=source(),bytes=redWmf();
 const planned={sourceBytes:bytes.length,sourceSha256:hash(bytes),width:1024,height:512};
 const bound=await changedGraph(service,input,g=>{
  plannedPictures(g,'windows-gdiplus',2,planned);
  g.representations[2].artifact.height=64;
 });
 const render=index=>service.renderResource({source:input,format:'docx',resourceUri:service.resources.registry.uri(bound.state.mount,`figures/${index}/image.png`)});
 await assert.rejects(render(1),{code:'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH'},'a part the package no longer yields is not rendered');
 evidence.parts.set('word/media/image1.bin',Buffer.alloc(bytes.length));
 await assert.rejects(render(1),{code:'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH'});
 evidence.parts.set('word/media/image1.bin',bytes);
 await assert.rejects(render(2),{code:'DOCUMENT_RENDER_FAILED'},'dimensions must match the graph');
 assert.equal((await service.resources.registry.load(bound.state.mount)).word.previews,undefined);
 const first=await render(1);
 assert.deepEqual([first.width,first.height],[1024,512]);
 assert.deepEqual((await render(1)).image,first.image);
 assert.equal(calls.filter(op=>op==='word_parts').length,4);
 assert.ok(!calls.includes('word_preview'));
});

test('a planned preview of an original field picture reads the picture from the inventory the graph carries',async t=>{
 const {service,calls,wordReader}=await setup(t),input=source(),requests=[];
 wordReader.preview=async request=>{calls.push('word_preview');requests.push(request);return nativePicturePng;};
 const bound=await changedGraph(service,input,g=>{
  plannedPictures(g,'sharp',2);
  g.representations.at(-2).artifact.source={field:'legacy-field-7',backend:'sharp'};
  Object.assign(g.representations.at(-1).artifact,{source:{field:'legacy-field-9',backend:'sharp'},sourceSha256:hash(Buffer.from('another picture'))});
  g.legacy={objects:[],fieldEvidence:{entries:[{sourceId:'legacy-field-7',route:'binary/fields/1',picture:{payloadBase64:savedImage.toString('base64')}}]}};
 });
 const render=index=>service.renderResource({source:input,format:'docx',resourceUri:service.resources.registry.uri(bound.state.mount,`figures/${index}/image.png`)});
 assert.deepEqual((await render(1)).image,nativePicturePng);
 assert.deepEqual(requests,[{image:{bytes:savedImage},bytes:savedImage.length,sha256:hash(savedImage),width:1,height:1,backend:'sharp'}]);
 await assert.rejects(render(2),{code:'DOCUMENT_RESOURCE_UNAVAILABLE'});
});

test('Word candidates retain all distinct alerts and their diagnostics namespace',async t=>{
 const {service}=await setup(t),input=source();
 const {state,version}=await service.resources.bind({source:input,format:'docx',intent:'text'});
 const resource={lines:['one'],references:[],alerts:Array.from({length:7},(_,i)=>({code:`TEST_${i}`,message:`Diagnostic ${i}`,severity:'warning'}))};
 for (const [route,diagnostics] of [['binary/reading.txt','binary/issues.txt'],['binary/fields/reading.txt','binary/issues.txt'],['meta/objects/binary/storages/1/latex.txt','binary/issues.txt'],['reading.txt','issues.txt']]) {
  const result=windowCandidate(service.resources,state,route,resource,1,1,version);
  assert.deepEqual(result.alerts,resource.alerts);
  assert.equal(result.diagnosticsRoute,diagnostics);
 }
});

test('Unicode aliases stay readable and escaped delimiters resolve the exact source',async t=>{
 const {service}=await setup(t);
 for(const [name,expected] of [
  ['2022离散.docx','2022离散.docx'],
  ['离散 é 📄 #?%E7.docx','离散%20é%20📄%20%23%3F%25E7.docx'],
  ['离散\u00a0\u2028\u202e.docx','离散%C2%A0%E2%80%A8%E2%80%AE.docx'],
 ]) {
  const input=source(name);
  const result=await service.readResource({source:input,format:'docx'});
  assert.equal(result.resourceUri,`docio://${expected}/versions/1/reading.txt`);
  assert.ok(result.resourceUri.includes('离散'));
  assert.equal(parseResourceUri(result.resourceUri).mount,name);
  assert.equal((await service.resolveResource({uri:result.resourceUri})).sourceIdentity,input.identity);
  const again=await service.readResource({source:input,format:'docx',resourceUri:result.resourceUri});
  assert.deepEqual(again.lines,result.lines);
 }
});

test('DOC suffix with DOCX content routes to the source graph and persists the actual format',async t=>{
 const {service,workspace,calls}=await setup(t),input=source('misnamed.doc');
 const docx = documentPackage(); input.set('zip-source', docx);
 const result=await service.readResource({source:input,format:'doc'});
 assert.equal(result.source.format,'docx');
 assert.ok(result.alerts.some(a=>a.code==='DOCUMENT_FORMAT_DETECTED'));
 assert.ok(!calls.includes('word_legacy'));
 const exported=await service.exportResource({source:input,format:'docx',resourceUri:result.resourceUri.replace('reading.txt','original.docx'),exportFormat:'original'});
 assert.deepEqual(exported.mainFiles[0].data, docx);
 await service.close();
 const replay=reopened(t,workspace,async()=>assert.fail('Published resource must not need format detection'));
 const again=await replay.readResource({source:input,format:'docx',resourceUri:result.resourceUri});
 assert.equal(again.source.format,'docx');
 assert.deepEqual(again.lines,result.lines);
});
test('service close cancels the first source read used for content detection',async t=>{
 const {service}=await setup(t);
 let opened;const ready=new Promise(resolve=>{opened=resolve});
 const input={path:'slow.doc',identity:'slow',version:'v1',stat:async()=>({kind:'file',version:'v1'}),
  open:async function*(signal){opened();await new Promise((resolve,reject)=>{signal.addEventListener('abort',()=>reject(signal.reason),{once:true});});}};
 const pending=service.readResource({source:input,format:'doc'});
 const rejection=assert.rejects(pending);
 await ready;await service.close();await rejection;
});

test('format-dependent selector errors remain input errors after detection',async t=>{
 const {service}=await setup(t),input=source('misnamed.doc');
 const docx = documentPackage(); input.set('zip-source', docx);
 await assert.rejects(service.readResource({source:input,format:'doc',selection:{sheet:'Sheet1'}}),{code:'INVALID_ARGS'});
 const workbook=source('book.xlsx');
 await assert.rejects(service.render({source:workbook,format:'xlsx'}),{code:'INVALID_ARGS'});
});

test('numbered Word URIs retain archived content and bare aliases resolve the current version',async t=>{
 const {service}=await setup(t),input=source();
 const first=await service.readResource({source:input,format:'docx',limit:1});
 assert.equal(first.source.version,1);
 const continuation={source:input,format:'docx',resourceUri:first.resourceUri,offset:2,limit:1};
 const next=await service.readResource(continuation);
 assert.equal(next.lines[0].text,'second');
 input.set('second','New first\nNew second');
 const archived=await service.readResource(continuation);
 assert.equal(archived.resourceUri,first.resourceUri);
 assert.deepEqual(archived.lines,next.lines);
 const fresh=await service.readResource({source:input,format:'docx',resourceUri:resourceUri(first.source.mount,'reading.txt')});
 assert.equal(fresh.source.version,2);
 assert.equal(fresh.lines[0].text,'New first');
 assert.deepEqual((await service.readResource(continuation)).lines,next.lines);
});
test('same filenames in different sources get isolated aliases and cannot cross provider identity',async t=>{
 const {service}=await setup(t),a=source('one/same.docx'),b=source('two/same.docx');
 const left=await service.readResource({source:a,format:'docx'}),right=await service.readResource({source:b,format:'docx'});
 assert.notEqual(parseResourceUri(left.resourceUri).mount,parseResourceUri(right.resourceUri).mount);
 await assert.rejects(service.readResource({source:a,format:'docx',resourceUri:right.resourceUri}),{code:'DOCUMENT_RESOURCE_ACCESS_DENIED'});
});
test('Word graph and projected resources survive service restart without rerunning source parser',async t=>{
 const {service,workspace}=await setup(t),input=source();
 const first=await service.readResource({source:input,format:'docx',limit:1});
 await service.close();
 const again=reopened(t,workspace,async()=>assert.fail('Published leaf should survive restart'));
 input.set('second','Changed after restart');
 const next=await again.readResource({source:input,format:'docx',resourceUri:first.resourceUri,offset:2,limit:1});
  assert.equal(next.lines[0].text,'second');
});

test('authorized child scopes share the same versioned Word source projection',async t=>{
 const {service}=await setup(t),input=source();
 const first=await service.readResource({source:input,format:'docx',limit:1});
 const other={...input,scope:'another-authorized-session'};
 const second=await service.readResource({source:other,format:'docx',limit:1});
 assert.equal(first.resourceUri,second.resourceUri);
 const next=await service.readResource({source:input,format:'docx',resourceUri:first.resourceUri,offset:2,limit:1});
 assert.equal(next.lines[0].text,'second');
});

test('tampered external Word projections fail closed instead of changing published source text',async t=>{
 const {service}=await setup(t),input=source();
 const first=await service.readResource({source:input,format:'docx'});
 const state=await service.resources.registry.load(first.source.mount),directory=await service.resources.registry.directory(state.mount);
 await writeFile(join(directory,state.word.projections['reading.txt']),JSON.stringify({lines:['tampered'],references:[],alerts:[]}));
 await assert.rejects(service.readResource({source:input,format:'docx',resourceUri:first.resourceUri}),{code:'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH'});
});

test('warm Word evidence is immutable while returned window metadata remains independent',async t=>{
 const {service}=await setup(t),input=source();
 const first=await service.readResource({source:input,format:'docx',limit:1});
 const state=await service.resources.registry.load(first.source.mount),word=service.resources.word;
 const before=await word.graph(state),again=await word.graph(state);
 assert.equal(before,again,'verified immutable graph is reused within the service');
 assert.ok(Object.isFrozen(before.objects[1].attributes));
 assert.throws(()=>{before.representations[0].text='poisoned';},TypeError);
 const bound=await service.resources.bind({source:input,format:'docx',intent:'text'});
 const left=await word.resource(bound,'reading.txt'),right=await word.resource(bound,'reading.txt');
 assert.equal(left.resource,right.resource,'persisted projection avoids repeated full JSON parsing');
 assert.ok(Object.isFrozen(left.resource.lines));
 first.references[0].label='poisoned navigation';
 first.facts.drawingsNotExtracted=999;
 const next=await service.readResource({source:input,format:'docx',resourceUri:first.resourceUri,offset:2,limit:1});
 assert.equal(next.resourceUri,first.resourceUri);assert.equal(next.lines[0].text,'second');
 assert.ok(next.references.every(ref=>ref.label!=='poisoned navigation'));
 assert.notEqual(next.facts.drawingsNotExtracted,999);
 const reference=Object.freeze({uri:first.resourceUri,label:'Frozen source link',kind:'text',status:'available',reason:null,inline:true,lines:Object.freeze([Object.freeze({start:1,end:1})])});
 const warning=Object.freeze({code:'SOURCE_WARNING',severity:'warning',message:'Frozen source warning'});
 const resource=Object.freeze({type:'text',lines:Object.freeze([first.resourceUri]),references:Object.freeze([reference]),alerts:Object.freeze([warning]),sealed:true});
 const window=windowCandidate(service.resources,state,'reading.txt',resource,1,1,first.source.version);
 window.references[0].label='caller label';window.alerts[0].message='caller warning';
 assert.equal(reference.label,'Frozen source link');assert.equal(warning.message,'Frozen source warning');
});

test('warm Word graph reuse continues verifying on-disk evidence and source identity',async t=>{
 const {service}=await setup(t),input=source();
 const first=await service.readResource({source:input,format:'docx'});
 const state=await service.resources.registry.load(first.source.mount),word=service.resources.word;
 await word.graph(state);
 await assert.rejects(word.graph({...state,source:{...state.source,sourceHash:'0'.repeat(64)}}),{code:'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH'});
 await writeFile(join(await service.resources.registry.directory(state.mount),state.word.graphArtifact),'tampered graph');
 await assert.rejects(service.readResource({source:input,format:'docx',resourceUri:first.resourceUri}),{code:'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH'});
});

test('the first Word reading is the leaf its scan stored and decodes no graph on the host',async t=>{
 const {service,calls}=await setup(t),input=source(),word=service.resources.word;
 const original=word.graph.bind(word);let graphReads=0;
 word.graph=async(...args)=>{graphReads++;return original(...args);};
 const first=await service.readResource({source:input,format:'docx',limit:1});
 assert.equal(first.lines[0].text,'A ⊆ B');assert.equal(graphReads,0,'the stored body reading carries the facts of its graph');
 const state=await service.resources.registry.load(first.source.mount);
 assert.match(state.word.graphArtifact,/^[0-9a-f]{64}\.jsonl$/);
 assert.equal(state.word.projections['reading.txt'],state.word.projections['reading.txt']);
 assert.equal((await service.readResource({source:input,format:'docx',resourceUri:first.root+'/reading.txt',limit:1})).lines[0].text,'A ⊆ B');
 assert.equal(graphReads,0);
 const index=await service.readResource({source:input,format:'docx',resourceUri:first.root+'/index.txt'});
 assert.ok(index.lines.length);assert.ok(graphReads>0,'another leaf is projected from the stored graph');
 assert.equal(calls.filter(op=>op==='word_build').length,1);
});

test('读取图头仍校验末尾对象行的字节，换图不复用前一代的质量',async t=>{
 const {service}=await setup(t),input=source(),registry=service.resources.registry;
 const first=await service.readResource({source:input,format:'docx'}),state=await registry.load(first.source.mount);
 const bound=await service.resources.bind({source:input,format:'docx',intent:'text'});
 const graph=await service.resources.word.graph(state);
 const changed=structuredClone(graph); changed.representations[0].sourceCoverage='partial';
 const other=await putGraph(registry,state,changed);
 await registry.locked(state.mount,current=>{current.word.graphArtifact=other;return current;});
 assert.equal((await service.resources.word.resource(bound,'meta/report.json')).resource.semanticQuality,'known-loss');
 await registry.locked(state.mount,current=>{current.word.graphArtifact=state.word.graphArtifact;return current;});
 const file=join(await registry.directory(state.mount),state.word.graphArtifact);
 const {appendFile}=await import('node:fs/promises'); await appendFile(file,'\n');
 await assert.rejects(service.readResource({source:input,format:'docx',resourceUri:first.root+'/meta/report.json'}),{code:'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH'});
});

test('concurrent first readings share one scan and both body routes read its stored leaf',async t=>{
 const {service,wordReader,calls}=await setup(t),input=source(),word=service.resources.word;
 const bound=await service.resources.bind({source:input,format:'docx',intent:'text'}),build=wordReader.build.bind(wordReader);
 let entered,release;const started=new Promise(resolve=>entered=resolve),gate=new Promise(resolve=>release=resolve);
 wordReader.build=async(...args)=>{entered();await gate;return build(...args);};
 const original=word.graph.bind(word);let graphReads=0;
 word.graph=async(...args)=>{graphReads++;return original(...args);};
 const statePromise=word.ensureGraph(bound);await started;
 const leftPromise=word.resource(bound,'reading.txt'),rightPromise=word.resource(bound,'reading.txt');
 release();const[state,left,right]=await Promise.all([statePromise,leftPromise,rightPromise]);
 assert.ok(state.word.graphArtifact);
 assert.ok(state.word.projections['reading.txt']);
 assert.equal(left.state.word.projections['reading.txt'],state.word.projections['reading.txt']);
 assert.equal(right.state.word.projections['reading.txt'],state.word.projections['reading.txt']);
 assert.deepEqual(left.resource.lines,['A ⊆ B','second','third']);assert.deepEqual(right.resource.lines,left.resource.lines);
 assert.equal(left.resource.wordReadSummary.graphArtifact,state.word.graphArtifact);
 assert.equal(graphReads,0);assert.equal(calls.filter(op=>op==='word_build').length,1);
});

test('a graph that is tampered with right after its publication fails the first reading',async t=>{
 const {service}=await setup(t),input=source(),registry=service.resources.registry,locked=registry.locked.bind(registry);
 let changed=false;
 registry.locked=async(...args)=>{
  const state=await locked(...args);
  if(!changed&&state?.word?.graphArtifact){
   changed=true;
   await writeFile(join(await registry.directory(state.mount),state.word.graphArtifact),'tampered after publication');
  }
  return state;
 };
 await assert.rejects(service.readResource({source:input,format:'docx'}),{code:'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH'});
 assert.equal(changed,true);
});

test('a body reading that exceeds its limits leaves the graph stored and fails where it is read',async t=>{
 const {service,calls}=await setup(t),input=source();
 service.config.maxArtifactBytes=8;
 await assert.rejects(service.readResource({source:input,format:'docx'}),{code:'DOCUMENT_TOO_LARGE'});
 const bound=await service.resources.bind({source:input,format:'docx',intent:'text'});
 const state=await service.resources.registry.load(bound.state.mount);
 assert.ok(state.word.graphArtifact);assert.deepEqual(state.word.projections,{});
 assert.equal(calls.filter(op=>op==='word_build').length,1);
 await assert.rejects(service.readResource({source:input,format:'docx'}),{code:'DOCUMENT_TOO_LARGE'});
 assert.equal(calls.filter(op=>op==='word_build').length,1,'the stored graph is not built again');
});

test('warm binding opens the frozen source lazily and verifies its persisted bytes',async t=>{
 const {service}=await setup(t),input=source();
 const first=await service.readResource({source:input,format:'docx'});
 const args={source:input,format:'docx',intent:'text',resourceUri:first.resourceUri};
 const frozen=await service.resources.bind(args),parts=[];
 input.set('changed-after-binding','later content');
 for await(const part of frozen.source.open())parts.push(part);
 assert.equal(Buffer.concat(parts).toString(),'A ⊆ B\nsecond\nthird');
 input.set('first','A ⊆ B\nsecond\nthird');
 const pending=await service.resources.bind(args);
 await writeFile(join(await service.resources.registry.directory(pending.state.mount),'source.bin'),'tampered frozen source');
 await assert.rejects(async()=>{for await(const _part of pending.source.open()){}},{code:'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH'});
});

test('verified Word graph reuse evicts old revisions and clears at service close',async t=>{
 const {service}=await setup(t),input=source();
 const bound=await service.resources.bind({source:input,format:'docx',intent:'text'});
 const state=await service.resources.word.ensureGraph(bound),word=service.resources.word;
 const first=await word.graph(state);
 for(let revision=1;revision<=9;revision++){
  const value=structuredClone(first);value.inventory.revision=revision;
  const artifact=await putGraph(service.resources.registry,state,value);
  await word.graph(state,artifact);
 }
 assert.notEqual(await word.graph(state),first,'old parsed revision is evicted');
 const retained=await word.graph(state);await service.close();
 assert.notEqual(await word.graph(state),retained,'service close releases parsed evidence');
});

async function changedGraph(service,input,change) {
 const bound=await service.resources.bind({source:input,format:'docx',intent:'text'});
 const state=await service.resources.word.ensureGraph(bound);
 const value=structuredClone(await service.resources.word.graph(state));
 await change(value,state);
 const artifact=await putGraph(service.resources.registry,state,value);
 await service.resources.registry.locked(state.mount,current=>{current.word.graphArtifact=artifact;current.word.projections={};});
 return bound;
}

test('meta/ir.json exports the source graph including unadmitted candidates', async t => {
 const { service } = await setup(t);
 const input = source();
 const bound = await changedGraph(service, input, graph => {
   const rep = { ...graph.representations[0], id: 'candidate', text: 'alternate', role: 'candidate', admission: 'rejected' };
   graph.objects[1].representationIds.push(rep.id);
   graph.representations.push(rep);
 });
 const resourceUri = service.resources.registry.uri(bound.state.mount, 'meta/ir.json');
 const result = await service.exportResource({ source:input,format:'docx',resourceUri,exportFormat:'json',includeEvidence:true });
 const ir = JSON.parse(result.mainFiles[0].data);
 assert.equal(ir.representations.find(r => r.id === 'candidate').text, 'alternate');
 assert.equal(ir.exportProjection, undefined);
});

test('native Word original export saves original bytes without parsing and includes scoped evidence when requested',async t=>{
 const {service,calls}=await setup(t),input=source();
 const out=await service.exportResource({source:input,format:'docx',exportFormat:'original',includeEvidence:true});
 assert.equal(out.main,'a #%.docx');assert.equal(out.selection,'original docx bytes');
 assert.equal(out.mainFiles[0].data.toString(),'A ⊆ B\nsecond\nthird');
 assert.equal(JSON.parse(out.evidenceFiles.find(f=>f.name==='coverage.json').data).originalBytesPreserved,true);
 assert.ok(!calls.includes('word_build'));
});

test('Word window facts and the issue ledger preserve source responsibility losses',async t=>{
 const {service}=await setup(t),input=source();
 await changedGraph(service,input,g=>{
  g.coverage={responsibilityCount:456,dispositions:{represented:432,unresolved:24},unexplainedPartCount:3};
  g.issues=Array.from({length:24},(_,i)=>({id:`i${i}`,code:'EMBEDDED_OBJECT_UNINTERPRETED',sourceId:`missing${i}`,message:'Stored object content has no text.',knownLoss:false}));
  for (let i=0;i<24;i++) {
   g.objects[0].childIds.push(`missing${i}`);
   g.objects.push({sourceId:`missing${i}`,kind:'unresolved',storyId:'body',parentId:g.objects[0].sourceId,route:`body/objects/${i+1}`,locator:{part:'word/document.xml',nodePath:[0,i+1]},
    childIds:[],attributes:{disposition:'unresolved'},representationIds:[],issueIds:[`i${i}`]});
  }
 });
 const result=await service.readResource({source:input,format:'docx'});
 assert.equal(result.facts.quality,'known-loss');
 assert.equal(result.facts.drawingsNotExtracted,undefined);
 const ledger=await service.readResource({source:input,format:'docx',resourceUri:`${result.root}/${result.diagnosticsRoute}`});
 assert.equal(ledger.lines.filter(line=>/EMBEDDED_OBJECT_UNINTERPRETED: 24 occurrences/.test(line.text)).length,1);
 assert.ok(ledger.lines.some(line=>line.text.includes('24 source issues')));
 const summary = ledger.lines.find(line => line.text.startsWith('[Summary]')).text;
 const entry = result.explore.find(item => item.route === 'issues.txt');
 assert.match(entry.summary, /24 actionable issues/);
 assert.ok(summary.includes(entry.summary));
});

test('Word marker paths open text evidence relative to the root', async t => {
 const {service} = await setup(t);
 const input = source();
 const object = (kind, route, attributes) => ({
  sourceId: kind, kind, route, storyId: 'body', parentId: 'p', childIds: [], attributes,
  locator: {kind: 'ooxml', part: 'word/document.xml', nodePath: [0]}, representationIds: [], issueIds: [],
 });
 const markers = [
  ['image unavailable', object('picture', 'body/figures/1', {disposition: 'unresolved'})],
  ['drawing not rendered', object('drawing', 'body/drawings/1', {disposition: 'unresolved'})],
  ['equation unreadable', object('equation', 'body/equations/1', {disposition: 'unresolved'})],
  ['field result missing', object('field', 'body/fields/1', {disposition: 'unresolved', resultStatus: 'missing'})],
 ];
 await changedGraph(service, input, g => {
  for (const [, item] of markers) {
   g.objects[0].childIds.push(item.sourceId);
   g.objects.push(item);
  }
  g.issues.push({id: 'drawing', code: 'DRAWING_CONTENT_UNSUPPORTED', sourceId: 'drawing', message: 'Unrendered drawing.'});
  g.objects[0].childIds.push('note');
  g.objects.push(object('note', 'body/notes/1', {disposition: 'represented', storyRef: 'comment', noteId: '2'}));
  const comment = { ...object('paragraph', 'comments/2/paragraphs/1', {}), parentId: null,
   storyId: 'comment', childIds: ['comment-text'] };
  g.objects.push(comment, { ...object('comment-text', 'comments/2/texts/1', {disposition: 'represented'}),
   kind: 'text', parentId: comment.sourceId, storyId: 'comment', representationIds: ['comment-rep'] });
  g.stories.push({id: 'comment', route: 'comments/2', kind: 'comment', rootIds: [comment.sourceId]});
  g.representations.push({ id: 'comment-rep', sourceId: 'comment-text', kind: 'text',
   text: 'comment source '.repeat(14), status: 'ready', admission: 'accepted' });
 });
 const read = args => service.readResource({source: input, format: 'docx', ...args});
 const result = await read({});
 assert.equal(result.facts.drawingsNotExtracted, 1);
 const body = result.lines.map(line => line.text).join('\n');
 for (const [label, route] of [
  ...markers.map(([label, item]) => [label, wordEvidencePath(item.route)]), ['comment 2', 'stories/comments/2/reading.txt'],
 ]) {
  const marker = markers.find(([, item]) => wordEvidencePath(item.route) === route);
  assert.ok(body.includes(marker ? `[${label} ${marker[1].sourceId}; see issues.txt]` : `[${label} ${route}]`), route);
  assert.ok(result.references.some(ref => ref.uri === `${result.root}/${route}`), route);
  assert.ok((await read({resourceUri: `${result.root}/${route}`})).lines.length, route);
 }
 assert.ok(!result.alerts.some(alert => alert.code === 'WORD_CONTENT_UNRESOLVED'));
});

test('ordinary Word JSON has direct reading text and an indexed source map and reads no XML from the package',async t=>{
 const {service,calls,evidence}=await setup(t),input=source();
 await changedGraph(service,input,g=>{
  g.objects[0].attributes.sourceXmlKind='reserialized-fragment';
  evidence.xml.set(place(g.objects[0]),'<p>'+('namespace '.repeat(1000))+'</p>');
 });
 const out=await service.exportResource({source:input,format:'docx',exportFormat:'json',includeEvidence:true});
 const data=JSON.parse(out.mainFiles[0].data);
 assert.equal(data.scope,'reading.txt');assert.match(data.text,/A ⊆ B/);assert.equal(data.objects,undefined);
 assert.ok(out.mainFiles[0].data.length<3000);
 const map=JSON.parse(out.evidenceFiles.find(f=>f.name==='source-map.json').data);
 assert.equal(map.projection,'reading.txt');assert.equal(map.spanColumns[0],'source');assert.ok(map.spans.every(span=>Number.isInteger(span[0])&&span.length===7));
 assert.ok(map.sources.some(item=>item.sourceId==='t'&&item.locator.part==='word/document.xml'));
 assert.ok(!out.evidenceFiles.some(file=>file.name.endsWith('.xml')));assert.ok(!calls.includes('word_source_xml'));
});

test('the XML of a source object is read from the stored package for its leaf, its data and its xml export',async t=>{
 const {service,calls,evidence,wordReader}=await setup(t),input=source(),xml='<w:p xmlns:w="urn:fixture"><w:r/></w:p>';
 const bound=await changedGraph(service,input,g=>{
  g.objects[0].attributes.sourceXmlKind='reserialized-fragment';evidence.xml.set(place(g.objects[0]),xml);
 });
 const uri=route=>service.resources.registry.uri(bound.state.mount,route),read=route=>service.readResource({source:input,format:'docx',resourceUri:uri(route)});
 const data=await read('meta/objects/body/paragraphs/1/record.json'),object=JSON.parse(data.lines.map(line=>line.text).join('\n'));
 assert.deepEqual(object.sourceEvidence,{state:'ready',kind:'reserialized-fragment',completeness:'full-subtree',byteIdenticalToSource:false,route:'meta/objects/body/paragraphs/1/source.xml'});
 assert.equal(object.object.sourceXml,undefined);assert.ok(!calls.includes('word_source_xml'),'the data of an object names its XML without reading it');
 const requests=[],sourceXml=wordReader.sourceXml.bind(wordReader);
 wordReader.sourceXml=async(stored,targets,signal)=>{requests.push({stored,targets});return sourceXml(stored,targets,signal);};
 const leaf=await read('meta/objects/body/paragraphs/1/source.xml');
 assert.deepEqual(leaf.lines.map(line=>line.text),['[Reserialized source subtree; not byte-identical to original part]',xml]);
 const state=await service.resources.registry.load(bound.state.mount);
 assert.equal(requests.length,1);assert.equal(requests[0].stored.sha256,state.source.sourceHash);assert.match(requests[0].stored.file,/source\.bin$/);
 assert.deepEqual(requests[0].targets.map(target=>target.locator),[{kind:'ooxml',part:'word/document.xml',nodePath:[0,0]}]);
 const exported=await service.exportResource({source:input,format:'docx',resourceUri:uri('meta/objects/body/paragraphs/1/source.xml'),exportFormat:'xml'});
 assert.equal(exported.main,'source.xml');assert.equal(exported.mainFiles[0].data.toString(),xml);
 assert.ok(exported.alerts.some(alert=>alert.code==='WORD_RESERIALIZED_SOURCE'));
 const bundle=await service.exportResource({source:input,format:'docx',resourceUri:uri('meta/objects/body/paragraphs/1/record.json'),exportFormat:'json',includeEvidence:true});
 assert.equal(JSON.parse(bundle.mainFiles[0].data).sourceEvidence.relativePath,'objects/body/paragraphs/1/source.xml');
 assert.equal(bundle.evidenceFiles.find(file=>file.name==='objects/body/paragraphs/1/source.xml').data.toString(),xml);
 await assert.rejects(read('meta/objects/body/texts/1/source.xml'),{code:'DOCUMENT_RESOURCE_NOT_FOUND'});
 evidence.xml.clear();
 await assert.rejects(read('meta/objects/body/paragraphs/1/source.xml'),{code:'DOCUMENT_RESOURCE_NOT_FOUND'});
 await assert.rejects(service.exportResource({source:input,format:'docx',resourceUri:uri('meta/objects/body/paragraphs/1/source.xml'),exportFormat:'xml'}),{code:'DOCUMENT_RESOURCE_NOT_FOUND'});
});

test('Word text and semantic exports keep preview positions and local evidence, including preview failures',async t=>{
 const {service,evidence}=await setup(t),input=source("John's document.docx");
 const png=await fixturePng();
 await changedGraph(service,input,async(g,state)=>{
  const artifact=await service.resources.registry.putBytes(state,png,'png');
  const obj={sourceId:'image1',kind:'object',storyId:'body',parentId:'p',route:'body/objects/1',locator:{part:'word/document.xml',nodePath:[0,1]},childIds:[],attributes:{sourceXmlKind:'reserialized-fragment'},representationIds:['preview'],issueIds:[]};
  evidence.xml.set(place(obj),'<object/>');
  g.objects[0].childIds.push(obj.sourceId);g.objects.push(obj);
  g.representations.push({id:'preview',sourceId:obj.sourceId,kind:'static-image',role:'preview',status:'ready',admission:'accepted',artifact:{path:artifact,sha256:hash(png),width:20,height:10}});
  g.objects[0].childIds.push('tail');g.objects.push({...g.objects[1],sourceId:'tail',route:'body/texts/2',attributes:{text:' END',disposition:'represented'},representationIds:['tail-text']});
  g.representations.push({id:'tail-text',sourceId:'tail',kind:'text',status:'ready',admission:'accepted',text:' END'});
 });
 for(const format of ['text','markdown','html']) {
  const out=await service.exportResource({source:input,format:'docx',exportFormat:format,include_assets:true,includeEvidence:true});
  const body=out.mainFiles[0].data.toString();
  assert.match(body,/assets\/image-001\.png/);
  assert.doesNotMatch(body,/Diagnostics:/);
  assert.ok(out.assetFiles.some(f=>f.name==='image-001.png'));
  const local=JSON.parse(out.evidenceFiles.find(f=>f.name==='objects/body/objects/1/record.json').data);
  assert.equal(local.sourceEvidence.relativePath,'objects/body/objects/1/source.xml');
  assert.equal(out.evidenceFiles.find(f=>f.name===local.sourceEvidence.relativePath).data.toString(),'<object/>');
  if(format==='html')assert.match(body,/<img[^>]*src="assets\/image-001.png"/);
  if(format==='markdown')assert.match(body,/!\[[^\]]+\]\(assets\/image-001.png\)/);
  const map=JSON.parse(out.evidenceFiles.find(file=>file.name==='source-map.json').data);
  const plain=(format==='text'?out.mainFiles[0]:out.evidenceFiles.find(file=>file.name==='reading.txt')).data.toString().split('\n');
  const tail=map.sources.findIndex(item=>item.sourceId==='tail'),span=map.spans.find(span=>span[0]===tail);
  assert.equal(Array.from(plain[span[1]-1]).slice(span[3],span[4]).join(''),' END');
 }
 service.resources.word.savedPreview=async()=>{throw new DocumentError('DOCUMENT_IMAGE_FAILED','Synthetic decoder failure');};
 for(const format of ['text','markdown','html']) {
  const out=await service.exportResource({source:input,format:'docx',exportFormat:format,include_assets:true,includeEvidence:true});
  const body=out.mainFiles[0].data.toString();
  assert.equal(out.coverage.assets,'partial');
  assert.doesNotMatch(body,/Diagnostics:/);
  assert.doesNotMatch(body,/<img[^>]+unavailable\.txt|!\[[^\]]*\]\([^)]*unavailable\.txt/);
  assert.ok(JSON.parse(out.evidenceFiles.find(f=>f.name==='issues.json').data).some(issue=>issue.code==='WORD_PREVIEW_EXPORT_FAILED'));
  assert.equal(out.assetFiles.length,0);
  assert.equal(out.assetRecords[0].status,'unavailable');
  assert.match(out.assetRecords[0].message,/Synthetic decoder failure/);
 }
});

test('Word exports share identical previews and embedded parts while preserving each source identity',async t=>{
 const {service,calls,evidence}=await setup(t),input=source(),payload=Buffer.from([0xff,0xfe,0,0x80]),preview=await fixturePng();
 const sourceXml='<object>'+('source evidence '.repeat(1000))+'</object>';
 await changedGraph(service,input,async(g,state)=>{
  const artifact=await service.resources.registry.putBytes(state,preview,'png');
  for (const index of [1,2]) {
   const sourceId=`shared${index}`,route=`body/objects/${index}`,part=`word/embeddings/ole${index}.bin`;
   g.objects[0].childIds.push(sourceId);
   g.objects.push({sourceId,kind:'object',storyId:'body',parentId:'p',route,locator:{part:'word/document.xml',nodePath:[index]},childIds:[],
    attributes:{sourceXmlKind:'reserialized-fragment',embeddedSources:[{part,origin:'original',packageSha256:state.source.sourceHash,bytes:payload.length,sha256:hash(payload),encoding:'package-part'}]},
    representationIds:[`preview${index}`],issueIds:[]});
   evidence.xml.set(place(g.objects.at(-1)),sourceXml);evidence.parts.set(part,payload);
   g.representations.push({id:`preview${index}`,sourceId,kind:'static-image',role:'preview',status:'ready',admission:'accepted',artifact:{path:artifact,sha256:hash(preview),width:20,height:10}});
  }
 });
 await service.readResource({source:input,format:'docx'});
 const loadGraph=service.resources.word.graph.bind(service.resources.word);let graphLoads=0;
 service.resources.word.graph=(...args)=>{graphLoads++;return loadGraph(...args);};
 const out=await service.exportResource({source:input,format:'docx',exportFormat:'markdown',includeEvidence:true});
 assert.equal(graphLoads,1,'all preview assets share the export graph');
 assert.equal(calls.filter(op=>op==='word_parts').length,1,'the parts of a bundle are read from the package together');
 assert.equal(calls.filter(op=>op==='word_source_xml').length,1,'the XML of a bundle is read from the package together');
 assert.equal(out.assetFiles.filter(file=>file.name.endsWith('.png')).length,1);
 assert.equal(out.evidenceFiles.filter(file=>file.name.endsWith('.bin')).length,1);
 const embedded=JSON.parse(out.evidenceFiles.find(file=>file.name==='embedded-sources.json').data);
 assert.deepEqual(embedded.map(item=>item.sourceId),['shared1','shared2']);assert.equal(embedded[0].relativePath,embedded[1].relativePath);
 assert.deepEqual(embedded.map(item=>item.status),['available','available']);
 const copied=out.evidenceFiles.find(file=>file.name===embedded[0].relativePath);assert.equal(copied.encoding,'binary');assert.deepEqual(copied.data,payload);
 assert.equal(out.assetRecords.length,2);assert.equal(out.assetRecords[0].relativePath,out.assetRecords[1].relativePath);assert.notEqual(out.assetRecords[0].sourceRoute,out.assetRecords[1].sourceRoute);
 const readingText=out.evidenceFiles.find(file=>file.name==='reading.txt').data.toString();
 assert.ok(readingText.includes('[image figures/1/image.png]: assets/image-001.png'));
 assert.ok(readingText.includes('[image figures/2/image.png]: assets/image-001.png'));
 for (const index of [1,2]) {
  const data=JSON.parse(out.evidenceFiles.find(file=>file.name===`objects/body/objects/${index}/record.json`).data);
  assert.equal(data.sourceEvidence.relativePath,`objects/body/objects/${index}/source.xml`);
  assert.equal(out.evidenceFiles.find(file=>file.name===data.sourceEvidence.relativePath).data.toString(),sourceXml);
  assert.deepEqual(data.payload, {route: `meta/objects/body/objects/${index}/payload.bin`, format: 'original'});
  const raw = await service.exportResource({source: input, format: 'docx', resourceUri: service.resources.registry.uri(out.source.mount, data.payload.route), exportFormat: 'original'});
  assert.equal(raw.main, 'payload.bin');
  assert.deepEqual(raw.mainFiles[0].data, payload);
  const source=data.object.attributes.embeddedSources[0];assert.equal(source.encoding,'package-part');assert.equal(source.part,`word/embeddings/ole${index}.bin`);
 }
});

test('an embedded part that the stored package no longer yields is reported without refusing the export',async t=>{
 const {service,evidence}=await setup(t),input=source(),payload=Buffer.from('embedded part bytes');
 const part=(name,extra={})=>({part:name,origin:'original',bytes:payload.length,sha256:hash(payload),encoding:'package-part',...extra});
 await changedGraph(service,input,(g,state)=>{
  g.objects.push({sourceId:'o',kind:'object',storyId:'body',parentId:'p',route:'body/objects/1',locator:{part:'word/document.xml',nodePath:[1]},childIds:[],representationIds:[],issueIds:[],
   attributes:{disposition:'unresolved',embeddedSources:[part('word/embeddings/kept.bin',{packageSha256:state.source.sourceHash}),part('word/embeddings/missing.bin',{packageSha256:state.source.sourceHash}),
    part('word/embeddings/changed.bin',{packageSha256:state.source.sourceHash}),part('word/embeddings/foreign.bin',{packageSha256:'f'.repeat(64)})]}});
  g.objects[0].childIds.push('o');
 });
 for(const name of ['kept','foreign'])evidence.parts.set(`word/embeddings/${name}.bin`,payload);
 evidence.parts.set('word/embeddings/changed.bin',Buffer.from('other bytes of a part'));
 const out=await service.exportResource({source:input,format:'docx',exportFormat:'text',includeEvidence:true});
 const manifest=JSON.parse(out.evidenceFiles.find(file=>file.name==='embedded-sources.json').data);
 assert.deepEqual(manifest.map(item=>item.status),['available','unavailable','unavailable','unavailable']);
 assert.deepEqual(out.evidenceFiles.find(file=>file.name===manifest[0].relativePath).data,payload);
 assert.match(manifest[1].error,/cannot be read from the stored source package/);
 assert.match(manifest[2].error,/do not match their declared size or SHA-256/);
 assert.match(manifest[3].error,/cannot be read from the stored source package/);
 assert.equal(out.alerts.filter(alert=>alert.code==='WORD_EMBEDDED_SOURCE_EXPORT_FAILED').length,3);
 assert.match(out.mainFiles[0].data.toString(),/A ⊆ B/);
});

test('layout failure recovery is readable and never retries the failed renderer',async t=>{
 const {service}=await setup(t),input=source();
 const read=await service.readResource({source:input,format:'docx'});
 let conversions=0;service.officePdf.convert=async()=>{conversions++;throw new DocumentError('DOCUMENT_RENDER_FAILED','Synthetic Office failure');};
 let error;
 try{await service.readResource({source:input,format:'docx',resourceUri:read.resourceUri.replace('reading.txt','layout/index.txt')});}catch(caught){error=caught;}
 assert.match(error.details.recovery.file_path,/layout\/recovery.txt$/);
 const recovery=await service.readResource({source:input,format:'docx',resourceUri:error.details.recovery.file_path});
 assert.equal(conversions,1);assert.match(recovery.lines.map(line=>line.text).join('\n'),/Synthetic Office failure/);
 assert.match(recovery.lines.map(line=>line.text).join('\n'),/"format":"original"/);
});

test('rendered Word PNG export uses unified page naming and audit evidence when requested',async t=>{
 const {service}=await setup(t,undefined,fixtureOffice),input=source();
 service.resources.word.renderBatch=async(bound,requested)=>({
  items: resolvePages(requested, 2, 2).map(page => ({
   image: Buffer.from('png'), width: 100, height: 200, page,
   resourceUri: service.resources.registry.uri(bound.state.mount, `layout/pages/${page}/image.png`),
   source: service.resources.sourceDto(bound.state, bound.version),
   mount: bound.state.mount, evidenceKind: 'rendered-page',
   label: { format: 'docx', unitKind: 'page', index: page, total: 2, evidence: 'rendered page' },
   representation: 'word-layout-image', alerts: [],
  })),
  root: service.resources.registry.uri(bound.state.mount, ''),
  source: service.resources.sourceDto(bound.state, bound.version),
  dpi: 144, unitTotal: 2, alerts: [],
 });
 const out=await service.exportResource({source:input,format:'docx',exportFormat:'png',pages:'1,2',includeEvidence:true});
 assert.equal(out.main,null);
 assert.deepEqual(out.mainFiles.map(f=>f.name),['page-0001.png','page-0002.png']);
 assert.equal(out.selection,'pages 1,2');
 assert.equal(out.representation,'word-layout-image');
 assert.equal(JSON.parse(out.evidenceFiles.find(f=>f.name==='coverage.json').data).objectToPageMapping,'unknown');
});

test('Word freezes layout pages at document-image resolution and bounds whole PNG exports',async t=>{
 const {service}=await setup(t,undefined,fixtureOffice);
 const input=source();
 input.set('v1',documentPackage());
 const args={source:input,format:'docx'};
 service.config.renderDpi=72;
 service.config.maxDocumentPages=1;
 service.rendererWorker=new PdfWorker(service.config,service.root);
 const pdf=pdfDocumentBytes([[],[{commands:'0 0 1 rg 0 0 96 72 re f'}]],{mediaBox:[0,0,96,72]});
 service.officePdf.convert=async()=>({pdf});
 await assert.rejects(service.exportResource({...args,exportFormat:'png',pages:'1-'}),{code:'DOCUMENT_TOO_LARGE'});
 const first=await service.renderResource({...args,page:2,imageLimits:{maxImageDimension:8}});
 assert.deepEqual([first.width,first.height],[96,72]);
 const replay=await service.renderResource({...args,resourceUri:first.resourceUri});
 assert.deepEqual(replay.image,first.image);
 const exported=await service.exportResource({...args,exportFormat:'png',pages:'2'});
 const image=exported.mainFiles.find(file=>file.name===exported.main);
 assert.deepEqual([image.width,image.height],[96,72]);
 assert.deepEqual(image.data,first.image);
});

test('native Word images rebind the existing alias to the current Host and a frozen URI stays readable offline', async t => {
 let mounted;
 const conversions = [];
 const provider = (generation, color) => ({ generation, async convert(request, signal) {
  await request.source.read(signal, 1024 * 1024);
  conversions.push(generation);
  const pdf = pdfDocumentBytes([[{ commands: color + ' rg 0 0 96 72 re f' }]], { mediaBox: [0,0,96,72] });
  return { pdf, generation, cacheKey: generation, missingFonts: [] };
 } });
 const {service} = await setup(t, undefined, () => mounted);
 const input = source();
 input.set('v1', documentPackage());
 const args = { source: input, format: 'docx' };
 service.rendererWorker = new PdfWorker(service.config, service.root);
 const text = await service.readResource(args);
 mounted = provider('first', '1 0 0');
 const first = await service.renderResource({ ...args, page: 1 });
 assert.equal(first.source.mount, text.source.mount);
 mounted = undefined;
 assert.deepEqual((await service.renderResource({ ...args, resourceUri: first.resourceUri })).image, first.image);
 const legacy = await service.renderResource({ ...args, resourceUri: first.resourceUri.replace(/\.png$/, '') });
 assert.equal(legacy.resourceUri, first.resourceUri);
 assert.deepEqual(legacy.image, first.image);
 await assert.rejects(service.renderResource({ ...args, page: 1 }), { code: 'DOCUMENT_BACKEND_UNAVAILABLE' });
 mounted = provider('second', '0 0 1');
 const second = await service.renderResource({ ...args, page: 1 });
 assert.equal(first.source.mount, second.source.mount);
 assert.ok(first.source.version < second.source.version);
 assert.notDeepEqual(first.image, second.image);
 assert.deepEqual((await service.renderResource({ ...args, resourceUri: first.resourceUri })).image, first.image);
 assert.deepEqual(conversions, ['first', 'second']);
});

test('Word PNG export enforces cumulative artifact byte budget during batch render', async t=>{
 const {service}=await setup(t,undefined,fixtureOffice);
 const args={source:source(),format:'docx',exportFormat:'png',pages:'1-'};
 service.resources.word.ensureLayout=async bound=>({...bound.state,word:{...bound.state.word,layout:{pageCount:5,pdfArtifact:'layout.pdf',warnings:[],fingerprint:'fp'}}});
 const originalBytes=service.resources.registry.bytes.bind(service.resources.registry);
 service.resources.registry.bytes=async(state,name,...rest)=>name==='layout.pdf'?Buffer.from('%PDF-synthetic'):originalBytes(state,name,...rest);
 service.renderPdfPages=async request=>{
  const png=Buffer.alloc(8);
  const items=[];
  let total=0;
  for(const page of request.pages){
   total+=png.length;
   if(total>request.maxTotalImageBytes)throw new DocumentError('DOCUMENT_TOO_LARGE','Rendered pages exceed total image budget.');
   items.push({image:png,width:1,height:1,page,pageCount:5,dpi:144,renderFingerprint:'fp',warnings:[]});
  }
  return {items,pageCount:5,dpi:144};
 };
 for(const budget of [15,16]){
  service.config.maxArtifactBytes=budget;
  await assert.rejects(service.exportResource(args),{code:'DOCUMENT_TOO_LARGE'});
 }
});

test('concurrent Word layout images return the bytes published under their shared URI', {timeout:10000}, async t=>{
 const {service,worker}=await setup(t,undefined,fixtureOffice);
 const args={source:source(),format:'docx',page:1};
 service.officePdf.convert=async()=>({pdf:Buffer.from('%PDF-layout')});
 worker.request=async op=>{assert.equal(op,'inspect');return {pageCount:1};};
 const both=Promise.withResolvers();
 let renders=0;
 service.derive=async()=>{
  const index=++renders;
  if(index===2)both.resolve();
  await both.promise;
  return {image:Buffer.from('candidate '+index),page:1,pageCount:1,width:20,height:20};
 };
 const [first,second]=await Promise.all([service.renderResource(args),service.renderResource(args)]);
 assert.equal(renders,2);
 assert.equal(first.resourceUri,second.resourceUri);
 assert.deepEqual(first.image,second.image);
 const replay=await service.renderResource({...args,page:undefined,resourceUri:first.resourceUri});
 assert.deepEqual(replay.image,first.image);
});

test('DOC layout exposes conversion preparation from the frozen PDF', async t => {
 const {service,worker}=await setup(t,undefined,fixtureOffice);
 const input=source('prepared.doc'), {bytes}=docCachedPictureFixture({picture:docPicfPngFixture()});
 input.set('doc',bytes);
 const preparation={schema:'doc-field-visibility',sourceSha256:hash(bytes),preparedSha256:'f'.repeat(64),recordCount:2};
 let conversions=0;
 service.officePdf.convert=async()=>{
  conversions++;
  return {pdf:Buffer.from('%PDF-prepared'),inspection:{docFieldVisibilityPreparation:preparation}};
 };
 const request=worker.request.bind(worker);
 worker.request=async op=>op==='inspect'?{pageCount:1}:request(op);
 service.derive=async()=>({image:Buffer.from('prepared page'),page:1,pageCount:1,width:20,height:20});
 const args={source:input,format:'doc'};
 const first=await service.renderResource({...args,page:1});
 const metadataUri=service.resources.registry.uri(first.mount,'meta/report.json');
 const metadata=await service.readResource({...args,resourceUri:metadataUri});
 assert.deepEqual(first.docFieldVisibilityPreparation,preparation);
 assert.deepEqual(JSON.parse(metadata.lines.map(line=>line.text).join('\n')).layout.docFieldVisibilityPreparation,preparation);
 assert.equal(conversions,1);
});

test('Word layout reading and original native text share PDF page extraction and image recovery',async t=>{
 const calls=[];
 const pdfTextWorker={async request(op,args){
  if(op==='health')return nativePdfHealth(args.config);
  assert.equal(op,'pdf_text_page');assert.equal(args.format,'pdf');calls.push(args.page);
  if(args.page===2)throw new DocumentError('DOCUMENT_PARSE_FAILED','Synthetic PDF text failure');
  return writePdfNativeFixture(args,{texts:['Saved body on rendered page\n[page 1]\n','Page two\n','']});
 },async dispose(){}};
 const {service,worker}=await setup(t,pdfTextWorker),input=source();
 service.config.maxDocumentPages=1;
 let inspections=0;
 const request=worker.request.bind(worker);
 worker.request=async(op,args)=>{
  if(op!=='inspect')return request(op,args);
  assert.equal(args.format,'pdf');
  assert.equal(args.config.maxDocumentPages,1);
  assert.equal(args.pageLimit,false);
  inspections++;
  return {format:'pdf',pageCount:3,warnings:[]};
 };
 service.officePdf.convert=async()=>({pdf:Buffer.from('%PDF-synthetic'),inspection:{warnings:['Synthetic layout limitation']}});
 const bound=await service.resources.bind({source:input,format:'docx',intent:'text'});
 const uri=route=>service.resources.registry.uri(bound.state.mount,route);
 const read=page=>service.readResource({source:input,format:'docx',resourceUri:uri(`layout/pages/${page}/reading.txt`)});
 const blank=await read(3);
 assert.match(blank.lines.map(line=>line.text).join('\n'),/visual-only page/);
 const index=await service.readResource({source:input,format:'docx',resourceUri:uri('layout/index.txt'),modelRead:true});
 const listing=index.lines.map(line=>line.text).join('\n');
 assert.equal(listing.match(/mapping unknown/gu).length,1);
 assert.doesNotMatch(listing,/docio:\/\//u);
 assert.match(listing,/^layout\/pages\/2$/mu);
 const links=index.references.filter(item=>item.uri.includes('/layout/pages/2/'));
 assert.deepEqual(links.map(item=>item.kind),['image','text']);
 for(const item of links)assert.equal(item.lines[0].start,index.lines.find(line=>line.text === 'layout/pages/2').number);
 assert.ok(blank.alerts.some(alert=>alert.code==='PDF_NO_NATIVE_TEXT'));
 assert.equal(blank.diagnosticsRoute,'issues.txt');
 const diagnostics=await service.readResource({source:input,format:'docx',resourceUri:uri('meta/layout/pages/3/report.json')});
 const report=JSON.parse(diagnostics.lines.map(line=>line.text).join('\n'));
 assert.equal(report.diagnostics.page,3);
 assert.ok(report.diagnostics.alerts.some(alert=>alert.code==='PDF_NO_NATIVE_TEXT'));
 assert.equal(diagnostics.diagnosticsRoute,'issues.txt');
 const meta=await service.readResource({source:input,format:'docx',resourceUri:uri('meta/report.json')});
 assert.ok(JSON.parse(meta.lines.map(line=>line.text).join('\n')).layout.warnings.includes('Synthetic layout limitation'));
 assert.equal(blank.references.find(ref=>ref.kind==='image').uri,blank.root+'/layout/pages/3/image.png');
 const first=await read(1);
 assert.match(first.lines.map(line=>line.text).join('\n'),/text layer of the rendered page; source-object mapping unknown\nSaved body on rendered page/);
 assert.equal(first.references.find(ref=>ref.kind==='image').uri,first.root+'/layout/pages/1/image.png');
 const model=await service.readResource({source:input,format:'docx',resourceUri:uri('layout/pages/1/reading.txt'),modelRead:true});
 assert.equal(model.lines[0].text,'[page 1]');
 assert.deepEqual(model.lines.slice(1,-1),first.lines.slice(1,-1));
 assert.equal(model.lines.at(-1).text, 'Image recovery: layout/pages/1/image.png');
 assert.equal((await read(1)).lines[0].text,first.lines[0].text);
 const nativeArgs={source:input,format:'docx',resourceUri:uri('meta/layout/pages/1/native.txt')};
 const native=await service.readResource(nativeArgs);
 assert.ok(native.lines.some(line=>line.text==='[page 1]'));
 assert.ok(first.lines.some(line=>line.text==='\\[page 1]'));
 assert.equal(native.references.find(ref=>ref.kind==='image').uri,native.root+'/layout/pages/1/image.png');
 const nativeJson=await service.exportResource({...nativeArgs,exportFormat:'json'});
 const saved=JSON.parse(nativeJson.mainFiles[0].data);
 assert.equal(saved.page,1);
 assert.equal(saved.text,'Saved body on rendered page\n[page 1]\n');
 assert.deepEqual(calls,[3,1]);
 const second=await read(2);
 assert.match(second.lines.map(line=>line.text).join('\n'),/DOCUMENT_PARSE_FAILED: Synthetic PDF text failure/);
 assert.equal(second.references.find(ref=>ref.kind==='image').uri,second.root+'/layout/pages/2/image.png');
 assert.equal(inspections,1);
});

test('missing static source pictures mark export assets partial without refusing readable text',async t=>{
 const {service,evidence}=await setup(t),input=source();
 const bound=await changedGraph(service,input,g=>{
  g.objects.push({sourceId:'unreadable',kind:'picture',storyId:'body',parentId:'p',route:'body/figures/1',locator:{part:'word/document.xml',nodePath:[1]},childIds:[],attributes:{disposition:'unresolved',sourceXmlKind:'reserialized-fragment'},representationIds:[],issueIds:[]});
  evidence.xml.set(place(g.objects.at(-1)),'<picture/>');
  g.objects[0].childIds.push('unreadable');
 });
 const out=await service.exportResource({source:input,format:'docx',exportFormat:'text',include_assets:true});
 assert.equal(out.coverage.assets,'partial');assert.match(out.mainFiles[0].data.toString(),/A ⊆ B/);
 assert.equal(out.assetRecords[0].sourceRoute,'body/figures/1');assert.equal(out.assetRecords[0].status,'unavailable');
 assert.ok(out.alerts.some(alert=>alert.code==='WORD_SOURCE_PREVIEW_UNAVAILABLE'));
 const recovery=await service.exportResource({source:input,format:'docx',resourceUri:service.resources.registry.uri(bound.state.mount,'meta/figures/1/record.json'),exportFormat:'text',includeEvidence:true});
 assert.equal(recovery.evidenceFiles.find(file=>file.name==='objects/body/figures/1/source.xml').data.toString(),'<picture/>');
});

test('unconverted embedded bytes are portable, hash checked and scoped across export formats when evidence enabled',async t=>{
 const {service}=await setup(t),input=source(),payload=Buffer.from('original object bytes');
 await changedGraph(service,input,g=>{
  g.objects.push({sourceId:'o',kind:'object',storyId:'body',parentId:'p',route:'body/objects/1',locator:{part:'word/document.xml',nodePath:[1]},childIds:[],attributes:{disposition:'unresolved',embeddedMath:[{code:'AXMATH_UNKNOWN_RECORD',message:'Unknown record 77',offset:31,part:'word/embeddings/ole1.bin'}],embeddedSources:[{part:'word/embeddings/ole1.bin',bytes:payload.length,sha256:hash(payload),encoding:'base64',data:payload.toString('base64')}]},representationIds:[],issueIds:[]});
  g.objects[0].childIds.push('o');
 });
 for(const format of ['text','markdown','html','json']){
  const out=await service.exportResource({source:input,format:'docx',exportFormat:format,includeEvidence:true});
  const manifest=JSON.parse(out.evidenceFiles.find(f=>f.name==='embedded-sources.json').data);
  assert.deepEqual(out.evidenceFiles.find(f=>f.name===manifest[0].relativePath).data,payload);
  assert.equal(manifest[0].status,'available');assert.equal(manifest[0].sourceId,'o');
  assert.match(out.mainFiles[0].data.toString(),/Unknown record 77/);
 }
 const root = (await service.readResource({source:input,format:'docx'})).root;
 const raw = {source:input, format:'docx', resourceUri: root + '/meta/objects/body/objects/1/payload.bin'};
 const handle = await service.readResource(raw);
 assert.match(handle.lines[0].text, /format="original"/);
 assert.deepEqual((await service.exportResource({...raw, exportFormat:'original'})).mainFiles[0].data,payload);
 await changedGraph(service,input,g=>{
  g.objects.find(object=>object.sourceId==='o').attributes.embeddedSources=[{part:'word/embeddings/bad.bin',bytes:1,sha256:hash(payload),encoding:'base64',data:'YQ=='}];
 });
 await assert.rejects(service.exportResource({...raw, exportFormat:'original'}), {code:'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH'});
 const failed=await service.exportResource({source:input,format:'docx',exportFormat:'text',includeEvidence:true});
 assert.doesNotMatch(failed.mainFiles[0].data.toString(),/Diagnostics:/);
 assert.ok(failed.alerts.some(a=>a.code==='WORD_EMBEDDED_SOURCE_EXPORT_FAILED' && /do not match their declared size or SHA-256/.test(a.message)));
 assert.ok(!failed.evidenceFiles.some(f=>f.name==='embedded/body/texts/1/embedded-1.bin'));
});

function windowOfWordLeaf(service, bound, route, offset, limit) {
  return service.resources.word.read(bound, route, (state, path, resource) =>
    windowCandidate(service.resources, state, path, resource, offset, limit, bound.version));
}

test('original binary reading stays independent when a fresh source read retries normalization',async t=>{
 const {service}=await setup(t),input=source('retry.doc');
 const args={source:input,format:'doc'};
 const {registry,word}=service.resources;
 const bound=await service.resources.bind({ ...args,intent:'text' });
 const original=graph('A ⊆ B\nsecond\nthird');
 original.source={format:'doc',origin:'original-binary',originalSha256:bound.state.source.sourceHash};
 original.objects[1].route='binary/body/texts/1';
 original.normalization={execution:'blocked-or-failed',fallback:'original-binary-static',failure:{code:'DOCUMENT_TIMEOUT',retryable:true}};
 const artifact=await putGraph(registry,bound.state,original);
 await registry.locked(bound.state.mount,state=>{
  state.word={generation:'binary-fallback',graphArtifact:artifact,projections:{},retryNormalization:true};
 });
 let retries=0;
 word.ensureGraph=async request=>{
  const state=await registry.load(request.state.mount);
  if(state.word?.graphArtifact)return state;
  retries++;
  const normalized=graph('Recovered normalized content');
  normalized.source={format:'docx',origin:'normalized',originalSha256:state.source.sourceHash};
  normalized.normalization={sourceArtifact:'normalized.docx'};
  const graphArtifact=await putGraph(registry,state,normalized);
  return registry.locked(state.mount,current=>{
   current.word={generation:'normalized-retry',graphArtifact,projections:{}};
   return current;
  });
 };
 const root=resourceUri(bound.state.alias,'',bound.version);
 const read=(route,extra={})=>service.readResource({...args,resourceUri:`${root}/${route}`,...extra});
 await assert.rejects(read('normalization/source.docx'),{code:'DOCUMENT_INVALID_URI'});
 const fallback=await read('reading.txt',{limit:1});
 const binaryRoute='binary/reading.txt',objectRoute='binary/meta/objects/body/texts/1/record.json';
 assert.equal((await read(binaryRoute,{limit:1})).lines[0].text,'A ⊆ B');
 const originalObject=await read(objectRoute);
 assert.match(originalObject.lines.map(line=>line.text).join('\n'),/binary\/body\/texts\/1/);
 assert.equal(retries,0);
 const fresh=await service.readResource(args);
 assert.equal(retries,1);
 assert.equal(fresh.source.version,2);
 assert.equal(fresh.lines[0].text,'Recovered normalized content');
 assert.equal(fallback.source.version,1);
 assert.equal((await read('reading.txt',{offset:2,limit:1})).lines[0].text,'second');
 assert.equal((await read(binaryRoute,{offset:2,limit:1})).lines[0].text,'second');
 assert.deepEqual((await read(objectRoute)).lines,originalObject.lines);
});

test('storing the leaf of a formula in another story preserves a committed body version',async t=>{
 const {service}=await setup(t),input=source();
 const bound=await changedGraph(service,input,g=>{
  g.objects.push({sourceId:'header-math',kind:'equation',storyId:'h',parentId:null,route:'headers/1/equations/1',locator:{part:'word/header1.xml'},childIds:[],representationIds:['header-rep'],issueIds:[],attributes:{disposition:'represented'}});
  g.representations.push({id:'header-rep',sourceId:'header-math',kind:'latex',role:'reading',status:'ready',admission:'accepted',text:'x'});
  g.stories.push({id:'h',kind:'header',route:'headers/1',rootIds:['header-math']});
 });
 const first=await service.readResource({source:input,format:'docx',limit:1});
 const latex=await service.readResource({source:input,format:'docx',resourceUri:service.resources.registry.uri(bound.state.mount,'stories/headers/1/equations/1/latex.txt')});
 assert.deepEqual(latex.lines.map(line=>line.text),['x']);
 const state=await service.resources.registry.load(bound.state.mount);
 assert.ok(state.word.projections['stories/headers/1/equations/1/latex.txt']);
 const next=await service.readResource({source:input,format:'docx',resourceUri:first.resourceUri,offset:2,limit:1});
 assert.equal(next.resourceUri,first.resourceUri);
 assert.equal(next.lines[0].text,'second');
});

test('a projection computed before graph refresh cannot republish stale text into the refreshed graph',async t=>{
 const {service}=await setup(t),input=source();const bound=await changedGraph(service,input,g=>{g.representations[0].text='old';});
 const registry=service.resources.registry,put=registry.putBytes.bind(registry);
 let entered,release,blocked=false;const started=new Promise(r=>entered=r),gate=new Promise(r=>release=r);
 registry.putBytes=async(state,bytes,extension)=>{
  if(!blocked && extension==='json' && JSON.parse(bytes).lines){blocked=true;entered();await gate;}
  return put(state,bytes,extension);
 };
 const stale=service.resources.word.resource(bound,'reading.txt');await started;
 const state=await registry.load(bound.state.mount),g=structuredClone(await service.resources.word.graph(state));g.representations[0].text='new';
 const artifact=await put(state,fixtureGraphBytes(g),'jsonl');
 await registry.locked(state.mount,current=>{current.word.graphArtifact=artifact;current.word.generation='refreshed';current.word.projections={};});
 release();await assert.rejects(stale,{code:'DOCUMENT_RESOURCE_SOURCE_CHANGED'});
 const fresh=await service.resources.word.resource(bound,'reading.txt');assert.equal(fresh.resource.lines.join('\n'),'new');
 registry.putBytes=put;
});

test('original DOC storage math travels in separate portable evidence without entering body or local scopes',async t=>{
 const {service}=await setup(t),input=source(),payload=Buffer.from('original Equation Native stream');
 const bound=await changedGraph(service,input,g=>{
  g.legacy={originalSha256:'a'.repeat(64),objects:[{sourceId:'legacy-object-1',route:'binary/storages/1',locator:{storage:'ObjectPool/_123'},activity:'unknown',mapping:'unknown',embeddedMath:[{text:'x^2',status:'ready',scope:'original-storage-evidence'}],embeddedSources:[{path:'ObjectPool/_123/Equation Native',encoding:'base64',data:payload.toString('base64'),bytes:payload.length,sha256:hash(payload)}]}]};
 });
 for(const format of ['text','markdown','html','json']){
  const out=await service.exportResource({source:input,format:'docx',exportFormat:format,includeEvidence:true});
  const evidence=JSON.parse(out.evidenceFiles.find(f=>f.name==='legacy-storage-evidence.json').data);
  assert.equal(evidence.bodyMapping,'unknown');assert.equal(evidence.objects[0].embeddedMath[0].text,'x^2');
  assert.deepEqual(out.evidenceFiles.find(f=>f.name==='embedded/binary/storages/1/embedded-1.bin').data,payload);
  assert.doesNotMatch(out.mainFiles[0].data.toString(),/x\^2/);
  assert.doesNotMatch(out.mainFiles[0].data.toString(),/Diagnostics:/);
 }
 const local=await service.exportResource({source:input,format:'docx',resourceUri:service.resources.registry.uri(bound.state.mount,'meta/objects/body/paragraphs/1/record.json'),exportFormat:'json',includeEvidence:true});
 assert.ok(!local.evidenceFiles.some(f=>f.name.includes('legacy')||f.name.endsWith('.bin')));
 assert.doesNotMatch(local.mainFiles[0].data.toString(),/ObjectPool|x\^2/);
});

test('portable original field bindings retain scoped bookmark proof without private preparation paths',async t=>{
 const {service}=await setup(t),input=source();
 const proof={status:'bound',method:'original-field-bookmark',bookmarkName:'dshEq_first',bookmarkId:'7',
  startNodePath:[0,1],endNodePath:[0,3],originalSha256:'a'.repeat(64),preparedSha256:'b'.repeat(64),normalizedSha256:'c'.repeat(64),streamSha256:'d'.repeat(64),
  normalizedLocator:{kind:'ooxml',origin:'normalized',part:'word/document.xml',nodePath:[0,2],privatePath:'private-normalized-location'},
  originalFieldLocator:{kind:'doc-binary-field',stream:'WordDocument',cpStart:10,cpEnd:20,sourceSha256:'a'.repeat(64),privatePath:'private-original-location'},
  preparedPath:'private-prepared-copy.doc',normalizationPath:'private-normalized-copy.docx'};
 const bound=await changedGraph(service,input,g=>{
  g.objects[1].kind='equation';g.objects[1].route='body/equations/1';
  g.objects[1].attributes={disposition:'represented',originalField:{sourceId:'field-10'},normalizedFieldBinding:proof};
  g.representations[0]={id:'r',sourceId:'t',kind:'latex',role:'reading',text:'1\\leq x_i\\leq9',status:'ready',admission:'accepted'};
  g.objects.push({...g.objects[1],sourceId:'other',route:'body/equations/2',parentId:null,representationIds:['other-r'],
   attributes:{disposition:'represented',originalField:{sourceId:'field-30'},normalizedFieldBinding:{...proof,bookmarkName:'dshPic_other',sourceKind:'cached-picture',pictureSha256:'e'.repeat(64),picLocation:1234}}});
  g.representations.push({...g.representations[0],id:'other-r',sourceId:'other',text:'0\\leq y_i\\leq8'});
  g.stories[0].rootIds.push('other');
  g.originalFieldBindings={bindings:[{...proof,sourceId:'t'},{...proof,sourceId:'other'}],preparedPath:'private-report-path'};
 });
 for(const format of ['text','markdown','html','json']){
  const out=await service.exportResource({source:input,format:'docx',exportFormat:format,includeEvidence:true});
  const evidence=JSON.parse(out.evidenceFiles.find(f=>f.name==='original-field-bindings.json').data);
  assert.equal(evidence.bindings.length,2);assert.equal(evidence.bindings[0].streamSha256,proof.streamSha256);
  assert.deepEqual(evidence.bindings[0].startNodePath,proof.startNodePath);
  assert.deepEqual(evidence.bindings[0].normalizedLocator.nodePath,proof.normalizedLocator.nodePath);
  assert.equal(evidence.bindings[0].fieldSourceId,'field-10');
  assert.equal(evidence.bindings[1].sourceKind,'cached-picture');
  assert.equal(evidence.bindings[1].pictureSha256,'e'.repeat(64));
  assert.equal(evidence.bindings[1].picLocation,1234);
  assert.ok(!JSON.stringify(evidence).includes('private-'));
  assert.doesNotMatch(out.mainFiles[0].data.toString(),/Diagnostics:/);
 }
 const selected=await service.exportResource({source:input,format:'docx',resourceUri:service.resources.registry.uri(bound.state.mount,'meta/objects/body/equations/1/record.json'),exportFormat:'markdown',includeEvidence:true});
 const local=JSON.parse(selected.evidenceFiles.find(f=>f.name==='original-field-bindings.json').data);
 assert.equal(local.bindings.length,1);assert.equal(local.bindings[0].bookmarkName,'dshEq_first');
 assert.doesNotMatch(JSON.stringify(local),/dshPic_other|field-30|private-/);
 const unrelated=await service.exportResource({source:input,format:'docx',resourceUri:service.resources.registry.uri(bound.state.mount,'issues.txt'),exportFormat:'json',includeEvidence:true});
 assert.ok(!unrelated.evidenceFiles.some(f=>f.name==='original-field-bindings.json'));
});


test('saved reading summaries retain source binding and avoid parsing the full graph on warm reads', async t => {
 const {service}=await setup(t),input=source();
 const first=await service.readResource({source:input,format:'docx'});
 const word=service.resources.word, bound=await service.resources.bind({source:input,format:'docx',intent:'text',resourceUri:first.resourceUri});
 const original=word.graph;word.graph=async()=>assert.fail('warm summary must not decode full graph');
 const repeat = await windowOfWordLeaf(service, bound, 'reading.txt', 1, 120);
 assert.deepEqual(repeat.lines, first.lines);
 word.graph=original;
 const resolved=await word.resource(bound,'reading.txt'), getResource=word.resource;
 word.resource=async()=>({...resolved,state:{...resolved.state,source:{...resolved.state.source,sourceHash:'0'.repeat(64)}}});
 await assert.rejects(windowOfWordLeaf(service, bound, 'reading.txt', 1, 120),
   { code: 'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH' });
 word.resource=getResource;
});

test('a Word resource whose alias record disappeared is rebuilt from its source on the same route', async t => {
  const { service, calls } = await setup(t);
  const input = source('reset.docx');
  const bound = await service.resources.bind({ source: input, format: 'docx', intent: 'text' });
  const registry = service.resources.registry;
  const uri = registry.uri(bound.state.mount, 'meta/objects/body/paragraphs/1/record.json');
  const first = await service.readResource({ source: input, format: 'docx', resourceUri: uri });
  assert.deepEqual(JSON.parse(first.lines.map(l=>l.text).join('\n')).reading, ['A ⊆ B', 'second', 'third']);
  await rm(join(registry.root, `alias-${hash(bound.state.alias)}.json`));
  await assert.rejects(registry.load(bound.state.alias), { code: 'DOCUMENT_RESOURCE_NOT_FOUND', reason: 'alias-not-registered' });
  const graphs = calls.filter(call => call === 'word_build').length;
  const rebuilt = await service.readResource({ source: input, format: 'docx', resourceUri: uri });
  assert.deepEqual(rebuilt.lines, first.lines);
  assert.equal(parseResourceUri(rebuilt.resourceUri).route, 'meta/objects/body/paragraphs/1/record.json');
  assert.ok(calls.filter(call => call === 'word_build').length >= graphs);
  const again = await service.readResource({ source: input, format: 'docx', resourceUri: rebuilt.resourceUri });
  assert.deepEqual(again.lines, first.lines);
});

test('Streaming Word index.txt and worker pre-projected index.txt match full-body projection byte-for-byte', async t => {
  const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const PKG = 'http://schemas.openxmlformats.org/package/2006/relationships';
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
  const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
  const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
  const W15 = 'http://schemas.microsoft.com/office/word/2012/wordml';
  const bodyXml = `
    <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Chapter 1 Overview</w:t></w:r></w:p>
    <w:p><w:r><w:t>Intro paragraph with comment.</w:t></w:r><w:r><w:commentReference w:id="1"/></w:r></w:p>
    <w:tbl><w:tr><w:tc><w:p><w:r><w:t>ColA</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>ColB</w:t></w:r></w:p></w:tc></w:tr>
      <w:tr><w:tc><w:p><w:r><w:t>V1</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>V2</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
    <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Chapter 2 Details</w:t></w:r></w:p>
    <w:p><w:r><w:t>Second section body text.</w:t></w:r></w:p>
    <w:p>
      <w:r><w:drawing><wp:inline><a:graphic><a:graphicData uri="${WPS}"><wps:wsp><wps:txbx id="3"><w:txbxContent><w:p><w:r><w:t>Box part 1</w:t></w:r></w:p></w:txbxContent></wps:txbx></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>
      <w:r><w:drawing><wp:inline><a:graphic><a:graphicData uri="${WPS}"><wps:wsp><wps:linkedTxbx id="3" seq="1"/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>
    </w:p>
  `;
  const base = docx(bodyXml);
  const files = unzipSync(base);
  const docXml = Buffer.from(files['word/document.xml']).toString('utf8');
  const needed = [['wp', WP], ['a', A], ['wps', WPS], ['r', REL]]
    .filter(([prefix]) => !docXml.includes(`xmlns:${prefix}=`)).map(([p, uri]) => `xmlns:${p}="${uri}"`).join(' ');
  files['word/document.xml'] = strToU8(docXml.replace(/<([a-z]+:document)\s/, `<$1 ${needed} `));
  files['word/styles.xml'] = strToU8(`<?xml version="1.0" encoding="UTF-8"?>
<w:styles xmlns:w="${W}">
  <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>
</w:styles>`);
  files['word/_rels/document.xml.rels'] = strToU8(`<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="${PKG}">
  <Relationship Id="rIdStyles" Type="${REL}/styles" Target="styles.xml"/>
  <Relationship Id="rIdComments" Type="${REL}/comments" Target="comments.xml"/>
  <Relationship Id="rIdCommentsEx" Type="http://schemas.microsoft.com/office/2011/relationships/commentsExtended" Target="commentsExtended.xml"/>
</Relationships>`);
  files['word/comments.xml'] = strToU8(`<?xml version="1.0" encoding="UTF-8"?>
<w:comments xmlns:w="${W}" xmlns:w14="${W14}">
  <w:comment w:id="1" w:author="Reviewer"><w:p w14:paraId="AAAAAAAA"><w:r><w:t>Looks good.</w:t></w:r></w:p></w:comment>
</w:comments>`);
  files['word/commentsExtended.xml'] = strToU8(`<?xml version="1.0" encoding="UTF-8"?>
<w15:commentsEx xmlns:w15="${W15}"><w15:commentEx w15:paraId="AAAAAAAA" w15:done="1"/></w15:commentsEx>`);
  files['[Content_Types].xml'] = strToU8(Buffer.from(files['[Content_Types].xml']).toString('utf8').replace(
    '</Types>',
    `<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
     <Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>
     <Override PartName="/word/commentsExtended.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml"/></Types>`,
  ));

  const workspace = await workspaceTemporary('dsh-word-idx-');
  const svc = new DocumentService({ resourceNamespace: 'word-idx' }, { workspace });
  t.after(async () => {
    await svc.close();
    await rm(workspace, { recursive: true, force: true });
  });

  const src = memorySource('multi-chapter.docx', Buffer.from(zipSync(files)));
  const reading = await svc.readResource({ source: src, format: 'docx', limit: 200 });
  const rootUri = reading.resourceUri.replace(/\/reading\.txt$/, '');
  const liveIdx = await svc.readResource({ source: src, format: 'docx', resourceUri: `${rootUri}/index.txt`, limit: 200 });

  const bound = await svc.resources.bind({ source: src, format: 'docx', resourceUri: `${rootUri}/index.txt` });
  const state = await svc.resources.registry.load(bound.state.mount);

  const g = await svc.resources.word.graph(state);
  const opts = svc.resources.word.options(state);
  const streamedIdx = projectWordResource(g, 'index.txt', opts);
  const projector = wordResourceProjector(g, opts);
  const fullBodyIdx = projector('index.txt');
  assert.ok(streamedIdx && streamedIdx.type === 'text');
  assert.ok(fullBodyIdx && fullBodyIdx.type === 'text');

  const expectedText = fullBodyIdx.lines.join('\n');
  assert.equal(streamedIdx.lines.join('\n'), expectedText);
  assert.equal(liveIdx.lines.map(l => l.text).join('\n'), expectedText);
  assert.match(expectedText, /Chapter 1 Overview — lines .*\[1 table\]/);
  assert.match(expectedText, /Chapter 2 Details — lines /);
  assert.match(expectedText, /## Comments \(1 total: 0 open, 1 resolved\)/);
  assert.match(expectedText, /## Linked Textbox Chains/);

  const largePad = ('<w:p><w:r><w:t>' + 'Word '.repeat(250) + '</w:t></w:r></w:p>').repeat(900);
  const largeDocx = docx(
    `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Large Section</w:t></w:r></w:p>${largePad}`,
    {
      extra: {
        'word/styles.xml': `<?xml version="1.0" encoding="UTF-8"?>
<w:styles xmlns:w="${W}">
  <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>
</w:styles>`,
      },
      rels: [['rIdStyles', `${REL}/styles`, 'styles.xml', false]],
      contentTypes: { 'word/styles.xml': 'application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml' },
    },
  );
  const largeSrc = memorySource('large-doc.docx', largeDocx);
  const largeRead = await svc.readResource({ source: largeSrc, format: 'docx', limit: 20 });
  const largeRoot = largeRead.resourceUri.replace(/\/reading\.txt$/, '');
  const largeIdx = await svc.readResource({ source: largeSrc, format: 'docx', resourceUri: `${largeRoot}/index.txt`, limit: 50 });
  const largeBound = await svc.resources.bind({ source: largeSrc, format: 'docx', resourceUri: `${largeRoot}/index.txt` });
  const largeState = await svc.resources.registry.load(largeBound.state.mount);
  assert.ok(largeState.word?.projections?.['index.txt'], 'large Word build should pre-project index.txt in worker');
  const largeGraph = await svc.resources.word.graph(largeState);
  const largeFullIdx = wordResourceProjector(largeGraph, svc.resources.word.options(largeState))('index.txt');
  assert.equal(largeIdx.lines.map(l => l.text).join('\n'), largeFullIdx.lines.join('\n'));

  const plain = memorySource('plain-large.docx', docx(largePad));
  const body = await svc.readResource({ source: plain, format: 'docx', limit: 2 });
  const indexUri = body.resourceUri.replace(/reading\.txt$/, 'index.txt');
  const build = t.mock.method(svc.wordReader, 'build');
  const plainIndex = await svc.readResource({ source: plain, format: 'docx', resourceUri: indexUri, limit: 50 });
  assert.equal(build.mock.calls[0].arguments[0].headinglessLines, body.totalLines);
  const plainState = await svc.resources.registry.load(body.source.mount);
  const plainGraph = await svc.resources.word.graph(plainState);
  const expected = projectWordResource(plainGraph, 'index.txt', svc.resources.word.options(plainState));
  assert.deepEqual(plainIndex.lines.map(line => line.text), expected.lines);
});

test('derived diagram addresses bind to the layout only for generated PDF markers', async () => {
  const { bindPdfImageNote } = await import('../dist/pdf/pdf-resources.js');
  const line = '[2 vector diagram regions, pages/6/image.png]';
  const source = { page: 6, line: 2, reason: 'vector-diagram-note', origin: 'generated' };
  assert.equal(bindPdfImageNote(line, source, 'layout/pages/6'), '[2 vector diagram regions, layout/pages/6]');
  assert.equal(bindPdfImageNote(line, { ...source, origin: 'source' }, 'layout/pages/6'), line);
});
