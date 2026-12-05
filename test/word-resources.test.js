import test from 'node:test';
import assert from 'node:assert/strict';
import { zipSync, strToU8 } from 'fflate';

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
import {PdfWorker} from '../dist/pdf-worker-client.js';
import {hash,jsonBytes,parseResourceUri} from '../dist/resource-registry.js';
import {DocumentError} from '../dist/errors.js';
import {redWmf} from './office-image-fixtures.js';
import {nativePdfHealth,pdfDocumentBytes,writePdfNativeFixture} from './pdf-native-fixture.js';
import {binaryGraphBytes,fixtureGraphBytes,fixtureWordReader,storedOnlyWordReader} from './word-fixture-reader.js';
import {docx, R} from './word-docx-fixture.js';
import {docCachedPictureFixture,docPicfPngFixture} from './doc-fields-fixture.js';
import sharp from 'sharp';
const putGraph=(registry,state,value)=>registry.putBytes(state,fixtureGraphBytes(value),'jsonl');
const place=object=>JSON.stringify(object.locator);

function graph(value='A ⊆ B') {
 const p={sourceId:'p',kind:'paragraph',storyId:'body',parentId:null,route:'body/paragraphs/1',locator:{kind:'ooxml',part:'word/document.xml',nodePath:[0,0]},childIds:['t'],attributes:{},representationIds:[],issueIds:[]};
 const t={...p,sourceId:'t',kind:'text',parentId:'p',route:'body/texts/1',childIds:[],attributes:{text:value,disposition:'represented'},representationIds:['r']};
 return {schemaVersion:'word-graph-v1',source:{format:'docx',origin:'original'},stories:[{id:'body',route:'body',kind:'body',rootIds:['p']}],objects:[p,t],representations:[{id:'r',sourceId:'t',kind:'text',text:value,status:'ready',admission:'accepted'}],issues:[],inventory:{},coverage:{responsibilityCount:1}};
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
 assert.ok(routes.every(route=>/^docio:\/\/source\.docx\/body\/pictures\/[1-9]\d*\/image\.png$/.test(route)));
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
 const { files }=await service.exportResource({...args,resourceUri:routes[0],exportFormat:'png'});
 assert.equal(files[0].name,'image-0001.png');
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
 assert.deepEqual(portable.files.find(file=>file.name==='assets/image-1.jpg').data,jpeg);
 assert.match(portable.files.find(file=>file.name==='document.html').data.toString(),/assets\/image-1\.jpg/);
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
  const resourceUri=service.resources.registry.uri(bound.state.mount,'binary/body/pictures/1/image.png');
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
 const uri=service.resources.registry.uri(bound.state.mount,'body/paragraphs/1/reading.txt');
 assert.match(uri,/a%20%23%25\.docx/);
 const result=await service.readResource({source:input,format:'docx',resourceUri:uri});
 assert.equal(result.lines[0].text,'A ⊆ B');
 assert.equal(calls.filter(c=>c==='word_build').length,1);assert.ok(!calls.includes('parse'));
 const exported=await service.exportResource({source:input,format:'docx',resourceUri:uri,exportFormat:'text'});
 assert.equal(exported.files[0].data.toString(),result.lines.map(x=>x.text).join('\n')+'\n');
 const original=await service.exportResource({source:input,format:'docx',resourceUri:service.resources.registry.uri(bound.state.mount,'original.docx'),exportFormat:'source'});
 assert.equal(original.files[0].data.toString(),'A ⊆ B\nsecond\nthird');
 await assert.rejects(service.resolveResource({uri:`docio://${bound.state.mount}/reading.txt`}),{code:'DOCUMENT_INVALID_URI'});
});

test('original DOC body and field resources work independently of Office normalization',async t=>{
 const {service,worker,calls}=await setup(t),input=source('original.doc');
 const previous=worker.request.bind(worker);
 const fields={entries:[{sourceId:'legacy-field-11',route:'legacy/fields/1',beginCp:11,separatorCp:20,endCp:22,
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
   await writeFile(join(args.outputDir,'manifest.json'),jsonBytes({schemaVersion:'word-manifest-v1',files:[{path:'word-graph.json',bytes:data.length,sha256:hash(data)}]}));
   return{artifacts:{manifest:'manifest.json'}};
  }
  return previous(op,args);
 };
 service.normalize=async()=>assert.fail('Explicit original reading must not invoke Office normalization');
 const bound=await service.resources.bind({source:input,format:'doc',intent:'text'});
 const uri=path=>service.resources.registry.uri(bound.state.mount,path);
 const result=await service.readResource({source:input,format:'doc',resourceUri:uri('binary/body/reading.txt')});
 assert.equal(result.lines[0].text,'$1\\leq x_i\\leq9$');
 assert.equal(result.route,'binary/body/reading.txt');
 assert.equal(result.root + result.diagnosticsRoute,uri('binary/issues.txt'));
 assert.ok(result.alerts.some(alert=>alert.code==='WORD_ORIGINAL_BINARY_SOURCE'));
 const field=await service.readResource({source:input,format:'doc',resourceUri:uri('legacy/fields/1/latex.txt')});
 assert.ok(field.lines.some(line=>line.text==='1\\leq x_i\\leq9'));
 assert.equal(field.facts.converted,undefined);
 assert.ok(field.references.some(ref=>ref.uri===uri('legacy/fields/data.json')));
 assert.ok(!field.references.some(ref=>ref.uri===uri('issues.txt')||ref.uri===uri('source-map.json')));
 const report=await service.readResource({source:input,format:'doc',resourceUri:uri('normalization/report.json'),limit:18});
 assert.ok(report.lines.some(line=>line.text.includes('"execution": "not-requested"')));
 const fieldWindow=await service.readResource({source:input,format:'doc',resourceUri:uri('legacy/fields/reading.txt'),offset:5,limit:1});
 assert.ok(fieldWindow.lines[0].text.includes('1\\leq x_i\\leq9'));
 assert.ok(fieldWindow.references.some(ref=>ref.uri===uri('legacy/fields/1/data.json')));
 assert.ok(fieldWindow.references.some(ref=>ref.uri===uri('legacy/fields/1/latex.txt')));
 const data=await service.readResource({source:input,format:'doc',resourceUri:uri('binary/body/objects/1/data.json')});
 assert.ok(data.lines.some(line=>line.text.includes('binary/body/objects/1')));
 const portable=await service.exportResource({source:input,format:'doc',resourceUri:uri('binary/body/reading.txt'),exportFormat:'text'});
 assert.ok(portable.files[0].data.toString().includes('$1\\leq x_i\\leq9$'));
 assert.ok(portable.files.some(file=>file.name==='legacy-field-evidence.json'));
 const fieldExport=await service.exportResource({source:input,format:'doc',resourceUri:uri('legacy/fields/reading.txt'),exportFormat:'text'});
 assert.ok(fieldExport.files[0].data.toString().includes('Resources: evidence/legacy/fields/1/data.json; evidence/legacy/fields/1/latex.txt'));
 assert.ok(fieldExport.files.some(file=>file.name==='evidence/legacy/fields/1/data.json'));
 assert.ok(fieldExport.files.some(file=>file.name==='evidence/legacy/fields/1/latex.txt'));
 assert.equal(calls.filter(op=>op==='word_binary').length,1);
 assert.ok(!calls.includes('word_build'));
 for (const route of ['binary/body/reading.txt','legacy/fields/reading.txt']) {
  input.set(`read-${route}`,`changed for read ${route}`);
  const fresh=await service.readResource({source:input,format:'doc',resourceUri:uri(route)});
  assert.ok(fresh.resourceUri.endsWith(`/${route}`));
  assert.ok(fresh.lines.some(line=>line.text.includes('1\\leq x_i\\leq9')));
  input.set(`export-${route}`,`changed for export ${route}`);
  const revised=await service.exportResource({source:input,format:'doc',resourceUri:uri(route),exportFormat:'text'});
  assert.ok(revised.files[0].data.toString().includes('1\\leq x_i\\leq9'));
  if(route.startsWith('legacy/'))assert.match(revised.files[0].data.toString(),/Original DOC main-story fields/);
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
  native.objects.push({sourceId:'picture',kind:'picture',storyId:'body',parentId:'p',route:'binary/body/pictures/1',locator:{kind:'doc-binary-field',cpStart:10,cpEnd:20},childIds:[],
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
  await writeFile(join(args.outputDir,'manifest.json'),jsonBytes({schemaVersion:'word-manifest-v1',files:Object.entries(artifacts).map(([path,data])=>({path,bytes:data.length,sha256:hash(data)}))}));
  return{artifacts:{manifest:'manifest.json'}};
 };
 context.service.normalize=async()=>assert.fail('Native previews must not invoke Office normalization');
 const bound=await context.service.resources.bind({source:input,format:'doc',intent:'text'});
 return{...context,input,bound,uri:path=>context.service.resources.registry.uri(bound.state.mount,path)};
}

test('original binary previews persist verified pixels and survive reading, render, portable exports and service restart',async t=>{
 const {service,workspace,calls,input,bound,uri}=await setupNativePicture(t);
 const route='binary/body/pictures/1/image.png',args={source:input,format:'doc',resourceUri:uri(route)};
 const read=await service.readResource({...args,resourceUri:uri('binary/body/reading.txt')});
 assert.match(read.lines.map(line=>line.text).join('\n'),/NATIVE \[image binary\/body\/pictures\/1\/image\.png\]/);
 assert.doesNotMatch(read.lines.map(line=>line.text).join('\n'),/unresolved/);
 assert.ok(read.references.some(ref=>ref.uri===uri(route)&&ref.kind==='image'));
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
 assert.deepEqual(rendered.image,nativePicturePng);assert.equal(rendered.evidenceKind,'saved-preview');assert.equal(rendered.resourceUri,uri(route));
 assert.deepEqual(rendered.label,{format:'doc',evidence:'saved preview'});
 for(const leaf of ['image','preview.png','preview.jpg']) {
  const legacy=await service.renderResource({...args,resourceUri:args.resourceUri.replace(/image\.png$/,leaf)});
  assert.equal(legacy.resourceUri,rendered.resourceUri);
  assert.deepEqual(legacy.image,rendered.image);
 }
 for(const format of ['markdown','html','json']) {
  const exported=await service.exportResource({...args,resourceUri:uri('binary/body/reading.txt'),exportFormat:format,include_assets:true});
  const payload=exported.files.find(file=>file.name===exported.main).data.toString();
  assert.equal(exported.coverage.assets,'complete');
  assert.deepEqual(exported.files.find(file=>file.name==='assets/image-1.png').data,nativePicturePng);
  assert.match(payload,/assets\/image-1\.png/);assert.doesNotMatch(payload,/unresolved|NORMALIZED/);
  const mapping=JSON.parse(exported.files.find(file=>file.name==='assets.json').data)[0];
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
 await assert.rejects(service.readResource({source:input,format:'doc',resourceUri:uri('binary/body/reading.txt')}),{code:'DOCUMENT_WORKER_PROTOCOL'});
 assert.equal((await service.resources.registry.load(bound.state.mount)).word?.binaryGraphArtifact,undefined);
});

test('native preview bytes fail closed after registry corruption and portable exports preserve explicit failure evidence',async t=>{
 const {service,input,bound,uri}=await setupNativePicture(t),args={source:input,format:'doc',resourceUri:uri('binary/body/pictures/1/image.png')};
 await service.renderResource(args);
 const state=await service.resources.registry.load(bound.state.mount),native=await service.resources.word.graph(state,state.word.binaryGraphArtifact);
 const artifact=native.representations.find(rep=>rep.id==='native-preview').artifact.path;
 await writeFile(join(await service.resources.registry.directory(state.mount),artifact),Buffer.from('tampered image'));
 await assert.rejects(service.renderResource(args),{code:'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH'});
 const exported=await service.exportResource({...args,resourceUri:uri('binary/body/reading.txt'),exportFormat:'html',include_assets:true});
 assert.equal(exported.coverage.assets,'partial');
 assert.ok(exported.alerts.some(alert=>alert.code==='WORD_PREVIEW_EXPORT_FAILED'));
 assert.ok(exported.files.some(file=>file.name==='assets/image-1-unavailable.txt'));
 assert.doesNotMatch(exported.files.find(file=>file.name===exported.main).data.toString(),/<img[^>]*unavailable\.txt/);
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
 normalized.objects.push({sourceId:'normalized-picture',kind:'picture',storyId:'body',parentId:'p',route:'body/pictures/1',locator:{part:'word/document.xml',nodePath:[0,1]},childIds:[],attributes:{disposition:'represented'},representationIds:['normalized-preview'],issueIds:[]});
 normalized.representations.push({id:'normalized-preview',sourceId:'normalized-picture',kind:'static-image',role:'preview',status:'ready',admission:'accepted',artifact:{path:artifact,bytes:normalizedPixels.length,sha256:hash(normalizedPixels),width:1,height:1}});
 const normalizedArtifact=await putGraph(registry,state,normalized);
 await registry.locked(state.mount,current=>{current.word.graphArtifact=normalizedArtifact;});
 service.resources.word.ensureLegacy=async()=>registry.load(state.mount);
 assert.deepEqual((await service.renderResource({source:input,format:'doc',resourceUri:uri('body/pictures/1/image.png')})).image,normalizedPixels);
 assert.deepEqual((await service.renderResource({source:input,format:'doc',resourceUri:uri('binary/body/pictures/1/image.png')})).image,nativePicturePng);
 state=await registry.load(state.mount);const binaryArtifact=state.word.binaryGraphArtifact;
 assert.notEqual(binaryArtifact,normalizedArtifact);assert.equal(state.word.graphArtifact,normalizedArtifact);
 await registry.locked(state.mount,current=>{current.word.binaryGraphArtifact=normalizedArtifact;});
 await assert.rejects(service.renderResource({source:input,format:'doc',resourceUri:uri('binary/body/pictures/1/image.png')}),{code:'DOCUMENT_WORKER_PROTOCOL'});
 assert.equal((await registry.load(state.mount)).word.graphArtifact,normalizedArtifact);
 await registry.locked(state.mount,current=>{current.word.graphArtifact=binaryArtifact;delete current.word.binaryGraphArtifact;});
 assert.deepEqual((await service.renderResource({source:input,format:'doc',resourceUri:uri('binary/body/pictures/1/image.png')})).image,nativePicturePng);
});

const savedImage=Buffer.from('bytes of a saved image');
function plannedPictures(g,backend,count=1,plan={}) {
 for(let index=1;index<=count;index++){
  g.objects[0].childIds.push(`picture${index}`);
  g.objects.push({sourceId:`picture${index}`,kind:'picture',storyId:'body',parentId:'p',route:`body/pictures/${index}`,locator:{kind:'ooxml',origin:'original',part:'word/document.xml',nodePath:[0,index]},
   childIds:[],attributes:{disposition:'represented'},representationIds:[`preview${index}`],issueIds:[]});
  g.representations.push({id:`preview${index}`,sourceId:`picture${index}`,kind:'static-image',role:'preview',status:'ready',admission:'accepted',
   artifact:{source:{part:'word/media/image1.bin',backend},sourceBytes:savedImage.length,sourceSha256:hash(savedImage),width:1,height:1,...plan}});
 }
}

test('a planned preview is made once from the saved image and stored for every object and service that shows it',async t=>{
 const {service,workspace,calls,wordReader}=await setup(t),input=source(),requests=[];
 wordReader.preview=async request=>{calls.push('word_preview');requests.push(request);return nativePicturePng;};
 const bound=await changedGraph(service,input,g=>plannedPictures(g,'sharp',2)),registry=service.resources.registry;
 const render=(owner,index)=>owner.renderResource({source:input,format:'docx',resourceUri:registry.uri(bound.state.mount,`body/pictures/${index}/image.png`)});
 const read=await service.readResource({source:input,format:'docx'});
 assert.match(read.lines.map(line=>line.text).join('\n'),/\[image body\/pictures\/1\/image\.png\]/);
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
 assert.equal(exported.coverage.assets,'complete');assert.deepEqual(exported.files.find(file=>file.name==='assets/image-1.png').data,nativePicturePng);
 await service.close();
 assert.deepEqual((await render(reopened(t,workspace),1)).image,nativePicturePng);
 assert.equal(calls.filter(op=>op==='word_preview').length,1);
});

test('concurrent readers of one planned preview make its pixels once',async t=>{
 const {service,calls,wordReader}=await setup(t),input=source();
 let release;const gate=new Promise(resolve=>release=resolve);
 wordReader.preview=async()=>{calls.push('word_preview');await gate;return nativePicturePng;};
 const bound=await changedGraph(service,input,g=>plannedPictures(g,'sharp',2));
 const render=index=>service.renderResource({source:input,format:'docx',resourceUri:service.resources.registry.uri(bound.state.mount,`body/pictures/${index}/image.png`)});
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
 const render=index=>service.renderResource({source:input,format:'docx',resourceUri:service.resources.registry.uri(bound.state.mount,`body/pictures/${index}/image.png`)});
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
  g.legacy={objects:[],fieldEvidence:{entries:[{sourceId:'legacy-field-7',route:'legacy/fields/1',picture:{payloadBase64:savedImage.toString('base64')}}]}};
 });
 const render=index=>service.renderResource({source:input,format:'docx',resourceUri:service.resources.registry.uri(bound.state.mount,`body/pictures/${index}/image.png`)});
 assert.deepEqual((await render(1)).image,nativePicturePng);
 assert.deepEqual(requests,[{image:{bytes:savedImage},bytes:savedImage.length,sha256:hash(savedImage),width:1,height:1,backend:'sharp'}]);
 await assert.rejects(render(2),{code:'DOCUMENT_RESOURCE_UNAVAILABLE'});
});

test('Word candidates retain all distinct alerts and their diagnostics namespace',async t=>{
 const {service}=await setup(t),input=source();
 const {state}=await service.resources.bind({source:input,format:'docx',intent:'text'});
 const resource={lines:['one'],references:[],alerts:Array.from({length:7},(_,i)=>({code:`TEST_${i}`,message:`Diagnostic ${i}`,severity:'warning'}))};
 for (const [route,diagnostics] of [['binary/body/reading.txt','binary/issues.txt'],['legacy/fields/reading.txt','legacy/fields/data.json'],['legacy/objects/1/latex.txt','normalization/report.json'],['reading.txt','issues.txt']]) {
  const result=service.resources.window(state,route,resource,1,1,'c_0123456789abcdef');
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
  assert.equal(result.resourceUri,`docio://${expected}/reading.txt`);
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
 const exported=await service.exportResource({source:input,format:'docx',resourceUri:result.resourceUri.replace('reading.txt','original.docx'),exportFormat:'source'});
 assert.deepEqual(exported.files[0].data, docx);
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

test('Word cursor freezes an internal projection and rejects changed source; bare aliases resolve latest source',async t=>{
 const {service}=await setup(t),input=source();
 const first=await service.readResource({source:input,format:'docx',limit:1});
 assert.match(first.cursor,/^c_[0-9a-f]{16}$/);
 const next=await service.readResource({source:input,format:'docx',resourceUri:first.resourceUri,offset:2,limit:1,cursor:first.cursor});
 assert.equal(next.lines[0].text,'second');
 input.set('second','New first\nNew second');
 await assert.rejects(service.readResource({source:input,format:'docx',resourceUri:first.resourceUri,offset:2,limit:1,cursor:first.cursor}),{code:'DOCUMENT_RESOURCE_SOURCE_CHANGED'});
 const fresh=await service.readResource({source:input,format:'docx',resourceUri:first.resourceUri});
 assert.equal(fresh.resourceUri,first.resourceUri);assert.equal(fresh.lines[0].text,'New first');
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
 const next=await again.readResource({source:input,format:'docx',resourceUri:first.resourceUri,offset:2,limit:1,cursor:first.cursor});
  assert.equal(next.lines[0].text,'second');
});

test('authorized child scopes share the same Word source projection without invalidating a cursor',async t=>{
 const {service}=await setup(t),input=source();
 const first=await service.readResource({source:input,format:'docx',limit:1});
 const other={...input,scope:'another-authorized-session'};
 const second=await service.readResource({source:other,format:'docx',limit:1});
 assert.equal(first.cursor,second.cursor);
 const next=await service.readResource({source:input,format:'docx',resourceUri:first.resourceUri,offset:2,limit:1,cursor:first.cursor});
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
 const next=await service.readResource({source:input,format:'docx',resourceUri:first.resourceUri,offset:2,limit:1,cursor:first.cursor});
 assert.equal(next.cursor,first.cursor);assert.equal(next.lines[0].text,'second');
 assert.ok(next.references.every(ref=>ref.label!=='poisoned navigation'));
 assert.notEqual(next.facts.drawingsNotExtracted,999);
 const reference=Object.freeze({uri:first.resourceUri,label:'Frozen source link',kind:'text',status:'available',reason:null,inline:true,lines:Object.freeze([Object.freeze({start:1,end:1})])});
 const warning=Object.freeze({code:'SOURCE_WARNING',severity:'warning',message:'Frozen source warning'});
 const resource=Object.freeze({type:'text',lines:Object.freeze([first.resourceUri]),references:Object.freeze([reference]),alerts:Object.freeze([warning]),sealed:true});
 const window=service.resources.window(state,'reading.txt',resource,1,1,first.cursor);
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
 assert.equal(state.word.projections['reading.txt'],state.word.projections['body/reading.txt']);
 assert.equal((await service.readResource({source:input,format:'docx',resourceUri:first.root+'body/reading.txt',limit:1})).lines[0].text,'A ⊆ B');
 assert.equal(graphReads,0);
 const meta=await service.readResource({source:input,format:'docx',resourceUri:first.root+'meta.json'});
 assert.ok(meta.lines.some(line=>line.text.includes('"rootCount": 1')));
 assert.equal(graphReads,0,'文档元数据只消费已验证图头');
 const index=await service.readResource({source:input,format:'docx',resourceUri:first.root+'index.txt'});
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
 assert.equal((await service.resources.word.resource(bound,'meta.json')).resource.semanticQuality,'known-loss');
 await registry.locked(state.mount,current=>{current.word.graphArtifact=state.word.graphArtifact;return current;});
 const file=join(await registry.directory(state.mount),state.word.graphArtifact);
 const {appendFile}=await import('node:fs/promises'); await appendFile(file,'\n');
 await assert.rejects(service.readResource({source:input,format:'docx',resourceUri:first.root+'meta.json'}),{code:'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH'});
});

test('concurrent first readings share one scan and both body routes read its stored leaf',async t=>{
 const {service,wordReader,calls}=await setup(t),input=source(),word=service.resources.word;
 const bound=await service.resources.bind({source:input,format:'docx',intent:'text'}),build=wordReader.build.bind(wordReader);
 let entered,release;const started=new Promise(resolve=>entered=resolve),gate=new Promise(resolve=>release=resolve);
 wordReader.build=async(...args)=>{entered();await gate;return build(...args);};
 const original=word.graph.bind(word);let graphReads=0;
 word.graph=async(...args)=>{graphReads++;return original(...args);};
 const statePromise=word.ensureGraph(bound);await started;
 const leftPromise=word.resource(bound,'reading.txt'),rightPromise=word.resource(bound,'body/reading.txt');
 release();const[state,left,right]=await Promise.all([statePromise,leftPromise,rightPromise]);
 assert.ok(state.word.graphArtifact);
 assert.equal(left.revision,state.word.projections['reading.txt']);assert.equal(right.revision,left.revision);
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
 service.config.maxViewBytes=8;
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

test('native Word source export saves original bytes without parsing and includes scoped diagnostics',async t=>{
 const {service,calls}=await setup(t),input=source();
 const out=await service.exportResource({source:input,format:'docx',exportFormat:'source'});
 assert.equal(out.main,'original.docx');assert.equal(out.selection,'original.docx');
 assert.equal(out.files.find(f=>f.name===out.main).data.toString(),'A ⊆ B\nsecond\nthird');
 assert.ok(out.files.some(f=>f.name==='issues.json'));
 assert.equal(JSON.parse(out.files.find(f=>f.name==='coverage.json').data).originalBytesPreserved,true);
 assert.ok(!calls.includes('word_build'));
});

test('Word window facts and the issue ledger preserve source responsibility losses',async t=>{
 const {service}=await setup(t),input=source();
 await changedGraph(service,input,g=>{
  g.coverage={responsibilityCount:456,dispositions:{represented:432,unresolved:24},unexplainedPartCount:3};
  g.issues=Array.from({length:24},(_,i)=>({id:`i${i}`,code:'EMBEDDED_OBJECT_UNINTERPRETED',sourceId:`missing${i}`,message:'Stored object content has no text.',knownLoss:false}));
  for (let i=0;i<24;i++) {
   g.objects[0].childIds.push(`missing${i}`);
   g.objects.push({sourceId:`missing${i}`,kind:'opaque',storyId:'body',parentId:g.objects[0].sourceId,route:`body/objects/${i+1}`,locator:{part:'word/document.xml',nodePath:[0,i+1]},
    childIds:[],attributes:{disposition:'unresolved'},representationIds:[],issueIds:[`i${i}`]});
  }
 });
 const result=await service.readResource({source:input,format:'docx'});
 assert.equal(result.facts.quality,'known-loss');
 assert.equal(result.facts.drawingsNotExtracted,undefined);
 const ledger=await service.readResource({source:input,format:'docx',resourceUri:result.root + result.diagnosticsRoute});
 assert.equal(ledger.lines.filter(line=>/^warning EMBEDDED_OBJECT_UNINTERPRETED /.test(line.text)).length,24);
 assert.match(ledger.lines[0].text,/Source issues: 24/);
});

test('Word marker paths open text evidence relative to the root', async t => {
 const {service} = await setup(t);
 const input = source();
 const object = (kind, route, attributes) => ({
  sourceId: kind, kind, route, storyId: 'body', parentId: 'p', childIds: [], attributes,
  locator: {kind: 'ooxml', part: 'word/document.xml', nodePath: [0]}, representationIds: [], issueIds: [],
 });
 const markers = [
  ['image unavailable', object('picture', 'body/pictures/1', {disposition: 'unresolved'})],
  ['drawing not rendered', object('opaque', 'body/opaque/1', {disposition: 'unresolved'})],
  ['equation unreadable', object('equation', 'body/equations/1', {disposition: 'unresolved'})],
  ['field result missing', object('field', 'body/fields/1', {disposition: 'unresolved', resultStatus: 'missing'})],
 ];
 await changedGraph(service, input, g => {
  for (const [, item] of markers) {
   g.objects[0].childIds.push(item.sourceId);
   g.objects.push(item);
  }
  g.issues.push({id: 'drawing', code: 'DRAWING_CONTENT_UNSUPPORTED', sourceId: 'opaque', message: 'Opaque drawing.'});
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
  ...markers.map(([label, item]) => [label, `${item.route}/recovery.txt`]), ['comment 2', 'comments/2/reading.txt'],
 ]) {
  assert.ok(body.includes(`[${label} ${route}]`), route);
  assert.ok(result.references.some(ref => ref.uri === result.root + route && ref.inline), route);
  assert.ok((await read({resourceUri: result.root + route})).lines.length, route);
 }
 assert.ok(!result.alerts.some(alert => alert.code === 'WORD_CONTENT_UNRESOLVED'));
});

test('ordinary Word JSON has direct reading text and an indexed source map and reads no XML from the package',async t=>{
 const {service,calls,evidence}=await setup(t),input=source();
 await changedGraph(service,input,g=>{
  g.objects[0].attributes.sourceXmlKind='reserialized-fragment';
  evidence.xml.set(place(g.objects[0]),'<p>'+('namespace '.repeat(1000))+'</p>');
 });
 const out=await service.exportResource({source:input,format:'docx',exportFormat:'json'});
 const data=JSON.parse(out.files.find(f=>f.name===out.main).data);
 assert.equal(data.schemaVersion,'word-reading-v1');assert.match(data.text,/A ⊆ B/);assert.equal(data.objects,undefined);
 assert.ok(out.files.find(f=>f.name===out.main).data.length<3000);
 const map=JSON.parse(out.files.find(f=>f.name==='source-map.json').data);
 assert.equal(map.schemaVersion,'word-source-map-v2');assert.equal(map.spanColumns[0],'source');assert.ok(map.spans.every(span=>Number.isInteger(span[0])&&span.length===7));
 assert.ok(map.sources.some(item=>item.sourceId==='t'&&item.locator.part==='word/document.xml'));
 assert.ok(!out.files.some(file=>file.name.endsWith('.xml')));assert.ok(!calls.includes('word_source_xml'));
});

test('the XML of a source object is read from the stored package for its leaf, its data and its source export',async t=>{
 const {service,calls,evidence,wordReader}=await setup(t),input=source(),xml='<w:p xmlns:w="urn:fixture"><w:r/></w:p>';
 const bound=await changedGraph(service,input,g=>{
  g.objects[0].attributes.sourceXmlKind='reserialized-fragment';evidence.xml.set(place(g.objects[0]),xml);
 });
 const uri=route=>service.resources.registry.uri(bound.state.mount,route),read=route=>service.readResource({source:input,format:'docx',resourceUri:uri(route)});
 const data=await read('body/paragraphs/1/data.json'),object=JSON.parse(data.lines.map(line=>line.text).join('\n'));
 assert.deepEqual(object.sourceEvidence,{state:'ready',kind:'reserialized-fragment',completeness:'full-subtree',byteIdenticalToSource:false,route:'body/paragraphs/1/source.xml'});
 assert.equal(object.object.sourceXml,undefined);assert.ok(!calls.includes('word_source_xml'),'the data of an object names its XML without reading it');
 const requests=[],sourceXml=wordReader.sourceXml.bind(wordReader);
 wordReader.sourceXml=async(stored,targets,signal)=>{requests.push({stored,targets});return sourceXml(stored,targets,signal);};
 const leaf=await read('body/paragraphs/1/source.xml');
 assert.deepEqual(leaf.lines.map(line=>line.text),['[Reserialized source subtree; not byte-identical to original part]',xml]);
 const state=await service.resources.registry.load(bound.state.mount);
 assert.equal(requests.length,1);assert.equal(requests[0].stored.sha256,state.source.sourceHash);assert.match(requests[0].stored.file,/source\.bin$/);
 assert.deepEqual(requests[0].targets.map(target=>target.locator),[{kind:'ooxml',part:'word/document.xml',nodePath:[0,0]}]);
 const exported=await service.exportResource({source:input,format:'docx',resourceUri:uri('body/paragraphs/1/source.xml'),exportFormat:'source'});
 assert.equal(exported.main,'source.xml');assert.equal(exported.files[0].data.toString(),xml);
 assert.ok(exported.alerts.some(alert=>alert.code==='WORD_RESERIALIZED_SOURCE'));
 const bundle=await service.exportResource({source:input,format:'docx',resourceUri:uri('body/paragraphs/1/data.json'),exportFormat:'json'});
 assert.equal(JSON.parse(bundle.files[0].data).sourceEvidence.relativePath,'evidence/body/paragraphs/1/source.xml');
 assert.equal(bundle.files.find(file=>file.name==='evidence/body/paragraphs/1/source.xml').data.toString(),xml);
 await assert.rejects(read('body/texts/1/source.xml'),{code:'DOCUMENT_RESOURCE_NOT_FOUND'});
 evidence.xml.clear();
 await assert.rejects(read('body/paragraphs/1/source.xml'),{code:'DOCUMENT_RESOURCE_NOT_FOUND'});
 await assert.rejects(service.exportResource({source:input,format:'docx',resourceUri:uri('body/paragraphs/1/source.xml'),exportFormat:'source'}),{code:'DOCUMENT_RESOURCE_NOT_FOUND'});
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
  const out=await service.exportResource({source:input,format:'docx',exportFormat:format,include_assets:true});
  const body=out.files.find(f=>f.name===out.main).data.toString();
  assert.doesNotMatch(body,/docio:\/\//);assert.match(body,/assets\/image-1\.png/);assert.match(body,/evidence\/body\/objects\/1\/data.json/);
  assert.ok(out.files.some(f=>f.name==='assets/image-1.png'));
  const local=JSON.parse(out.files.find(f=>f.name==='evidence/body/objects/1/data.json').data);
  assert.equal(local.sourceEvidence.relativePath,'evidence/body/objects/1/source.xml');
  assert.equal(out.files.find(f=>f.name===local.sourceEvidence.relativePath).data.toString(),'<object/>');
  if(format==='html')assert.match(body,/<img[^>]*src="assets\/image-1.png"/);
  if(format==='markdown')assert.match(body,/!\[[^\]]+\]\(assets\/image-1.png\)/);
  const map=JSON.parse(out.files.find(file=>file.name==='source-map.json').data),plain=out.files.find(file=>file.name===map.textFile).data.toString().split('\n');
  const tail=map.sources.findIndex(item=>item.sourceId==='tail'),span=map.spans.find(span=>span[0]===tail);
  assert.equal(Array.from(plain[span[1]-1]).slice(span[3],span[4]).join(''),' END');
 }
 service.resources.word.savedPreview=async()=>{throw new DocumentError('DOCUMENT_IMAGE_FAILED','Synthetic decoder failure');};
 for(const format of ['text','markdown','html']) {
  const out=await service.exportResource({source:input,format:'docx',exportFormat:format,include_assets:true});
  const body=out.files.find(f=>f.name===out.main).data.toString();
  assert.equal(out.coverage.assets,'partial');assert.match(body,/Synthetic decoder failure/);assert.doesNotMatch(body,/<img[^>]+unavailable\.txt|!\[[^\]]*\]\([^)]*unavailable\.txt/);
  assert.ok(JSON.parse(out.files.find(f=>f.name==='issues.json').data).some(issue=>issue.code==='WORD_PREVIEW_EXPORT_FAILED'));
  assert.match(out.files.find(f=>f.name==='assets/image-1-unavailable.txt').data.toString(),/docio:.*body\/objects\/1\/image\.png/);
 }
});

test('Word bundles share identical previews and embedded parts while preserving each source identity',async t=>{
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
 const out=await service.exportResource({source:input,format:'docx',exportFormat:'markdown'});
 assert.equal(graphLoads,1,'all preview assets share the export graph');
 assert.equal(calls.filter(op=>op==='word_parts').length,1,'the parts of a bundle are read from the package together');
 assert.equal(calls.filter(op=>op==='word_source_xml').length,1,'the XML of a bundle is read from the package together');
 assert.equal(out.files.filter(file=>file.name.endsWith('.png')).length,1);
 assert.equal(out.files.filter(file=>file.name.endsWith('.bin')).length,1);
 const embedded=JSON.parse(out.files.find(file=>file.name==='embedded-sources.json').data);
 assert.deepEqual(embedded.map(item=>item.sourceId),['shared1','shared2']);assert.equal(embedded[0].relativePath,embedded[1].relativePath);
 assert.deepEqual(embedded.map(item=>item.status),['available','available']);
 const copied=out.files.find(file=>file.name===embedded[0].relativePath);assert.equal(copied.encoding,'binary');assert.deepEqual(copied.data,payload);
 const assets=JSON.parse(out.files.find(file=>file.name==='assets.json').data);
 assert.equal(assets.length,2);assert.equal(assets[0].relativePath,assets[1].relativePath);assert.notEqual(assets[0].sourceRoute,assets[1].sourceRoute);
 const readingText=out.files.find(file=>file.name==='reading.txt').data.toString();
 assert.ok(readingText.includes('[image body/objects/1/image.png]: assets/image-1.png; details: evidence/body/objects/1/data.json'));
 assert.ok(readingText.includes('[image body/objects/2/image.png]: assets/image-1.png; details: evidence/body/objects/2/data.json'));
 for (const index of [1,2]) {
  const data=JSON.parse(out.files.find(file=>file.name===`evidence/body/objects/${index}/data.json`).data);
  assert.equal(data.sourceEvidence.relativePath,`evidence/body/objects/${index}/source.xml`);
  assert.equal(out.files.find(file=>file.name===data.sourceEvidence.relativePath).data.toString(),sourceXml);
  const source=data.object.attributes.embeddedSources[0];assert.equal(source.encoding,'package-part');assert.equal(source.part,`word/embeddings/ole${index}.bin`);
 }
});

test('an embedded part that the stored package no longer yields is reported without refusing the bundle',async t=>{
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
 const out=await service.exportResource({source:input,format:'docx',exportFormat:'text'});
 const manifest=JSON.parse(out.files.find(file=>file.name==='embedded-sources.json').data);
 assert.deepEqual(manifest.map(item=>item.status),['available','unavailable','unavailable','unavailable']);
 assert.deepEqual(out.files.find(file=>file.name===manifest[0].relativePath).data,payload);
 assert.match(manifest[1].error,/cannot be read from the stored source package/);
 assert.match(manifest[2].error,/do not match their declared size or SHA-256/);
 assert.match(manifest[3].error,/cannot be read from the stored source package/);
 assert.equal(out.alerts.filter(alert=>alert.code==='WORD_EMBEDDED_SOURCE_EXPORT_FAILED').length,3);
 assert.match(out.files[0].data.toString(),/A ⊆ B/);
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
 assert.match(recovery.lines.map(line=>line.text).join('\n'),/"format":"source"/);
});

test('rendered Word PNG export declares its main image and page selection with audit files',async t=>{
 const {service}=await setup(t,undefined,fixtureOffice),input=source();
 service.resources.word.ensureLayout=async bound=>({...bound.state,word:{...bound.state.word,layout:{pageCount:2}}});
 service.resources.word.render=async(_bound,route)=>({image:Buffer.from('png'),width:100,height:200,page:Number(route.split('/')[2]),alerts:[]});
 const out=await service.exportResource({source:input,format:'docx',exportFormat:'png',pages:'1,2'});
 assert.equal(out.main,'image-0001.png');assert.equal(out.selection,'layout/pages/1/image.png, layout/pages/2/image.png');
 assert.equal(out.representation,'word-layout-image-v1');assert.ok(out.files.some(f=>f.name==='issues.json'));
 assert.equal(JSON.parse(out.files.find(f=>f.name==='coverage.json').data).objectToPageMapping,'unknown');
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
 await assert.rejects(service.exportResource({...args,exportFormat:'png',pages:'all'}),{code:'DOCUMENT_TOO_LARGE'});
 const first=await service.renderResource({...args,page:2,imageLimits:{maxImageDimension:8}});
 assert.deepEqual([first.width,first.height],[96,72]);
 const replay=await service.renderResource({...args,resourceUri:first.resourceUri});
 assert.deepEqual(replay.image,first.image);
 const exported=await service.exportResource({...args,exportFormat:'png',pages:'2'});
 const image=exported.files.find(file=>file.name===exported.main);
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
 assert.equal(first.resourceUri, second.resourceUri);
 assert.notDeepEqual(first.image, second.image);
 assert.deepEqual((await service.renderResource({ ...args, resourceUri: first.resourceUri })).image, second.image);
 assert.deepEqual(conversions, ['first', 'second']);
});

test('Word PNG export stops rendering additional pages when its cumulative image bytes exhaust the bundle budget', async t=>{
 const {service}=await setup(t,undefined,fixtureOffice);
 const args={source:source(),format:'docx',exportFormat:'png',pages:'all'};
 service.resources.word.ensureLayout=async bound=>({...bound.state,word:{...bound.state.word,layout:{pageCount:5}}});
 const rendered=[];
 service.resources.word.render=async(_bound,path)=>{
  rendered.push(path);
  return {image:Buffer.alloc(8),width:1,height:1};
 };
 for(const budget of [15,16]){
  rendered.length=0;
  service.config.maxArtifactBytes=budget;
  await assert.rejects(service.exportResource(args),{code:'DOCUMENT_TOO_LARGE'});
  assert.deepEqual(rendered,['layout/pages/1/image.png','layout/pages/2/image.png']);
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
 const preparation={schema:'doc-field-visibility-1',sourceSha256:hash(bytes),preparedSha256:'f'.repeat(64),recordCount:2};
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
 const metadataUri=service.resources.registry.uri(first.mount,'layout/meta.json');
 const metadata=await service.readResource({...args,resourceUri:metadataUri});
 assert.deepEqual(first.docFieldVisibilityPreparation,preparation);
 assert.deepEqual(JSON.parse(metadata.lines.map(line=>line.text).join('\n')).docFieldVisibilityPreparation,preparation);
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
 assert.match(blank.lines.map(line=>line.text).join('\n'),/visual-only page; image read required/);
 assert.ok(blank.alerts.some(alert=>alert.code==='PDF_NO_NATIVE_TEXT'));
 assert.equal(blank.references.find(ref=>ref.kind==='image').uri,uri('layout/pages/3/image.png'));
 const first=await read(1);
 assert.match(first.lines.map(line=>line.text).join('\n'),/text layer of the rendered page; source-object mapping unknown\.\nSaved body on rendered page/);
 assert.equal(first.references.find(ref=>ref.kind==='image').uri,uri('layout/pages/1/image.png'));
 const nativeArgs={source:input,format:'docx',resourceUri:uri('layout/pages/1/native.txt')};
 const native=await service.readResource(nativeArgs);
 assert.ok(native.lines.some(line=>line.text==='[page 1]'));
 assert.ok(first.lines.some(line=>line.text==='\\[page 1]'));
 assert.equal(native.references.find(ref=>ref.kind==='image').uri,uri('layout/pages/1/image.png'));
 const nativeJson=await service.exportResource({...nativeArgs,exportFormat:'json'});
 const saved=JSON.parse(nativeJson.files[0].data);
 assert.equal(saved.page,1);
 assert.equal(saved.text,'Saved body on rendered page\n[page 1]\n');
 assert.deepEqual(calls,[3,1]);
 const second=await read(2);
 assert.match(second.lines.map(line=>line.text).join('\n'),/DOCUMENT_PARSE_FAILED: Synthetic PDF text failure/);
 assert.equal(second.references.find(ref=>ref.kind==='image').uri,uri('layout/pages/2/image.png'));
 assert.equal(inspections,1);
});

test('missing static source pictures mark export assets partial without refusing readable text',async t=>{
 const {service,evidence}=await setup(t),input=source();
 const bound=await changedGraph(service,input,g=>{
  g.objects.push({sourceId:'unreadable',kind:'picture',storyId:'body',parentId:'p',route:'body/pictures/1',locator:{part:'word/document.xml',nodePath:[1]},childIds:[],attributes:{disposition:'unresolved',sourceXmlKind:'reserialized-fragment'},representationIds:[],issueIds:[]});
  evidence.xml.set(place(g.objects.at(-1)),'<picture/>');
  g.objects[0].childIds.push('unreadable');
 });
 const out=await service.exportResource({source:input,format:'docx',exportFormat:'text'});
 assert.equal(out.coverage.assets,'partial');assert.match(out.files[0].data.toString(),/A ⊆ B/);
 const missing=JSON.parse(out.files.find(file=>file.name==='assets.json').data);
 assert.equal(missing[0].sourceId,'unreadable');assert.equal(missing[0].locator.part,'word/document.xml');
 assert.ok(out.alerts.some(alert=>alert.code==='WORD_SOURCE_PREVIEW_UNAVAILABLE'));
 const recovery=await service.exportResource({source:input,format:'docx',resourceUri:service.resources.registry.uri(bound.state.mount,'body/pictures/1/recovery.txt'),exportFormat:'text'});
 assert.equal(recovery.files.find(file=>file.name==='evidence/body/pictures/1/source.xml').data.toString(),'<picture/>');
});

test('unconverted embedded bytes are portable, hash checked and scoped across export formats',async t=>{
 const {service}=await setup(t),input=source(),payload=Buffer.from('original object bytes');
 await changedGraph(service,input,g=>{
  g.objects.push({sourceId:'o',kind:'object',storyId:'body',parentId:'p',route:'body/objects/1',locator:{part:'word/document.xml',nodePath:[1]},childIds:[],attributes:{disposition:'unresolved',embeddedMath:[{code:'AXMATH_UNKNOWN_RECORD',message:'Unknown record 77',offset:31,part:'word/embeddings/ole1.bin'}],embeddedSources:[{part:'word/embeddings/ole1.bin',bytes:payload.length,sha256:hash(payload),encoding:'base64',data:payload.toString('base64')}]},representationIds:[],issueIds:[]});
  g.objects[0].childIds.push('o');
 });
 for(const format of ['text','markdown','html','json']){
  const out=await service.exportResource({source:input,format:'docx',exportFormat:format});
  const manifest=JSON.parse(out.files.find(f=>f.name==='embedded-sources.json').data);
  assert.deepEqual(out.files.find(f=>f.name===manifest[0].relativePath).data,payload);
  assert.equal(manifest[0].status,'available');assert.equal(manifest[0].sourceId,'o');
  assert.match(out.files[0].data.toString(),/Unknown record 77/);
 }
 await changedGraph(service,input,g=>{
  g.objects[1].attributes.embeddedSources=[{part:'word/embeddings/bad.bin',bytes:1,sha256:hash(payload),encoding:'base64',data:'YQ=='}];
 });
 const failed=await service.exportResource({source:input,format:'docx',exportFormat:'text'});
 assert.match(failed.files[0].data.toString(),/do not match their declared size or SHA-256/);
 assert.ok(failed.alerts.some(a=>a.code==='WORD_EMBEDDED_SOURCE_EXPORT_FAILED'));
 assert.ok(!failed.files.some(f=>f.name==='evidence/body/texts/1/embedded-1.bin'));
});

function windowOfWordLeaf(service, bound, route, offset, limit) {
  return service.resources.word.read(bound, route, (state, path, resource, cursor) =>
    service.resources.window(state, path, resource, offset, limit, cursor));
}

test('original binary reading stays independent when a fresh source read retries normalization',async t=>{
 const {service}=await setup(t),input=source();
 const bound=await changedGraph(service,input,(g,state)=>{
  g.source.originalSha256=state.source.sourceHash;
  g.source.origin='original-binary';
  g.objects[1].route='binary/body/texts/1';
  g.normalization={execution:'blocked-or-failed',fallback:'original-binary-static',failure:{code:'DOCUMENT_TIMEOUT',retryable:true}};
 });
 await service.resources.registry.locked(bound.state.mount,state=>{state.format='doc';state.word.retryNormalization=true;});
 bound.state=await service.resources.registry.load(bound.state.mount);
 let retries=0;const original=service.resources.word.ensureGraph.bind(service.resources.word);
 service.resources.word.ensureGraph=async(b,refresh)=>{
  if(!refresh)return service.resources.registry.load(b.state.mount);
  retries++;
  const current=await service.resources.registry.load(b.state.mount),g=structuredClone(await service.resources.word.graph(current));
  g.normalization={sourceArtifact:'normalized.docx'};g.source.origin='normalized';g.representations[0].text='Recovered normalized content';g.objects[1].route='body/texts/1';
  const artifact=await putGraph(service.resources.registry,current,g);
  await service.resources.registry.locked(current.mount,s=>{s.word.graphArtifact=artifact;s.word.generation='normalized-retry';s.word.projections={};delete s.word.retryNormalization;});
  return service.resources.registry.load(current.mount);
 };
 await assert.rejects(service.resources.word.resource(bound,'normalization/source.docx'),{code:'DOCUMENT_RESOURCE_UNAVAILABLE'});
 const explicit={...bound,args:{...bound.args,resourceUri:service.resources.registry.uri(bound.state.mount,'reading.txt')}};
 const frozen = await windowOfWordLeaf(service, explicit, 'reading.txt', 1, 1);
 assert.equal(retries, 0);
 const oldObject={...explicit,args:{...explicit.args,resourceUri:service.resources.registry.uri(bound.state.mount,'binary/body/texts/1/data.json')}};
 assert.ok((await service.resources.word.resource(oldObject,'binary/body/texts/1/data.json')).resource.raw.object);
 const binaryRoute = 'binary/body/reading.txt';
 const resourceUri = service.resources.registry.uri(bound.state.mount, binaryRoute);
 const binary = { ...explicit, args: { ...explicit.args, resourceUri } };
 const originalWindow = await windowOfWordLeaf(service, binary, binaryRoute, 1, 1);
 const fresh = await windowOfWordLeaf(service, { ...bound, args: { ...bound.args, offset: 1 } }, 'reading.txt', 1, 120);
 assert.equal(retries, 1);
 assert.match(fresh.lines.map(line => line.text).join('\n'), /Recovered normalized content/);
 const stale = { ...explicit, args: { ...explicit.args, cursor: frozen.cursor } };
 await assert.rejects(windowOfWordLeaf(service, stale, 'reading.txt', 2, 1),
   { code: 'DOCUMENT_RESOURCE_SOURCE_CHANGED' });
 const retained=await service.resources.word.resource(oldObject,'binary/body/texts/1/data.json');
 assert.equal(retained.resource.raw.object.route,'binary/body/texts/1');
 assert.doesNotMatch(JSON.stringify(retained.resource.raw),/Recovered normalized content/);
 const continued = { ...binary, args: { ...binary.args, cursor: originalWindow.cursor } };
 const originalNext = await windowOfWordLeaf(service, continued, binaryRoute, 2, 1);
 assert.equal(originalNext.lines[0].text,'second');
 service.resources.word.ensureGraph=original;
});

test('storing the leaf of a formula in another story preserves a committed body cursor',async t=>{
 const {service}=await setup(t),input=source();
 const bound=await changedGraph(service,input,g=>{
  g.objects.push({sourceId:'header-math',kind:'equation',storyId:'h',parentId:null,route:'headers/1/equations/1',locator:{part:'word/header1.xml'},childIds:[],representationIds:['header-rep'],issueIds:[],attributes:{disposition:'represented'}});
  g.representations.push({id:'header-rep',sourceId:'header-math',kind:'latex',role:'reading',status:'ready',admission:'accepted',text:'x'});
  g.stories.push({id:'h',kind:'header',route:'headers/1',rootIds:['header-math']});
 });
 const first=await service.readResource({source:input,format:'docx',limit:1});
 const latex=await service.readResource({source:input,format:'docx',resourceUri:service.resources.registry.uri(bound.state.mount,'headers/1/equations/1/latex.txt')});
 assert.deepEqual(latex.lines.map(line=>line.text),['x']);
 const state=await service.resources.registry.load(bound.state.mount);
 assert.ok(state.word.projections['headers/1/equations/1/latex.txt']);
 const next=await service.readResource({source:input,format:'docx',resourceUri:first.resourceUri,offset:2,limit:1,cursor:first.cursor});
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
  g.legacy={originalSha256:'a'.repeat(64),objects:[{sourceId:'legacy-object-1',route:'legacy/objects/1',locator:{storage:'ObjectPool/_123'},activity:'unknown',mapping:'unknown',embeddedMath:[{text:'x^2',status:'ready',scope:'original-storage-evidence'}],embeddedSources:[{path:'ObjectPool/_123/Equation Native',encoding:'base64',data:payload.toString('base64'),bytes:payload.length,sha256:hash(payload)}]}]};
 });
 for(const format of ['text','markdown','html','json']){
  const out=await service.exportResource({source:input,format:'docx',exportFormat:format});
  const evidence=JSON.parse(out.files.find(f=>f.name==='legacy-storage-evidence.json').data);
  assert.equal(evidence.bodyMapping,'unknown');assert.equal(evidence.objects[0].embeddedMath[0].text,'x^2');
  assert.deepEqual(out.files.find(f=>f.name==='evidence/legacy/objects/1/embedded-1.bin').data,payload);
  assert.match(out.files[0].data.toString(),/legacy-storage-evidence.json/);
  assert.doesNotMatch(out.files[0].data.toString(),/x\^2/);
 }
 const local=await service.exportResource({source:input,format:'docx',resourceUri:service.resources.registry.uri(bound.state.mount,'body/paragraphs/1/data.json'),exportFormat:'json'});
 assert.ok(!local.files.some(f=>f.name.includes('legacy')||f.name.endsWith('.bin')));
 assert.doesNotMatch(local.files[0].data.toString(),/ObjectPool|x\^2/);
});

test('portable original field bindings retain scoped bookmark proof without private preparation paths',async t=>{
 const {service}=await setup(t),input=source();
 const proof={status:'bound',method:'original-field-bookmark-v1',bookmarkName:'dshEq_first',bookmarkId:'7',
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
  const out=await service.exportResource({source:input,format:'docx',exportFormat:format});
  const evidence=JSON.parse(out.files.find(f=>f.name==='original-field-bindings.json').data);
  assert.equal(evidence.bindings.length,2);assert.equal(evidence.bindings[0].streamSha256,proof.streamSha256);
  assert.deepEqual(evidence.bindings[0].startNodePath,proof.startNodePath);
  assert.deepEqual(evidence.bindings[0].normalizedLocator.nodePath,proof.normalizedLocator.nodePath);
  assert.equal(evidence.bindings[0].fieldSourceId,'field-10');
  assert.equal(evidence.bindings[1].sourceKind,'cached-picture');
  assert.equal(evidence.bindings[1].pictureSha256,'e'.repeat(64));
  assert.equal(evidence.bindings[1].picLocation,1234);
  assert.ok(!JSON.stringify(evidence).includes('private-'));
  assert.match(out.files[0].data.toString(),/original-field-bindings\.json/);
 }
 const selected=await service.exportResource({source:input,format:'docx',resourceUri:service.resources.registry.uri(bound.state.mount,'body/equations/1/reading.txt'),exportFormat:'markdown'});
 const local=JSON.parse(selected.files.find(f=>f.name==='original-field-bindings.json').data);
 assert.equal(local.bindings.length,1);assert.equal(local.bindings[0].bookmarkName,'dshEq_first');
 assert.doesNotMatch(JSON.stringify(local),/dshPic_other|field-30|private-/);
 const unrelated=await service.exportResource({source:input,format:'docx',resourceUri:service.resources.registry.uri(bound.state.mount,'issues.txt'),exportFormat:'json'});
 assert.ok(!unrelated.files.some(f=>f.name==='original-field-bindings.json'));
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
  const uri = registry.uri(bound.state.mount, 'body/paragraphs/1/reading.txt');
  const first = await service.readResource({ source: input, format: 'docx', resourceUri: uri });
  assert.equal(first.lines[0].text, 'A ⊆ B');
  await rm(join(registry.root, `alias-${hash(bound.state.alias)}.json`));
  await assert.rejects(registry.load(bound.state.alias), { code: 'DOCUMENT_RESOURCE_NOT_FOUND', reason: 'alias-not-registered' });
  const graphs = calls.filter(call => call === 'word_build').length;
  const rebuilt = await service.readResource({ source: input, format: 'docx', resourceUri: uri });
  assert.deepEqual(rebuilt.lines, first.lines);
  assert.equal(parseResourceUri(rebuilt.resourceUri).route, 'body/paragraphs/1/reading.txt');
  assert.ok(calls.filter(call => call === 'word_build').length >= graphs);
  const again = await service.readResource({ source: input, format: 'docx', resourceUri: rebuilt.resourceUri });
  assert.deepEqual(again.lines, first.lines);
});
