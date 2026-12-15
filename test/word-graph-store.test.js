import test from 'node:test';
import assert from 'node:assert/strict';
import {mkdtemp,readFile,rm} from 'node:fs/promises';
import {join} from 'node:path';
import {tmpdir} from 'node:os';
import {encodeWordGraphStore,decodeWordGraphStore,writeWordGraphStore,wordGraphStoreLines,WORD_GRAPH_STORE} from '../dist/word/word-graph-store.js';
import {hash} from '../dist/resource-registry.js';

const MAX=64*1024*1024;
const roundTrip=value=>decodeWordGraphStore(encodeWordGraphStore(value,MAX));
const plain=value=>JSON.parse(JSON.stringify(value));
function edited(value,change){
 const lines=[...wordGraphStoreLines(value)].map(line=>JSON.parse(line));change(lines);
 return Buffer.from(lines.map(line=>JSON.stringify(line)).join('\n')+'\n');
}

function graph(count=100){
 const style={fonts:{ascii:'Times New Roman',eastAsia:'ＭＳ 明朝'},size:22,language:{val:'ja-JP',eastAsia:'ja-JP'}};
 const result={schemaVersion:'word-graph-v1',source:{format:'docx',origin:'original'},stories:[{id:'body',route:'body',kind:'body',rootIds:[]}],objects:[],representations:[],issues:[],
  unknown:JSON.parse('{"__proto__":[0,1,2,3,4,5],"constructor":null}')};
 for(let index=0;index<count;index++){
  const identity=`source-${index}`;
  result.stories[0].rootIds.push(identity);
  result.objects.push({sourceId:identity,kind:index%7?'text':'paragraph',storyId:'body',parentId:index?`source-${index-1}`:null,route:`body/paragraphs/${index+1}`,
   locator:{kind:'ooxml',origin:'original',part:'word/document.xml',nodePath:[0,index]},childIds:index+1<count?[`source-${index+1}`]:[],
   attributes:{style:structuredClone(style),disposition:'represented',sourceXmlKind:'reserialized-fragment'},representationIds:[`rep-${index}`],issueIds:index%10?[]:[`issue-${index}`]});
  result.representations.push({id:`rep-${index}`,sourceId:identity,ownerId:identity,kind:'text',role:'reading',origin:'deterministic-transform',status:'ready',execution:'ready',
   admission:'accepted',sourceCoverage:'accounted',correctness:'not-independently-verified',visualMatch:'not-applicable',issueIds:[],provenance:{backend:'word-source-reader'},text:`語${index} 😀 &`});
  if(index%10===0)result.issues.push({id:`issue-${index}`,code:'DRAWING_LAYOUT_UNRESOLVED',severity:'warning',sourceId:identity,knownLoss:false,message:'Saved pixels do not establish page layout.',fallback:{kind:'recovery'}});
 }
 return result;
}

test('a stored graph decodes to what JSON keeps of it, with its key order and unknown fields',()=>{
 const original=graph(),stored=encodeWordGraphStore(original,MAX),decoded=decodeWordGraphStore(stored);
 assert.deepEqual(decoded,plain(original));
 assert.equal(JSON.stringify(decoded),JSON.stringify(original));
 assert.equal(Object.getPrototypeOf(decoded.unknown),Object.prototype);
 assert.ok(Object.hasOwn(decoded.unknown,'__proto__'));
 assert.ok(stored.length<Buffer.byteLength(JSON.stringify(original))*.35,'rows are stored by position against a template');
 const head=JSON.parse(stored.subarray(0,stored.indexOf(10)).toString());
 assert.equal(head.schema,WORD_GRAPH_STORE);
 assert.deepEqual(head.keys,Object.keys(original));
 assert.deepEqual(head.graph.stories[0].rootIds.slice(0,3),[0,1,2],'a story names its roots by position');
});

test('rows are the reader\'s own while values that rows share are one frozen instance',()=>{
 const decoded=roundTrip(graph(3));
 assert.equal(decoded.objects[0].attributes.style,decoded.objects[1].attributes.style);
 assert.ok(Object.isFrozen(decoded.objects[0].attributes.style.fonts));
 assert.equal(decoded.representations[0].provenance,decoded.representations[2].provenance);
 decoded.normalization={execution:'ready'};
 decoded.objects[0].route='body/paragraphs/changed';
 decoded.objects[0].attributes.disposition='unresolved';
 decoded.representations[0].text='updated representation';
 assert.equal(decoded.objects[1].attributes.disposition,'represented');
 assert.equal(decoded.representations[1].text,'語1 😀 &');
 assert.throws(()=>{decoded.objects[0].attributes.style.fonts.ascii='mutated';},TypeError);
});

test('a row that does not fit the positional form is stored as it is',()=>{
 const original=graph(6);
 original.objects[1].future={value:'source-0'};
 original.objects[2].childIds=['source-3',7];
 original.objects[3].locator={kind:'doc-binary-field',cpStart:10,cpEnd:20};
 original.objects[4].attributes={['__proto__']:'own key'};
 original.objects[5].parentId='not-an-object';original.objects[5].childIds=['also-missing'];
 original.representations[0].sourceId='not-an-object';original.representations[1].sourceId=4;
 delete original.representations[2].ownerId;
 original.representations[3].text=undefined;
 original.issues[0].extra=[{deep:[1,2,{three:null}]}];
 original.stories.push({id:'other',route:'other',kind:'header',rootIds:['missing-root','source-2']},'not a story');
 const decoded=roundTrip(original);
 assert.deepEqual(decoded,plain(original));
 assert.equal(JSON.stringify(decoded),JSON.stringify(original));
});

test('numeric keys and nested numbering state keep their JSON object form',()=>{
 const original=graph(2);
 original.objects[0].attributes.style.numberingState={0:{level:0,counter:3},2:{level:2,counter:7}};
 original.future={1:'earlier numeric','1':'last string',2.5:{false:'false key',null:'null key'},nested:[{7:'seven'},{true:'true key'}]};
 assert.deepEqual(roundTrip(original),plain(original));
});

test('many rows are stored in chunks and every definition precedes the rows that use it',()=>{
 const original=graph(9000);
 for(const [index,object] of original.objects.entries()){object.attributes.width=index*3;object.attributes.align=['left','right','center'][index%3];}
 const lines=[...wordGraphStoreLines(original)].map(line=>JSON.parse(line));
 assert.equal(lines.filter(line=>line.objects).length,3);
 assert.deepEqual(lines.filter(line=>line.objects).map(line=>line.objects.length),[4096,4096,808]);
 const templates=lines.flatMap(line=>line.define?.attributes??[]);
 assert.ok(templates.length<40,`${templates.length} attribute templates`);
 assert.ok(templates.some(template=>template.vary.includes('width')));
 let defined=0;
 for(const line of lines){
  defined+=line.define?.attributes?.length??0;
  for(const row of line.objects??[])assert.ok(row[9]<defined,'an object names a template that is already defined');
 }
 assert.deepEqual(decodeWordGraphStore(Buffer.from(lines.map(line=>JSON.stringify(line)).join('\n'))),plain(original));
});

test('writing a store to a file gives the stored bytes, their size and their digest',async t=>{
 const directory=await mkdtemp(join(tmpdir(),'word-graph-store-'));t.after(()=>rm(directory,{recursive:true,force:true}));
 const original=graph(50),expected=encodeWordGraphStore(original,MAX),file=join(directory,'graph.jsonl');
 assert.deepEqual(writeWordGraphStore(original,file,MAX),{bytes:expected.length,sha256:hash(expected)});
 assert.deepEqual(await readFile(file),expected);
 assert.throws(()=>writeWordGraphStore(original,file,MAX),{code:'EEXIST'});
 assert.throws(()=>writeWordGraphStore(original,join(directory,'small.jsonl'),expected.length-1),{code:'DOCUMENT_TOO_LARGE'});
 assert.throws(()=>encodeWordGraphStore(original,expected.length-1),{code:'DOCUMENT_TOO_LARGE'});
 assert.equal(encodeWordGraphStore(original,expected.length).length,expected.length);
});

test('a graph without its row families is refused, and one without stories is stored',()=>{
 assert.throws(()=>encodeWordGraphStore({schemaVersion:'word-graph-v1',objects:{},stories:[],representations:[],issues:[]},MAX),{code:'DOCUMENT_WORKER_PROTOCOL'});
 assert.throws(()=>encodeWordGraphStore({schemaVersion:'word-graph-v1',stories:[],representations:[],issues:[]},MAX),{code:'DOCUMENT_WORKER_PROTOCOL'});
 assert.throws(()=>encodeWordGraphStore({schemaVersion:'word-graph-v1',objects:['row'],stories:[],representations:[],issues:[]},MAX),{code:'DOCUMENT_WORKER_PROTOCOL'});
 const bare={schemaVersion:'word-graph-v1',objects:[],representations:[],issues:[]};
 assert.deepEqual(roundTrip(bare),bare);
});

for(const [name,change] of Object.entries({
 'another schema':lines=>{lines[0].schema='word-graph-rows-v0';},
 'a head without keys':lines=>{delete lines[0].keys;},
 'a key that is not a string':lines=>{lines[0].keys.push(7);},
 'an unknown line':lines=>{lines.push({rows:[]});},
 'an undefined string':lines=>{lines.find(line=>line.objects).objects[0][1]=9999;},
 'a negative template':lines=>{lines.find(line=>line.objects).objects[0][9]=-2;},
 'an undefined template':lines=>{lines.find(line=>line.representations).representations[0][0]=9999;},
 'an undefined shared value':lines=>{const row=lines.find(line=>line.objects).objects[0];row[row.length-1]=9999;},
 'a row with a value too many':lines=>{lines.find(line=>line.issues).issues[0].push('extra');},
 'a row with a value too few':lines=>{lines.find(line=>line.representations).representations[0].pop();},
 'an owner beyond the objects':lines=>{const line=lines.find(line=>line.representations),template=lines.flatMap(item=>item.define?.representations??[])[line.representations[0][0]];
  line.representations[0][1+template.vary.indexOf('sourceId')]=9999;},
 'a child beyond the objects':lines=>{lines.find(line=>line.objects).objects[0][6]=[9999];},
 'a root beyond the objects':lines=>{lines[0].graph.stories[0].rootIds[0]=9999;},
 'a template without its lists':lines=>{delete lines.find(line=>line.define?.attributes).define.attributes[0].vary;},
 'a row that is not a row':lines=>{lines.find(line=>line.objects).objects[0]='row';},
}))test(`a store with ${name} is refused`,()=>{
 assert.throws(()=>decodeWordGraphStore(edited(graph(3),change)),{code:'DOCUMENT_WORKER_PROTOCOL'});
});

test('bytes that are not a store are refused',()=>{
 for(const bytes of [Buffer.alloc(0),Buffer.from('\n\n'),Buffer.from('tampered graph'),Buffer.from('{"schemaVersion":"word-graph-v1","objects":[]}\n'),
  Buffer.concat([encodeWordGraphStore(graph(2),MAX),Buffer.from('{"objects":[')])]){
  assert.throws(()=>decodeWordGraphStore(bytes),{code:'DOCUMENT_WORKER_PROTOCOL'});
 }
});

test('a long text is a value of its row and a short one that recurs is a template constant',()=>{
 const original=graph(40);
 for(const [index,representation] of original.representations.entries())representation.text=index%2?'x'.repeat(200):'same';
 const lines=[...wordGraphStoreLines(original)].map(line=>JSON.parse(line));
 const templates=lines.flatMap(line=>line.define?.representations??[]);
 assert.ok(templates.some(template=>template.base.text==='same'));
 assert.ok(templates.every(template=>template.base.text===null||template.base.text.length<=64));
 assert.deepEqual(roundTrip(original),plain(original));
});
