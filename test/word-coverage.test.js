import { wordEvidencePath } from '../dist/word/word-routes.js';
import test from 'node:test';
import assert from 'node:assert/strict';
import { projectWord, projectWordResource, projectWordCoverage, exportWordGraph } from '../dist/word/word-projector.js';
import { wordAccounting } from '../dist/word/word-export.js';
import { WordResources } from '../dist/word/word-resources.js';

const options = {uri: route => `docio://coverage.docx/${route}`};
function graph() {
  return {schemaVersion:'word-graph', stories:[{id:'body',kind:'body',route:'body',rootIds:[]}], objects:[], representations:[], issues:[],
    coverage:{responsibilityCount:999, dispositions:{represented:999}, unexplainedPartCount:2}};
}
function object(g, id, kind, attributes = {}, storyId = 'body', parentId = null) {
  const value = {sourceId:id,kind,storyId,parentId,route:`${storyId}/${kind}s/${id}`,locator:{kind:'ooxml',nodePath:[g.objects.length]},
    attributes,childIds:[],representationIds:[],issueIds:[]};
  g.objects.push(value);
  if (parentId) g.objects.find(item => item.sourceId === parentId).childIds.push(id);
  else g.stories.find(item => item.id === storyId).rootIds.push(id);
  return value;
}
function reading(g, owner, text, extra = {}) {
  const rep = {id:`r-${owner.sourceId}`,sourceId:owner.sourceId,kind:'text',role:'reading',execution:'ready',admission:'accepted',text,...extra};
  g.representations.push(rep);owner.representationIds.push(rep.id);return rep;
}
function preview(g, owner) {
  const rep = {id:`preview-${owner.sourceId}`,sourceId:owner.sourceId,kind:'static-image',role:'preview',execution:'ready',admission:'accepted',
    artifact:{path:`${'a'.repeat(64)}.png`,width:10,height:10}};
  g.representations.push(rep);owner.representationIds.push(rep.id);
}

test('projected responsibility and loss accounting agrees with read and ordinary JSON export', () => {
  const g = graph();
  const partial = object(g,'partial','field',{disposition:'represented',resultStatus:'missing',fieldClass:'math'});
  reading(g,partial,'partial source',{sourceCoverage:'partial'});
  const covered = projectWordCoverage(g,options), accounting = wordAccounting(g);
  assert.deepEqual(covered.dispositions,{unresolved:1});
  assert.deepEqual(covered.sourceDispositions,{represented:999});
  assert.equal(covered.knownLossCount,1);
  assert.equal(covered.reportedKnownLossIssueCount,0);
  assert.equal(covered.semanticQuality,'known-loss');
  assert.equal(projectWord(g,options).semanticQuality,'known-loss');
  assert.equal(accounting.responsibilityCount,1);
  assert.equal(accounting.represented,0);
  assert.equal(accounting.unresolved,1);
  assert.equal(accounting.unexplainedPartCount,2);
  assert.match(accounting.unexplainedPartCountBasis,/package-part-inventory/);
  assert.equal(exportWordGraph(g).coverage.knownLossCount,1);
});

test('accounting identifies normalized and original binary source scopes independently',()=>{
  const g=graph();
  g.source={origin:'normalized'};assert.equal(wordAccounting(g).scope,'normalized DOCX source');
  g.source={origin:'original-binary'};assert.equal(wordAccounting(g).scope,'original DOC binary source');
});

test('loss evidence counts affected source objects once while preserving explicit issue count', () => {
  const g = graph(), failed = object(g,'e','equation',{disposition:'unresolved'});
  reading(g,failed,'wrong',{correctness:'known-error'});
  g.issues.push({id:'a',sourceId:'e',code:'LOSS',message:'a',knownLoss:true}, {id:'b',sourceId:'e',code:'LOSS',message:'b',knownLoss:true},
    {id:'unowned',code:'LOSS',message:'document evidence',knownLoss:true});
  const covered = projectWordCoverage(g,options);
  assert.equal(covered.knownLossCount,2);
  assert.equal(covered.reportedKnownLossIssueCount,3);
  assert.equal(exportWordGraph(g).coverage.knownErrorRepresentations,1);
  assert.equal(exportWordGraph(g).coverage.knownLossCount,2);
});

test('saved visual-only objects declare deferred pixels without inferring text or mathematical loss', () => {
  const g = graph(), image = object(g,'image','picture',{disposition:'represented'});
  preview(g,image);
  const covered = projectWordCoverage(g,options);
  assert.equal(covered.readingImpact.degraded,0);
  assert.equal(covered.readingImpact['deferred-visual'],1);
  assert.equal(covered.knownLossCount,0);
  assert.equal(covered.semanticQuality,'not-independently-verified');
  assert.equal(projectWord(g,options).semanticQuality,'not-verified');
  assert.equal(covered.textReadingBoundary.visualOnlyObjectCount,1);
  assert.equal(covered.textReadingBoundary.savedPreviewAvailableCount,1);
  assert.equal(covered.textReadingBoundary.visualPixelsIncluded,false);
  assert.equal(covered.textReadingBoundary.imageContentSemantics,'not-inferred');
  assert.deepEqual(covered.textReadingBoundary.visualOnlyByKind,{picture:1,object:0,ole:0});
  const data = projectWordResource(g,wordEvidencePath(image.route),options).raw;
  assert.equal(data.readingImpact,'deferred-visual');
  assert.equal(data.textReadingBoundary.kind,'visual-only');
  assert.equal(data.textReadingBoundary.visualPixelsIncluded,false);
});

test('unavailable visual source and admitted object text have separate boundaries', () => {
  const g = graph();object(g,'missing','picture',{disposition:'unresolved'});
  const formula = object(g,'formula','object',{disposition:'represented'});
  reading(g,formula,'x+1',{kind:'latex',latex:'x+1'});preview(g,formula);
  const covered = projectWordCoverage(g,options);
  assert.equal(covered.readingImpact.blocking,1);
  assert.equal(covered.knownLossCount,1);
  assert.equal(covered.textReadingBoundary.visualOnlyObjectCount,1);
  assert.equal(covered.textReadingBoundary.savedPreviewAvailableCount,0);
});

test('failed mathematical interpretation remains degraded alongside deferred visual content', () => {
  const g=graph(), image=object(g,'image','picture',{disposition:'represented'});preview(g,image);
  const math=object(g,'math','object',{disposition:'unresolved',embeddedMath:[{code:'MTEF_UNKNOWN_RECORD',message:'Unknown record'}]});preview(g,math);
  g.issues.push({id:'m',sourceId:'math',code:'MTEF_UNKNOWN_RECORD',message:'Unknown record'});
  const covered=projectWordCoverage(g,options);
  assert.deepEqual(covered.readingImpact,{blocking:0,degraded:1,'deferred-visual':1,none:0});
  assert.equal(covered.knownLossCount,1);
  assert.equal(covered.semanticQuality,'known-loss');
  const ledger=projectWordResource(g,'issues.txt',options);
  assert.equal(ledger.raw.summary[0].impact,'degraded');
});

test('an unknown OLE without an equation stream is not evidence of lost mathematics', () => {
  const g=graph(), picture=object(g,'pbrush','object',{disposition:'unresolved',objects:[{progId:''}],
    embeddedMath:[{progId:'',code:'MTEF_STREAM_MISSING',message:'No Equation Native stream'}]});preview(g,picture);
  g.issues.push({id:'m',sourceId:'pbrush',code:'EMBEDDED_OBJECT_UNINTERPRETED',message:'No Equation Native stream'});
  const covered=projectWordCoverage(g,options);
  assert.equal(covered.readingImpact['deferred-visual'],1);
  assert.equal(covered.readingImpact.degraded,0);
  assert.equal(covered.knownLossCount,0);
  picture.attributes.objects[0].progId='Equation.DSMT4';
  assert.equal(projectWordCoverage(g,options).readingImpact.degraded,1);
});

test('per-story character accounting distinguishes expanded textboxes from deferred visible stories', () => {
  const g = graph();
  for (const [id,kind] of [['anchor','textbox'],['orphan','textbox'],['header','header'],['hidden','textbox']]) {
    g.stories.push({id,kind,route:id,rootIds:[],...(id==='hidden'?{attributes:{excludedFromDefault:true}}:{})});
    reading(g,object(g,`${id}-text`,'text',{disposition:'represented'},id),id==='header'?'𝑥O':'𝑥中');
  }
  object(g,'box','textbox',{disposition:'represented',storyRef:'anchor'});
  const boundary = projectWordCoverage(g,options).textReadingBoundary;
  assert.equal(boundary.externalStoryCount,1);
  assert.equal(boundary.externalStoryCharacterCount,2);
  assert.equal(boundary.stories.find(story=>story.id==='anchor').includedInBody,true);
  assert.equal(boundary.stories.find(story=>story.id==='orphan').includedInBody,true);
  assert.equal(boundary.stories.find(story=>story.id==='header').outsideBodyReadingCharacterCount,2);
  assert.ok(!boundary.stories.some(story=>story.id==='hidden'));
});

test('Word candidate carries visual object and external story counts', async () => {
  const g = graph(), picture = object(g,'image','picture',{disposition:'represented'});preview(g,picture);
  g.stories.push({id:'header',kind:'header',route:'header',rootIds:[]});
  reading(g,object(g,'header-text','text',{disposition:'represented'},'header'),'𝑥O');
  const resource = projectWordResource(g,'reading.txt',options);
  const state = {key:'test',mount:'coverage.docx',format:'docx',word:{graphArtifact:'graph',generation:'test',bodyIndex:false}};
  const fake = new WordResources({registry:{uri:(_mount,route)=>options.uri(route)}});
  fake.resource=async()=>({state,resource});fake.graph=async()=>g;fake.current=async()=>{};
  const window = await fake.read({args:{},state,version:1}, 'reading.txt',
    () => ({ facts: { quality: 'not-verified' }, references: [], alerts: [] }));
  assert.ok(window.references.length > 0);
  assert.ok(window.references.every(reference =>
    !reference.inline && reference.scope === 'document' && reference.role === 'navigation'));
  assert.deepEqual(window.facts, { quality: 'not-verified', visualOnlyObjectCount: 1 });
  const story = window.alerts.find(alert => alert.code === 'WORD_EXTERNAL_STORIES');
  assert.equal(story.count, 1);
  assert.deepEqual(story.params, { characters: 2 });
});

test('scoped nested anchors become valid story roots before accounting, with unrelated stories isolated', () => {
  const g = graph(), paragraph = object(g,'paragraph','paragraph');
  const anchor = object(g,'anchor','textbox',{disposition:'represented',storyRef:'box'},'body',paragraph.sourceId);
  g.stories.push({id:'box',kind:'textbox',route:'box',rootIds:[]}, {id:'private',kind:'header',route:'private',rootIds:[]});
  reading(g,object(g,'box-text','text',{disposition:'represented'},'box'),'𝑥O');
  reading(g,object(g,'private-text','text',{disposition:'represented'},'private'),'PRIVATE');
  const exported = exportWordGraph(g,wordEvidencePath(anchor.route));
  assert.deepEqual(exported.stories.find(story=>story.id==='body').rootIds,['anchor']);
  assert.equal(exported.objects.find(item=>item.sourceId==='anchor').parentId,null);
  assert.deepEqual(exported.objects.map(item=>item.sourceId),['anchor','box-text']);
  assert.equal(exported.coverage.textReadingBoundary.stories[0].includedInBody,true);
  assert.equal(exported.coverage.textReadingBoundary.externalStoryCharacterCount,0);
  assert.ok(!JSON.stringify(exported).includes('PRIVATE'));
  assert.equal(projectWordCoverage(exported,options).responsibilityCount,2);
});

test('a grouped equation and a nearby floating condition keep independent source text and a located note', () => {
  const g = graph();
  g.source = { originalFormat: 'doc', origin: 'normalized' };
  const paragraph = object(g, 'p', 'paragraph');
  const equation = object(g, 'eq', 'equation', { disposition: 'represented' }, 'body', paragraph.sourceId);
  const latex = '\\left\\{\\begin{gathered}a\\\\b\\end{gathered}\\right.';
  reading(g, equation, latex, { kind: 'latex', latex });
  const second = object(g, 'p2', 'paragraph');
  const owner = object(g, 'tb', 'textbox', { storyRef: 'tb', disposition: 'represented',
    layout: { kind: 'floating', anchorParagraphId: second.sourceId } }, 'body', second.sourceId);
  g.stories.push({ id: 'tb', kind: 'textbox', route: 'tb', rootIds: [] });
  const box = object(g, 't', 'paragraph', {}, 'tb');
  reading(g, object(g, 'value', 'text', { disposition: 'represented' }, 'tb', box.sourceId), 'x > 1');
  const view = projectWord(g, options);
  assert.deepEqual(view.lines, ['$' + latex + '$', '[textbox: x > 1]']);
  const note = view.alerts.find(a => a.code === 'WORD_EQUATION_ADJACENT_TEXTBOX');
  assert.equal(note.severity, 'info');
  assert.ok(note.lines.some(line => line.start === 1));
  delete owner.attributes.layout;
  assert.equal(projectWord(g, options).alerts.some(a => a.code === note.code), false);
});
