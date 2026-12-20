import { wordObjectImageRoute } from '../dist/word/word-image-routes.js';
import { projectLineForSearch } from '../dist/view/search-projection.js';
import { wordEvidencePath, wordStoryPath, wordObjectPath } from '../dist/word/word-routes.js';
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { projectWord, projectWordReading, projectWordResource, wordResourceProjector, exportWordGraph, exportWordPortable, singlePlainWordLine } from '../dist/word/word-projector.js';

const uri = route => `docio://fixture.docx/${route}`;
const options = { uri, lineWidth: 120 };
const evidenced = node => { node.attributes.sourceXmlKind ??= 'reserialized-fragment'; return node; };
const withXml = entries => ({ ...options, sourceXml: new Map(Object.entries(entries)) });

test('bookmark navigation excludes generated DOC binding names and retains similarly named user bookmarks', () => {
  const graph = fixture();
  object(graph, 'p', 'paragraph');
  graph.stories[0].attributes = { bookmarks: [{ name: 'dshEq_1' }, { name: 'dshEq_2' }] };
  graph.originalFieldBindings = { bindings: [{ bookmarkName: 'dshEq_1' }], rejected: [{ name: 'dshEq_2' }] };
  const index = () => projectWordResource(graph, 'index.txt', options).lines.join('\n');
  assert.doesNotMatch(index(), /bookmarks\.txt/);
  graph.stories[0].attributes.bookmarks.push({ name: 'dshEq_author' });
  assert.match(index(), /bookmarks\.txt/);
  assert.deepEqual(projectWordResource(graph, 'bookmarks.txt', options).lines, ['[reading.txt] dshEq_author']);
});

test('a repeated Word diagnostic keeps its locator, exact first message and complete source records', () => {
  const g = fixture();
  object(g, 'p', 'paragraph', null, {}, 'body/paragraphs/1');
  object(g, 'q', 'paragraph', null, {}, 'body/paragraphs/2');
  const message = 'Drawing placement remains in the original package.';
  g.issues = ['p', 'q'].map(sourceId => ({ sourceId, code: 'DRAWING_LAYOUT_NOT_RECONSTRUCTED', message }));
  const ledger = projectWordResource(g, 'issues.txt', options);
  assert.deepEqual(ledger.lines.slice(0, 2), ['[Actionable Gaps]', 'No actionable gaps recorded']);
  assert.match(ledger.lines[2], /2 info/);
  assert.deepEqual(ledger.raw.issues.map(issue => issue.message), [message, message]);
});

test('floating textbox follows its source anchor paragraph in every reading projection',()=>{
  const g=fixture(); object(g,'p','paragraph');
  object(g,'box','textbox','p',{storyRef:'textbox',layout:{kind:'floating',anchorParagraphId:'p',mapping:'source-paragraph-anchor'}});
  text(g,'body','p','QUESTION');
  const q=object(g,'q','paragraph'); g.stories[0].rootIds.pop(); q.storyId='textbox';
  const label=text(g,'label','q','LABEL');label.storyId='textbox';
  g.stories.push({id:'textbox',kind:'textbox',route:'textboxes/1',rootIds:['q']});
  const out=projectWord(g,options), exported=exportWordPortable(g,'reading.txt',options);
  for(const value of [out.lines.join('\n'),exported.text,exported.markdown,exported.html]) assert.ok(value.indexOf('QUESTION') < value.indexOf('LABEL'));
  assert.ok(out.alerts.some(item=>item.code==='READING_ORDER_ANCHORED'));
  assert.ok(out.sourceMap.spans.some(item=>item.sourceId==='label'));
});

test('a saved page number anchored in a footer textbox has one index entry with two working scopes', () => {
  const graph = fixture();
  const p = object(graph, 'f', 'paragraph');
  const anchor = object(graph, 'anchor', 'textbox', 'f', { storyRef: 'box', disposition: 'represented' });
  const inner = object(graph, 't', 'paragraph');
  const field = object(graph, 'page', 'field', 't', { fieldType: 'PAGE', resultStatus: 'saved' });
  const value = text(graph, 'saved', 'page', 'iii');
  for (const item of [p, anchor]) item.storyId = 'footer';
  for (const item of [inner, field, value]) item.storyId = 'box';
  graph.stories[0].rootIds.length = 0;
  graph.stories.push({ id: 'footer', route: 'footers/1', kind: 'footer', rootIds: ['f'] },
    { id: 'box', route: 'textboxes/1', kind: 'textbox', rootIds: ['t'], attributes: { anchorId: 'anchor' } });
  const index = projectWordResource(graph, 'index.txt', options).lines.join('\n');
  assert.match(index, /stories\/footers\/1/);
  assert.doesNotMatch(index, /stories\/textboxes\/1/);
  for (const story of ['footers', 'textboxes']) {
    const leaf = projectWordResource(graph, 'stories/' + story + '/1/reading.txt', options);
    assert.deepEqual(leaf.lines, ['[saved page number] iii']);
  }
  anchor.attributes.excludedFromDefault = true;
  const remaining = projectWordResource(graph, 'index.txt', options).lines.join('\n');
  assert.match(remaining, /stories\/textboxes\/1/);
});

test('Word table data shares visual-cell evidence and the actual projection contract',()=>{
  const g=fixture();object(g,'table','table',null,{},'body/tables/1');
  object(g,'cell','cell','table',{row:1,column:1,columnSpan:2});
  for(const [i,value] of ['first paragraph','second paragraph'].entries()){object(g,`p${i}`,'paragraph','cell');text(g,`t${i}`,`p${i}`,value);}
  const data=projectWordResource(g,'meta/tables/1/record.json',options).raw.table;
  assert.equal(data.projection.format,'records');
  assert.equal(data.data.table_cells[0].rawText,'first paragraph\nsecond paragraph');
  const imageGraph=fixture();object(imageGraph,'table','table',null,{},'body/tables/1');object(imageGraph,'cell','cell','table',{row:1,column:1});
  object(imageGraph,'im','picture','cell',{disposition:'unresolved'});
  const out=projectWord(imageGraph,options), evidence=projectWordResource(imageGraph,'meta/tables/1/record.json',options).raw.table;
  assert.equal(evidence.visualOnly,true);assert.equal(evidence.data.table_cells[0].rawText,'');
  assert.equal(evidence.imageCells.length,1);assert.ok(out.alerts.some(item=>item.code==='TABLE_VISUAL_ONLY'));
});

test('portable HTML retains exact letter, Roman and custom list markers as visible text',()=>{
  const g=fixture();
  for(const [i,marker] of ['a.','Ⅱ','(1)'].entries()) {
    const p=object(g,`p${i}`,'paragraph',null,{resolvedMarker:marker,numbering:{status:'resolved',numId:String(i),ilvl:0,numFmt:['lowerLetter','upperRoman','decimal'][i],numberingState:{0:i+1}}});
    text(g,`t${i}`,p.sourceId,`item${i}`);
  }
  const out=exportWordPortable(g,'reading.txt',options);
  assert.equal(out.text,'a. item0\nⅡ item1\n(1) item2');
  for(const marker of ['a.','Ⅱ','(1)'])assert.ok(out.html.includes(`<span class="source-list-marker">${marker}</span>`));
  assert.equal((out.html.match(/style="list-style-type:none"/g)||[]).length,3);
  assert.equal(out.markdown,'a. item0\n\nⅡ item1\n\n(1) item2\n');
});

test('portable Markdown preserves non-ASCII, parenthesized and decimal list markers without fabricating 1. prefixes',()=>{
  const g=fixture();
  const cases=[
    ['1、','decimal',0,'第一题'],
    ['2、','decimal',0,'第二题'],
    ['1．','decimal',0,'全角点'],
    ['(1)','decimal',0,'括号一'],
    ['(2)','decimal',0,'括号二'],
    ['（1）','decimal',0,'全角括号'],
    ['1.','decimal',0,'标准一点'],
    ['2.','decimal',0,'标准二点'],
    ['•','bullet',0,'圆点项'],
  ];
  for(const [i,[marker,numFmt,ilvl,body]] of cases.entries()) {
    const p=object(g,`p${i}`,'paragraph',null,{resolvedMarker:marker,numbering:{status:'resolved',numId:String(Math.floor(i/2)),ilvl,numFmt,numberingState:{0:i+1}}});
    text(g,`t${i}`,p.sourceId,body);
  }
  const out=exportWordPortable(g,'reading.txt',options);
  assert.equal(out.markdown,[
    '1、 第一题',
    '2、 第二题',
    '1． 全角点',
    '(1) 括号一',
    '(2) 括号二',
    '（1） 全角括号',
    '1. 标准一点',
    '2. 标准二点',
    '- 圆点项',
  ].join('\n\n')+'\n');
  assert.doesNotMatch(out.markdown,/^1\. (?:1、|2、|1．|\(1\)|\(2\)|（1）)/m);
});

test('unresolved automatic numbering stays visible with its source evidence in read and exports',()=>{
  for(const fmt of ['japaneseCounting','bullet']) {
    const g=fixture(),route='body/paragraphs/1';
    const numbering={status:'unresolved',numId:'7',ilvl:1,numFmt:fmt,lvlText:fmt==='bullet'?'\uf0b7':'%2、',numberingState:{0:2,1:9},resolvedMarker:null};
    const p=object(g,'p','paragraph',null,{disposition:'unresolved',resolvedMarker:null,numbering},route);
    evidenced(p);
    text(g,'t','p','题干正文');
    p.issueIds.push('numbering-issue');
    g.issues.push({id:'numbering-issue',sourceId:'p',code:'NUMBERING_FORMAT_UNSUPPORTED',message:'Source automatic marker is not interpreted.',knownLoss:true});
    const before=JSON.stringify(g),out=projectWord(g,options),label=`[list number unresolved]`;
    assert.deepEqual(out.lines,[`  ${label} 题干正文`]);
    assert.ok(!out.lines[0].trimStart().startsWith('- '));
    assert.ok(!out.lines[0].includes('九'));
    assert.ok(!out.materializeOwnerIds.includes('p'));
    assert.ok(!out.references.some(ref => ref.uri?.includes(`${route}/`)));
    const data=projectWordResource(g,wordEvidencePath(route),options).raw;
    assert.deepEqual(data.object.attributes.numbering,numbering);
    assert.equal(data.issues[0].code,'NUMBERING_FORMAT_UNSUPPORTED');
    assert.equal(data.readingImpact,'blocking');
    const recovery=data.recoveryDetails;
    assert.equal(recovery.target,wordEvidencePath(route));
    assert.equal(recovery.routes[0].kind,'numbering-context');
    assert.equal(recovery.routes[0].containsPayload,'verified');
    assert.equal(recovery.routes.at(-1).containsPayload,'unverified');
    assert.equal(out.coverage.knownLossCount,1);
    assert.equal(out.coverage.semanticQuality,'known-loss');
    assert.deepEqual(out.coverage.projectionDispositions,{unresolved:1,represented:1});
    assert.equal(out.coverage.readingImpact.blocking,1);
    const source=out.sourceMap.sources.find(source=>source.sourceId==='p');
    assert.equal(source.semantics.listLevel,1);
    assert.deepEqual(source.semantics.numbering,numbering);
    const start=Array.from(`  ${label} `).length;
    assert.ok(out.sourceMap.spans.some(span=>span.sourceId==='p'&&span.generated&&span.startChar===0&&span.endChar===start));
    assert.ok(out.sourceMap.spans.some(span=>span.sourceId==='t'&&!span.generated&&span.startChar===start&&span.endChar===start+4));
    const portable=exportWordPortable(g,'reading.txt',options);
    assert.ok(portable.text.startsWith(`  ${label} 题干正文`));
    assert.ok(portable.markdown.startsWith('  [\\[list number unresolved\\]]('));
    assert.ok(!portable.markdown.trimStart().startsWith('1. '));
    assert.ok(!portable.markdown.trimStart().startsWith('- '));
    assert.ok(portable.markdown.includes(`](${uri(wordEvidencePath(route))}) 题干正文`));
    assert.match(portable.html,fmt==='bullet'?/<ul data-level="1">/:/<ol start="9" data-level="1">/);
    assert.ok(portable.html.includes(`<li data-source-marker="" style="list-style-type:none"><a href="${uri(wordEvidencePath(route))}"`));
    assert.ok(portable.html.includes(`${label}</a> 题干正文</li>`));
    assert.deepEqual(portable.sourceMap.sources.find(source=>source.sourceId==='p').semantics.numbering,numbering);
    assert.equal(portable.raw.coverage.knownLossCount,1);
    assert.equal(JSON.stringify(g),before);
  }
});

test('excluded and hidden automatic numbering does not emit unresolved prefix or recovery requests',()=>{
  const g=fixture();
  for(const [id,attrs] of [['deleted',{disposition:'excluded',excludedFromDefault:true}],['hidden',{disposition:'excluded',excludedFromDefault:true,style:{hidden:true}}]]) {
    const p=object(g,id,'paragraph',null,{...attrs,numbering:{status:'unresolved',numId:'7',ilvl:0,numFmt:'japaneseCounting',numberingState:{0:999}}});
    p.issueIds.push(`${id}-numbering`);
    g.issues.push({id:`${id}-numbering`,sourceId:id,code:'NUMBERING_FORMAT_UNSUPPORTED',message:'Excluded automatic marker is not interpreted.',knownLoss:false});
    text(g,`${id}-text`,id,`${id}-secret`,{disposition:'excluded',excludedFromDefault:true});
  }
  const out=projectWord(g,options),portable=exportWordPortable(g,'reading.txt',options);
  for(const value of [out.lines.join('\n'),portable.text,portable.markdown,portable.html]) {
    assert.ok(!value.includes('[unresolved:'));
    assert.ok(!value.includes('deleted-secret')&&!value.includes('hidden-secret'));
    assert.ok(!value.includes('<ol')&&!value.includes('<ul'));
  }
  assert.deepEqual(out.materializeOwnerIds,[]);
  assert.ok(!out.references.some(ref=>ref.uri.endsWith('/recovery.txt')));
  assert.equal(out.coverage.readingImpact.blocking,0);
  assert.equal(out.coverage.knownLossCount,0);
  assert.equal(portable.raw.coverage.knownLossCount,0);
});

test('unresolved automatic marker survives an otherwise empty paragraph',()=>{
  const g=fixture();
  object(g,'p','paragraph',null,{disposition:'unresolved',resolvedMarker:null,numbering:{status:'unresolved',numId:'1',ilvl:0,numFmt:'japaneseCounting',numberingState:{0:1}}});
  text(g,'empty','p','');
  const out=projectWord(g,options);
  assert.deepEqual(out.lines,['[list number unresolved] ']);
  assert.equal(out.coverage.knownLossCount,1);
  assert.ok(exportWordPortable(g,'reading.txt',options).html.includes('[list number unresolved]</a> '));
});

test('resolved answer-line numbering retains underlined source spaces and their character mappings',()=>{
  const g=fixture(), spaces=' '.repeat(26), opts={...options,lineWidth:2000};
  object(g,'table','table',null,{},'body/tables/1');
  object(g,'cell','cell','table',{row:1,column:1},'body/tables/1/cells/1');
  for(let n=1;n<=6;n++) {
    object(g,`p${n}`,'paragraph','cell',{resolvedMarker:`${n}.`,numbering:{status:'resolved',numId:'3',ilvl:0,numFmt:'decimal',numberingState:{0:n}}},`body/paragraphs/${79+n}`);
    text(g,`t${n}`,`p${n}`,n===6?'……':spaces,n===6?{}:{style:{underline:'single'}});
  }
  const projection=projectWord(g,opts);
  for(const read of [projection,projectWordResource(g,'meta/objects/body/tables/1/cells/1/reading.txt',opts)]) {
    for(let n=1;n<=6;n++) {
      const rendered=read.lines.join('\n');
      assert.ok(rendered.includes(n===6?'6. ……':`${n}. <u>${spaces}</u>`),`paragraph ${79+n} retains its resolved marker and underline`);
    }
  }
  for(let n=1;n<=6;n++) {
    const value=n===6?'……':spaces;
    const spans=projection.sourceMap.spans.filter(span=>span.sourceId===`t${n}`&&span.precision==='unicode-scalar'&&!span.generated);
    assert.ok(spans.length>0,`paragraph ${79+n} retains source characters`);
    assert.equal(spans.map(span=>Array.from(projection.lines[span.startLine-1]).slice(span.startChar,span.endChar).join('')).join(''),value);
    assert.ok(projection.sourceMap.spans.some(span=>span.sourceId===`p${n}`&&span.generated&&span.precision==='unicode-scalar'&&Array.from(projection.lines[span.startLine-1]).slice(span.startChar,span.endChar).join('').includes(`${n}. `)));
  }
});

test('a resolved nonempty marker survives a paragraph with no body characters',()=>{
  for(const withEmptyRun of [false,true]) {
    const g=fixture();
    object(g,'p','paragraph',null,{resolvedMarker:'(7)',numbering:{status:'resolved',numId:'3',ilvl:0,numFmt:'decimal',numberingState:{0:7}}});
    if(withEmptyRun)text(g,'empty','p','');
    const read=projectWord(g,options);
    assert.deepEqual(read.lines,['(7) ']);
    assert.ok(read.sourceMap.spans.some(span=>span.sourceId==='p'&&span.generated&&span.startChar===0&&span.endChar===4));
    const out=exportWordPortable(g,'reading.txt',options);
    assert.equal(out.text,'(7) ');
    assert.ok(out.markdown.includes('(7)'));
    assert.ok(out.html.includes('<span class="source-list-marker">(7)</span>'));
  }
});

test('resolved numbering with an empty marker does not invent a visible list marker',()=>{
  for(const numFmt of ['none','decimal']) {
    const g=fixture();
    object(g,'p','paragraph',null,{resolvedMarker:'',numbering:{status:'resolved',resolvedMarker:'',numId:'3',ilvl:0,numFmt,numberingState:{0:7}}});
    text(g,'t','p','source body');
    assert.deepEqual(projectWord(g,options).lines,['source body']);
    const out=exportWordPortable(g,'reading.txt',options);
    assert.equal(out.text,'source body');
    assert.equal(out.markdown.trim(),'source body');
    const htmlBody=out.html.match(/<body>([\s\S]*)<\/body>/)?.[1];
    assert.equal(htmlBody?.replace(/<[^>]*>/g,'').trim(),'source body');
    for(const [item] of out.html.matchAll(/<li\b[^>]*>/g))assert.match(item,/\bstyle="[^"]*list-style-type:\s*none(?:;[^"]*)?"/,'HTML must not delegate an absent source marker to browser numbering');
  }
});

test('a standalone resolved marker is not removed when Markdown does not rebuild a list',()=>{
  const g=fixture();object(g,'p','paragraph',null,{resolvedMarker:'(7)'});
  const out=exportWordPortable(g,'reading.txt',options);
  assert.equal(out.text,'(7) ');
  assert.equal(out.markdown.trim(),'\\(7\\)');
  assert.match(out.html,/<p>\(7\) <\/p>/);
});

test('decimal textbox markers remain literal continuations of their outer Markdown list item',()=>{
  const g=fixture();
  object(g,'host','paragraph',null,{resolvedMarker:'1.',numbering:{status:'resolved',numId:'1',ilvl:0,numFmt:'decimal'}});
  text(g,'before','host','HOST_BEFORE');object(g,'anchor','textbox','host',{storyRef:'box'});text(g,'after','host','HOST_AFTER');
  const start=g.objects.length;
  object(g,'inner','paragraph',null,{resolvedMarker:'2.',numbering:{status:'resolved',numId:'2',ilvl:0,numFmt:'decimal'}});g.stories[0].rootIds.pop();
  text(g,'inside','inner','INNER');
  for(const item of g.objects.slice(start))item.storyId='box';
  g.stories.push({id:'box',kind:'textbox',route:'textboxes/1',rootIds:['inner'],attributes:{anchorId:'anchor'}});
  const out=exportWordPortable(g,'reading.txt',options),lines=out.markdown.trimEnd().split('\n');
  assert.equal(lines[0],'1. HOST_BEFORE');
  assert.ok(lines.includes('   2\\. INNER'));
  assert.ok(lines.includes('   HOST_AFTER'));
  assert.ok(!lines.slice(1).some(line=>/^\d+[.)] /.test(line)));
  assert.match(out.html,/<li[^>]*>.*HOST_BEFORE.*2\. INNER.*HOST_AFTER<\/li>/s);
});

test('custom inner markers cannot turn textbox content into Markdown headings or separators',()=>{
  for(const [marker,escaped] of [['#','\\#'],['===','\\=\\=\\='],['___','\\_\\_\\_'],['-','\\-'],['+','\\+']]) {
    const g=fixture();object(g,'host','paragraph');text(g,'before','host','BEFORE');
    object(g,'anchor','textbox','host',{storyRef:'box'});text(g,'after','host','AFTER');
    const start=g.objects.length;
    object(g,'inner','paragraph',null,{resolvedMarker:marker,numbering:{status:'resolved',numId:'1',ilvl:0,numFmt:'bullet'}});g.stories[0].rootIds.pop();
    for(const item of g.objects.slice(start))item.storyId='box';
    g.stories.push({id:'box',kind:'textbox',route:'textboxes/1',rootIds:['inner'],attributes:{anchorId:'anchor'}});
    const out=exportWordPortable(g,'reading.txt',options);
    assert.ok(out.markdown.includes(`\n${escaped} \nAFTER`));
    assert.ok(!out.markdown.split('\n').includes(`${marker} `));
  }
});

test('excluded resolved answer lines stay excluded even when their markers are nonempty',()=>{
  const g=fixture();
  object(g,'p','paragraph',null,{disposition:'excluded',excludedFromDefault:true,resolvedMarker:'987.',numbering:{status:'resolved',numId:'3',ilvl:0,numFmt:'decimal',numberingState:{0:987}}});
  text(g,'blank','p',' '.repeat(26),{style:{underline:'single'}});
  const read=projectWord(g,options), out=exportWordPortable(g,'reading.txt',options);
  for(const value of [read.lines.join('\n'),out.text,out.markdown,out.html]) {
    assert.ok(!value.includes('987.'));
    assert.ok(!value.includes('<u'));
  }
  assert.ok(!read.sourceMap.spans.some(span=>span.sourceId==='blank'&&!span.generated));
});

test('merged Word tables preserve explicit span and anchor records',()=>{
  const g=fixture(),table=object(g,'merged-table','table',null,{coordinateBase:1},'body/tables/1');
  const joined=object(g,'joined','cell',table.sourceId,{row:1,column:1,rowSpan:2,columnSpan:2});
  text(g,'joined-text',joined.sourceId,'JOINED');
  const top=object(g,'top','cell',table.sourceId,{row:1,column:3});
  text(g,'top-text',top.sourceId,'TOP');
  const bottom=object(g,'bottom','cell',table.sourceId,{row:2,column:3});
  text(g,'bottom-text',bottom.sourceId,'BOTTOM');
  const out=projectWord(g,{...options,lineWidth:120});
  assert.ok(out.lines.some(line=>line.startsWith('r1c1:r2c2="JOINED"')));
  assert.equal(out.lines.join('\n').split('JOINED').length-1,1);
  assert.ok(out.lines.some(line=>line.includes('r2c3=')));
  assert.ok(out.blocks.some(block=>block.blockId===table.sourceId&&block.mapping==='source-table-records'));
  assert.ok(out.sourceMap.spans.some(span=>span.sourceId==='joined-text'&&span.precision==='block'));
});

test('resolved markers in ordinary table cells appear once and keep their source cell ownership',()=>{
  const g=fixture();object(g,'before','paragraph');text(g,'before-text','before','BEFORE_TABLE');
  object(g,'table','table',null,{},'body/tables/1');
  object(g,'left','cell','table',{row:1,column:1});
  for(const [id,marker,body] of [['first','a.','FIRST_ITEM'],['second','b.','SECOND_ITEM']]) {
    object(g,id,'paragraph','left',{resolvedMarker:marker,numbering:{status:'resolved',numId:'7',ilvl:0,numFmt:'lowerLetter',numberingState:{0:id==='first'?1:2}}});
    text(g,`${id}-text`,id,body);
  }
  object(g,'right','cell','table',{row:1,column:2});text(g,'right-text','right','RIGHT_CELL');
  object(g,'after','paragraph');text(g,'after-text','after','AFTER_TABLE');
  const read=projectWord(g,{...options,lineWidth:2000}), out=exportWordPortable(g,'reading.txt',options);
  for(const [format,value] of Object.entries({read:read.lines.join('\n'),text:out.text,markdown:out.markdown.replace(/\\\./g,'.'),html:out.html.replace(/<[^>]*>/g,'')})) {
    for(const marker of ['a.','b.'])assert.equal(value.split(marker).length-1,1,`${format}: ${marker} appears once`);
    assert.ok(value.indexOf('BEFORE_TABLE')<value.indexOf('a.'));
    assert.ok(value.indexOf('a.')<value.indexOf('FIRST_ITEM'));
    assert.ok(value.indexOf('FIRST_ITEM')<value.indexOf('b.'));
    assert.ok(value.indexOf('b.')<value.indexOf('SECOND_ITEM'));
    assert.ok(value.indexOf('SECOND_ITEM')<value.indexOf('RIGHT_CELL'));
    assert.ok(value.indexOf('RIGHT_CELL')<value.indexOf('AFTER_TABLE'));
  }
  assert.match(out.markdown,/\| a\\\. FIRST_ITEM<br>b\\\. SECOND_ITEM \| RIGHT_CELL \|/);
  assert.match(out.html,/<td[^>]*>.*a\.<\/span> FIRST_ITEM.*b\.<\/span> SECOND_ITEM.*<\/td><td[^>]*>RIGHT_CELL<\/td>/);
});

test('nested textbox list markers appear once around their own source text and table blocks',()=>{
  const g=fixture();
  object(g,'host','paragraph',null,{resolvedMarker:'a.',numbering:{status:'resolved',numId:'1',ilvl:0,numFmt:'lowerLetter',numberingState:{0:1}}});
  text(g,'host-before','host','HOST_BEFORE ');
  object(g,'outer-anchor','textbox','host',{storyRef:'outer-box'});
  text(g,'host-after','host',' HOST_AFTER');
  const outerStart=g.objects.length;
  object(g,'outer-p','paragraph',null,{resolvedMarker:'b.',numbering:{status:'resolved',numId:'2',ilvl:0,numFmt:'lowerLetter',numberingState:{0:2}}});g.stories[0].rootIds.pop();
  text(g,'outer-before','outer-p','OUTER_BEFORE ');
  object(g,'inner-anchor','textbox','outer-p',{storyRef:'inner-box'});
  text(g,'outer-after','outer-p',' OUTER_AFTER');
  for(const item of g.objects.slice(outerStart))item.storyId='outer-box';
  g.stories.push({id:'outer-box',kind:'textbox',route:'textboxes/1',rootIds:['outer-p'],attributes:{anchorId:'outer-anchor'}});
  const innerStart=g.objects.length;
  object(g,'inner-p','paragraph',null,{resolvedMarker:'c.',numbering:{status:'resolved',numId:'3',ilvl:0,numFmt:'lowerLetter',numberingState:{0:3}}});g.stories[0].rootIds.pop();
  text(g,'inner-before','inner-p','INNER_BEFORE');
  object(g,'inner-table','table','inner-p',{},'textboxes/2/tables/1');
  object(g,'inner-cell','cell','inner-table',{row:1,column:1});text(g,'inner-value','inner-cell','INNER_TABLE');
  text(g,'inner-after','inner-p','INNER_AFTER');
  for(const item of g.objects.slice(innerStart))item.storyId='inner-box';
  g.stories.push({id:'inner-box',kind:'textbox',route:'textboxes/2',rootIds:['inner-p'],attributes:{anchorId:'inner-anchor'}});
  const read=projectWord(g,{...options,lineWidth:2000}), out=exportWordPortable(g,'reading.txt',options);
  for(const [format,value] of Object.entries({read:read.lines.join('\n'),text:out.text,markdown:out.markdown.replace(/\\\./g,'.'),html:out.html.replace(/<[^>]*>/g,'')})) {
    for(const marker of ['a.','b.','c.'])assert.equal(value.split(marker).length-1,1,`${format}: ${marker} appears once`);
    const ordered=['a.','HOST_BEFORE','b.','OUTER_BEFORE','c.','INNER_BEFORE','INNER_TABLE','INNER_AFTER','OUTER_AFTER','HOST_AFTER'];
    for(let i=1;i<ordered.length;i++)assert.ok(value.indexOf(ordered[i-1])<value.indexOf(ordered[i]),`${ordered[i-1]} precedes ${ordered[i]}`);
  }
  assert.match(out.html,/INNER_BEFORE.*<table>.*INNER_TABLE.*<\/table>.*INNER_AFTER/s);
  assert.match(out.markdown,/INNER_BEFORE[\s\S]*\| INNER_TABLE \|[\s\S]*INNER_AFTER/);
});
function fixture() {
  return { schemaVersion: 'word-graph', source: { format: 'docx' }, objects: [], stories: [{ id: 'body', kind: 'body', route: 'body', rootIds: [] }], representations: [], issues: [], coverage: {}, futureGraphField: { preserved: true } };
}
function object(graph, id, kind, parent = null, attrs = {}, route = `body/${kind === 'picture' ? 'figures' : `${kind}s`}/${id}`) {
  const node = { sourceId: id, kind, storyId: 'body', parentId: parent, route, locator: { kind: 'ooxml', part: 'word/document.xml', nodePath: [graph.objects.length] }, childIds: [], representationIds: [], issueIds: [], attributes: attrs };
  graph.objects.push(node);
  if (parent) graph.objects.find(item => item.sourceId === parent).childIds.push(id);
  else graph.stories[0].rootIds.push(id);
  return node;
}
function text(graph, id, parent, value, attrs = {}) {
  const node = object(graph, id, 'text', parent, { disposition: 'represented', ...attrs });
  const rep = { id: `rep-${id}`, sourceId: id, kind: 'text', status: 'ready', admission: 'accepted', text: value };
  node.representationIds.push(rep.id); graph.representations.push(rep); return node;
}

function spanningFieldFixture() {
  const g=fixture();
  const p1=object(g,'p1','paragraph',null,{},'body/paragraphs/1');
  evidenced(p1);
  text(g,'before','p1','BEFORE ');
  const field=object(g,'field','field','p1',{instruction:'REF saved',resultStatus:'saved',executed:false,paragraphId:'p1',continuationSourceIds:['fragment2','fragment3'],paragraphBoundaryStatus:'source-paragraphs'},'body/fields/1');
  evidenced(field);
  object(g,'instruction','text','field',{text:'REF saved',fieldInstruction:true,excludedFromDefault:true});
  text(g,'first','field','FIRST');
  const p2=object(g,'p2','paragraph',null,{},'body/paragraphs/2');
  evidenced(p2);
  object(g,'fragment2','field-fragment','p2',{fieldId:'field',paragraphId:'p2'});
  object(g,'link','link','fragment2',{anchor:'saved'});
  text(g,'second','link','SECOND');
  const p3=object(g,'p3','paragraph',null,{},'body/paragraphs/3');
  evidenced(p3);
  object(g,'fragment3','field-fragment','p3',{fieldId:'field',paragraphId:'p3'});
  text(g,'last','fragment3','LAST');
  text(g,'after','p3',' AFTER');
  return g;
}

test('spanning fields preserve physical paragraphs, adjacent text and original field source spans',()=>{
  const g=spanningFieldFixture(),before=JSON.stringify(g),out=projectWord(g,options);
  assert.deepEqual(out.lines,['BEFORE FIRST','SECOND','LAST AFTER']);
  assert.equal(out.markdown,'BEFORE FIRST\n\nSECOND\n\nLAST AFTER');
  assert.equal(out.html,'<p>BEFORE FIRST</p><p>SECOND</p><p>LAST AFTER</p>');
  assert.deepEqual(projectWordResource(g,'meta/objects/body/paragraphs/2/reading.txt',options).lines,['SECOND']);
  for(const [id,line] of [['p1',1],['p2',2],['p3',3],['first',1],['second',2],['last',3]]) {
    const spans=out.sourceMap.spans.filter(span=>span.sourceId===id&&!span.generated);
    assert.ok(spans.length>0,id);
    assert.ok(spans.every(span=>span.startLine===line&&span.endLine===line),id);
  }
  const spans=out.sourceMap.spans.filter(span=>span.sourceId==='field'&&!span.generated);
  assert.deepEqual([...new Set(spans.map(span=>span.startLine))],[1,2,3]);
  assert.equal(spans.map(span=>Array.from(out.lines[span.startLine-1]).slice(span.startChar,span.endChar).join('')).join(''),'FIRSTSECONDLAST');
  assert.equal(JSON.stringify(g),before);
});

test('field-local read and all export formats aggregate only exact field paragraph fragments',()=>{
  const g=spanningFieldFixture(),route='meta/objects/body/fields/1/reading.txt';
  assert.deepEqual(projectWordResource(g,route,options).lines,['FIRST','SECOND','LAST']);
  const out=exportWordPortable(g,route,options);
  assert.equal(out.text,'FIRST\nSECOND\nLAST');
  assert.equal(out.markdown,'FIRST\n\nSECOND\n\nLAST\n');
  assert.ok(out.html.includes('<p>FIRST</p><p>SECOND</p><p>LAST</p>'));
  for(const value of [out.text,out.markdown,out.html,JSON.stringify(out.raw)])assert.doesNotMatch(value,/BEFORE|AFTER/);
  assert.deepEqual(out.raw.objects.find(o=>o.sourceId==='field').attributes.continuationSourceIds,['fragment2','fragment3']);
  for(const id of ['p1','p2','p3']) {
    const paragraph=out.raw.objects.find(o=>o.sourceId===id);
    assert.ok(paragraph,id);
    assert.equal(paragraph.attributes.sourceXmlKind,undefined,'a paragraph that holds text outside the field names no XML');
    assert.equal(paragraph.attributes.sourceXmlCompleteness,'selected-descendants');
    assert.ok(out.sourceMap.sources.some(source=>source.sourceId===id));
    assert.ok(out.sourceMap.spans.some(span=>span.sourceId===id));
  }
  assert.deepEqual(projectWord(out.raw,options).lines,['FIRST','SECOND','LAST']);
  assert.deepEqual(projectWordResource(out.raw,route,options).lines,['FIRST','SECOND','LAST']);
  const paragraph=exportWordGraph(g,'meta/objects/body/paragraphs/1/reading.txt');
  assert.deepEqual(projectWord(paragraph,options).lines,['BEFORE FIRST']);
  assert.equal(paragraph.objects.find(o=>o.sourceId==='field').attributes.continuationScope,'partial');
  assert.deepEqual(paragraph.objects.find(o=>o.sourceId==='field').attributes.continuationSourceIds,[]);
});

test('nested spanning fields retain instruction phase, independent local scopes, tabs and line breaks',()=>{
  const g=fixture();
  object(g,'p1','paragraph');
  object(g,'outer','field','p1',{instruction:'REF outer',resultStatus:'saved',paragraphId:'p1',continuationSourceIds:['outer2','outer3']},'body/fields/1');
  text(g,'a','outer','A');
  object(g,'inner','field','outer',{instruction:'REF inner',resultStatus:'saved',paragraphId:'p1',continuationSourceIds:['inner2','inner3']},'body/fields/2');
  object(g,'instruction','text','inner',{text:'REF ',fieldInstruction:true,excludedFromDefault:true});
  object(g,'p2','paragraph');
  object(g,'outer2','field-fragment','p2',{fieldId:'outer',paragraphId:'p2'});
  object(g,'inner2','field-fragment','outer2',{fieldId:'inner',paragraphId:'p2'});
  object(g,'instruction2','text','inner2',{text:'inner',fieldInstruction:true,excludedFromDefault:true});
  text(g,'b','inner2','B\t2\nline');
  object(g,'p3','paragraph');
  object(g,'outer3','field-fragment','p3',{fieldId:'outer',paragraphId:'p3'});
  object(g,'inner3','field-fragment','outer3',{fieldId:'inner',paragraphId:'p3'});
  text(g,'c','inner3','C');text(g,'d','outer3','D');text(g,'tail','p3','tail');
  assert.deepEqual(projectWord(g,options).lines,['A','B\t2','line','CDtail']);
  assert.deepEqual(projectWordResource(g,'meta/objects/body/fields/1/reading.txt',options).lines,['A','B\t2','line','CD']);
  assert.deepEqual(projectWordResource(g,'meta/objects/body/fields/2/reading.txt',options).lines,['B\t2','line','C']);
  const local=exportWordPortable(g,'meta/objects/body/fields/2/reading.txt',options);
  assert.equal(local.text,'B\t2\nline\nC');
  assert.equal(local.markdown,'B\t2\nline\n\nC\n');
  assert.ok(local.html.includes('<p>B\t2<br>line</p><p>C</p>'));
  assert.ok(!local.raw.objects.some(o=>['a','d','tail','outer','outer2','outer3'].includes(o.sourceId)));
  assert.deepEqual(projectWord(local.raw,options).lines,['B\t2','line','C']);
  assert.doesNotMatch(projectWord(g,options).lines.join('\n'),/REF|inner/);
});

test('excluded field continuations and local scopes suppress stored hidden or deleted caches',()=>{
  const g=spanningFieldFixture();
  for(const id of ['field','fragment2','fragment3'])g.objects.find(o=>o.sourceId===id).attributes.excludedFromDefault=true;
  assert.deepEqual(projectWord(g,options).lines,['BEFORE ',' AFTER']);
  assert.deepEqual(projectWordResource(g,'meta/objects/body/fields/1/reading.txt',options).lines,[]);
  const out=exportWordPortable(g,'meta/objects/body/fields/1/reading.txt',options);
  assert.equal(out.text,'');assert.equal(out.markdown,'\n');
  assert.doesNotMatch(out.html,/FIRST|SECOND|LAST/);
  const review=exportWordPortable(g,'meta/objects/body/fields/1/reading.txt',{...options,review:true});
  assert.match(review.text,/FIRST\nSECOND\nLAST/);
  assert.match(review.text,/Excluded source field instruction; not executed: REF saved/);
});

test('continuation indexes reject duplicate ownership and respect field-local output budgets',()=>{
  for(const mutation of ['duplicate','wrong-owner','owned','overlap','field-inside-fragment']) {
    const g=spanningFieldFixture(),field=g.objects.find(o=>o.sourceId==='field'),fragment=g.objects.find(o=>o.sourceId==='fragment2');
    if(mutation==='duplicate')field.attributes.continuationSourceIds.push('fragment2');
    if(mutation==='wrong-owner')fragment.attributes.fieldId='other';
    if(mutation==='owned'){
      g.objects.find(o=>o.sourceId==='p2').childIds=[];fragment.parentId='field';field.childIds.push('fragment2');
    }
    if(mutation==='overlap') {
      g.objects.find(o=>o.sourceId==='p3').childIds=[];
      g.objects.find(o=>o.sourceId==='fragment3').parentId='fragment2';fragment.childIds.push('fragment3');
    }
    if(mutation==='field-inside-fragment') {
      g.objects.find(o=>o.sourceId==='p1').childIds=['before'];field.parentId='fragment2';fragment.childIds.push('field');
    }
    assert.throws(()=>projectWord(g,options),error=>error.code==='DOCUMENT_WORKER_PROTOCOL');
  }
  for(const limits of [{maxLines:2},{maxOutputBytes:10},{maxObjects:5}]) {
    assert.throws(()=>projectWordResource(spanningFieldFixture(),'meta/objects/body/fields/1/reading.txt',{...options,...limits}),error=>error.code==='DOCUMENT_TOO_LARGE');
  }
});

test('field JSON scope keeps canonical source order under storage shuffles and withholds paragraph prefixes',()=>{
  const g=spanningFieldFixture();
  const control=object(g,'control','content-control');
  control.childIds=['p1','p2','p3'];g.stories[0].rootIds=['control'];
  for(const id of control.childIds)g.objects.find(o=>o.sourceId===id).parentId='control';
  g.objects.find(o=>o.sourceId==='p1').attributes={style:{outlineLvl:0},resolvedMarker:'7.',numbering:{status:'resolved',numFmt:'decimal',numId:'1',ilvl:0}};
  g.objects.find(o=>o.sourceId==='p2').attributes={resolvedMarker:'8.',numbering:{status:'resolved',numFmt:'decimal',numId:'1',ilvl:0}};
  g.objects.reverse();
  const ordinary=exportWordGraph(g);
  assert.deepEqual(projectWord(ordinary,options).lines,projectWord(g,options).lines);
  assert.deepEqual(ordinary.objects.find(o=>o.sourceId==='field').childIds,['instruction','first']);
  const out=exportWordPortable(g,'meta/objects/body/fields/1/reading.txt',options);
  assert.equal(out.text,'FIRST\nSECOND\nLAST');
  assert.deepEqual(out.raw.stories[0].rootIds,['p1','p2','p3']);
  assert.deepEqual(projectWord(out.raw,options).lines,['FIRST','SECOND','LAST']);
  assert.equal(out.raw.objects.find(o=>o.sourceId==='p1').attributes.sourceParagraphAttributes.resolvedMarker,'7.');
  assert.equal(out.sourceMap.sources.find(o=>o.sourceId==='p1').semantics.headingLevel,1);
  assert.equal(out.sourceMap.sources.find(o=>o.sourceId==='p2').semantics.numbering.numId,'1');
});

function fieldEndingInLinkFixture(hidden=false) {
  const g=fixture(),loc=path=>({kind:'ooxml',part:'word/document.xml',nodePath:path});
  const p1=object(g,'p1','paragraph');p1.locator=loc([0,0]);
  text(g,'before','p1','BEFORE ').locator=loc([0,0,0,0]);
  const field=object(g,'field','field','p1',{resultStatus:'saved',paragraphId:'p1',continuationSourceIds:['fragment'],excludedFromDefault:hidden,sourceSpan:{start:loc([0,0,0,1]),end:loc([0,1,0,0,1])}},'body/fields/1');
  field.locator=loc([0,0,0,1]);evidenced(field);
  text(g,'first','field','FIRST',{excludedFromDefault:hidden}).locator=loc([0,0,0,4]);
  object(g,'p2','paragraph').locator=loc([0,1]);
  object(g,'fragment','field-fragment','p2',{fieldId:'field',paragraphId:'p2',excludedFromDefault:hidden}).locator=loc([0,1,0]);
  const link=object(g,'link','link','fragment',{anchor:'target'});link.locator=loc([0,1,0]);evidenced(link);
  text(g,'second','link','SECOND',{excludedFromDefault:hidden}).locator=loc([0,1,0,0,0]);
  text(g,'after','link',' AFTER_SECRET').locator=loc([0,1,0,0,2]);
  return g;
}

test('field end inside a source hyperlink clips local reading, XML and aliases without splitting the physical tail',()=>{
  const g=fieldEndingInLinkFixture(),out=projectWord(g,options);
  assert.deepEqual(out.lines,['BEFORE FIRST','SECOND AFTER_SECRET']);
  for(const id of ['field','fragment']) {
    const spans=out.sourceMap.spans.filter(span=>span.sourceId===id&&!span.generated);
    const value=spans.map(span=>Array.from(out.lines[span.startLine-1]).slice(span.startChar,span.endChar).join('')).join('');
    assert.equal(value,id==='field'?'FIRSTSECOND':'SECOND');
  }
  assert.deepEqual(projectWordResource(g,'meta/objects/body/fields/1/reading.txt',options).lines,['FIRST','SECOND']);
  const local=exportWordPortable(g,'meta/objects/body/fields/1/reading.txt',options);
  for(const value of [local.text,local.markdown,local.html,JSON.stringify(local.raw)])assert.doesNotMatch(value,/AFTER_SECRET|BEFORE/);
  assert.equal(local.raw.objects.find(o=>o.sourceId==='link').attributes.sourceXmlKind,undefined,'a wrapper that holds text outside the field names no XML');
  assert.equal(local.raw.objects.find(o=>o.sourceId==='link').attributes.sourceXmlCompleteness,'selected-descendants');
  assert.equal(local.raw.objects.find(o=>o.sourceId==='field').attributes.sourceXmlKind,'reserialized-fragment');
  assert.deepEqual(projectWord(local.raw,options).lines,['FIRST','SECOND']);
});

test('an excluded field ending inside a source wrapper leaves its adjacent physical tail readable',()=>{
  const g=fieldEndingInLinkFixture(true);
  assert.deepEqual(projectWord(g,options).lines,['BEFORE ',' AFTER_SECRET']);
  assert.deepEqual(projectWordResource(g,'meta/objects/body/fields/1/reading.txt',options).lines,[]);
  const local=exportWordPortable(g,'meta/objects/body/fields/1/reading.txt',options);
  assert.equal(local.text,'');
  assert.doesNotMatch(JSON.stringify(local.raw),/AFTER_SECRET|BEFORE/);
  assert.deepEqual(projectWord(local.raw,options).lines,[]);
});
function equation(graph, id, parent, latex, admission = 'accepted', correctness = 'fixture-verified') {
  const node = object(graph, id, 'equation', parent, { disposition: 'unresolved' });
  evidenced(node);
  const rep = { id: `rep-${id}`, ownerId: id, role: 'reading', execution: 'ready', admission, correctness, latex };
  node.representationIds.push(rep.id); graph.representations.push(rep); return node;
}
test('source children preserve exact order and repeated source occurrences', () => {
  const graph = fixture(); object(graph, 'p1', 'paragraph');
  text(graph, 'a', 'p1', 'repeat'); equation(graph, 'e', 'p1', 'x+1'); text(graph, 'b', 'p1', 'repeat');
  graph.objects.reverse(); graph.representations.reverse();
  const reading = projectWord(graph, options);
  assert.equal(reading.lines.join('\n'), 'repeat$x+1$repeat');
  assert.equal((reading.lines.join('\n').match(/repeat/g) ?? []).length, 2);
  assert.deepEqual(projectWordResource(graph, 'reading.txt', options).lines, reading.lines);
  assert.deepEqual(projectWordResource(graph, 'meta/objects/body/paragraphs/p1/reading.txt', options).lines, reading.lines);
  assert.ok(reading.sourceMap.spans.some(span => span.sourceId === 'a' && span.startChar === 0 && span.endChar === 6));
  assert.ok(reading.sourceMap.spans.some(span => span.sourceId === 'b' && span.startChar === 11 && span.endChar === 17));
  assert.equal(reading.raw.futureGraphField.preserved, true);
});

test('adjacent source formulas keep separate delimiters and exact source spans', () => {
  for (const [leftDisplay,rightDisplay] of [[false,false],[false,true],[true,false],[true,true]]) {
    const graph=fixture();object(graph,'p','paragraph');
    const left=equation(graph,'left','p','a'), right=equation(graph,'right','p','b');
    left.attributes.display=leftDisplay;right.attributes.display=rightDisplay;
    const a=leftDisplay?'$$a$$':'$a$', b=rightDisplay?'$$b$$':'$b$';
    const reading=projectWord(graph,options), expected=`${a} ${b}`;
    assert.equal(reading.lines.join('\n'),expected);
    const portable=exportWordPortable(graph,'reading.txt',options);
    assert.equal(portable.markdown.trim(),expected);
    for (const [id,value,start] of [['left',a,0],['right',b,a.length+1]]) {
      const spans=reading.sourceMap.spans.filter(span=>span.sourceId===id&&!span.generated);
      assert.equal(spans.length,1);
      assert.equal(spans[0].startChar,start);assert.equal(spans[0].endChar,start+value.length);
      assert.equal(expected.slice(spans[0].startChar,spans[0].endChar),value);
    }
    assert.ok(!reading.sourceMap.spans.some(span=>span.startChar<=a.length && span.endChar>a.length));
    assert.ok(reading.sourceMap.generated.some(span=>span.startLine===1));
  }
});

test('formula boundary separation preserves source punctuation, whitespace and literal dollars', () => {
  const graph=fixture();object(graph,'p','paragraph');
  text(graph,'literal','p','$cash$');equation(graph,'a','p','a');
  text(graph,'punctuation','p',',');equation(graph,'b','p','b');
  text(graph,'space','p','  ');equation(graph,'c','p','c');
  assert.equal(projectWord(graph,options).lines.join('\n'),'$cash$$a$,$b$  $c$');
});

test('semantic examination formatting retains the exact underlined and emphasis-marked source words',()=>{
 const g=fixture();object(g,'p','paragraph',null,{},'body/paragraphs/1');
 text(g,'a','p','解释加点词：');text(g,'b','p','进退维谷',{style:{emphasisMark:'dot'}});text(g,'c','p','；');
 text(g,'d','p','画线句',{style:{underline:'single'}});text(g,'e','p','旧词',{style:{strike:true}});
 const output=projectWord(g,options).lines.join('\n');
 assert.match(output,/<span data-emphasis="dot">进退维谷<\/span>/);assert.match(output,/<u>画线句<\/u>/);assert.match(output,/<s>旧词<\/s>/);
 assert.ok(!output.includes('<span data-emphasis="dot">解释加点词'));
});

test('decoration tags merge source runs and keep rendering styles only where needed', () => {
  const g=fixture(); object(g,'p','paragraph');
  text(g,'u','p','康瓠',{style:{underline:'single'}});
  text(g,'space','p','   ',{style:{underline:'double'}});
  const style={emphasisMark:'dot',languages:{eastAsia:'zh-CN'}};
  for(const [id,value,extra] of [['a','还有',{}],['b','4',{vertAlign:'superscript'}],['c','个计时点',{}]]) text(g,id,'p',value,{style:{...style,...extra}});
  text(g,'literal','p','<span data-emphasis="dot">literal</span>');
  const out=exportWordPortable(g,'reading.txt',{...options,lineWidth:2000});
  assert.ok(out.text.includes('<span data-emphasis="dot">还有^{4}个计时点</span>'));
  for(const rendered of [out.html,out.markdown]) {
    assert.ok(rendered.includes('<u>康瓠</u>'));
    assert.ok(rendered.includes('white-space:pre-wrap;text-decoration-style:double'));
    assert.ok(rendered.includes('text-emphasis-position:under right'));
  }
  assert.ok(out.html.includes('&lt;span data-emphasis=&quot;dot&quot;&gt;literal&lt;/span&gt;'));
  assert.ok(out.markdown.includes('\\<span data-emphasis="dot"\\>literal\\</span\\>'));
  const bodySpan=out.sourceMap.spans.find(span=>span.sourceId==='a'&&!span.generated);
  assert.equal(Array.from(out.text.split('\n')[bodySpan.startLine-1]).slice(bodySpan.startChar,bodySpan.endChar).join(''),'还有');
});

test('emphasis language and mark changes retain separate source ranges', () => {
  const g=fixture();object(g,'p','paragraph');
  text(g,'a','p','甲',{style:{emphasisMark:'dot',languages:{eastAsia:'zh-CN'}}});
  text(g,'b','p','A',{style:{emphasisMark:'dot',languages:{eastAsia:'ko-KR'}}});
  text(g,'c','p','B',{style:{emphasisMark:'underDot',dstrike:true}});
  const out=exportWordPortable(g,'reading.txt',{...options,lineWidth:2000});
  assert.equal((out.text.match(/data-emphasis/g)||[]).length,3);
  assert.match(out.html,/lang="zh-CN" style="text-emphasis-style:filled dot;text-emphasis-position:under right"/);
  assert.match(out.html,/lang="ko-KR" style="text-emphasis-style:filled dot;text-emphasis-position:over right"/);
  assert.ok(out.text.includes('<s data-style="double"><span data-emphasis="underDot">B</span></s>'));
});

test('unsupported structural revision stays local in every reading and portable format',()=>{
 const g=fixture(),p=object(g,'p','paragraph',null,{},'body/paragraphs/1');text(g,'t','p','retained');
 p.issueIds=['revision'];g.issues.push({id:'revision',sourceId:'p',code:'STRUCTURAL_REVISION_UNSUPPORTED',message:'paragraph mark revision'});
 assert.match(projectWord(g,{...options,lineWidth:2000}).lines.join('\n'),/结构修订未完整解释/);
 const portable=exportWordPortable(g,'meta/objects/body/paragraphs/1/reading.txt',{...options,lineWidth:2000});
 for(const value of [portable.text,portable.html,portable.markdown]){assert.match(value,/结构修订未完整解释/);assert.match(value,/retained/);}
});

test('long source tokens retain graphemes and Unicode scalar spans; evidence JSON stays parseable',()=>{
 const g=fixture();object(g,'p','paragraph',null,{},'body/paragraphs/1');text(g,'t','p','𝑥'.repeat(2000));
 const result=projectWord(g,{...options,lineWidth:2000});
 assert.deepEqual(result.lines.map(line=>line.length),[2000,2000]);
 assert.equal(result.lines.join(''),'𝑥'.repeat(2000));
 assert.ok(result.sourceMap.spans.every(span=>span.endChar===1000));
 const data=projectWordResource(g,'meta/ir.json',{...options,lineWidth:2000});assert.deepEqual(JSON.parse(data.lines.join('\n')).objects.map(item=>item.sourceId),['p','t']);
 const oversized=fixture();object(oversized,'p','paragraph',null,{},'body/paragraphs/1');text(oversized,'t','p','x'+'\u0301'.repeat(2000));
 assert.equal(projectWord(oversized,{...options,lineWidth:2000}).lines.join(''),'x'+'\u0301'.repeat(2000));
});
test('known-error and provisional mathematics stay diagnostic, with in-place recovery', () => {
  const graph = fixture(); object(graph, 'p', 'paragraph'); text(graph, 'before', 'p', 'before ');
  equation(graph, 'e', 'p', 'WRONG_LATEX', 'accepted', 'known-error'); text(graph, 'after', 'p', ' after');
  const result = projectWord(graph, options), output = result.lines.join('\n');
  assert.ok(!output.includes('WRONG_LATEX')); assert.ok(output.indexOf('before') < output.indexOf('[equation unreadable ')); assert.ok(output.indexOf('[equation unreadable ') < output.indexOf(' after'));
  assert.match(projectWordResource(graph, 'meta/objects/body/equations/e/record.json', options).lines.join('\n'), /known-error/i);
  assert.deepEqual(result.materializeOwnerIds, ['e']);
  assert.throws(() => projectWordResource(graph, 'equations/e/latex.txt', options), { code: 'DOCUMENT_RESOURCE_UNAVAILABLE' });
  assert.match(projectWordResource(graph, 'meta/objects/body/equations/e/record.json', options).lines.join('\n'), /known-error/);
  assert.match(projectWordResource(graph, 'meta/objects/body/equations/e/record.json', options).lines.join('\n'), /WRONG_LATEX/);
  assert.equal(exportWordGraph(graph).representations.some(rep => rep.latex === 'WRONG_LATEX'), false);
  assert.ok(projectWordResource(graph, 'meta/objects/body/equations/e/record.json', options).raw.representations.some(rep => rep.latex === 'WRONG_LATEX'));
  const recovery = projectWordResource(graph, 'meta/objects/body/equations/e/record.json', options);
  assert.equal(recovery.raw.recoveryDetails.target, 'layout/index.txt');
  assert.ok(projectWordResource(graph, 'layout/index.txt', options));
});
test('rich source cells share projection, keep formula order, and expose immutable source JSON', () => {
  const graph = fixture(); object(graph, 'table', 'table', null, {}, 'body/tables/1'); object(graph, 'row', 'row', 'table');
  object(graph, 'cell', 'cell', 'row', { row: 1, column: 1, rowSpan: 1, columnSpan: 1 }, 'body/tables/1/cells/1');
  object(graph, 'p', 'paragraph', 'cell'); text(graph, 'a', 'p', 'A'); equation(graph, 'e', 'p', 'z'); text(graph, 'b', 'p', 'B', { style: { vertAlign: 'superscript' } });
  const projection = projectWord(graph, options);
  assert.deepEqual(projection.lines, ['[table 1x1]', 'A$z$^{B}']);
  const tableBlock = projection.blocks.find(block => block.mapping === 'source-table-text');
  assert.deepEqual([tableBlock.startLine, tableBlock.endLine], [1, 2]);
  assert.ok(projection.sourceMap.generated.some(span =>
    span.startLine === 1 && span.endLine === 1 && span.reason === 'table dimensions'));
  const cell = projectWordResource(graph, 'meta/objects/body/tables/1/cells/1/reading.txt', options);
  assert.equal(cell.lines.join('\n'), 'A$z$^{B}');
  assert.deepEqual(projectWordResource(graph, 'tables/1/reading.txt', options).lines, projection.lines);
  const data = projectWordResource(graph, 'meta/objects/body/tables/1/cells/1/record.json', options).raw;
  assert.deepEqual(data.object.childIds, ['p']); assert.equal(data.children[0].sourceId, 'p');
  assert.ok(projection.sourceMap.spans.some(span => span.sourceId === 'e' && span.precision === 'block'));
  assert.ok(projection.blocks.some(item => item.mapping === 'source-table-text'));
});
test('every available reference resolves, including missing object previews and non-body story', () => {
  const graph = fixture(); object(graph, 'p', 'paragraph'); object(graph, 'unresolved', 'unresolved', 'p', { disposition: 'unresolved' });
  const textbox = object(graph, 'box', 'textbox', 'p', { storyRef: 'boxstory' });
  graph.stories.push({ id: 'boxstory', kind: 'textbox', route: 'textboxes/1', rootIds: ['boxp'] });
  const boxp = object(graph, 'boxp', 'paragraph'); graph.stories[0].rootIds.pop(); boxp.storyId = 'boxstory';
  const boxtext = text(graph, 'boxtext', 'boxp', 'textbox content'); boxtext.storyId = 'boxstory';
  const projection = projectWord(graph, options);
  assert.equal(projection.lines.join('\n').match(/textbox content/g).length, 1);
  assert.ok(projection.lines.includes('[textbox: textbox content]'));
  assert.ok(!projection.lines.join('\n').includes('docio://fixture.docx/stories/textboxes/1/reading.txt'));
  assert.ok(!projection.references.some(ref => ref.uri === uri('stories/textboxes/1/reading.txt')));
  const indexReference = projection.references.find(ref => ref.uri === uri('index.txt'));
  assert.equal(indexReference.inline, false);
  assert.equal(indexReference.lines, undefined);
  const portable=exportWordPortable(graph,'reading.txt',options);
  assert.ok(portable.text.includes('[textbox]: '+uri('stories/textboxes/1/reading.txt')));
  assert.ok(portable.html.includes('href="'+uri('stories/textboxes/1/reading.txt')+'"'));
  assert.match(projectWordResource(graph, 'stories/textboxes/1/reading.txt', options).lines.join('\n'), /textbox content/);
  assert.equal(projectWordResource(graph, `${textbox.route}/image.png`, options), null);
  for (const reference of projection.references) {
    assert.equal(reference.status, 'available');
    assert.ok(projectWordResource(graph, reference.uri.replace('docio://fixture.docx/', ''), options), reference.uri);
  }
});
test('deleted source remains reviewable; field instructions never enter current reading', () => {
  const graph = fixture(); object(graph, 'p', 'paragraph'); text(graph, 'a', 'p', 'current');
  text(graph, 'deleted', 'p', 'deleted', { excludedFromDefault: true, disposition: 'excluded', revision: 'del' });
  assert.equal(projectWord(graph, options).lines.join('\n'), 'current');
  assert.match(projectWordResource(graph, 'all/reading.txt', options).lines.join('\n'), /deleted/);
  assert.equal(projectWordResource(graph, 'hidden/reading.txt', options).raw.length, 1);
});
test('controls are visible, normal source characters preserved, HTML escaped at output boundary', () => {
  const graph = fixture(); object(graph, 'p', 'paragraph'); text(graph, 't', 'p', '<script>&\u001b\u202e𝑥');
  const result = projectWord(graph, { ...options, lineWidth: 20 });
  assert.match(result.lines.join('\n'), /<script>&/); assert.ok(!result.lines.join('\n').includes('\u001b')); assert.ok(!result.lines.join('\n').includes('\u202e'));
  assert.ok(result.html.includes('&lt;script&gt;&amp;')); assert.ok(!result.html.includes('<script>'));
  assert.equal(result.sourceMap.characterUnit, 'unicode-scalar');
  assert.ok(result.lines.every(line => Array.from(line).length <= 20));
});
test('source XML is explicitly reserialized, known fields and future fields are retained', () => {
  const graph = fixture(); const node = equation(graph, 'e', null, 'x'); node.futureField = { value: 1 };
  const xml = '<m:oMath xmlns:m="m"><m:r><m:t>x</m:t></m:r></m:oMath>';
  assert.equal(projectWordResource(graph, 'meta/objects/body/equations/e/source.xml', options), null, 'the leaf exists when the caller supplies the XML');
  const source = projectWordResource(graph, 'meta/objects/body/equations/e/source.xml', withXml({ e: xml }));
  assert.match(source.lines.join('\n'), /not byte-identical/); assert.equal(source.raw.text, xml);
  assert.deepEqual(source.raw, { text: xml, sourceId: 'e', locator: node.locator, kind: 'reserialized-subtree', byteIdenticalToSource: false });
  assert.deepEqual(projectWordResource(graph, 'meta/objects/body/equations/e/record.json', options).raw.sourceEvidence,
    { state: 'ready', kind: 'reserialized-fragment', completeness: 'full-subtree', byteIdenticalToSource: false, route: 'meta/objects/body/equations/e/source.xml' });
  assert.equal(projectWordResource(graph, 'meta/objects/body/equations/e/record.json', options).raw.object.futureField.value, 1);
  assert.equal(projectWordResource(graph, 'unknown/unsupported.txt', options), null);
});
test('only durable verified image artifact recipes become available previews', () => {
  const graph = fixture(), image = object(graph, 'picture', 'picture', null, { disposition: 'represented' });
  const rep = { id: 'image', sourceId: 'picture', kind: 'static-image', status: 'ready', admission: 'accepted', artifact: { path: 'assets/image.png', width: 20, height: 30 } };
  graph.representations.push(rep); image.representationIds.push(rep.id);
  assert.equal(projectWordResource(graph, wordObjectImageRoute(image), options), null);
  rep.artifact.path = 'a'.repeat(64) + '.png';
  const preview = projectWordResource(graph, wordObjectImageRoute(image), options);
  assert.equal(preview.type, 'image'); assert.equal(preview.metadata.width, 20);
  assert.match(projectWord(graph, options).lines.join('\n'), /\[image figures\/picture\/image\.png\]/);
  image.attributes.previewName = 'ChemDraw';
  assert.match(projectWord(graph, options).lines.join('\n'), /\[image figures\/picture\/image\.png · ChemDraw preview\]/);
});
test('accepted diagnostic candidate cannot become the reading representation', () => {
  const graph = fixture(), node = equation(graph, 'e', null, 'BAD_CANDIDATE');
  graph.representations[0].role = 'candidate';
  const projection = projectWord(graph, options);
  assert.ok(!projection.lines.join('\n').includes('BAD_CANDIDATE'));
  assert.equal(exportWordGraph(graph).representations.length, 0);
  assert.equal(node.representationIds.length, 1);
});
test('review uses explicitly stored excluded source without invented admitted result', () => {
  const graph = fixture(); object(graph, 'p', 'paragraph');
  object(graph, 'deleted', 'text', 'p', { text: 'deleted original source', disposition: 'excluded', excludedFromDefault: true, revision: { kind: 'del' } });
  assert.equal(projectWord(graph, options).lines.join('\n'), '');
  const review = projectWordResource(graph, 'all/reading.txt', options);
  assert.match(review.lines.join('\n'), /Excluded source: deleted original source/);
  const hiddenOnly = projectWordResource(graph, 'hidden/reading.txt', options);
  assert.match(hiddenOnly.lines.join('\n'), /deleted original source/);
  assert.equal(graph.representations.length, 0);
});
test('explicit zero-based source grid contract maps into one-based rendered coordinates', () => {
  const graph = fixture(); object(graph, 'table', 'table', null, { coordinateBase: 0 });
  object(graph, 'cell', 'cell', 'table', { row: 0, column: 0, rowSpan: 1, columnSpan: 1 });
  object(graph, 'p', 'paragraph', 'cell'); text(graph, 't', 'p', 'zero-based');
  assert.match(projectWord(graph, options).lines.join('\n'), /zero-based/);
});
test('unsupported table structure stays in original order with declared grid fallback', () => {
  const graph = fixture(); object(graph, 'table', 'table');
  object(graph, 'cell1', 'cell', 'table', { row: 1, column: 1 }); text(graph, 't1', 'cell1', 'FIRST_CELL');
  object(graph, 'unresolved', 'unresolved', 'table', { disposition: 'unresolved' });
  object(graph, 'cell2', 'cell', 'table', { row: 1, column: 2 }); text(graph, 't2', 'cell2', 'LAST_CELL');
  const result = projectWord(graph, options), output = result.lines.join('\n');
  assert.ok(output.includes('[unresolved table · issues.txt]'));
  assert.match(exportWordPortable(graph, 'reading.txt', options).text, /grid structure is unsupported/);
  assert.ok(output.indexOf('FIRST_CELL') < output.indexOf('[unresolved · issues.txt]'));
  assert.ok(output.indexOf('[unresolved · issues.txt]') < output.indexOf('LAST_CELL'));
  const portable = exportWordPortable(graph, 'reading.txt', options);
  for(const content of [portable.html,portable.markdown]) assert.ok(content.includes('href="'+uri('meta/objects/body/unresolveds/unresolved/record.json')+'"'));
});
test('portable table export contains full cells and grid widths ignore long inline URI budget', () => {
  const graph = fixture(); object(graph, 'table', 'table', null, { coordinateBase: 1 }, 'body/tables/1');
  object(graph, 'cell', 'cell', 'table', { row: 1, column: 1, rowSpan: 1, columnSpan: 1 }, 'body/tables/1/cells/1');
  object(graph, 'p', 'paragraph', 'cell'); text(graph, 't', 'p', 'PREFIX' + '字'.repeat(1100) + 'SUFFIX<script>');
  const wide = { ...options, lineWidth: 2000 };
  const read = projectWord(graph, wide);
  assert.match(read.lines.join('\n'), /…\[\+\d+ chars /); assert.ok(!read.lines.join('\n').includes('SUFFIX'));
  assert.ok(read.lines.some(line => line.includes('meta/objects/body/tables/1/cells/1/record.json]')));
  const portable = exportWordPortable(graph, 'reading.txt', wide);
  assert.ok(portable.text.includes('SUFFIX<script>')); assert.ok(!portable.text.includes('cell preview'));
  assert.match(portable.html, /<table>/); assert.match(portable.html, /SUFFIX&lt;script&gt;/); assert.ok(!portable.html.includes('<script>'));
  assert.ok(portable.markdown.includes('SUFFIX\\<script\\>'));
  assert.ok(exportWordPortable(graph, 'meta/tables/1/table.html', wide).html.includes('<table>'));
});
test('portable links are serializer-owned; matching literal source URI remains literal', () => {
  const graph = fixture(); object(graph, 'p', 'paragraph');
  text(graph, 'literal', 'p', uri('meta/objects/body/unresolveds/o/record.json'));
  object(graph, 'o', 'unresolved', 'p', { disposition: 'unresolved' });
  const exported = exportWordPortable(graph, 'reading.txt', options);
  assert.equal((exported.html.match(/href="docio:\/\/fixture.docx\/body\/unresolveds\/o\/data.json"/g) ?? []).length, 0);
  assert.equal((exported.html.match(/href="docio:\/\/fixture.docx\/meta\/objects\/body\/unresolveds\/o\/record.json"/g) ?? []).length, 1);
  assert.ok(exported.html.startsWith('<!doctype html>'));
  assert.ok(exported.html.includes('<p>docio://fixture.docx/meta/objects/body/unresolveds/o/record.json'));
});
test('short footnotes keep anchor text and source evidence while separators stay excluded', () => {
  const graph = fixture(); object(graph, 'p', 'paragraph');
  const note = object(graph, 'note', 'note', 'p', { storyRef: 'footnote', noteId: '5', noteKind: 'footnote', disposition: 'represented' }, 'body/notes/1');
  graph.representations.push({ id: 'note-rep', sourceId: note.sourceId, role: 'reading', kind: 'text', status: 'ready', admission: 'accepted', text: '[footnote 5]' });
  note.representationIds.push('note-rep');
  const p = object(graph, 'footnote-p', 'paragraph'); graph.stories[0].rootIds.pop(); p.storyId = 'footnote';
  const t = text(graph, 'footnote-t', 'footnote-p', 'note source body'); t.storyId = 'footnote';
  graph.stories.push({ id: 'footnote', route: 'footnotes/5', kind: 'footnote', rootIds: ['footnote-p'], attributes: { noteId: '5' } });
  graph.stories.push({ id: 'separator', route: 'footnotes/-1', kind: 'footnote', rootIds: [], attributes: { noteId: '-1', excludedFromDefault: true } });
  const projected = projectWord(graph, options);
  assert.match(projected.lines.join('\n'), /\[footnote 5: note source body\]/);
  assert.equal(projected.coverage.textReadingBoundary.externalStoryCount, 0);
  assert.ok(projectWordResource(graph, 'meta/objects/body/paragraphs/p/reading.txt', options).references.some(ref => ref.uri === uri('stories/footnotes/5/reading.txt')));
  assert.ok(!projected.references.some(ref => ref.uri === uri('stories/footnotes/-1/reading.txt')));
  assert.equal(projectWordResource(graph, 'stories/footnotes/5/reading.txt', options).lines.join('\n'), 'note source body');
});

test('source rows keep full numeric tokens and merges in a text grid', () => {
  const g = fixture(); object(g, 'table', 'table', null, {}, 'body/tables/1');
  object(g, 'a', 'cell', 'table', { row: 1, column: 1, rowSpan: 2, columnSpan: 2 }); text(g, 'at', 'a', '100-105 eV');
  object(g, 'b', 'cell', 'table', { row: 1, column: 3 }); text(g, 'bt', 'b', 'second cell\ncontinued second cell');
  object(g, 'merge', 'cell', 'table', { row: 2, column: 1, merge: 'continue' });
  for (let row = 2; row <= 10; row++) for (let col = 3; col <= 8; col++) object(g, `empty${row}-${col}`, 'cell', 'table', { row, column: col });
  const result = projectWord(g, { ...options, lineWidth: 300 });
  const output = result.lines.join('\n');
  assert.ok(output.includes('100-105') && output.includes('eV'));
  assert.match(output, /^r1c1:r2c2=.*/m);
  assert.ok(!output.includes('r1c1..r2c2') && !output.includes('merged from r1c1'));
  assert.ok(output.includes('continued'));
  assert.ok(result.blocks.some(block => block.blockId === 'table' && block.mapping === 'source-table-records'));
  assert.ok(result.sourceMap.spans.some(span => span.sourceId === 'empty10-8'));
  const portable = exportWordPortable(g, 'reading.txt', options);
  assert.match(portable.html, /rowspan="2" colspan="2"/); assert.match(portable.markdown, /<table>/);
});

test('heading and list semantics enter text, Markdown and complete HTML documents', () => {
  const g = fixture(); object(g, 'h', 'paragraph', null, { style: { outlineLvl: '1', styleId: 'Heading2' } }); text(g, 'ht', 'h', '章节');
  object(g, 'a', 'paragraph', null, { resolvedMarker: '3.', numbering: { numId: '7', ilvl: 0, numFmt: 'decimal', numberingState: { 0: 3 } } }); text(g, 'at', 'a', 'first');
  object(g, 'b', 'paragraph', null, { resolvedMarker: '4.', numbering: { numId: '7', ilvl: 0, numFmt: 'decimal', numberingState: { 0: 4 } } }); text(g, 'bt', 'b', 'second');
  object(g, 'empty', 'paragraph');
  const portable = exportWordPortable(g, 'reading.txt', options);
  assert.match(portable.text, /^## 章节\n3\. first\n4\. second$/);
  assert.match(portable.markdown, /^## 章节\n\n3\. first\n\n4\. second\n$/); assert.ok(!portable.markdown.includes('```text'));
  assert.match(portable.html, /<html><head>.*<\/head><body>/); assert.match(portable.html, /<h2>章节<\/h2>/);
  assert.match(portable.html, /<ol start="3" data-level="0"><li[^>]*><span class="source-list-marker">3\.<\/span> first<\/li><li[^>]*><span class="source-list-marker">4\.<\/span> second<\/li><\/ol>/); assert.ok(!portable.html.includes('<p></p>'));
});

test('localized heading style names work while explicit body levels and empty paragraphs suppress headings', () => {
  const g = fixture();
  object(g, 'heading', 'paragraph', null, {style: {styleId: '2', styleName: 'heading 1'}}); text(g, 'title', 'heading', '标题');
  object(g, 'body', 'paragraph', null, {style: {styleId: 'Heading1', styleName: 'heading 1', outlineLvl: '9'}}); text(g, 'bodyText', 'body', '正文');
  object(g, 'direct', 'paragraph', null, {outlineLvl: '2', style: {outlineLvl: '0'}}); text(g, 'directText', 'direct', '直接级别');
  object(g, 'emptyHeading', 'paragraph', null, {style: {outlineLvl: '1'}});
  const projected = projectWord(g, options);
  assert.deepEqual(projected.blocks.filter(block => block.heading).map(block => block.blockId), ['heading', 'direct']);
  const out = exportWordPortable(g, 'reading.txt', options);
  assert.equal(out.text, '# 标题\n正文\n### 直接级别');
  assert.match(out.html, /<h1>标题<\/h1><p>正文<\/p><h3>直接级别<\/h3>/);
  assert.ok(!/^#+\s*$/m.test(out.markdown));
});

test('adjacent identical examination styles keep a complete searchable phrase', () => {
  const g = fixture(); object(g, 'p', 'paragraph');
  for (const [i, value] of ['所贵圣人', '之神德兮', '，远浊世而自藏'].entries()) text(g, `t${i}`, 'p', value, {style: {underline: 'single'}});
  text(g, 'plain', 'p', '。'); text(g, 'double', 'p', '另一处', {style: {underline: 'double'}});
  const out = projectWord(g, {...options,lineWidth:2000});
  assert.equal(out.lines.join('\n'), '<u>所贵圣人之神德兮，远浊世而自藏</u>。<u data-style="double">另一处</u>');
  for (const id of ['t0', 't1', 't2']) assert.ok(out.sourceMap.spans.some(span => span.sourceId === id));
  const exact = out.sourceMap.spans.find(span => span.sourceId === 't1' && !span.generated);
  assert.equal(Array.from(out.lines[exact.startLine - 1]).slice(exact.startChar, exact.endChar).join(''), '之神德兮');
});

test('one underline spans adjacent base and script runs without fragmenting the formula', () => {
  const g = fixture(); object(g, 'p', 'paragraph');
  text(g, 'intro', 'p', '答案：');
  for (const [id, value, vertAlign] of [['a', 'z'], ['b', '2', 'subscript'], ['c', '＋z'], ['d', '1', 'subscript']]) {
    text(g, id, 'p', value, {style: {underline: 'single', ...(vertAlign ? {vertAlign} : {})}});
  }
  const out = exportWordPortable(g, 'reading.txt', {...options,lineWidth:2000});
  assert.equal(out.text, '答案：<u>z_{2}＋z_{1}</u>');
  assert.match(out.markdown, /答案：<u[^>]*>z_\{2\}＋z_\{1\}<\/u>/);
  assert.ok(!out.markdown.includes('<underlined>'));
  assert.match(out.html, /<u[^>]*>z<sub>2<\/sub>＋z<sub>1<\/sub><\/u>/);
  for (const id of ['a','b','c','d']) assert.ok(out.sourceMap.spans.some(span => span.sourceId === id));
});

test('underline scope changes inside scripts and whitespace-only blanks retain their exact source range', () => {
  const g = fixture(); object(g, 'p', 'paragraph');
  text(g, 'base', 'p', 'z');
  text(g, 'first', 'p', '1', {style: {vertAlign:'subscript',underline:'single'}});
  text(g, 'second', 'p', '2', {style: {vertAlign:'subscript'}});
  text(g, 'blank', 'p', '   ', {style: {underline:'single'}});
  text(g, 'literal', 'p', '<u>literal</u>___');
  const out = exportWordPortable(g, 'reading.txt', {...options,lineWidth:2000});
  assert.ok(out.text.startsWith('z_{<u>1</u>2}<u>   </u>'));
  assert.match(out.html, /<sub><u[^>]*>1<\/u>2<\/sub><u[^>]*>   <\/u>/);
  assert.ok(out.html.includes('&lt;u&gt;literal&lt;/u&gt;___'));
  assert.ok(out.markdown.includes('\\<u\\>literal\\</u\\>___'));
  const blank = out.sourceMap.spans.find(span => span.sourceId === 'blank' && !span.generated);
  assert.equal(out.text.slice(blank.startChar, blank.endChar), '   ');
});

test('source markup inside a uniformly decorated script remains literal in portable Markdown', () => {
  const g=fixture(); object(g,'p','paragraph'); text(g,'base','p','x');
  text(g,'script','p',' <b>literal</b> ',{style:{vertAlign:'superscript',underline:'single'}});
  const out=exportWordPortable(g,'reading.txt',{...options,lineWidth:2000});
  assert.ok(out.markdown.includes('^{ \\<b\\>literal\\</b\\> }'));
  assert.ok(!out.markdown.includes('<b>literal</b>'));
  assert.ok(out.html.includes('&lt;b&gt;literal&lt;/b&gt;'));
  assert.ok(out.text.includes('^{ <b>literal</b> }'));
});

test('a heading beginning with a textbox does not export an empty Markdown heading line', () => {
  const g = fixture(); object(g, 'p', 'paragraph', null, {style: {outlineLvl:0}});
  object(g, 'box', 'textbox', 'p', {storyRef:'textbox'});
  const q = object(g, 'q', 'paragraph'); g.stories[0].rootIds.pop(); q.storyId='textbox';
  const t = text(g, 'label', 'q', '图中标注'); t.storyId='textbox';
  g.stories.push({id:'textbox',kind:'textbox',route:'textboxes/1',rootIds:['q']});
  const out = exportWordPortable(g, 'reading.txt', {...options,lineWidth:2000});
  assert.ok(!/^#+\s*$/m.test(out.markdown));
  assert.ok(out.markdown.startsWith('# '));
  assert.ok(out.markdown.includes('图中标注'));
});

test('unmerged source tables use compact Markdown rows with mapped empty cells', () => {
  const g = fixture(); object(g, 'table', 'table', null, {}, 'body/tables/1');
  for (let row = 1; row <= 22; row++) for (let column = 1; column <= 6; column++) {
    const id = `r${row}c${column}`;
    object(g, id, 'cell', 'table', {row, column});
    if (column !== 6) { object(g, `${id}-p`, 'paragraph', id); text(g, `${id}-t`, `${id}-p`, `内容${row}-${column}`); }
  }
  const out = projectWord(g, options);
  assert.equal(out.lines[0], '[table 22x6]');
  assert.equal(out.lines[1], '| 内容1-1 | 内容1-2 | 内容1-3 | 内容1-4 | 内容1-5 |  |');
  assert.equal(out.lines[2], '| --- | --- | --- | --- | --- | --- |');
  assert.equal(out.lines[3], '| 内容2-1 | 内容2-2 | 内容2-3 | 内容2-4 | 内容2-5 |  |');
  assert.equal(out.lines.length, 24);
  assert.deepEqual(out.sourceMap.generated[0], { startLine: 1, endLine: 1, reason: 'table dimensions' });
  assert.ok(out.sourceMap.spans.some(span => span.sourceId === 'r22c5-t'));
  assert.ok(out.sourceMap.spans.some(span => span.sourceId === 'r22c6'));
});

test('every Word table starts with its dimensions, so adjacent tables stay apart in each notation', () => {
  const g = fixture();
  const table = (id, cells) => {
    object(g, id, 'table', null, {}, `body/tables/${id}`);
    for (const [row, column, value, spans] of cells) {
      const cellId = `${id}-r${row}c${column}`;
      object(g, cellId, 'cell', id, { row, column, ...spans });
      if (value) text(g, `${cellId}-t`, cellId, value);
    }
  };
  table('1', [[1, 1, 'a'], [1, 2, 'b'], [2, 1, 'c'], [2, 2, 'd']]);
  table('2', [[1, 1, 'e'], [1, 2, 'f'], [2, 1, 'g'], [2, 2, 'h']]);
  table('3', [[1, 1, 'wide', { columnSpan: 2 }], [2, 1, 'i'], [2, 2, ''], [3, 1, ''], [3, 2, '']]);
  table('4', [[1, 1, 'only'], [2, 1, 'column']]);
  const out = projectWord(g, options);
  assert.deepEqual(out.lines, [
    '[table 2x2]', '| a | b |', '| --- | --- |', '| c | d |',
    '[table 2x2]', '| e | f |', '| --- | --- |', '| g | h |',
    '[table 3x2]', 'r1c1:r1c2="wide"', 'r2c1="i"', 'r3c1=""',
    '[table 2x1]', 'only', 'column',
  ]);
  assert.deepEqual(out.sourceMap.generated.filter(item => item.reason === 'table dimensions').map(item => item.startLine),
    [1, 5, 9, 13]);
  for (const id of ['3-r2c2', '3-r3c1', '3-r3c2']) {
    assert.ok(out.sourceMap.spans.some(span => span.sourceId === id && span.precision === 'block'), id);
  }
});

test('single-column table multiline reading and complete cell recovery retain source punctuation', () => {
  const g = fixture(); object(g, 'table', 'table', null, {}, 'body/tables/1');
  object(g, 'cell', 'cell', 'table', {row: 1, column: 1}, 'body/tables/1/cells/1');
  text(g, 'text', 'cell', 'a|b\nc\\d'.repeat(40));
  const preview = projectWord(g, {...options, lineWidth: 200, grid: { maxCellCharacters: 64 }});
  assert.equal(preview.lines[0], '[table 1x1]');
  assert.match(preview.lines[1], /…\[\+\d+ chars meta\/objects\/body\/tables\/1\/cells\/1\/record\.json\]/u);
  assert.ok(preview.references.some(ref => ref.uri === uri('meta/objects/body/tables/1/cells/1/record.json')));
  const recovered = projectWordResource(g, 'meta/objects/body/tables/1/cells/1/reading.txt', { ...options, lineWidth: 2000 });
  assert.equal(recovered.lines.join('\n'), 'a|b\nc\\d'.repeat(40));
});

test('a long cell flows at 64 characters with one coordinate and one provenance interval', () => {
  const g = fixture(); object(g, 'table', 'table', null, {}, 'body/tables/1');
  object(g, 'cell', 'cell', 'table', { row: 1, column: 1 }, 'body/tables/1/cells/r1c1');
  const value = '支持各类作品参赛。'.repeat(24);
  text(g, 'source', 'cell', value);
  const out = projectWord(g, { ...options, lineWidth: 64, grid: { maxCellCharacters: 64 } });
  assert.equal(out.lines[0], '[table 1x1]');
  assert.ok(out.lines.every(s => s.length <= 64));
  assert.match(out.lines[1], /^\[cell r1c1\] /u);
  assert.equal(out.lines.slice(1).map(s => projectLineForSearch(s, 'docx').joinText).join(''), value);
  const spans = out.sourceMap.spans.filter(s => s.sourceId === 'source');
  assert.deepEqual(spans.map(s => [s.startLine, s.endLine, s.precision]), [[2, out.lines.length, 'block']]);
});

test('wide tables split between complete records and keep all source cells for portable export', () => {
  const g = fixture(); object(g, 'table', 'table', null, {}, 'body/tables/1');
  for (let column = 1; column <= 60; column++) {
    object(g, `c${column}`, 'cell', 'table', {row: 1, column}, `body/tables/1/cells/${column}`);
    text(g, `t${column}`, `c${column}`, '字'.repeat(1000));
  }
  const out = projectWord(g, { ...options, maxTableRowBytes: 8192 });
  assert.equal(out.lines[0], '[table 1x60]');
  assert.ok(out.lines.slice(1).every(line => Buffer.byteLength(line) <= 8192 && /^r1c\d+=/.test(line)));
  assert.ok(out.lines.length > 2);
  assert.ok(out.lines.some(line => line.includes('r1c60=')));
  for (let column = 1; column <= 60; column++) {
    assert.ok(out.sourceMap.spans.some(span => span.sourceId === `t${column}`));
  }
  const portable = exportWordPortable(g, 'reading.txt', { ...options, maxTableRowBytes: 8192 });
  assert.equal((portable.text.match(/字/g) ?? []).length, 60000);
});

test('field recovery leads to its instruction evidence and exposes unverified layout separately', () => {
  const g = fixture();
  const field = object(g, 'f', 'field', null, {disposition: 'unresolved', fieldClass: 'math', resultStatus: 'missing', instruction: 'EQ \\unknown(x)', sourceXmlKind: 'reserialized-field-span', sourceXmlCompleteness: 'full-span'}, 'body/fields/1');
  const recovery = projectWordResource(g, 'meta/objects/body/fields/1/record.json', options);
  assert.equal(recovery.raw.recoveryDetails.target, 'meta/objects/body/fields/1/record.json');
  assert.equal(recovery.raw.recoveryDetails.routes[0].containsPayload, 'verified');
  assert.equal(recovery.raw.recoveryDetails.routes.at(-1).containsPayload, 'unverified');
  assert.match(recovery.lines.join('\n'), /object.attributes.instruction/);
  const data = projectWordResource(g, 'meta/objects/body/fields/1/record.json', options).raw;
  assert.equal(data.sourceEvidence.completeness, 'full-span');
  assert.equal(data.readingImpact, 'blocking');
  assert.equal(projectWord(g, options).coverage.readingImpact.blocking, 1);
});

test('partial EQ source text cannot appear as a complete mathematical interpretation', () => {
  const g = fixture();
  const field = object(g, 'f', 'field', null, {disposition: 'unresolved', fieldClass: 'math', resultStatus: 'missing', instruction: 'EQ \\f(1,ab)'}, 'body/fields/1');
  field.representationIds.push('eq-source');
  g.representations.push({id: 'eq-source', sourceId: 'f', role: 'reading', kind: 'text', status: 'ready', admission: 'accepted', sourceCoverage: 'partial', text: 'EQ \\f(1,ab)'});
  const out = exportWordPortable(g, 'reading.txt', options);
  for (const value of [out.text, out.markdown, out.html]) assert.match(value, /partial field instruction; mathematical meaning is unresolved/);
  assert.ok(out.references.some(ref => ref.uri === uri('meta/objects/body/fields/1/record.json')));
  assert.equal(projectWord(g, options).coverage.readingImpact.degraded, 1);
});

test('issue summaries retain counts and prioritize reading failures over repeated font diagnostics', () => {
  const g = fixture(); text(g, 'text', null, 'readable');
  const field = object(g, 'f', 'field', null, {disposition: 'unresolved', resultStatus: 'missing', instruction: 'EQ \\unknown(x)'}, 'body/fields/1');
  for (let n = 0; n < 158; n++) g.issues.push({id: `font-${n}`, sourceId: 'text', code: 'THEME_FONT_UNRESOLVED', message: 'Theme font unavailable'});
  g.issues.push({id: 'field', sourceId: field.sourceId, code: 'FIELD_RESULT_MISSING', message: 'No saved result'});
  const out = projectWord(g, options), ledger = projectWordResource(g, 'issues.txt', options);
  const font = out.alerts.find(item => item.code === 'THEME_FONT_UNRESOLVED');
  assert.deepEqual([font.count, font.impact, font.lines], [158, 'none', [{ start: 1, end: 1 }]]);
  assert.equal(ledger.raw.summary[0].code, 'FIELD_RESULT_MISSING');
  assert.equal(ledger.raw.issues.length, 159);
  assert.equal(ledger.raw.summary[1].count, 158);
  assert.match(ledger.lines.join('\n'), /meta\/objects\/body\/fields\/1\/record\.json/);
  assert.doesNotMatch(ledger.lines.join('\n'), /nodePath=/);
});

test('adjacent script runs keep surrounding source spaces outside the script and retain TAB', () => {
  const g = fixture(); object(g, 'p', 'paragraph'); text(g, 'base', 'p', '10');
  text(g, 'minus', 'p', '-', { style: { vertAlign: 'superscript' } });
  text(g, 'five', 'p', '5 ', { style: { vertAlign: 'superscript' } }); text(g, 'blank', 'p', ' ', { style: { vertAlign: 'superscript' } });
  object(g, 'tab', 'tab', 'p'); text(g, 'next', 'p', 'H'); text(g, 'sub', 'p', '2 ', { style: { vertAlign: 'subscript' } });
  const portable = exportWordPortable(g, 'reading.txt', options);
  assert.equal(portable.text, '10^{-5}  \tH_{2} '); assert.ok(!portable.text.includes('\\u0009')); assert.ok(!portable.text.includes('^{ }'));
  assert.match(portable.html, /10<sup>-5<\/sup>  \tH<sub>2<\/sub> /);
  const spans = projectWord(g, options).sourceMap.spans; assert.ok(spans.some(span => span.sourceId === 'minus')); assert.ok(spans.some(span => span.sourceId === 'five'));
});

test('Word projects visible blank ink and preserves word breaks in scripts across reading and portable views', () => {
  const g = fixture();
  const colored = { color: 'AF3268', b: true, i: true, emphasisMark: 'dot' };
  object(g, 'empty', 'paragraph'); text(g, 'paint', 'empty', '   ', { style: colored });
  object(g, 'line', 'paragraph'); text(g, 'left', 'line', 'Figure');
  text(g, 'space', 'line', ' ', { style: { ...colored, vertAlign: 'superscript' } });
  text(g, 'right', 'line', 'A');
  text(g, 'power', 'line', '2', { style: { vertAlign: 'superscript' } });
  text(g, 'gap', 'line', ' ', { style: { ...colored, vertAlign: 'superscript' } });
  text(g, 'end', 'line', 'value');
  object(g, 'field', 'paragraph'); text(g, 'blank', 'field', '   ', { style: { ...colored, underline: 'single' } });
  object(g, 'words', 'paragraph'); text(g, 'word-space', 'words', '  ', { style: { underline: 'words' } });
  object(g, 'highlight', 'paragraph'); text(g, 'marked', 'highlight', '  ', { style: { ...colored, highlight: 'yellow', vertAlign: 'subscript' } });
  const projected = projectWord(g, options), out = exportWordPortable(g, 'reading.txt', options);
  assert.deepEqual(projected.lines, ['Figure A^{2} value', '<u>   </u>', '<mark>_{  }</mark>']);
  for (const view of [out.text, out.html, out.markdown]) assert.doesNotMatch(view, /data-color|data-emphasis|<strong>|<em>/u);
  assert.match(out.html, /Figure A<sup>2<\/sup> value/u);
  assert.match(out.markdown, /Figure A\^\{2\} value/u);
  assert.ok(projected.sourceMap.spans.some(span => span.sourceId === 'space' && !span.generated));
});

test('discretionary hyphens do not add text or empty scripts to Word reading', () => {
  const g = fixture(); object(g, 'p', 'paragraph');
  text(g, 'base', 'p', 'R');
  const softHyphen = '\u00ad';
  const soft = text(g, 'soft', 'p', softHyphen, { text: softHyphen, nodeKind: 'softHyphen', style: { vertAlign: 'subscript' } });
  text(g, 'power', 'p', '2', { style: { vertAlign: 'superscript' } });
  object(g, 'dash', 'soft-hyphen', 'p');
  text(g, 'suffix', 'p', ` = R, dis${softHyphen}cretionary, A‑B, C-D`);

  const expected = 'R^{2} = R, discretionary, A‑B, C-D';
  const reading = projectWord(g, options), portable = exportWordPortable(g, 'reading.txt', options);
  assert.deepEqual(reading.lines, [expected]);
  assert.equal(portable.text, expected);
  assert.equal(portable.markdown, `${expected}\n`);
  assert.match(portable.html, /R<sup>2<\/sup> = R, discretionary, A‑B, C-D/);
  assert.ok(reading.sourceMap.spans.some(span => span.sourceId === 'power'));
  assert.equal(g.objects.find(item => item.sourceId === soft.sourceId).attributes.text, softHyphen);
  assert.equal(singlePlainWordLine(`dis${softHyphen}cretionary`, 120), 'discretionary');
});

test('generated source markers and long URI tokens remain intact at a narrow preferred width', () => {
  const g = fixture(); object(g, 'p', 'paragraph'); object(g, 'o', 'unresolved', 'p', { disposition: 'unresolved' });
  const opts = { uri: route => `docio://${'文档'.repeat(80)}.docx/${route}`, lineWidth: 20 };
  const result = projectWord(g, opts);
  assert.deepEqual(result.lines, ['[unresolved · issues.txt]']);
  for (const ref of result.references.filter(ref => /unresolved/.test(ref.uri))) {
    assert.ok(!result.lines[0].includes(ref.uri));
    assert.ok(ref.lines.some(range => range.start === 1 && range.end === 1));
  }
  assert.throws(() => projectWord(g, { ...opts, maxOutputBytes: 20 }), { code: 'DOCUMENT_TOO_LARGE' });
});

test('long single underlines read as one blank with the original runs and width retained in portable output', () => {
  const g = fixture();
  object(g, 'p', 'paragraph');
  const style = { underline: 'single' };
  text(g, 'q', 'p', '填写');
  text(g, 'a', 'p', ' '.repeat(27), { style });
  text(g, 'b', 'p', ' '.repeat(15), { style });
  text(g, 'literal', 'p', ' [blank]');
  object(g, 'p2', 'paragraph');
  text(g, 'answer', 'p2', '  原文  ', { style });
  object(g, 'p3', 'paragraph');
  text(g, 'q3', 'p3', '填入合适的答案后确认');
  text(g, 'gap3', 'p3', ' '.repeat(42), { style });
  text(g, 'end3', 'p3', '。');
  const rendered = projectWord(g, { ...options, lineWidth: 24 });
  assert.equal(rendered.lines.at(-1), '[blank]。');
  assert.equal(rendered.lines[0], '填写[blank] \\[blank]');
  assert.equal(rendered.lines[1], '<u>  原文  </u>');
  for (const owner of ['a', 'b']) {
    const span = rendered.sourceMap.spans.find(s => s.sourceId === owner && s.generated);
    assert.equal(rendered.lines[0].slice(span.startChar, span.endChar), '[blank]');
  }
  assert.deepEqual(projectWord(g, { ...options, lineWidth: 50 }).lines.slice(0, 2), ['填写', '<u>' + ' '.repeat(42) + '</u> ']);
  const portable = exportWordPortable(g, 'reading.txt', { ...options, lineWidth: 120 });
  assert.ok(portable.text.includes('<u>' + ' '.repeat(42) + '</u>'));
  assert.ok(portable.html.includes(' '.repeat(42) + '</u>'));
});

test('Word escapes literal marker lines and preserves decorated, underscore and ideographic answer blanks', () => {
  const g = fixture();
  for (const [id, value, style] of [
    ['a', ' \t  '], ['u', '   ', { underline: 'single' }], ['s', '  ', { strike: true }],
    ['h', ' ', { highlight: 'yellow' }], ['x', '____'], ['w', '\u3000'], ['literal', ' [image figures/1/image.png]'],
  ]) {
    object(g, `p-${id}`, 'paragraph');
    text(g, id, `p-${id}`, value, { style });
  }
  const out = projectWord(g, options);
  assert.deepEqual(out.lines, [
    '<u>   </u>', '<s>  </s>', '<mark> </mark>', '____', '\u3000',
    '\\ [image figures/1/image.png]',
  ]);
  assert.ok(!out.sourceMap.spans.some(span => span.sourceId === 'a'));
  const span = out.sourceMap.spans.find(span => span.sourceId === 'literal' && !span.generated);
  assert.equal(span.startChar, 1);
  assert.equal(out.lines[span.startLine - 1].slice(span.startChar, span.endChar), ' [image figures/1/image.png]');
  assert.ok(out.sourceMap.generated.some(entry => entry.startLine === span.startLine && entry.reason === 'reserved marker escape'));
  assert.ok(!out.references.some(ref => ref.kind === 'image'));
});

test('Word separates empty, short and long textboxes and preserves source characters inside short markers', () => {
  const g = fixture();
  object(g, 'parent', 'paragraph');
  text(g, 'lead', 'parent', 'leading');
  const descriptions = [[], ['short Ａ|Ｂ]'], ['blank test', ' ', 'after'], ['wide '.repeat(19)]];
  for (const [index, paragraphs] of descriptions.entries()) {
    const storyId = `story${index}`;
    object(g, `box${index}`, 'textbox', 'parent', { storyRef: storyId });
    const ids = paragraphs.map((value, ordinal) => {
      const id = `box${index}p${ordinal}`;
      object(g, id, 'paragraph').storyId = storyId;
      g.stories[0].rootIds.pop();
      text(g, `${id}t`, id, value).storyId = storyId;
      return id;
    });
    g.stories.push({ id: storyId, kind: 'textbox', route: `textboxes/${index + 1}`, rootIds: ids });
  }
  const out = projectWord(g, { ...options, lineWidth: 20 });
  assert.deepEqual(out.lines.slice(0, 8), [
    'leading', '[textbox: short Ａ\\|Ｂ\\]]', '[textbox]', 'blank test', 'after', '[/textbox]', '[textbox]', 'wide wide wide wide ',
  ]);
  assert.equal(out.lines.at(-1), '[/textbox]');
  assert.ok(!out.lines.some(line => !line.trim()));
  const span = out.sourceMap.spans.find(span => span.sourceId === 'box1p0t' && !span.generated);
  assert.equal(Array.from(out.lines[span.startLine - 1]).slice(span.startChar, span.endChar).join(''), 'short Ａ\\|Ｂ\\]');
});

test('portable Markdown uses pipe table structure and places previews at source positions', () => {
  const g = fixture(); object(g, 'table', 'table', null, {}, 'body/tables/1');
  object(g, 'cell', 'cell', 'table', { row: 1, column: 1 }); text(g, 'ct', 'cell', 'A|B');
  object(g, 'p', 'paragraph'); text(g, 'before', 'p', 'before ');
  const image = object(g, 'im', 'object', 'p', {}); image.representationIds = ['preview'];
  g.representations.push({ id: 'preview', sourceId: 'im', kind: 'static-image', admission: 'accepted', status: 'ready', artifact: { path: 'a'.repeat(64) + '.png', width: 2, height: 2 } });
  text(g, 'after', 'p', ' after');
  const portable = exportWordPortable(g, 'reading.txt', options);
  assert.match(portable.markdown, /\| A\\\|B \|\n\| --- \|/);
  assert.ok(portable.markdown.indexOf('before ') < portable.markdown.indexOf('![object figures/im/image.png]')); assert.ok(portable.markdown.indexOf('![object figures/im/image.png]') < portable.markdown.indexOf(' after'));
  assert.match(portable.html, /before <img src="docio:[^"]+" alt="object figures\/im\/image.png">.* after/);
});

test('unanchored textbox story content joins default reading once and local scope remains local', () => {
  const g = fixture(); object(g, 'p', 'paragraph'); text(g, 't', 'p', 'body');
  const box = object(g, 'bp', 'paragraph'); g.stories[0].rootIds.pop(); box.storyId = 'box';
  const bt = text(g, 'bt', 'bp', 'orphan textbox content'); bt.storyId = 'box';
  g.stories.push({ id: 'box', kind: 'textbox', route: 'textboxes/1', rootIds: ['bp'] });
  assert.equal(projectWord(g, options).lines.join('\n').match(/orphan textbox content/g).length, 1);
  assert.match(exportWordPortable(g, 'reading.txt', options).markdown, /orphan textbox content/);
  assert.equal(exportWordPortable(g, 'meta/objects/body/paragraphs/p/reading.txt', options).text, 'body');
});

test('textboxes anchored in external stories stay out of body and remain independently readable', () => {
  const g=fixture();object(g,'body-p','paragraph');text(g,'body-text','body-p','main body');
  for (const [index,kind] of ['header','footer','footnote'].entries()) {
    const id=`external-${index}`, boxId=`box-${index}`, route=`${kind}s/${index+1}`, boxRoute=`textboxes/${index+1}`;
    const start=g.objects.length;
    const p=object(g,`${id}-p`,'paragraph',null,{},`${route}/paragraphs/1`);
    g.stories[0].rootIds.pop();
    const anchor=object(g,`${id}-anchor`,'textbox',p.sourceId,{storyRef:boxId},`${route}/textboxes/1`);
    for (const node of g.objects.slice(start)) node.storyId=id;
    const boxStart=g.objects.length;
    object(g,`${boxId}-p`,'paragraph',null,{},`${boxRoute}/paragraphs/1`);g.stories[0].rootIds.pop();
    text(g,`${boxId}-text`,`${boxId}-p`,`${kind} content`);
    for (const node of g.objects.slice(boxStart)) node.storyId=boxId;
    g.stories.push({id,kind,route,rootIds:[p.sourceId]},
      {id:boxId,kind:'textbox',route:boxRoute,rootIds:[`${boxId}-p`],attributes:{anchorId:anchor.sourceId}});
    assert.ok(projectWordResource(g,wordStoryPath(route) + 'reading.txt',options).lines.join('\n').includes(`${kind} content`));
    assert.equal(projectWordResource(g,wordStoryPath(boxRoute) + 'reading.txt',options).lines.join('\n'),`${kind} content`);
  }
  const output=projectWord(g,options);
  assert.deepEqual(output.lines,['main body']);
  assert.ok(!output.sourceMap.spans.some(span=>span.sourceId.startsWith('box-')));
  const portable=exportWordPortable(g,'reading.txt',options);
  for (const body of [portable.text,portable.markdown,portable.html]) assert.ok(!body.includes('footer content')&&!body.includes('header content')&&!body.includes('footnote content'));
  assert.ok(output.coverage.textReadingBoundary.externalStoryCount>=3);
  assert.equal(output.coverage.textReadingBoundary.indexStoryCharacterCount, output.coverage.textReadingBoundary.externalStoryCharacterCount);
  assert.equal(output.coverage.textReadingBoundary.externalStoryCharacterCount,
    ['header content','footer content','footnote content'].join('').length, 'nested story routes must not count the same source characters twice');
});

test('equation text fallback remains readable without claiming admitted LaTeX', () => {
  const g = fixture(); const equation = object(g, 'e', 'equation', null, { disposition: 'unresolved' });
  equation.representationIds = ['fallback']; g.representations.push({ id: 'fallback', sourceId: 'e', kind: 'text', role: 'reading', admission: 'accepted', execution: 'ready', text: 'x/2 [OMML unknown]' });
  assert.equal(projectWord(g, options).lines.join('\n'), 'x/2 [OMML unknown]');
  assert.throws(() => projectWordResource(g, wordObjectPath(equation.route) + '/latex.txt', options), { code: 'DOCUMENT_RESOURCE_UNAVAILABLE' });
  assert.match(projectWordResource(g, 'meta/objects/' + equation.route + '/reading.txt', options).lines.join('\n'), /x\/2/);
});

test('embedded MathType LaTeX enters reading and retains source and saved-preview recovery when partial',()=>{
  const g=fixture();object(g,'p','paragraph');text(g,'a','p','before ');
  const o=object(g,'math','object','p',{disposition:'unresolved'},'body/objects/1');
  o.representationIds=['m'];g.representations.push({id:'m',sourceId:o.sourceId,role:'reading',kind:'latex',status:'ready',admission:'accepted',text:'\\frac{x}{2}',sourceCoverage:'accounted'});
  text(g,'b','p',' after');
  assert.equal(projectWord(g,options).lines.join('\n'),'before $\\frac{x}{2}$ after');
  assert.equal(exportWordPortable(g,'reading.txt',options).markdown.trim(),'before $\\frac{x}{2}$ after');
  assert.equal(projectWordResource(g,'meta/objects/body/objects/1/latex.txt',options).lines.join('\n'),'\\frac{x}{2}');
  o.attributes.style={vertAlign:'superscript'};
  assert.match(projectWord(g,options).lines.join('\n'),/before \^\{\\frac\{x\}\{2\}\} after/);
  delete o.attributes.style;
  g.representations[1].sourceCoverage='partial';
  const hash='a'.repeat(64);o.representationIds.push('preview');g.representations.push({id:'preview',sourceId:o.sourceId,kind:'static-image',role:'preview',status:'ready',admission:'accepted',artifact:{path:hash+'.png',sha256:hash,width:10,height:10}});
  const out=projectWord(g,options);
  assert.match(out.lines.join('\n'),/\[image figures\/1; formula conversion incomplete\]/);
  assert.match(exportWordPortable(g,'reading.txt',options).text, /Partial formula/);
  assert.ok(out.references.some(ref=>ref.uri===uri('meta/objects/body/objects/1/record.json')));
  assert.ok(out.references.some(ref=>ref.kind==='image'&&ref.uri===uri('figures/1/image.png')));
  assert.ok(!out.lines.join('\n').includes('[unresolved: body/objects/1]'));
  for (const path of ['meta/objects/body/objects/1/record.json', 'figures/1/image.png']) assert.ok(out.references.find(ref => ref.uri === uri(path)).lines.length > 0);
});

test('generic embedded preview reports interpretation separately from formula conversion', () => {
  const graph = fixture();
  const drawing = object(graph, 'diagram', 'object', null, { disposition: 'unresolved', embeddedMath: [] }, 'body/objects/1');
  drawing.representationIds = ['diagram-preview'];
  graph.representations.push({ id: 'diagram-preview', sourceId: drawing.sourceId, kind: 'static-image', role: 'preview', admission: 'accepted',
    status: 'ready', artifact: { path: 'a'.repeat(64) + '.png', width: 3, height: 3 } });
  graph.issues.push({ id: 'unknown-object', sourceId: drawing.sourceId, code: 'EMBEDDED_OBJECT_UNINTERPRETED', message: 'Unsupported object type.' });
  const out = projectWord(graph, options);
  assert.equal(out.lines.join('\n'), '[image figures/1; embedded object interpretation incomplete]');
  assert.ok(out.references.some(ref => ref.uri === uri('meta/objects/body/objects/1/record.json')));
});

test('unconverted embedded math exposes its reason beside the preview in every projection',()=>{
  const g=fixture(), o=object(g,'o','object',null,{disposition:'unresolved',embeddedMath:[{part:'word/embeddings/ole1.bin',code:'AXMATH_UNKNOWN_RECORD',message:'Unknown record 77',offset:31}],embeddedSources:[{part:'word/embeddings/ole1.bin',bytes:3,sha256:'a'.repeat(64),encoding:'base64',data:'YWJj'}]},'body/objects/1');
  o.representationIds=['preview'];g.representations.push({id:'preview',sourceId:'o',kind:'static-image',role:'preview',admission:'accepted',status:'ready',artifact:{path:'a'.repeat(64)+'.png',width:3,height:3}});
  const output=exportWordPortable(g,'reading.txt',options);
  assert.equal(projectWord(g,{...options,lineWidth:2000}).lines.join('\n'),'[image figures/1; formula conversion incomplete]');
  for(const text of [output.text,output.markdown,output.html]){
    assert.match(text,/AXMATH_UNKNOWN_RECORD: Unknown record 77/);assert.match(text,/byte 31/);assert.match(text,/word\/embeddings\/ole1.bin/);
  }
  assert.match(output.html,/<img /);assert.match(output.markdown,/!\[object figures\/1\]/);
  assert.ok(output.references.some(ref=>ref.uri===uri('meta/objects/body/objects/1/record.json')));
  for (const part of [output.text, output.html, output.markdown]) {
    assert.equal(part.split(uri('meta/objects/body/objects/1/record.json')).length, 2, part);
  }
  assert.ok(output.markdown.includes('[Unresolved content]('+uri('meta/objects/body/objects/1/record.json')+')'));
  assert.ok(output.html.includes('href="'+uri('meta/objects/body/objects/1/record.json')+'"'));
  const recovery=projectWordResource(g,'meta/objects/body/objects/1/record.json',options).lines.join('\n');
  assert.match(recovery,/Unknown record 77/);assert.match(recovery,/embeddedSources\[\].data/);
  assert.equal(projectWordResource(g,'meta/objects/body/objects/1/record.json',options).raw.object.attributes.embeddedSources[0].data,'YWJj');
});

test('partial math carries byte diagnostics and stays unresolved in coverage',()=>{
  const g=fixture(),o=equation(g,'e',null,'x');
  g.representations[0].sourceCoverage='partial';
  o.attributes.embeddedMath=[{part:'word/embeddings/eq.bin',provenance:{stream:'Equation Native'},diagnostics:[{code:'MTEF_TRAILING_DATA',message:'3 trailing bytes remain uninterpreted',offset:37,streamOffset:65}]}];
  const out=projectWord(g,options);
  assert.match(projectWordResource(g, 'meta/objects/body/equations/e/record.json', options).lines.join('\n'),
    /MTEF_TRAILING_DATA.*MTEF byte 37; Equation Native byte 65/);
  assert.match(out.lines.join('\n'),/\[equation source incomplete · issues.txt\]/);
  assert.equal(out.coverage.projectionDispositions.unresolved,1);
  assert.equal(out.coverage.projectionDispositions.represented,undefined);
});

test('generated binary fallback diagnostics are identified in source maps',()=>{
 const g=fixture(),banner=text(g,'banner',null,'[DOC partial fallback]',{generatedDiagnostic:true,disposition:'unresolved'});
 banner.locator={kind:'generated-diagnostic',sourceSha256:'a'.repeat(64)};
 const result=projectWord(g,options);
 assert.equal(result.sourceMap.spans.find(s=>s.sourceId==='banner').generated,true);
 assert.equal(result.sourceMap.generated.length,1);
});

test('unmapped binary objects have one source marker and retain original CP evidence',()=>{
 const g=fixture();object(g,'p','paragraph');text(g,'a','p','before ');
 const obj=object(g,'obj','object','p',{binaryTextOnly:true,disposition:'unresolved'},'body/objects/1');
 obj.locator={kind:'doc-binary',stream:'WordDocument',cpStart:25,cpEnd:26,ranges:[{offset:2050,byteLength:2}]};
 text(g,'b','p',' after');
 const reading=projectWord(g,options);
 assert.equal(reading.lines.join('\n'),'before [image unavailable · issues.txt] after');
 assert.equal(reading.coverage.readingImpact.blocking,1);
 assert.equal(projectWordResource(g,'meta/objects/body/objects/1/record.json',options).raw.object.locator.cpStart,25);
 assert.ok(reading.references.some(ref=>ref.uri===uri('meta/objects/body/objects/1/record.json')));
});

test('scoped textbox exports retain reachable story evidence and issues while isolating unrelated stories', () => {
  const g = fixture(); object(g, 'p', 'paragraph', null, {}, 'body/paragraphs/1');
  object(g, 'b', 'textbox', 'p', { storyRef: 'box' });
  const q = object(g, 'q', 'paragraph'); g.stories[0].rootIds.pop(); q.storyId = 'box';
  const e = object(g, 'e', 'equation', 'q', { disposition: 'unresolved' }); e.storyId = 'box'; e.issueIds = ['math'];
  g.issues.push({ id: 'math', sourceId: 'e', code: 'MATH_CONVERSION_FAILED', message: 'textbox equation reading is approximate', fallback: 'source-recovery' });
  g.stories.push({ id: 'box', kind: 'textbox', route: 'textboxes/1', rootIds: ['q'] });
  const other = object(g, 'other', 'paragraph'); g.stories[0].rootIds.pop(); other.storyId = 'unrelated'; evidenced(other);
  const secret = text(g, 'secret', 'other', 'SECRET_STORY'); secret.storyId = 'unrelated';
  g.stories.push({ id: 'unrelated', kind: 'textbox', route: 'textboxes/2', rootIds: ['other'] });
  g.issues.push({ id: 'private-issue', sourceId: 'secret', code: 'PRIVATE', message: 'SECRET_ISSUE' });
  const portable = exportWordPortable(g, 'meta/objects/body/paragraphs/1/reading.txt', options);
  assert.deepEqual(portable.raw.objects.map(item => item.sourceId), ['p', 'b', 'q', 'e']);
  assert.deepEqual(portable.raw.stories.map(item => item.id), ['body', 'box']);
  assert.deepEqual(portable.raw.issues.map(item => item.id), ['math']);
  assert.deepEqual(portable.sourceMap.sources.map(item => item.sourceId), ['p', 'b', 'q', 'e']);
  for (const span of portable.sourceMap.spans) assert.ok(portable.sourceMap.sources.some(item => item.sourceId === span.sourceId));
  assert.match(portable.text, /no admitted text representation/);
  assert.ok(!JSON.stringify({ raw: portable.raw, sourceMap: portable.sourceMap }).includes('SECRET_'));
  const anchor = exportWordGraph(g, 'meta/objects/body/textboxs/b/record.json');
  assert.deepEqual(anchor.objects.map(item => item.sourceId), ['b', 'q', 'e']);
  assert.deepEqual(anchor.issues.map(item => item.id), ['math']);
});

function textboxTable(rows = [
  ['次数','1','2','3','4','5','6','7'],
  ['U/V','0.10','0.30','0.70','1.00','1.50','1.70','2.30'],
  ['I/A','0.020','0.060','0.160','0.220','0.340','0.460','0.520'],
]) {
  const g=fixture();
  object(g,'host','paragraph',null,{},'body/paragraphs/1');
  text(g,'before','host','before ',{style:{underline:'single'}});
  object(g,'anchor','textbox','host',{storyRef:'box'},'body/textboxes/1');
  text(g,'after','host',' after');
  const start=g.objects.length;
  const table=object(g,'boxed-table','table',null,{coordinateBase:1},'textboxes/23/tables/1');
  g.stories[0].rootIds.pop();
  rows.forEach((row,r)=>row.forEach((value,c)=>{
    const cell=object(g,`cell-${r+1}-${c+1}`,'cell',table.sourceId,{row:r+1,column:c+1},`${table.route}/cells/${r*row.length+c+1}`);
    text(g,`value-${r+1}-${c+1}`,cell.sourceId,value);
  }));
  for(const item of g.objects.slice(start))item.storyId='box';
  g.stories.push({id:'box',kind:'textbox',route:'textboxes/23',rootIds:[table.sourceId],attributes:{anchorId:'anchor'}});
  return {g,table,rows};
}

test('textbox root tables retain source rows, cell precision and anchor references in body and portable output',()=>{
  const {g,table,rows}=textboxTable(), opts={...options,lineWidth:2000};
  const reading=projectWord(g,opts), local=projectWordResource(g,'stories/textboxes/23/reading.txt',opts);
  const tableLines=reading.lines.filter(line=>line.startsWith('|'));
  assert.deepEqual(['[table 3x8]',...tableLines],local.lines);
  assert.equal(reading.lines[reading.lines.findIndex(line=>line.startsWith('|'))-1],'[table 3x8]');
  assert.equal(tableLines.length,4);
  for(const [r,row] of rows.entries())assert.equal(tableLines[r === 0 ? 0 : r+1],`| ${row.join(' | ')} |`);
  const first=reading.lines.findIndex(line=>line.startsWith('|'))+1, last=first+3;
  for(const [r,row] of rows.entries())for(const [c,value] of row.entries()) {
    const span=reading.sourceMap.spans.find(s=>s.sourceId===`value-${r+1}-${c+1}`&&s.precision==='unicode-scalar'&&!s.generated);
    assert.ok(span);
    assert.equal(Array.from(reading.lines[span.startLine-1]).slice(span.startChar,span.endChar).join(''),value);
    assert.ok(reading.sourceMap.spans.some(s=>s.sourceId===`cell-${r+1}-${c+1}`&&s.precision==='block'));
  }
  assert.ok(reading.sourceMap.spans.some(s=>s.sourceId==='anchor'&&s.precision==='block'&&s.startLine===first-1&&s.endLine===last));
  assert.ok(!reading.references.some(ref => ref.uri === uri('stories/textboxes/23/reading.txt')));
  assert.ok(reading.lines.includes('[textbox]'));
  assert.ok(reading.lines.includes('[/textbox]'));
  assert.ok(reading.blocks.some(b=>b.blockId===table.sourceId&&b.mapping==='source-table-markdown'));
  const portable=exportWordPortable(g,'meta/objects/body/paragraphs/1/reading.txt',opts);
  assert.ok(portable.markdown.includes(tableLines.join('\n')));
  assert.ok(!portable.markdown.includes('\\| Row'));
  assert.match(portable.html,/<\/p><table><tr><td rowspan="1" colspan="1">次数<\/td>/);
  assert.match(portable.html,/<\/table><p><br> after<\/p>/);
  assert.equal((portable.html.match(/<tr>/g)||[]).length,3);
  assert.equal((portable.html.match(/<td /g)||[]).length,24);
  for(const output of [portable.text,portable.markdown,portable.html]) {
    assert.ok(output.indexOf('before')<output.indexOf('次数'));
    assert.ok(output.indexOf('0.520')<output.lastIndexOf(' after'));
    assert.match(output,/<u(?: style="white-space:pre-wrap")?>before <\/u>/);
  }
});

test('textbox merged tables retain merge strategy, formulas, previews and list ownership',()=>{
  const {g,table}=textboxTable([['left','right'],['','tail']]);
  const host=g.objects.find(o=>o.sourceId==='host');host.attributes.numbering={numFmt:'bullet',numId:'1',ilvl:0};
  g.objects.find(o=>o.sourceId==='cell-1-1').attributes.rowSpan=2;
  g.objects.find(o=>o.sourceId==='cell-2-1').attributes.merge='continue';
  const eq=equation(g,'boxed-math','cell-1-2','x^2');eq.storyId='box';
  const image=object(g,'boxed-picture','picture','cell-2-2');image.storyId='box';image.representationIds=['boxed-preview'];
  g.representations.push({id:'boxed-preview',sourceId:image.sourceId,kind:'static-image',admission:'accepted',status:'ready',artifact:{path:'a'.repeat(64)+'.png',width:2,height:2}});
  const reading=projectWord(g,{...options,lineWidth:2000});
  const grid=reading.lines.join('\n');
  assert.match(grid,/^r1c1:r2c1="left"/m);
  assert.ok(grid.includes('r1c2=') && grid.includes('r2c2='));
  assert.ok(grid.includes('$x^2$'), grid);
  assert.ok(reading.references.some(ref => ref.inline && ref.uri === uri('figures/boxed-picture/image.png')));
  assert.ok(grid.includes('[image figures/boxed-picture/image.png]'), grid);
  assert.ok(!grid.includes('r1c1..r2c1') && !grid.includes('merged from r1c1'));
  assert.ok(reading.blocks.some(b=>b.blockId===table.sourceId&&b.mapping==='source-table-records'));
  const portable=exportWordPortable(g,'reading.txt',{...options,lineWidth:2000});
  for(const output of [portable.text,portable.markdown,portable.html])assert.ok(output.includes('$x^2$'));
  for(const output of [portable.markdown,portable.html])assert.match(output,/<table>.*rowspan="2"/s);
  assert.match(portable.html,/<li[^>]*>.*<table>.*<img .*<\/table>.*<\/li>/s);
  assert.match(portable.markdown,/<img src="docio:[^"]+" alt="picture figures\/boxed-picture\/image.png">/);
  assert.match(portable.markdown,/^- /);
  assert.match(portable.markdown,/\n  <table>/);
  assert.match(portable.markdown,/\n   after\n/);
  assert.ok(!portable.markdown.split('\n').some(line=>line.startsWith('<table>')||line===' after'));
});

test('textbox tables inside cells stay nested blocks and retain scripts around their anchor',()=>{
  const {g}=textboxTable([['nested']]);
  const outer=object(g,'outer','table',null,{},'body/tables/outer');
  const cell=object(g,'outer-cell','cell',outer.sourceId,{row:1,column:1});
  const host=g.objects.find(o=>o.sourceId==='host');g.stories[0].rootIds=g.stories[0].rootIds.filter(id=>id!==host.sourceId);
  host.parentId=cell.sourceId;cell.childIds.push(host.sourceId);
  const before=g.objects.find(o=>o.sourceId==='before');before.attributes.style={vertAlign:'superscript',underline:'single'};
  const reading=projectWord(g,{...options,lineWidth:2000});
  assert.ok(reading.lines.includes('nested'));
  assert.match(reading.lines.join('\n'),/<u>\^\{before \}<\/u>/);
  const portable=exportWordPortable(g,'reading.txt',{...options,lineWidth:2000});
  for(const output of [portable.html,portable.markdown]) {
    assert.equal((output.match(/<table>/g)||[]).length,2);
    assert.match(output,/<td[^>]*>.*<\/p><table>.*nested.*<\/table><p>/s);
  }
  const direct=fixture();object(direct,'outer','table',null,{},'body/tables/1');
  object(direct,'cell','cell','outer',{row:1,column:1});
  object(direct,'inner','table','cell',{},'body/tables/2');
  object(direct,'inner-cell','cell','inner',{row:1,column:1});text(direct,'inner-text','inner-cell','nested');
  const projected=projectWord(direct,options), inner=projected.sourceMap.spans.find(s=>s.sourceId==='inner-text'&&s.precision==='unicode-scalar'&&!s.generated);
  assert.ok(inner);assert.equal(projected.lines[inner.startLine-1].slice(inner.startChar,inner.endChar),'nested');
  const exported=exportWordPortable(direct,'reading.txt',options);
  for(const output of [exported.html,exported.markdown])assert.equal((output.match(/<table>/g)||[]).length,2);
  const local=projectWordResource(direct,'meta/tables/1/table.html',options).lines.join('\n');
  assert.equal((local.match(/<table>/g)||[]).length,2);assert.match(local,/nested/);
});

test('merge continuation cells containing only a nested table stay visible in portable and local HTML',()=>{
  const g=fixture();object(g,'outer','table',null,{},'body/tables/1');
  object(g,'anchor','cell','outer',{row:1,column:1,rowSpan:2});text(g,'anchor-text','anchor','anchor');
  object(g,'continuation','cell','outer',{row:2,column:1,merge:'continue'});
  object(g,'inner','table','continuation',{},'body/tables/2');
  object(g,'inner-cell','cell','inner',{row:1,column:1});text(g,'only-nested','inner-cell','CONTINUATION_TABLE');
  const portable=exportWordPortable(g,'reading.txt',options);
  for(const output of [portable.text,portable.html,portable.markdown,projectWordResource(g,'meta/tables/1/table.html',options).lines.join('\n')]) {
    assert.match(output,/CONTINUATION_TABLE/);assert.match(output,/merged from r1c1/);
  }
});

test('table blocks split heading paragraphs into nonempty matching semantic fragments without escaping formulas twice',()=>{
  const {g}=textboxTable([['data']]);g.objects.find(o=>o.sourceId==='host').attributes.style={outlineLvl:'1'};
  equation(g,'before-math','host','a|b');
  const portable=exportWordPortable(g,'reading.txt',options);
  assert.match(portable.html,/<h2>.*before .*<\/h2><table>.*<\/table><h2>.*after.*\$a\|b\$<\/h2>/s);
  assert.equal((portable.markdown.match(/^## /gm)||[]).length,2);
  assert.match(portable.markdown,/^## after\$a\|b\$$/m);
  assert.ok(!portable.markdown.includes('a\\|b'));
  assert.ok(!/^##\s*$/m.test(portable.markdown));
});

test('deferred textbox table blocks retain cycle and output budget enforcement',()=>{
  const {g}=textboxTable([['long '.repeat(100)]]);
  assert.throws(()=>projectWord(g,{...options,maxOutputBytes:80}),{code:'DOCUMENT_TOO_LARGE'});
  assert.throws(()=>exportWordPortable(g,'reading.txt',{...options,maxOutputBytes:400}),{code:'DOCUMENT_TOO_LARGE'});
  const again=object(g,'again','textbox','cell-1-1',{storyRef:'box'});again.storyId='box';
  assert.throws(()=>projectWord(g,options),{code:'DOCUMENT_WORKER_PROTOCOL'});
  assert.throws(()=>exportWordPortable(g,'reading.txt',options),{code:'DOCUMENT_WORKER_PROTOCOL'});
  assert.throws(()=>projectWordResource(g,'meta/stories/textboxes/23/tables/1/table.html',options),{code:'DOCUMENT_WORKER_PROTOCOL'});
  const {g:cross}=textboxTable([['A']]);
  const toOther=object(cross,'to-other','textbox','cell-1-1',{storyRef:'other'});toOther.storyId='box';
  const start=cross.objects.length, other=object(cross,'other-table','table',null,{},'textboxes/24/tables/1');
  cross.stories[0].rootIds.pop();object(cross,'other-cell','cell',other.sourceId,{row:1,column:1});
  object(cross,'to-first','textbox','other-cell',{storyRef:'box'});
  for(const item of cross.objects.slice(start))item.storyId='other';
  cross.stories.push({id:'other',kind:'textbox',route:'textboxes/24',rootIds:[other.sourceId]});
  for(const route of ['meta/stories/textboxes/23/tables/1/table.html','meta/stories/textboxes/24/tables/1/table.html']) {
    assert.throws(()=>projectWordResource(cross,route,options),{code:'DOCUMENT_WORKER_PROTOCOL'});
  }
});


test('reading-only projection retains model content and coverage without eager portable copies', () => {
  const plain = fixture(); object(plain,'p','paragraph'); text(plain,'t','p','Source text <tag> & math');
  for (const graph of [plain, spanningFieldFixture(), textboxTable().g]) {
    const full = projectWord(graph, options), reading = projectWordReading(graph, options);
    for (const key of ['lines','blocks','references','alerts','coverage','semanticQuality','processedUnits','totalUnits','sealed']) {
      assert.deepEqual(reading[key], full[key], key);
    }
    for (const key of ['html','markdown','sourceMap','materializeOwnerIds','resources']) assert.equal(Object.hasOwn(reading,key),false);
  }
});

test('single-format portable exports retain content, markers, and evidence', () => {
  const plain=fixture();object(plain,'p','paragraph');text(plain,'t','p','Source <tag> & text');
  for (const graph of [plain, spanningFieldFixture(), textboxTable().g]) {
    const all=exportWordPortable(graph,'reading.txt',options);
    for (const format of ['text','html','markdown']) {
      const selected=exportWordPortable(graph,'reading.txt',options,format);
      for (const key of [format,'text','raw','references','alerts','sourceMap']) assert.deepEqual(selected[key],all[key],`${format}:${key}`);
      if(format!=='html')assert.equal(selected.html,'');
      if(format!=='markdown')assert.equal(selected.markdown,'');
    }
  }
});

test('export resource index reuse preserves independent scope and diagnostics', () => {
  for (const graph of [spanningFieldFixture(), textboxTable().g]) {
    const project=wordResourceProjector(graph,options);
    const routes=['issues.txt','coverage.json','reading.txt',...graph.objects.flatMap(object=>[`${object.route}/data.json`,`${object.route}/reading.txt`])];
    for (const route of [...routes,...routes.reverse()]) assert.deepEqual(project(route),projectWordResource(graph,route,options),route);
  }
});

test('known-loss text flags exclude unowned and missing-owner issues while full accounting retains them',()=>{
  const g=fixture();text(g,'plain',null,'readable');
  g.issues.push({id:'unowned',code:'LOSS_UNOWNED',message:'Explicit package loss',knownLoss:true},
    {id:'missing-owner',ownerId:'missing',code:'LOSS_MISSING_OWNER',message:'Explicit unavailable owner loss',knownLoss:true});
  const project=wordResourceProjector(g,options);
  for(const route of ['meta/objects/body/texts/plain/reading.txt','meta/objects/body/texts/plain/record.json','meta/objects/body/texts/plain/record.json','issues.txt']) {
    assert.equal(project(route).semanticQuality,'not-verified',route);
  }
  const covered=project('meta/report.json');
  assert.equal(covered.semanticQuality,'not-verified');
  assert.equal(covered.raw.coverage.knownLossCount,2);
  assert.equal(covered.raw.coverage.semanticQuality,'known-loss');
  assert.equal(project('issues.txt').raw.summary.reduce((sum,group)=>sum+group.knownLossCount,0),2);
  const owned=structuredClone(g);
  owned.issues.push({id:'owned',ownerId:'plain',code:'LOSS_OWNED',message:'Explicit owned loss',knownLoss:true});
  assert.equal(wordResourceProjector(owned,options)('meta/objects/body/texts/plain/reading.txt').semanticQuality,'known-loss');
});

test('known-loss caches preserve local span scope and global text metadata scope',()=>{
  const g=fixture();text(g,'good',null,'readable');equation(g,'bad',null,'wrong','rejected','known-error');
  g.issues.push({id:'unowned',code:'LOSS_UNOWNED',message:'Explicit package loss',knownLoss:true});
  const project=wordResourceProjector(g,options);
  for(const route of ['meta/objects/body/equations/bad/reading.txt','meta/objects/body/texts/good/record.json','meta/objects/body/texts/good/record.json']) {
    assert.equal(project(route).semanticQuality,'known-loss',route);
    assert.deepEqual(project(route),projectWordResource(g,route,options),route);
  }
  assert.equal(project('meta/objects/body/texts/good/reading.txt').semanticQuality,'not-verified');
  assert.equal(project('meta/report.json').raw.coverage.knownLossCount,2);
  assert.equal(project('meta/objects/body/texts/good/reading.txt').semanticQuality,'not-verified');
});

test('known-loss checks reuse source indexes without iterating every graph ledger for each footnote',()=>{
  const g=fixture(),visits={objects:0,issues:0,representations:0};
  for(let i=0;i<250;i++)evidenced(text(g,`t${i}`,null,`text ${i}`));
  evidenced(object(g,'missing','field',null,{disposition:'unresolved',resultStatus:'missing'}));
  g.issues.push({id:'package',code:'PACKAGE_LOSS',message:'Explicit package loss',knownLoss:true});
  const routes=g.objects.map(object=>wordEvidencePath(object.route, 'source.xml'));
  for(const key of Object.keys(visits)) {
    const original=g[key][Symbol.iterator];
    g[key][Symbol.iterator]=function*(){for(const value of original.call(this)){visits[key]++;yield value;}};
  }
  const project=wordResourceProjector(g,{...options,sourceXml:new Map(g.objects.map(object=>[object.sourceId,`<${object.kind}/>`]))});
  for(const key of Object.keys(visits))visits[key]=0;
  assert.equal(project('meta/objects/body/texts/t0/reading.txt').semanticQuality,'not-verified');
  assert.deepEqual(visits,{objects:0,issues:0,representations:0},JSON.stringify(visits));
  for(const key of Object.keys(visits))visits[key]=0;
  for(const route of routes)assert.equal(project(route).semanticQuality,'known-loss');
  assert.deepEqual(visits,{objects:0,issues:0,representations:0},JSON.stringify(visits));
});

test('Word projection formats chromatic color, bold/italic/highlight exports, defers floating images, and skips white shading banners',()=>{
  const g=fixture();
  object(g,'p1','paragraph');
  text(g,'empty','p1','',{style:{underline:'single'}});
  text(g,'red','p1','重点',{style:{color:'C00000',b:true,i:true,highlight:'yellow'}});
  object(g,'lnk','link','p1',{external:true,target:'https://example.com'});
  text(g,'lt','lnk','链接');
  const pic=object(g,'pic','picture','p1',{layout:{kind:'floating',anchorParagraphId:'p1'}},'body/figures/1');
  pic.representationIds.push('img1');
  g.representations.push({id:'img1',sourceId:'pic',kind:'static-image',status:'ready',admission:'accepted',artifact:{path:`${'0'.repeat(64)}.png`,sha256:'0'.repeat(64),byteLength:10,width:20,height:30}});
  text(g,'after','p1','正文');
  object(g,'tbl','table',null,{},'body/tables/1');
  object(g,'r1','row','tbl',{isHeader:true});
  object(g,'c1','cell','r1',{row:1,column:1,backgroundColor:'#FFFFFF'});
  object(g,'cp1','paragraph','c1');
  text(g,'ct1','cp1','标题');
  const out=projectWord(g,options);
  assert.equal(out.lines[0],'<span data-color="#C00000"><mark>重点</mark></span>链接正文');
  assert.equal(out.lines[1],'[floating image figures/1]');
  assert.ok(out.alerts.some(item=>item.code==='READING_ORDER_ANCHORED'));
  assert.ok(!out.lines.some(line=>line.includes('cell background')));
  assert.match(out.markdown,/<em><strong><span data-color="#C00000" style="color:#C00000"><mark data-highlight="yellow" style="background-color:#ffff00">重点<\/mark><\/span><\/strong><\/em>\[链接\]\(https:\/\/example\.com\)/);
  assert.match(out.html,/color:#C00000/);
  assert.match(out.html,/background-color:#ffff00/i);
  assert.match(out.html,/<em><strong>/);
  assert.match(out.html,/<a href="https:\/\/example\.com">链接<\/a>/);
});

test('reading escapes marker lookalikes across adjacent runs and inside table cells', () => {
  const g = fixture();
  object(g, 'p', 'paragraph');
  text(g, 'a', 'p', 'Text <');
  text(g, 'b', 'p', 'u>word</u> [im');
  text(g, 'c', 'p', 'age example]');
  object(g, 't', 'table');
  object(g, 'c1', 'cell', 't', { row: 1, column: 1 });
  object(g, 'c2', 'cell', 't', { row: 1, column: 2 });
  text(g, 'c1-a', 'c1', 'Table [');
  text(g, 'c1-b', 'c1', 'image example]');
  text(g, 'c2-t', 'c2', 'Value');
  const out = projectWord(g, options);
  assert.equal(out.lines[0], 'Text \\<u>word\\</u> \\[image example]');
  assert.equal(out.lines[2], '| Table \\[image example] | Value |');
  assert.match(out.html, /Text &lt;u&gt;word&lt;\/u&gt; \[image example\]/);
});

test('a shared foreground is stated once per table while the cell spans and exports retain their sources', () => {
  const g = fixture();
  object(g, 'table', 'table', null, {}, 'body/tables/1');
  for (const [i, value] of ['序号', '格式', '1', '居中'].entries()) {
    const parent = 'cell' + i;
    object(g, parent, 'cell', 'table', { row: 1 + Math.floor(i / 2), column: 1 + i % 2 });
    text(g, 'run' + i, parent, value, { style: { color: 'FF0000' } });
  }
  const opts = { ...options, lineWidth: 64 };
  const out = projectWord(g, opts);
  assert.deepEqual(out.lines, ['[table 2x2 · red text]', '| 序号 | 格式 |', '| --- | --- |', '| 1 | 居中 |']);
  assert.deepEqual(projectWordResource(g, 'tables/1/reading.txt', opts).lines, out.lines);
  const span = out.sourceMap.spans.find(s => s.sourceId === 'run3' && !s.generated && s.precision === 'unicode-scalar');
  assert.equal(out.lines[span.startLine - 1].slice(span.startChar, span.endChar), '居中');
  for (const exportText of [out.markdown, out.html]) assert.match(exportText, /color:#FF0000/);
  g.objects.find(o => o.sourceId === 'run2').attributes.style.color = '0000FF';
  const mixed = projectWord(g, options).lines.join('\n');
  assert.match(mixed, /data-color="#0000FF">1<\/span>/);
  assert.match(mixed, /data-color="#FF0000">居中<\/span>/);
  assert.doesNotMatch(mixed, /red text/);
});

test('Word color prefixes follow line breaks, preserve scalar offsets and never hide literal bracketed text', () => {
  const g = fixture();
  object(g, 'p', 'paragraph');
  const label = '关注报告格式及质量。注意文字（图中所示）和标点，正确。';
  text(g, 'r', 'p', label, { style: { color: 'FF0000' } });
  object(g, 'q', 'paragraph');
  text(g, 'r1', 'q', '[re');
  text(g, 'r2', 'q', 'd] literal [color #007BB8] text');
  const out = projectWord(g, { ...options, lineWidth: 26 });
  const lines = out.lines.filter(s => s.startsWith('[red] '));
  assert.ok(lines.length >= 3);
  assert.equal(lines.map(s => projectLineForSearch(s, 'docx').joinText).join(''), label);
  assert.ok(lines.every(s => !/^\[red\] [。），]|（$/u.test(s)), JSON.stringify(lines));
  assert.equal(out.sourceMap.spans.filter(s => s.sourceId === 'r' && !s.generated && s.precision === 'unicode-scalar')
    .map(s => out.lines[s.startLine - 1].slice(s.startChar, s.endChar)).join(''), label);
  const literal = projectWord(g, options).lines.at(-1);
  assert.equal(projectLineForSearch(literal, 'doc').joinText, '[red] literal [color #007BB8] text');
  assert.equal(projectLineForSearch('[red] literal', 'pptx').joinText, 'literal');
  assert.equal(projectLineForSearch('\\[red] literal', 'pptx').joinText, '[red] literal');
  assert.equal(projectLineForSearch('body [red] literal', 'ppt').joinText, 'body [red] literal');
});

test('Word table continuations retain grouped column labels and the merged value covering a later row', () => {
  const g = fixture();
  object(g, 't', 'table', null, {}, 'body/tables/1');
  for (const [id, row, column, value, span] of [
    ['label', 1, 1, 'Test scores', { columnSpan: 3 }],
    ['group', 2, 1, 'Group', {}], ['person', 2, 2, 'Participant', {}], ['score', 2, 3, 'Score', {}],
    ['merge', 3, 1, 'Team A', { rowSpan: 2 }], ['one', 3, 2, '11', {}], ['two', 3, 3, '23', {}],
    ['three', 4, 2, '12', {}], ['four', 4, 3, '24', {}],
  ]) {
    object(g, id, 'cell', 't', { row, column, ...span });
    text(g, `${id}-text`, id, value);
  }
  const out = projectWordReading(g, options);
  assert.deepEqual(out.tableContexts, [{ startLine: 1, endLine: 5, header: { startLine: 2, endLine: 3 },
    rows: [{ startLine: 2, firstRow: 1, rowCount: 4, linesPerRow: 1 }],
    merges: [{ firstRow: 3, lastRow: 4, token: 'r3c1:r4c1="Team A"' }] }]);
});
