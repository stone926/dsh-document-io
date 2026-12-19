import test from 'node:test';
import assert from 'node:assert/strict';
import { legacyFieldResource } from '../dist/word/word-legacy-fields.js';

const uri=route=>`docio://source.doc/${route}`;
const field=(extra={})=>({sourceId:'legacy-field-1117',route:'binary/fields/1',beginCp:1117,separatorCp:1137,endCp:1139,
  cachedResultCpRange:[1138,1139],mappingStatus:'mapped',storagePath:'ObjectPool/_1590254164',storageRoute:'binary/storages/8',
  currentViewVisibility:'visible',currentViewAdmission:'accepted',
  equation:{text:'\\begin{gathered}x_1+x_2+x_3+x_4=18\\\\1\\leq x_i\\leq9\\end{gathered}',status:'ready',diagnostics:[]},...extra});

test('original field reads keep the complete equation, source identity and independent scope',()=>{
  const input={entries:[field()]};
  const before=structuredClone(input);
  const reading=legacyFieldResource(input,'binary/fields/reading.txt',uri);
  assert.ok(reading.lines.some(line=>line.includes('1\\leq x_i\\leq9')));
  assert.ok(reading.lines.some(line=>line.includes('CP 1117–1139')&&line.includes('admission=accepted')));
  assert.ok(reading.alerts.some(alert=>alert.message.includes('character position in the saved DOC')));
  assert.doesNotMatch(reading.lines.join('\n'),/docio:\/\//);
  assert.doesNotMatch(reading.lines.join('\n'),/reading\.txt|latex\.txt|normalized objects/);
  assert.equal(reading.lines.filter(line=>line.includes('binary/fields/1')).length,1);
  assert.ok(reading.references.some(ref=>ref.uri===uri('binary/fields/1/latex.txt') && ref.role==='evidence'));
  const equationLine=reading.lines.indexOf(`$${input.entries[0].equation.text}$`)+1;
  const details=reading.references.find(ref=>ref.uri===uri('meta/objects/binary/fields/1/record.json'));
  assert.equal(details.role,'evidence');
  assert.ok(details.lines.some(range=>range.start<=equationLine&&range.end>=equationLine));
  assert.ok(reading.references.every(ref=>(ref.inline || ref.role === 'evidence')&&ref.lines.length>0));
  const latex=legacyFieldResource(input,'binary/fields/1/latex.txt',uri);
  assert.ok(latex.lines.includes(input.entries[0].equation.text));
  assert.ok(latex.references.some(ref=>ref.uri===uri('meta/objects/binary/storages/8/record.json')));
  assert.deepEqual(legacyFieldResource(input,'meta/objects/binary/fields/1/record.json',uri).raw,input.entries[0]);
  assert.deepEqual(input,before);
});

test('field inventory groups repeated diagnostics while retaining exact evidence and localizable references',()=>{
  const issue={code:'DOC_FIELD_SPRM_UNSUPPORTED',message:'Unknown property.',beginCp:1117};
  const input={entries:[field()],issues:[issue,{...issue,beginCp:1185}]};
  const reading=legacyFieldResource(input,'binary/fields/reading.txt',uri);
  assert.equal(reading.lines.filter(line=>line.includes('DOC_FIELD_SPRM_UNSUPPORTED')).length,1);
  assert.match(reading.lines.join('\n'),/Unknown property \(2 occurrences\)/);
  assert.deepEqual(legacyFieldResource(input,'meta/objects/binary/fields/record.json',uri).raw.issues,input.issues);
  const local=legacyFieldResource(input,'binary/fields/index.txt',uri,path=>`evidence/${path}`);
  assert.ok(local.lines.some(line=>line.startsWith('evidence/binary/fields/1/reading.txt · body CP')));
  assert.doesNotMatch(local.lines.join('\n'),/latex\.txt/);
  assert.ok(local.references.some(ref=>ref.uri===uri('meta/objects/binary/fields/record.json')));
});

test('unknown or excluded visibility remains explicit without discarding original evidence',()=>{
  for (const admission of ['not-established','excluded']) {
    const input={entries:[field({currentViewAdmission:admission,currentViewVisibility:admission==='excluded'?'excluded':'unknown'})]};
    const reading=legacyFieldResource(input,'binary/fields/1/reading.txt',uri);
    assert.ok(reading.lines.some(line=>line.includes(`admission=${admission}`)));
    assert.ok(reading.lines.some(line=>line.includes('x_1+x_2')));
  }
  const unavailable={entries:[field({mappingStatus:'unmapped',equation:null,diagnostics:[{code:'DOC_FIELD_PRM_UNSUPPORTED',message:'Unverified source property modifier.'}]})]};
  assert.match(legacyFieldResource(unavailable,'binary/fields/reading.txt',uri).lines.join('\n'),/DOC_FIELD_PRM_UNSUPPORTED/);
  assert.throws(()=>legacyFieldResource(unavailable,'binary/fields/1/latex.txt',uri),{code:'DOCUMENT_RESOURCE_UNAVAILABLE'});
  assert.throws(()=>legacyFieldResource(unavailable,'meta/objects/binary/fields/2/record.json',uri),{code:'DOCUMENT_RESOURCE_NOT_FOUND'});
});

test('partial equation diagnostics survive field reading and controls stay visibly escaped',()=>{
  const input={entries:[field({equation:{text:'x+\\text{[unknown]}',status:'partial',diagnostics:[{code:'MTEF_UNKNOWN',message:'Unknown\u0000record'}]}})]};
  const reading=legacyFieldResource(input,'binary/fields/1/reading.txt',uri);
  assert.ok(reading.alerts.some(alert=>alert.code==='DOC_FIELD_MATH_PARTIAL'));
  assert.match(reading.lines.join('\n'),/Unknown\\u0000record/);
});
