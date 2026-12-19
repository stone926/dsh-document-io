import { diagnosticText } from '../diagnostic-text.js';
import type { ResourceAlert, ResourceReference, TextResource } from '../resource-types.js';
import { DocumentError } from '../errors.js';
import { wordHyperlinkAddress, type WordHyperlink } from './word-hyperlink.js';
import { wordStoryPath } from './word-routes.js';
import { displayRoute } from '../resource-uri.js';
import { lineRange } from '../reading-facts.js';

interface FieldDiagnostic { code?: string; message?: string; offset?: number }
interface FieldEquation { text?: string; status?: string; sourceCoverage?: string; code?: string; message?: string; diagnostics?: FieldDiagnostic[] }
export interface LegacyFieldEvidence {
  sourceId: string; route: string; beginCp: number; separatorCp?: number | null; endCp?: number | null;
  mappingStatus: string; storagePath?: string; storageRoute?: string; equation?: FieldEquation | null;
  currentViewVisibility?: string; currentViewAdmission?: string; diagnostics?: FieldDiagnostic[]; locator?: Record<string, unknown>;
  hyperlink?: WordHyperlink; embeddedSources?: unknown[]; [key: string]: unknown;
}
export interface LegacyFieldInventory {
  entries: LegacyFieldEvidence[]; issues?: FieldDiagnostic[];
  currentViewVisibility?: string; boundaries?: string[]; [key: string]: unknown;
}
const boundary = 'CP = character position in the saved DOC. Visibility and admission use the saved view.';
const clean = (value: string) => value.replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u061c\u200e\u200f\u202a-\u202e\u2066-\u2069]/g, ch => `\\u${ch.charCodeAt(0).toString(16).padStart(4,'0')}`);

export function legacyFieldResource(inventory: LegacyFieldInventory | undefined, route: string, uri: (route: string) => string,
  displayPath: (route: string) => string = displayRoute): TextResource {
  const entries = inventory?.entries ?? [];
  const references: ResourceReference[] = [];
  const alerts: ResourceAlert[] = [{code:'DOC_FIELD_SOURCE_EVIDENCE',severity:'warning',message:boundary}];
  const bindRange=(from:number,startLine:number,endLine:number)=>{
    for (const ref of references.slice(from)) (ref.lines??=[]).push(lineRange(startLine,endLine));
  };
  const result = (lines: string[], raw: unknown, selectedScope: string): TextResource => ({type:'text',lines:lines.map(clean),raw,references,alerts,
    selection:selectedScope,sealed:true,processedUnits:1,totalUnits:1,representation:'original-doc-field-evidence',semanticQuality:'not-verified'});
  const caption = (field: LegacyFieldEvidence) => {
    const type = field.fieldTypeName ?? field.sourceKind ?? ('field ' + (field.fieldType ?? '?'));
    const story = typeof field.storyRoute === 'string' ? displayRoute(wordStoryPath(field.storyRoute) + 'reading.txt')
      : field.story === 'headers' ? 'header/footer stream' : field.story ?? 'body';
    const position = `${story} CP ${field.beginCp}–${field.endCp ?? '?'}`;
    const view = field.resultSourceId ? 'result in reading'
      : `${field.currentViewVisibility ?? 'visibility unknown'}, admission=${field.currentViewAdmission ?? 'not-established'}`;
    const absent = field.sourceKind === 'saved-field' && (field.resultStatus === 'missing' || field.resultStatus === 'empty');
    const status = absent ? 'saved result ' + field.resultStatus : `${field.mappingStatus}, ${view}`;
    return `${position} · ${type} · ${status}`;
  };
  const formula = (field: LegacyFieldEvidence, latexOnly = false) => {
    if (field.emptyPreview) return ['Empty equation and saved preview'];
    const equation=field.equation;
    const lines: string[]=[];
    const target = field.resultSourceId && field.fieldType === 88
      ? wordHyperlinkAddress(field.hyperlink?.target, field.hyperlink?.anchor) : undefined;
    if (typeof equation?.text === 'string' && equation.text) lines.push(latexOnly || /^[①-⑳]$/u.test(equation.text) ? equation.text : `$${equation.text}$`);
    else if (equation || field.sourceKind === 'eq-instruction') lines.push('Equation unavailable');
    else if (field.picture) lines.push('Saved picture');
    else if (field.sourceKind === 'saved-field' && typeof field.savedText === 'string') {
      lines.push(target && target === field.savedText ? 'Saved link · ' + target : 'Saved · ' + JSON.stringify(field.savedText));
    }
    if (target !== undefined && (!target || target !== field.savedText)) lines.push(target || 'Link target unverified');
    for (const diagnostic of [...(field.diagnostics ?? []),...(equation?.diagnostics ?? []),...(equation?.code ? [equation] : [])]) {
      lines.push(`${latexOnly ? '% ' : ''}${diagnostic.code ?? 'DOC_FIELD_DIAGNOSTIC'}: ${diagnosticText(diagnostic.message ?? 'Uninterpreted original source')}`);
    }
    if (equation?.sourceCoverage === 'partial' || equation?.status === 'partial' || equation?.diagnostics?.length) {
      alerts.push({code:'DOC_FIELD_MATH_PARTIAL',severity:'warning',message:`${field.route}: original equation decoding is partial; source diagnostics remain available.`});
    }
    return lines;
  };
  if (['binary/fields/index.txt','binary/fields/reading.txt','meta/objects/binary/fields/record.json'].includes(route)) {
    if (route.endsWith('record.json')) return result(JSON.stringify(inventory ?? {entries:[],status:'unavailable'},null,2).split('\n'),inventory ?? {entries:[]},'original DOC field inventory');
    const lines = [`DOC fields · ${entries.length}`,diagnosticText(boundary)];
    if (!inventory) lines.push('Original field mapping evidence is unavailable');
    const groups=new Map<string,{message:string;count:number}>();
    for (const issue of inventory?.issues ?? []) {
      const message=`${issue.code ?? 'DOC_FIELD_DIAGNOSTIC'}: ${diagnosticText(issue.message ?? 'Original field mapping is incomplete')}`;
      const group=groups.get(message);
      if (group) group.count++; else groups.set(message,{message,count:1});
    }
    if (groups.size) {
      const from=references.length,start=lines.length+1;
      references.push({ status: 'available', uri: uri('meta/objects/binary/fields/record.json'),
        label: 'Field inventory', kind: 'data', reason: null, inline: false, role: 'evidence' });
      for (const {message,count} of groups.values()) lines.push(`${message}${count>1 ? ` (${count} occurrences)` : ''}`);
      bindRange(from,start,lines.length);
    }
    const index = route.endsWith('/index.txt');
    for (const field of entries) {
      const from = references.length, start = lines.length + 1, path = field.route + '/reading.txt';
      const label = index ? displayPath(path) : field.route;
      lines.push(`${label} · ${caption(field)}`);
      if (!index) lines.push(...formula(field));
      references.push({ status: 'available', uri: uri('meta/objects/' + field.route + '/record.json'),
        label: 'Field evidence', kind: 'data', reason: null, inline: false, role: 'evidence' });
      if (field.equation?.text && !field.emptyPreview) references.push({ status: 'available', uri: uri(field.route + '/latex.txt'),
        label: 'Field LaTeX', kind: 'text', reason: null, inline: false, role: 'evidence' });
      if (index) references.push({ status: 'available', uri: uri(path),
        label: 'Original DOC field', kind: 'text', reason: null, inline: true });
      bindRange(from, start, lines.length);
    }
    return result(lines,inventory ?? {entries:[]},'original DOC field evidence');
  }
  const match=/^(?:meta\/objects\/)?(binary\/fields\/[1-9]\d*)\/(reading\.txt|latex\.txt|record\.json)$/.exec(route);
  const field=match && entries.find(entry=>entry.route===match[1]);
  if (!field) throw new DocumentError('DOCUMENT_RESOURCE_NOT_FOUND','This original DOC field is not inventoried.');
  if (match![2]==='record.json') return result(JSON.stringify(field,null,2).split('\n'),field,field.route);
  const latexOnly=match![2]==='latex.txt';
  if (latexOnly && (!field.equation?.text || field.emptyPreview)) throw new DocumentError('DOCUMENT_RESOURCE_UNAVAILABLE','The original DOC field has no decoded equation; inspect its data resource.');
  const lines=[`${latexOnly ? '% ' : ''}${caption(field)}`,...formula(field,latexOnly)];
  for (const path of [field.route, field.storageRoute]) {
    if (path) references.push({ status: 'available', uri: uri('meta/objects/' + path + '/record.json'),
      label: 'Original DOC source evidence', kind: 'data', reason: null, inline: false, role: 'evidence' });
  }
  bindRange(0,1,lines.length);
  return result(lines,field,field.route);
}
