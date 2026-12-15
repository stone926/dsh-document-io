import { isFontPuaConflict } from '../font/font-pua-policy.js';
import type { CompatibilityAlert, CompatibilityAudit } from './pptx-compat-symbols.js';
import type { SymbolEvidence } from '../font/symbol-maps.js';

type SymbolKind = 'mappings' | 'unmapped';
type AlertKind = SymbolKind | 'bullet-unmapped' | 'original-conflicts' | 'font-conflicts';

interface SymbolContext { format: string; part: string; sourceId: string; slide?: number }
interface SymbolAlert extends CompatibilityAlert { sourceIds: string[]; codePoints: string[]; characterCount: number }

export class PptxSymbolAudit {
  private readonly summary: Partial<Record<AlertKind, { alert: SymbolAlert; codePoints: Set<string> }>> = {};

  constructor(private readonly audit: CompatibilityAudit) {}

  record(kind: SymbolKind, context: SymbolContext, records: readonly SymbolEvidence[]): void {
    if (!records.length) return;
    const list = this.audit[kind] ??= [];
    for (const entry of records) list.push({ ...context, ...entry });
    const visible = kind === 'mappings' ? records.filter(entry => entry.recovery?.derivation !== 'heuristic') : records;
    const mapped = kind === 'mappings';
    this.count(kind, context, mapped ? visible : visible.filter(entry => entry.sourceKind !== 'drawingml-bullet'),
      mapped ? 'SYMBOL_PUA_DECODED' : 'SYMBOL_PUA_UNMAPPED', mapped ? 'info' : 'warning',
      mapped ? 'Declared-font symbols decoded with source mapping evidence.'
        : 'Symbols have no supported font mapping; visible codepoint markers retain their source positions.');
    if (!mapped) this.count('bullet-unmapped', context, visible.filter(entry => entry.sourceKind === 'drawingml-bullet'),
      'PPT_BULLET_SYMBOL_UNMAPPED', 'warning', 'Unresolved source bullet symbols use a structural list marker.');
    this.count('original-conflicts', context, records.filter(entry => entry.originalPptConflict !== undefined),
      'PPT_SOURCE_SYMBOL_CONFLICT', 'warning', 'The original PowerPoint font binding and its conversion disagree for the same symbol.');
    this.count('font-conflicts', context, records.filter(entry => isFontPuaConflict(entry.conflict)
      && (entry.recovery?.derivation !== 'heuristic' || (entry.symbolTable as { contradicted?: boolean } | undefined)?.contradicted)),
    'SYMBOL_PUA_CONFLICT', 'warning', 'The selected font mapping disagrees with another mapping for the same source character.');
  }

  private count(kind: AlertKind, context: SymbolContext, records: readonly SymbolEvidence[], code: string,
    severity: SymbolAlert['severity'], message: string): void {
    if (!records.length) return;
    let summary = this.summary[kind];
    if (!summary) {
      const alert: SymbolAlert = { ...context, code, sourceIds: [], codePoints: [], characterCount: 0, severity, message };
      summary = this.summary[kind] = { alert, codePoints: new Set() };
      (this.audit.alerts ??= []).push(alert);
    }
    summary.alert.sourceIds.push(context.sourceId);
    for (const entry of records) summary.codePoints.add(String(entry.sourceCodepoint));
    summary.alert.characterCount += records.length;
  }

  finish(): void {
    for (const { alert, codePoints } of Object.values(this.summary)) alert.codePoints = [...codePoints].sort();
  }
}
