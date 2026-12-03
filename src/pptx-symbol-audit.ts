import type { CompatibilityAlert, CompatibilityAudit } from './pptx-compat-symbols.js';
import type { SymbolEvidence } from './symbol-maps.js';

type SymbolKind = 'mappings' | 'unmapped';

interface SymbolContext { format: string; part: string; sourceId: string; slide?: number }
interface SymbolAlert extends CompatibilityAlert { sourceIds: string[]; codePoints: string[]; characterCount: number }

export class PptxSymbolAudit {
  private readonly summary: Partial<Record<SymbolKind, { alert: SymbolAlert; codePoints: Set<string> }>> = {};

  constructor(private readonly audit: CompatibilityAudit) {}

  record(kind: SymbolKind, context: SymbolContext, records: readonly SymbolEvidence[]): void {
    if (!records.length) return;
    const list = this.audit[kind] ??= [];
    for (const entry of records) list.push({ ...context, ...entry });

    let summary = this.summary[kind];
    if (!summary) {
      const mapped = kind === 'mappings';
      const alert: SymbolAlert = { ...context, code: mapped ? 'SYMBOL_PUA_DECODED' : 'SYMBOL_PUA_UNMAPPED',
        sourceIds: [], codePoints: [], characterCount: 0, severity: mapped ? 'info' : 'warning',
        message: mapped ? 'Declared-font symbols decoded with locked mapping evidence.'
          : 'Symbols have no verified font mapping; visible codepoint markers retain their source positions.' };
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
