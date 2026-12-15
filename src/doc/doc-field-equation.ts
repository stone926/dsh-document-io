export function bookmarkEquationReading(equation: Record<string, unknown>): { text: string; sourceCoverage: 'accounted' | 'partial' } | null {
  const { text, sourceCoverage, diagnostics } = equation;
  if (typeof text !== 'string' || !text.trim() || !Array.isArray(diagnostics)) return null;
  if (sourceCoverage === 'accounted' && !diagnostics.length) return { text, sourceCoverage };
  if (sourceCoverage !== 'partial' || diagnostics.length !== 1) return null;
  const diagnostic: unknown = diagnostics[0];
  if (diagnostic === null || typeof diagnostic !== 'object' || !('code' in diagnostic) || diagnostic.code !== 'MTEF_TRAILING_DATA'
    || !('equationBodyTextEnd' in diagnostic)) return null;
  const end = diagnostic.equationBodyTextEnd;
  if (typeof end !== 'number' || !Number.isSafeInteger(end) || end <= 0 || end >= text.length) return null;
  return { text: text.slice(0, end), sourceCoverage };
}
