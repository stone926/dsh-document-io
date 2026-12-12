// Diagnostic prose only. Document text, identifiers and structured evidence stay verbatim.
export function diagnosticText(message: string): string {
  return message.replace(/(?<=[^\s.])\.$/u, '');
}

// The first full message stays addressable within this resource. Locators and
// codes stay on every record, even when their explanatory text is shared.
export function diagnosticWriter(lines: string[]) {
  const originals = new Map<string, number>();
  return (label: string, code: string, message: string) => {
    const detail = diagnosticText(message);
    const key = JSON.stringify([code, message]);
    const first = originals.get(key);
    const reference = first && 'see line ' + first;
    const body = reference && reference.length < detail.length ? reference : detail;
    if (!first) originals.set(key, lines.length + 1);
    lines.push(...(label + ': ' + body).split(/\r\n?|\n/u));
  };
}
