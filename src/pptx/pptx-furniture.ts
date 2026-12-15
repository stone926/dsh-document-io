export const FURNITURE_ROLES = new Map([
  ['sldNum', ['slide-number', 'SLIDE_NUMBER']], ['ftr', ['footer', 'FOOTER']],
  ['hdr', ['header', 'HEADER']], ['dt', ['date', 'DATE']],
]);

const markers = new Map([...FURNITURE_ROLES.values()].map(([role]) => [role, '[' + role + '] ']));

export function furniturePrefix(furniture: unknown): string {
  if (!furniture || typeof furniture !== 'object' || !('role' in furniture) || typeof furniture.role !== 'string') return '';
  return markers.get(furniture.role) ?? '';
}
