// Test-only query builders. Fixture tests describe a document selection with
// fields such as pages, range, lines and find; these helpers spell it as a
// unified query string for the production query/resume contract.

export function quoteQueryPath(path) {
  return /[\s|;()'"]/u.test(path) ? "'" + path.replaceAll("'", "''") + "'" : path;
}

function quotePattern(pattern) {
  return "'" + pattern.replaceAll("'", "''") + "'";
}

function findStages(find, context) {
  if (find === undefined) return '';
  let flags;
  let pattern;
  let field;
  if (typeof find === 'string') {
    pattern = find.trim();
    flags = '-Fi';
  } else if (find && typeof find === 'object' && 'text' in find) {
    pattern = String(find.text).trim();
    flags = '-Fi';
    field = find.field;
  } else if (find && typeof find === 'object' && 'regex' in find) {
    pattern = String(find.regex);
    flags = find.normalize === true ? '' : '--raw';
    field = find.field;
  } else {
    return '';
  }
  const parts = ['rg', flags];
  if (typeof context === 'number' && Number.isFinite(context) && context > 0) parts.push('-C', String(context));
  if (field) parts.push('--field', String(field));
  parts.push(quotePattern(pattern));
  return parts.filter(Boolean).join(' ');
}

function composeReadQuery(args) {
  const { file_path: path, view, content, pages, range, lines, find, context, recalculate } = args;
  if (view !== undefined && view !== 'text' && view !== 'outline') return undefined;
  if (find === undefined && context !== undefined) return undefined;
  if (typeof path !== 'string' || !path) return undefined;
  const stages = [];
  if (recalculate === true) stages.push('recalc');
  if (content !== undefined) stages.push(String(content));
  if (view === 'outline') stages.push('outline');
  if (pages !== undefined) stages.push('pages ' + String(pages).replace(/\s+/g, ''));
  if (range !== undefined) {
    const areas = Array.isArray(range) ? range : [range];
    stages.push('range ' + areas.join(' '));
  }
  if (lines !== undefined) stages.push('lines ' + String(lines).replace(/\s+/g, ''));
  const search = findStages(find, context);
  if (search) stages.push(search);
  return quoteQueryPath(path) + (stages.length ? ' | ' + stages.join(' | ') : '');
}

/** Build the unified read query for a file plus optional stage fields. */
export function readQuery(file, fields = {}) {
  return composeReadQuery({ file_path: file, ...fields });
}

/** Build the unified read_image query for a file plus pages/range selection. */
export function imageQuery(file, fields = {}) {
  return composeImageQuery({ file_path: file, ...fields });
}

/** Build the unified export query for a file plus content/selection stages. */
export function exportQuery(file, fields = {}) {
  return composeExportQuery({ file_path: file, ...fields });
}

function composeImageQuery(args) {
  const { file_path: path, pages, range } = args;
  if (typeof path !== 'string' || !path) return undefined;
  if (pages !== undefined && range !== undefined) return undefined;
  let query = quoteQueryPath(path);
  if (pages !== undefined) query += ' | pages ' + String(pages).replace(/\s+/g, '');
  if (range !== undefined) {
    const areas = Array.isArray(range) ? range : [range];
    query += ' | range ' + areas.join(' ');
  }
  return query;
}

function composeExportQuery(args) {
  const { file_path: path, content, pages, range, recalculate } = args;
  if (typeof path !== 'string' || !path) return undefined;
  if (pages !== undefined && range !== undefined) return undefined;
  const stages = [];
  if (recalculate === true) stages.push('recalc');
  if (content !== undefined) stages.push(String(content));
  if (pages !== undefined) stages.push('pages ' + String(pages).replace(/\s+/g, ''));
  if (range !== undefined) {
    const areas = Array.isArray(range) ? range : [range];
    stages.push('range ' + areas.join(' '));
  }
  return quoteQueryPath(path) + (stages.length ? ' | ' + stages.join(' | ') : '');
}
