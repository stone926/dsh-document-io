import { renderDiagramMermaid, type MermaidProjectionLimits } from '../mermaid-projection.js';
import { diagramPointText, type OoxmlDiagramOutline } from './ooxml-diagrams.js';

interface DiagramOptions extends MermaidProjectionLimits {
  label?: string;
  preview?: string;
  hidden?: boolean;
}

/** Display order and hierarchy come from the diagram model. A drawing-only
 * fallback retains its captions independently of the declared layout. */
export function diagramReading(diagram: Partial<OoxmlDiagramOutline> = {}, options: DiagramOptions = {}) {
  const { layoutKind: kind, points = [], embeddedImageCount: images, uncertainOrder, truncated } = diagram;
  const fallback = diagram.source === 'drawing-fallback';
  const mermaid = renderDiagramMermaid({ ...diagram, points, truncated: !!truncated }, options);
  const grouped = !fallback && !uncertainOrder && !truncated;
  const radial = grouped && kind === 'radial' && points.length > 1 && points[0]!.id &&
    points.slice(1).every(point => point.parentId === points[0]!.id && point.depth === 2);
  const rows = mermaid ? [] : points.map((point, i) => {
    const marker = radial ? i === 0 ? 'Center' : 'Around' : '-';
    const depth = radial || !grouped ? 1 : point.depth;
    const text = diagramPointText(point);
    const line = '  '.repeat(Math.max(0, depth - 1)) + marker + ' ' + text;
    return { ordinal: point.ordinal, marker, text, depth, line };
  });
  const visual = !!images || !grouped || !points.length ||
    (!mermaid && !radial && kind !== 'hierarchy' && kind !== 'list');
  const notes = [options.hidden && 'hidden', !points.length && 'no readable text', mermaid && 'layout order',
    uncertainOrder && 'order unverified', fallback && 'drawing text', truncated && 'partial',
    images && images + ' embedded image' + (images === 1 ? '' : 's'), visual && options.preview].filter(Boolean);
  const title = (options.label ?? 'diagram') + (kind ? ' (' + kind + ')' : '');
  const header = '[' + [title, ...notes].join(' · ') + ']';
  return { header, visual, mermaid, rows, lines: mermaid ?? rows.map(row => row.line) };
}
