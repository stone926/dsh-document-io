import type { GridOptions, WorksheetObject, WorksheetDrawingText } from '../grid-types.js';
import { diagramReading } from '../office/diagram-reading.js';
import { shapeGraph } from '../office/shape-graph.js';
import { relationLines } from '../office/shape-reading.js';
import { escapeHtml } from '../resource-projection-utils.js';

export function worksheetDrawings(objects: WorksheetObject[] = [], options: GridOptions, keep = (_hidden?: boolean) => true) {
  const drawings: WorksheetDrawingText[] = [], relations: string[][] = [];
  const width = options.maxLineChars;
  for (const { drawing } of objects) {
    const shapes = drawing?.textShapes?.filter(s => keep(s.hidden)) ?? [];
    const connectors = shapes.flatMap(shape => shape.connector ? [{ ...shape.connector,
      ...(shape.hidden && { hidden: true as const }), ...(shape.paragraphs.length && { label: shape.paragraphs.join(' ') }) }] : []);
    for (const shape of shapes) {
      if (!shape.connector && (!connectors.length || !shape.shapeId) && shape.paragraphs.length) drawings.push(shape);
    }
    if (!connectors.length) continue;
    const graph = shapeGraph(shapes.flatMap(shape => !shape.connector && shape.shapeId ? [{
      id: shape.shapeId, sourceObject: 'shape-' + shape.shapeId, range: shape.range,
      geometry: shape.geometry, group: shape.group, ...(shape.hidden && { hidden: true as const }), text: shape.paragraphs.join(' '),
    }] : []), connectors);
    relations.push(relationLines(graph, { width }));
  }
  const diagrams = objects.flatMap(item => item.drawing?.diagrams ?? []).filter(item => keep(item.hidden))
    .map((diagram, i) => {
      const anchor = diagram.range ? ` ${diagram.range}` : diagram.anchor === 'absolute' ? ' (absolute anchor)' : '';
      const projection = diagramReading(diagram, { ...options, mermaidMaxLineChars: width,
        label: `Diagram ${i + 1}${anchor}`, hidden: diagram.hidden });
      return { diagram, projection };
    });
  const pictures = objects.flatMap(item => item.drawing?.pictures ?? []).filter(item => keep(item.hidden));
  return { drawings, relations, diagrams, pictures };
}

export function* portableDiagrams(view: ReturnType<typeof worksheetDrawings>, format: 'markdown' | 'html') {
  const blocks = [...view.relations, ...view.diagrams.map(({ projection }) => [projection.header, ...projection.lines])];
  for (const block of blocks) {
    let fence = '';
    for (const line of block) {
      if (!fence && /^`{3,}mermaid$/u.test(line)) {
        fence = line.slice(0, -'mermaid'.length);
        yield format === 'html' ? '<pre><code class="language-mermaid">' : line;
      } else if (fence && line === fence) {
        fence = '';
        yield format === 'html' ? '</code></pre>' : line;
      } else if (format === 'html') {
        yield fence ? escapeHtml(line) : '<p>' + escapeHtml(line) + '</p>';
      } else {
        yield fence ? line : line.replace(/[<>`]/gu, token => '\\' + token);
      }
    }
    yield '';
  }
}
