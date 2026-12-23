import { isLineMarker } from '../line-marker.js';
import { readCardWindow } from '../presentation/read-card.js';
import { isRecord } from '../host/values.js';
import { ACTION_SLOT, ROW_KEY, ROW_SLOT, type SettingsContext } from './settings/model.js';
import { createSettingsAction, type ActionProps } from './settings/action.js';
import { createSettingsPage, type PageProps } from './settings/page.js';

// Narrow browser-only surfaces provided by DSH's module loader and slot registry.
// The Host bundle does not import React or initialize the Web client.
interface RowProps {
  block: Record<string, unknown>;
  renderFactorySlot(name: string, owner: unknown): unknown;
}

type Row = (props: RowProps) => unknown;

interface ToolEntry {
  options: { key: string; priority?: number };
  component: Row;
  inject?: (sessionId: string) => object;
  locale?: string;
}

interface Slots {
  inject(key: string, effect: () => (() => void) | void): void;
  entriesOfSlot(key: string): readonly ToolEntry[];
  register(options: ToolEntry['options'] & {
    name: string;
    inject?: ToolEntry['inject'];
    locale?: string;
  }, row: Row): () => void;
  register(options: { name: typeof ROW_SLOT; key: string }, row: (props: PageProps) => unknown): () => void;
  register(options: { name: typeof ACTION_SLOT; id: string }, row: (props: ActionProps) => unknown): () => void;
}

interface React {
  createElement(component: Row, props: RowProps & { renderSlot?: (key: string, owner: unknown) => unknown }): unknown;
}

// Session history is untyped. Recover a grouped card only from complete,
// valid local windows. Leave other shapes to DSH's normal fallback.
function validGroup(group: unknown): boolean {
  if (!isRecord(group)) return false;
  const { totalLines, lines, part } = group;
  if (typeof totalLines !== 'number' || !Number.isSafeInteger(totalLines) || totalLines < 0 || !Array.isArray(lines)) return false;
  if (part !== undefined && !(isRecord(part) && typeof part.kind === 'string' && Number.isSafeInteger(part.index)
    && (part.label === undefined || typeof part.label === 'string')
    && (part.range === undefined || typeof part.range === 'string'))) return false;
  let previous = 0;
  for (const line of lines) {
    if (!isRecord(line) || typeof line.text !== 'string' || typeof line.number !== 'number'
      || !Number.isSafeInteger(line.number) || line.number <= previous || line.number > totalLines
      || (line.marker !== undefined && !isLineMarker(line.marker))) return false;
    previous = line.number;
  }
  return true;
}

function replayText(block: RowProps['block']) {
  const meta = block.meta;
  if (!isRecord(meta) || meta.lines !== undefined || !isRecord(meta.docio) || meta.docio.kind !== 'docio-view') return block;
  const groups = meta.docio.groups;
  if (!Array.isArray(groups) || !groups.length || !groups.every(validGroup)) return block;
  return { ...block, meta: { ...meta, ...readCardWindow(groups) } };
}

export function createClient(react: React & typeof import('react')) {
  return {
    inject: ['slots', 'configForms', 'locale'],
    apply(ctx: SettingsContext & { slots: Slots }) {
      const { slots } = ctx;
      const Page = createSettingsPage(react, ctx);
      slots.inject(ROW_SLOT, () => slots.register({ name: ROW_SLOT, key: ROW_KEY }, Page));
      slots.inject(ACTION_SLOT, () => slots.register({ name: ACTION_SLOT, id: ROW_KEY }, createSettingsAction(react, ctx, Page)));
      // The image row owns this child slot. Bind only while both native rows
      // exist, and release our override together with the gallery declaration.
      slots.inject('tool.call.images', () => {
        const name = 'tool.call.toolview';
        const rows = slots.entriesOfSlot(name);
        const read = rows.find(row => row.options.key === 'read');
        const image = rows.find(row => row.options.key === 'read_image');
        if (!read || !image) return;
        return slots.register({
          name, key: 'read', priority: (read.options.priority ?? 0) - 1,
          locale: read.locale, inject: read.inject,
        }, function DocumentReadRow(props) {
          const { block } = props;
          const call = block.call;
          if (!('kind' in block) || block.isError || !isRecord(call) || call.name !== 'read') {
            return react.createElement(read.component, props);
          }
          if (!Array.isArray(block.content) || !block.content.some(part => part?.type === 'image')) {
            return react.createElement(read.component, { ...props, block: replayText(block) });
          }
          // The native image card validates the tool name, envelope and
          // attachments. Adapt only its display input, never the session node.
          return react.createElement(image.component, {
            ...props,
            block: { ...block, call: { ...call, name: 'read_image' } },
            renderSlot: (_key, owner) => props.renderFactorySlot('conversation.images.content', owner),
          });
        });
      });
    },
  };
}
