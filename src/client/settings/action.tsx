import { BUNDLE, ENTRY, type SettingsContext } from './model.js';
import type { createSettingsPage } from './page.js';

export interface ActionProps {
  subject: {
    kind: string;
    pkg?: { name: string; installed: boolean; enabled: boolean; rows: { rowId: string; enabled: boolean }[] };
  };
}

// The bundle header is visible before the scrollable README. Unlike a row
// page, an action slot receives a package subject rather than a form.
export function createSettingsAction(React: typeof import('react'), ctx: SettingsContext, Page: ReturnType<typeof createSettingsPage>) {
  function Dialog({ dismiss }: { dismiss(): void }) {
    const dialog = React.useRef<HTMLDialogElement>(null);
    const form = ctx.configForms.get(ENTRY);
    const state = React.useSyncExternalStore(
      React.useCallback(listener => form.subscribe(listener), [form]),
      React.useCallback(() => form.getSnapshot(), [form]),
    );
    const title = React.useId();
    React.useLayoutEffect(() => {
      const node = dialog.current!;
      node.showModal();
      return () => node.close();
    }, []);
    const t = (zh: string, en: string) => ctx.locale.resolveText({ zh, en });
    return <dialog ref={dialog} aria-labelledby={title} className="docio-dialog" onCancel={dismiss}>
      <div className="dio-head">
        <h3 id={title}>{t('文档读取与导出设置', 'Document reading and export')}</h3>
        <button type="button" onClick={dismiss} aria-label={t('关闭配置', 'Close settings')}>
          <svg width="18" height="18" viewBox="0 0 18 18" fill="none" aria-hidden="true">
            <path d="m4 4 10 10M4 14 14 4" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" />
          </svg>
        </button>
      </div>
      <div className="dio-body">
        <Page view="page" form={{ state, mutate: (ops, rev) => form.mutate(ops, rev) }} />
      </div>
    </dialog>;
  }

  return function Action({ subject }: ActionProps) {
    const [open, setOpen] = React.useState(false);
    const { pkg } = subject;
    if (subject.kind !== 'bundle' || pkg?.name !== BUNDLE || !pkg.installed || !pkg.enabled
      || !pkg.rows.some(row => row.rowId === ENTRY && row.enabled)) return null;
    return <>
      <style>{dialogStyles}</style>
      <button type="button" className="docio-configure" aria-haspopup="dialog" onClick={() => setOpen(true)}>
        {ctx.locale.resolveText({ zh: '配置', en: 'Configure' })}
      </button>
      {open && <Dialog dismiss={() => setOpen(false)} />}
    </>;
  };
}

const dialogStyles = `
button.docio-configure {
  display: inline-flex; align-items: center; justify-content: center; box-sizing: border-box;
  padding: 0 12px; height: 28px; border: 1px solid var(--dsw-alias-border-l3); border-radius: 8px;
  font: inherit; font-size: 13px; color: var(--dsw-alias-label-primary); background: transparent; cursor: pointer;
}
button.docio-configure:hover, .docio-dialog .dio-head button:hover { background: var(--dsw-alias-interactive-bg-hover) }
dialog.docio-dialog {
  box-sizing: border-box; margin: auto; padding: 0; width: min(998px, 95vw); height: min(802px, 92vh);
  max-width: none; max-height: none; overflow: hidden; white-space: normal; text-align: start;
  color: var(--dsw-alias-label-primary); background: var(--dsw-alias-bg-base);
  border: 1px solid var(--dsw-alias-border-l3); border-radius: 18px;
  box-shadow: 0 14px 70px #0004; --dio-inset: clamp(14px, 3vw, 28px);
}
dialog.docio-dialog[open] { display: flex; flex-direction: column }
dialog.docio-dialog::backdrop { background: #0007 }
.docio-dialog .dio-head { display: flex; align-items: center; justify-content: space-between; padding: 18px var(--dio-inset) 6px }
.docio-dialog .dio-head h3 { margin: 0; font: inherit; font-size: 18px; font-weight: 550 }
.docio-dialog .dio-head button {
  padding: 0; border: 0; background: transparent; border-radius: 8px; width: 32px; height: 32px;
  cursor: pointer; color: var(--dsw-alias-label-secondary); display: grid; place-items: center;
}
.docio-dialog .dio-body {
  overflow-y: auto; scrollbar-gutter: stable; overscroll-behavior: contain; margin-top: 12px; padding: 0 var(--dio-inset) 24px; flex: 1;
}
.docio-dialog .dio-body .dio-toolbar { margin-top: 0 }
/* The 64px toolbar and the 20px gap above the layout sit above the nav in the
   scroll flow. Sticking at that same 84px offset keeps the nav from sliding up
   those last 4px before it reaches its normal sticky position. */
.docio-dialog .docio-settings nav { top: 84px }
`;
