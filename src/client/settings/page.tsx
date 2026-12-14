import { groups, type FieldKey, type Locale } from './catalog.js';
import { createFieldRow } from './controls.js';
import { changes, ENTRY, readSnapshot, resetAll, visibleGroups } from './model.js';
import type { Draft, Edit, Filter, Form, SettingsContext, Snapshot } from './model.js';
import { styles } from './styles.js';

const icons: Record<Filter | 'search', string> = {
  common: 'M3 6h6m4 0h4M3 14h3m4 0h7M13 6a2 2 0 1 1-4 0 2 2 0 1 1 4 0M10 14a2 2 0 1 1-4 0 2 2 0 1 1 4 0',
  modified: 'M4 16l3.5-.8L17 5.7 14.3 3l-9.5 9.5L4 16Zm8-10.6 2.7 2.7M10 17h7',
  reading: 'M10 5C8 3 5 3 2 4v12c3-1 6-1 8 1 2-2 5-2 8-1V4c-3-1-6-1-8 1Zm0 0v12',
  pdf: 'M11 2H5a1 1 0 0 0-1 1v14a1 1 0 0 0 1 1h10a1 1 0 0 0 1-1V7l-5-5Zm0 0v5h5M7 11h6m-6 3h4',
  images: 'M4 3h12q1.5 0 1.5 1.5v11Q17.5 17 16 17H4q-1.5 0-1.5-1.5v-11Q2.5 3 4 3Zm-1.5 11 4-4 3 3 4-5 4 5M8 7a1 1 0 1 1-2 0 1 1 0 1 1 2 0',
  tables: 'M4 3h12q1.5 0 1.5 1.5v11Q17.5 17 16 17H4q-1.5 0-1.5-1.5v-11Q2.5 3 4 3Zm-1 5h14M3 12.5h14M8 8v9',
  office: 'M3 3v14h14M7 13V9m4 4V4m4 9V7',
  performance: 'M4 15a7.5 7.5 0 1 1 12 0H4ZM10 12l4-5M5 10h1m4-5v1',
  timeouts: 'M17.5 10a7.5 7.5 0 1 1-15 0 7.5 7.5 0 1 1 15 0M10 6v4l3 2',
  limits: 'M10 2 3 5v5c0 4 3 6 7 8 4-2 7-4 7-8V5l-7-3ZM7 10l2 2 4-4',
  search: 'M14.5 8.5a6 6 0 1 1-12 0 6 6 0 1 1 12 0Zm-1.5 4.5 4.5 4.5',
};

export interface PageProps { view: 'summary' | 'page'; form?: Form }

export function createSettingsPage(React: typeof import('react'), ctx: SettingsContext) {
  const FieldRow = createFieldRow(React);

  function Icon({ name }: { name: keyof typeof icons }) {
    return <svg aria-hidden="true" width="18" height="18" viewBox="0 0 20 20" fill="none"
      stroke="currentColor" strokeWidth="1.45" strokeLinecap="round" strokeLinejoin="round"><path d={icons[name]} /></svg>;
  }

  function Editor({ form, current, lang }: { form: Form; current: Snapshot; lang: Locale }) {
    const zh = lang === 'zh';
    const [selected, setSelected] = React.useState<Filter>('common');
    const [query, setQuery] = React.useState('');
    const [draft, setDraft] = React.useState<Draft>();
    const [reset, setReset] = React.useState(false);
    const [status, setStatus] = React.useState<'idle' | 'saving' | 'saved' | 'failed'>('idle');
    const start = React.useRef<HTMLDivElement>(null);
    const source = draft?.source ?? current;
    const { errors, operations, dirty } = changes(draft ?? { source, edits: new Map() }, lang);
    const conflict = source.revision !== current.revision && dirty.size > 0 && status !== 'saving';
    const locked = !form.state.writable || status === 'saving';
    const searching = !!query.trim();
    const filtered = visibleGroups(source, selected, query, dirty);
    const modified = [...source.settings.values()].filter(field => field.overridden || dirty.has(field.key));
    const pending = dirty.size;
    const discard = () => { setDraft(undefined); setStatus('idle'); setReset(false); };
    React.useEffect(() => {
      if (!pending && source.revision !== current.revision) setDraft(undefined);
    }, [current.revision, source.revision, pending]);

    function change(key: FieldKey, edit?: Edit) {
      const edits = new Map(draft?.edits);
      if (edit) edits.set(key, edit);
      else edits.delete(key);
      setDraft(edits.size ? { source, edits } : undefined);
      setStatus('idle');
      setReset(false);
    }

    function navigate(id: Filter) {
      setSelected(id);
      setQuery('');
      setReset(false);
      if (status === 'saved') setStatus('idle');
      revealStart();
    }

    function revealStart() {
      // Target a point above the sticky toolbar, even when both ends of
      // the entire editor are outside the scrollport.
      start.current?.scrollIntoView({ block: 'nearest' });
    }

    async function save() {
      if (locked || conflict || errors.size || !operations.length || reset) return;
      setStatus('saving');
      try {
        if (await form.mutate(operations, source.revision)) {
          setDraft(undefined);
          setStatus('saved');
          return;
        }
      } catch {
        // A transport failure must leave the draft intact for retry.
      }
      setStatus('failed');
    }

    function item(id: Filter, title: string, count: number, invalid: boolean) {
      return <button type="button" key={id} aria-current={!searching && selected === id ? 'page' : undefined}
        onClick={() => navigate(id)}>
        <Icon name={id} /><span>{title}</span>
        {!!count && <small data-invalid={invalid}>{count}</small>}
      </button>;
    }

    const summary = errors.size ? (zh ? errors.size + ' 项需修正' : errors.size + ' invalid')
      : pending ? (zh ? pending + ' 项待保存' : pending + ' unsaved')
      : status === 'saved' ? (zh ? '已保存' : 'Saved') : '';

    return <div className="docio-settings">
      <style>{styles}</style>
      <div className="dio-start" ref={start} />
      <div className="dio-toolbar">
        <label className="dio-search">
          <Icon name="search" />
          <input type="search" placeholder={zh ? '搜索设置或配置键' : 'Search settings or keys'}
            aria-label={zh ? '搜索所有设置' : 'Search all settings'} value={query}
            onChange={event => { setQuery(event.currentTarget.value); setReset(false); revealStart(); }} />
        </label>
        <div className="dio-actions">
          <span role="status" className={errors.size ? 'dio-error' : ''}>{summary}</span>
          {pending > 0 && <button type="button" className="dio-button" disabled={status === 'saving'} onClick={discard}>{zh ? '放弃修改' : 'Discard'}</button>}
          <button type="button" className="dio-button dio-primary" onClick={save}
            disabled={locked || conflict || !operations.length || !!errors.size || reset}>
            {status === 'saving' ? (zh ? '保存中…' : 'Saving…') : (zh ? '保存' : 'Save')}
          </button>
        </div>
      </div>
      {(!form.state.writable || conflict || status === 'failed') && <div role="alert" className="dio-notice dio-error">
        {!form.state.writable ? (zh ? '当前配置为只读' : 'These settings are read-only')
          : conflict ? (zh ? '其他窗口已更改配置。草稿已保留，请放弃修改后查看最新值' : 'Settings changed elsewhere. Your draft is preserved. Discard it to load the latest values')
          : (zh ? '保存失败，草稿已保留。请重试或检查配置是否可写' : 'Save failed. Your draft is intact. Retry or check write access')}
      </div>}
      {reset && <div className="dio-notice" role="alert">
        <span>{zh ? '移除所有分类中的自定义值并放弃当前草稿？保存后生效' : 'Remove overrides in all categories and discard this draft? Save to apply'}</span>
        <button type="button" className="dio-button" onClick={() => setReset(false)}>{zh ? '取消' : 'Cancel'}</button>
        <button type="button" className="dio-button" disabled={locked || conflict} onClick={() => {
          setDraft(resetAll(source)); setStatus('idle'); navigate('modified');
        }}>{zh ? '全部恢复' : 'Reset all'}</button>
      </div>}
      <div className="dio-layout">
        <nav aria-label={zh ? '配置分类' : 'Settings categories'}>
          {item('common', groups[0]!.title[lang], ...counts('common'))}
          {item('modified', zh ? '已自定义' : 'Customized', modified.length, !!errors.size)}
          {groups.slice(1).map(group => <React.Fragment key={group.id}>
            {group.id === 'reading' && <div className="dio-category">{zh ? '文档处理' : 'Documents'}</div>}
            {group.id === 'performance' && <div className="dio-category">{zh ? '高级' : 'Advanced'}</div>}
            {item(group.id, group.title[lang], ...counts(group.id))}
          </React.Fragment>)}
          <button type="button" className="dio-reset" disabled={locked || conflict || !modified.length}
            onClick={() => { setReset(true); revealStart(); }}>{zh ? '全部恢复默认' : 'Reset all settings'}</button>
        </nav>
        <div className="dio-content">
          {filtered.length === 0 && <div className="dio-empty">
            {searching ? (zh ? '没有找到匹配的设置' : 'No matching settings') : (zh ? '当前使用默认设置' : 'All settings use their defaults')}
            <button className="dio-link" type="button" onClick={() => navigate('common')}>{zh ? '返回常用' : 'Back to general'}</button>
          </div>}
          {filtered.map(group => group.sections.map(section =>
            <section key={group.id + section.title.en}>
              <h4>{(searching || selected === 'modified') && <span>{group.title[lang]} · </span>}{section.title[lang]}</h4>
              <div className="dio-panel">
                {section.fields.map(({ key }) => <FieldRow key={key} field={source.settings.get(key)!} edit={draft?.edits.get(key)}
                  error={errors.get(key)} changed={dirty.has(key)} lang={lang} change={change} disabled={locked} searching={searching} />)}
              </div>
            </section>))}
          {!!filtered.length && <div className="dio-footnote">
            {zh ? '保存后用于新请求，正在执行的任务保持原设置' : 'New requests use saved settings. Running jobs keep their existing settings'}
          </div>}
        </div>
      </div>
    </div>;

    function counts(id: Filter): [number, boolean] {
      const entries = groups.find(group => group.id === id)!.sections.flatMap(section => section.fields);
      return [entries.filter(field => dirty.has(field.key)).length, entries.some(field => errors.has(field.key))];
    }
  }

  return function SettingsPage({ view, form }: PageProps) {
    const lang = ctx.locale.resolveText({ zh: 'zh', en: 'en' }) === 'zh' ? 'zh' : 'en';
    if (view === 'summary') return lang === 'zh' ? '文档读取、渲染与性能设置' : 'Document reading, rendering and performance';
    const schema = ctx.configForms.describe().getSnapshot().view?.namespaces.find(row => row.ns === ENTRY)?.schema;
    const current = form && readSnapshot(form.state, schema);
    if (!form || !current) return <div role="status">{lang === 'zh' ? '暂时无法获取配置，请检查插件是否正在运行' : 'Settings unavailable. Check that the plugin is running'}</div>;
    return <Editor form={form} current={current} lang={lang} />;
  };
}
