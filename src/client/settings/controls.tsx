import type { FieldKey, Locale } from './catalog.js';
import { check, defaultUnit, present, type Edit, type Setting } from './model.js';

interface Props {
  field: Setting;
  edit?: Edit;
  error?: string;
  changed: boolean;
  lang: Locale;
  disabled: boolean;
  searching: boolean;
  change(key: FieldKey, value?: Edit): void;
}

export function createFieldRow(React: typeof import('react')) {
  return function FieldRow({ field, edit, error, changed, lang, disabled, searching, change }: Props) {
    const { key, value, base, units, overridden } = field;
    const zh = lang === 'zh';
    const label = field.label[lang];
    const id = React.useId();
    const [scale, setScale] = React.useState<number>();
    const resetting = edit && 'reset' in edit;
    const input = edit && 'text' in edit ? edit : undefined;
    const unit = units.find(option => option.factor === (input?.factor ?? scale)) ?? defaultUnit(field);
    const text = input?.text ?? present(resetting ? base : value, unit);
    const update = (text: string) => change(key, { text, factor: unit.factor });
    const identity = { id, 'aria-labelledby': id + '-label', 'aria-describedby': id + '-description', disabled };
    const resetLabel = changed ? (zh ? '撤销修改' : 'Undo change') : (zh ? '恢复默认' : 'Reset');
    const changedText = resetting ? (zh ? '待恢复' : 'Reset pending') : (zh ? '未保存' : 'Unsaved');
    const fallbackUnit = unit.factor > 1 && typeof base === 'number' && base % unit.factor !== 0 ? units.at(-1)! : unit;
    const baseline = present(base, fallbackUnit) + (fallbackUnit.name ? ' ' + fallbackUnit.name : '');

    function control() {
      if (key === 'recoveryMode') {
        return <div className="dio-modes" role="group" aria-labelledby={id + '-label'} aria-describedby={id + '-description'}>
          {(['strict', 'heuristic'] as const).map(mode => <button type="button" key={mode} disabled={disabled}
            aria-pressed={text === mode} onClick={() => update(mode)}>
            {mode === 'strict' ? (zh ? '严谨' : 'Strict') : (zh ? '启发式' : 'Heuristic')}
          </button>)}
        </div>;
      }
      if (typeof value === 'boolean') {
        return <button {...identity} type="button" className="dio-switch" role="switch"
          aria-checked={text === 'true'} onClick={() => update(String(text !== 'true'))}><span /></button>;
      }
      const numeric = typeof value === 'number';
      return <div className={numeric ? 'dio-input' : 'dio-input dio-string'} data-invalid={!!error}>
        <input {...identity} type="text" spellCheck={false} autoComplete="off" value={text}
          inputMode={numeric ? (unit.factor > 1 ? 'decimal' : 'numeric') : 'text'}
          aria-invalid={!!error} onChange={event => update(event.currentTarget.value)} />
        {units.length > 1
          ? <select value={unit.factor} aria-label={label + (zh ? '单位' : ' unit')}
              disabled={disabled || !!error} onChange={event => {
                const to = units.find(item => item.factor === Number(event.currentTarget.value))!;
                setScale(to.factor);
                if (input) {
                  const parsed = check(field, input, lang);
                  if (parsed.value !== undefined) change(key, { text: present(parsed.value, to), factor: to.factor });
                }
              }}>
              {units.map(item => <option key={item.name} value={item.factor}>{item.name}</option>)}
            </select>
          : unit.name && <span>{unit.name}</span>}
      </div>;
    }

    return <div className="dio-row" data-setting={key} data-dirty={changed}>
      <div className="dio-copy">
        <div className="dio-label">
          <span id={id + '-label'} title={key}>{label}</span>
          {changed && <small>{changedText}</small>}
          {searching && <code>{key}</code>}
        </div>
        <div id={id + '-description'} className="dio-help">
          {zh ? field.help : field.english}
          {error && <div role="alert" className="dio-error">{error}</div>}
        </div>
      </div>
      <div className="dio-controls">
        {control()}
        {(overridden || changed) && <div className="dio-baseline">
          {typeof value === 'number' && <span>{zh ? '默认 ' : 'Default '}{baseline}</span>}
          <button className="dio-link" type="button" disabled={disabled} aria-label={resetLabel + ' · ' + label}
            onClick={() => change(key, changed ? undefined : { reset: true })}>{resetLabel}</button>
        </div>}
      </div>
    </div>;
  };
}
