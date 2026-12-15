// Keep all rules local to the row slot. The plugin manager supplies the theme.
export const styles = `
.docio-settings {
  --muted: var(--dsw-alias-label-secondary);
  --soft: var(--dsw-alias-label-tertiary);
  --edge: var(--dsw-alias-border-l2);
  --hover: var(--dsw-alias-interactive-bg-hover);
  --accent: var(--dsw-alias-brand-primary);
  --ink: var(--dsw-alias-label-primary);
  container: docio / inline-size;
  font-size: 14px;
  line-height: 20px;
  min-width: 0;
  color: var(--ink);
}
.docio-settings * { box-sizing: border-box }
.docio-settings .dio-start { height: 1px; margin-bottom: -1px; scroll-margin-top: 12px }
.docio-settings :is(button, select, input) {
  font: inherit; color: inherit; border: 0; background: transparent; padding: 0; margin: 0;
}
.docio-settings :is(button, select) { cursor: pointer }
.docio-settings :is(button, select, input):disabled { cursor: default; opacity: .45 }
.docio-settings :is(button, select):focus-visible { outline: 2px solid var(--accent); outline-offset: 2px }
.docio-settings input { user-select: text; min-width: 0; width: 100%; outline: none }
.docio-settings svg { flex-shrink: 0 }
.docio-settings .dio-toolbar {
  position: sticky; top: 0; z-index: 2; background: var(--dsw-alias-bg-base);
  display: flex; align-items: center; justify-content: space-between; gap: 12px;
  margin-top: -12px; padding: 12px 0 16px; box-shadow: inset 0 -1px 0 var(--edge);
}
.docio-settings .dio-search, .docio-settings .dio-input {
  display: flex; align-items: center; gap: 8px; padding: 0 10px;
  height: 34px; border-radius: 9px; box-shadow: inset 0 0 0 1px var(--dsw-alias-border-l3);
  background: var(--dsw-alias-bg-base); color: var(--ink);
}
.docio-settings .dio-search { flex: 1; max-width: 340px; min-width: 0; height: 36px }
.docio-settings .dio-search svg, .docio-settings input::placeholder { color: var(--soft) }
.docio-settings .dio-search:focus-within, .docio-settings .dio-input:focus-within { box-shadow: inset 0 0 0 1.5px var(--accent) }
.docio-settings .dio-actions, .docio-settings .dio-notice { display: flex; align-items: center; gap: 10px }
.docio-settings .dio-actions span { color: var(--muted); font-size: 13px; white-space: nowrap }
.docio-settings .dio-button {
  height: 34px; line-height: 20px; padding: 0 15px; border-radius: 9px;
  font-weight: 500; background-color: var(--hover); white-space: nowrap;
}
@media (hover: hover) {
  .docio-settings .dio-button:hover:enabled { background-color: var(--dsw-alias-interactive-bg-active) }
  .docio-settings .dio-primary:hover:enabled { background-color: var(--dsw-alias-button-primary-hover) }
}
.docio-settings .dio-primary { color: var(--dsw-alias-label-primary-foreground); background-color: var(--dsw-alias-button-primary-fill); min-width: 74px }
.docio-settings .dio-notice { padding: 12px; margin: 14px 0 0; border-radius: 10px; background: var(--hover); flex-wrap: wrap }
.docio-settings .dio-notice span { flex: 1 1 218px }
.docio-settings .dio-layout { display: grid; grid-template-columns: 174px minmax(0, 1fr); gap: clamp(18px, 3cqw, 36px); margin-top: 20px }
.docio-settings nav { display: flex; flex-direction: column; gap: 4px; position: sticky; top: 80px; align-self: start; contain: layout style }
.docio-settings nav button {
  display: flex; gap: 10px; align-items: center; width: 100%; height: 36px; padding: 0 10px;
  text-align: start; border-radius: 9px; color: var(--muted); font-size: 14px; line-height: 20px;
  font-weight: 400; background-color: transparent; corner-shape: round;
}
@media (hover: hover) {
  .docio-settings nav button:hover:enabled { background-color: var(--hover); color: var(--ink) }
}
.docio-settings nav button[aria-current] { color: var(--ink); background-color: var(--dsw-alias-interactive-bg-active) }
.docio-settings nav button span { flex: 1; min-width: 0; overflow: hidden; white-space: nowrap; text-overflow: ellipsis }
.docio-settings nav small {
  font-size: 11px; line-height: 18px; padding: 0 5px; border-radius: 6px;
  background: var(--hover); font-variant-numeric: tabular-nums; min-width: 18px; text-align: center; flex-shrink: 0;
}
.docio-settings nav .dio-reset { margin-top: 12px; font-size: 13px }
.docio-settings .dio-category { margin: 14px 10px 4px; font-size: 12px; line-height: 18px; color: var(--soft) }
.docio-settings h4 { font-size: 15px; line-height: 22px; font-weight: 550; margin: 4px 0 10px }
.docio-settings h4 span { color: var(--muted); font-weight: 400 }
.docio-settings section + section { margin-top: 24px }
.docio-settings .dio-panel {
  border-radius: 14px; background: var(--dsw-alias-settings-card-fill, var(--dsw-alias-bg-layer-1));
  border: 1px solid var(--dsw-alias-settings-card-stroke, var(--edge)); padding: 0 18px;
}
.docio-settings .dio-row { display: flex; align-items: center; gap: 18px; justify-content: space-between; padding: 16px 0 }
.docio-settings .dio-row :is(input, select, button) { scroll-margin-top: 96px }
.docio-settings .dio-row + .dio-row { border-top: 1px solid var(--edge) }
.docio-settings .dio-copy { min-width: 0; overflow-wrap: anywhere }
.docio-settings .dio-label { display: flex; align-items: center; flex-wrap: wrap; gap: 4px 8px; font-weight: 500 }
.docio-settings .dio-label span { user-select: text }
.docio-settings .dio-label small { font-size: 11px; font-weight: 400; color: var(--accent) }
.docio-settings .dio-label code { font-size: 11px; font-weight: 400; font-family: var(--dsw-font-mono, monospace); color: var(--soft); user-select: text }
.docio-settings .dio-help, .docio-settings .dio-footnote {
  font-size: 13px; font-weight: 400; color: var(--muted); line-height: 1.55; margin-top: 4px; user-select: text;
}
.docio-settings .dio-footnote { margin: 14px 2px 0; color: var(--soft); font-size: 12px }
.docio-settings .dio-controls { flex: 0 0 auto; display: flex; align-items: flex-end; flex-direction: column; gap: 5px; max-width: 100% }
.docio-settings .dio-input { width: 158px; max-width: 100% }
.docio-settings .dio-string { width: 198px }
.docio-settings .dio-input:not(.dio-string) input { font-variant-numeric: tabular-nums; text-align: right }
.docio-settings .dio-input span, .docio-settings .dio-input select { color: var(--muted); font-size: 12px }
.docio-settings .dio-input select { border-left: 1px solid var(--edge); padding-left: 5px }
.docio-settings .dio-input option { background: var(--dsw-alias-bg-layer-1); color: var(--ink) }
.docio-settings .dio-input[data-invalid=true] { box-shadow: inset 0 0 0 1px var(--dsw-alias-state-error-primary) }
.docio-settings .dio-actions .dio-error, .docio-settings .dio-error, .docio-settings nav small[data-invalid=true] { color: var(--dsw-alias-state-error-primary) }
.docio-settings .dio-switch {
  height: 20px; width: 36px; padding: 2px; border-radius: 99px;
  background: var(--dsw-alias-border-l4); display: flex; justify-content: flex-start;
}
.docio-settings .dio-switch span { width: 16px; height: 16px; border-radius: 50%; background: var(--muted) }
.docio-settings .dio-switch[aria-checked=true] { background: var(--ink); justify-content: flex-end }
.docio-settings .dio-switch[aria-checked=true] span { background: var(--dsw-alias-label-primary-foreground) }
.docio-settings .dio-modes { display: flex; padding: 3px; border-radius: 10px; background: var(--hover) }
.docio-settings .dio-modes button { color: var(--muted); border-radius: 7px; min-width: 76px; height: 28px; line-height: 20px; padding: 0 9px; font-size: 13px; font-weight: 400 }
.docio-settings .dio-modes button[aria-pressed=true] {
  color: var(--ink); background: var(--dsw-alias-bg-layer-2);
  box-shadow: inset 0 0 0 1px var(--edge), 0 1px 3px #0001;
}
.docio-settings .dio-baseline { display: flex; align-items: center; gap: 10px; color: var(--soft); font-size: 12px; flex-wrap: wrap; max-width: 205px }
.docio-settings .dio-link { color: var(--accent); font-size: 12px }
.docio-settings .dio-link:hover { text-decoration: underline }
.docio-settings .dio-empty { color: var(--muted); text-align: center; padding: 44px 0 }
.docio-settings .dio-empty button { display: block; margin: 10px auto }
@media (max-height: 745px) { .docio-settings nav { position: static } }
@container docio (width < 740px) {
  .docio-settings .dio-layout { grid-template-columns: minmax(0,1fr); gap: 16px; margin-top: 12px }
  .docio-settings nav { position: static; flex-direction: row; flex-wrap: wrap; gap: 4px }
  .docio-settings nav button { width: auto; height: 32px; font-size: 13px; padding: 0 10px; gap: 5px }
  .docio-settings nav .dio-category, .docio-settings nav svg { display: none }
  .docio-settings nav .dio-reset { margin: 0 }
}
@container docio (width < 485px) {
  .docio-settings .dio-row :is(input, select, button) { scroll-margin-top: 130px }
  .docio-settings .dio-toolbar { flex-wrap: wrap; gap: 8px; padding-bottom: 10px }
  .docio-settings .dio-search { flex-basis: 100%; max-width: none }
  .docio-settings .dio-actions { width: 100%; justify-content: flex-end }
  .docio-settings .dio-actions span { margin-right: auto }
  .docio-settings .dio-panel { padding: 0 14px }
  .docio-settings .dio-row { flex-direction: column; align-items: stretch; gap: 10px; padding: 14px 0 }
  .docio-settings .dio-controls { align-items: flex-start }
  .docio-settings .dio-input { width: 100% }
}
`;
