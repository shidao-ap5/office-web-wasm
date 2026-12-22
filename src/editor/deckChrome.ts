const STATUS_STYLE_ID = 'qy-deck-status-style';

const STATUS_CSS = `
:host {
  display: block;
  height: 32px;
  background: #f8f9fb;
  color: #68717e;
  border-top: 1px solid #e5e8ec;
  font: 12px/1.3 var(--office-font, -apple-system, BlinkMacSystemFont, "PingFang SC", "Microsoft YaHei", sans-serif);
}
:host([data-controlled]) {
  display: block;
}
:host([data-controlled]) .bar {
  box-sizing: border-box;
  height: 32px;
  min-height: 32px;
  padding: 0 10px;
  gap: 3px;
  color: #68717e;
}
.item[data-item="counter"] { display: none; }
slot:not([name]) { order: -1; display: flex; align-items: center; }
.items {
  min-width: 0;
  gap: 0;
}
.item {
  overflow: hidden;
  color: #6b7481;
  font-size: 12px;
  line-height: 32px;
  text-overflow: ellipsis;
  white-space: nowrap;
}
.item + .item::before {
  width: 1px;
  height: 12px;
  margin: 0 8px;
  background: #e2e6eb;
  opacity: 1;
  vertical-align: middle;
}
.item[data-item="save"] {
  color: #89919c;
}
.spacer {
  flex: 1 1 auto;
}
.toggles,
.group {
  align-items: center;
  gap: 2px;
  background: transparent;
  border-radius: 0;
}
.bar button {
  box-sizing: border-box;
  display: inline-grid;
  place-items: center;
  width: 28px;
  min-width: 28px;
  height: 28px;
  min-height: 28px;
  padding: 0;
  border: 0;
  border-radius: 6px;
  background: transparent;
  color: #6d7785;
  font: inherit;
}
.bar button:hover {
  background: #f1f3f5;
  color: #2f3743;
}
.bar button[aria-pressed="true"] {
  background: #fff1e6;
  color: #c3510a;
}
.bar button:focus-visible {
  outline: 2px solid rgba(216, 95, 15, 0.42);
  outline-offset: 1px;
}
.bar svg {
  width: 15px;
  height: 15px;
  stroke-width: 1.55;
}
.bar button.toggle {
  display: inline-flex;
  justify-content: center;
  align-items: center;
  width: auto !important;
  min-width: 30px !important;
  padding: 0 7px !important;
  gap: 4px;
}
.toggle .label {
  color: inherit;
  font-size: 12px;
  white-space: nowrap;
}
.sep {
  flex: none;
  width: 1px;
  height: 16px;
  margin: 0 4px;
  background: #e3e6ea;
  opacity: 1;
}
.sep[hidden] {
  display: none;
}
.group.views {
  gap: 1px;
}
.group.views button {
  width: 28px;
  min-width: 28px;
}
.group.views button[aria-pressed="true"] {
  background: #fff1e6;
  color: #c3510a;
}
.group.zoom {
  gap: 0;
  margin-left: 2px;
}
.group.zoom .zoom-step {
  width: 26px;
  min-width: 26px;
  color: #737d8b;
  font-size: 16px;
}
.group.zoom .zoom-fit {
  width: auto;
  min-width: 46px;
  padding: 0 6px;
  color: #46505e;
  font-size: 12px;
  font-weight: 400;
  font-variant-numeric: tabular-nums;
}
.group.zoom .zoom-fit:hover {
  background: #f1f3f5;
}
@media (max-width: 900px) {
  .item.narrow-hide {
    display: none !important;
  }
}
@media (max-width: 620px) {
  :host([data-controlled]) .bar {
    padding-inline: 7px;
  }
  .toggle .label,
  .item[data-item="save"] {
    display: none !important;
  }
}
`;

export function installDeckChrome(editor: HTMLElement | null | undefined): void {
  if (!editor) return;
  const statusBar = editor.querySelector<HTMLElement>('pptx-ui-status-bar');
  const shadow = statusBar?.shadowRoot;
  if (!shadow) return;
  let style = shadow.querySelector<HTMLStyleElement>(`#${STATUS_STYLE_ID}`);
  if (!style) {
    style = document.createElement('style');
    style.id = STATUS_STYLE_ID;
    shadow.append(style);
  }
  if (style.textContent !== STATUS_CSS) style.textContent = STATUS_CSS;
}
