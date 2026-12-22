import { Layers3 } from 'lucide-vue-next';
import { h, render } from 'vue';
import { workbookIcon } from './workbookIcon';

const STYLE_ID = 'qy-workbook-grid-style';
const STATUS_STYLE_ID = 'qy-workbook-grid-status-style';
const ZOOM_STYLE_ID = 'qy-workbook-grid-zoom-style';
const FULLSCREEN_PATH = 'M3 7.5V3h4.5M12.5 3H17v4.5M17 12.5V17h-4.5M7.5 17H3v-4.5';

// Kdocs uses a slim formula strip, a calm grid with green selection, and a
// compact sheet/status area. Keep the worksheet engine untouched and tune the
// chrome through its shared tokens and shadow roots.
const GRID_CSS = `
.xve-frame {
  --xve-sheet-bg: #ffffff;
  --xve-grid-line: #e7eaee;
  --xve-header-bg: #f6f7f9;
  --xve-header-fg: #6c7583;
  --xve-header-line: #e2e5ea;
  --xve-header-active-bg: #e7f5ee;
  --xve-header-full-bg: #daf2e5;
  --xve-selection-border: #0d9d67;
  --xve-selection: rgba(13, 157, 103, 0.1);
  --xve-accent: #0d9d67;
  --xve-primary: #0d9d67;
  --xve-foreground: #2a313d;
}

.xve-frame .xve-canvas-row,
.xve-frame .xve-grid-host,
.xve-frame .xg-root {
  background: #ffffff;
}

/* Formula bar */
.xve-frame .xve-formula-row {
  padding-right: var(--sheet-formula-space, 0);
  border-bottom: 1px solid #e8ebef;
  background: #ffffff;
}

.xve-frame .xve-formula-row .xfb {
  min-height: 36px;
  height: 36px;
  padding: 4px 10px 4px 12px;
  gap: 0;
  align-items: center;
  border: 0;
  background: #ffffff;
  color: #2a313d;
  font: 13px/20px var(--office-font);
}

.xve-frame .xfb-namebox {
  box-sizing: border-box;
  width: 92px;
  min-width: 92px;
  height: 28px;
  min-height: 28px;
  border: 1px solid #e2e6eb;
  border-radius: 4px;
  background: #ffffff;
}

.xve-frame .xfb-namebox:focus-within {
  border-color: #0d9d67;
  outline: 0;
  box-shadow: 0 0 0 2px rgba(13, 157, 103, 0.16);
}

.xve-frame .xfb-name {
  height: 26px;
  padding: 0 2px 0 8px;
  color: #2f3743;
  font-size: 13px;
  font-weight: 500;
  text-align: center;
}

.xve-frame .xfb-name-toggle {
  width: 20px;
  height: 26px;
  color: #8a93a0;
  border-radius: 3px;
}

.xve-frame .xfb-name-toggle:hover {
  background: #f1f3f5;
  color: #495464;
}

.xve-frame .xfb-name-toggle svg {
  width: 10px;
  height: 10px;
}

.xve-frame .xfb-actions {
  height: 28px;
  margin-left: 2px;
  padding: 0 4px;
  border-left: 0;
}

.xve-frame .xfb-btn {
  width: 24px;
  height: 24px;
  border-radius: 4px;
  color: #7e8794;
}

.xve-frame .xfb-btn:hover:not(:disabled) {
  background: #f0f2f4;
  color: #364150;
}

.xve-frame .xfb-fx i {
  color: #737c89;
  font: italic 15px/1 Cambria, "Times New Roman", serif;
}

.xve-frame .xfb-input {
  box-sizing: border-box;
  height: 28px;
  min-height: 28px;
  border: 1px solid #e2e6eb;
  border-radius: 4px;
  background: #ffffff;
}

.xve-frame .xfb-input:focus-within {
  border-color: #0d9d67;
  outline: 0;
  box-shadow: 0 0 0 2px rgba(13, 157, 103, 0.16);
}

.xve-frame .xfb-editing .xfb-input {
  border-color: #0d9d67;
  box-shadow: 0 0 0 2px rgba(13, 157, 103, 0.12);
}

.xve-frame .xfb:not(.xfb-expanded) .xfb-input .xg-field-input,
.xve-frame .xfb:not(.xfb-expanded) .xfb-input .xg-field-backdrop {
  padding: 3px 8px;
  line-height: 20px;
}

.xve-frame .xfb-expand {
  width: 26px;
  height: 26px;
  margin-left: 3px;
  color: #7f8996;
}

.xve-frame .xfb-expand:hover {
  background: #f0f2f4;
  color: #364150;
}

.xve-frame .xfb-expand svg {
  width: 12px;
  height: 12px;
}

.xve-frame .xve-formula-row .xfb-expanded {
  height: auto;
  min-height: 104px;
  align-items: flex-start;
  padding-top: 6px;
  padding-bottom: 6px;
}

.xve-frame .xfb-expanded .xfb-input {
  height: 90px;
  border-color: #0d9d67;
  box-shadow: 0 0 0 2px rgba(13, 157, 103, 0.12);
}

.xve-frame .xfb-expanded .xfb-namebox,
.xve-frame .xfb-expanded .xfb-actions,
.xve-frame .xfb-expanded .xfb-expand {
  align-self: flex-start;
}

/* Worksheet grid */
.xve-frame .xg-root {
  color: #222831;
  font-family: var(--office-font);
  letter-spacing: 0;
}

.xve-frame .xg-hbox {
  background: var(--xve-header-bg);
  color: var(--xve-header-fg);
}

.xve-frame .xg-hd {
  color: var(--xve-header-fg);
  border-color: var(--xve-header-line);
  font-size: 11px !important;
  font-weight: 500;
  letter-spacing: 0;
  user-select: none;
}

.xve-frame .xg-hd-sel {
  background: var(--xve-header-active-bg);
  color: #0b9361;
  font-weight: 600;
}

.xve-frame .xg-hd-full {
  background: var(--xve-header-full-bg);
  color: #08794f;
  font-weight: 600;
}

.xve-frame .xg-corner {
  background: var(--xve-header-bg);
  border-color: var(--xve-header-line);
}

.xve-frame .xg-corner::after {
  right: 3px;
  bottom: 3px;
  border-left-width: 8px;
  border-bottom-width: 8px;
  border-bottom-color: #c4cbd5;
}

.xve-frame .xg-gl {
  background: var(--xve-grid-line);
}

.xve-frame .xg-shade {
  background: var(--xve-selection);
}

.xve-frame .xg-outline {
  border-color: var(--xve-selection-border);
  box-shadow: 0 0 0 1px rgba(13, 157, 103, 0.08);
}

.xve-frame .xg-active {
  border-color: var(--xve-selection-border);
}

.xve-frame .xg-handle {
  background: var(--xve-selection-border);
  border: 1.5px solid #ffffff;
  box-shadow: 0 0 0 1px #0d9d67;
  border-radius: 1px;
}

.xve-frame .xg-editor-host.xg-editing {
  box-shadow:
    0 0 0 2px #0d9d67,
    0 3px 10px rgba(22, 42, 33, 0.16);
}

.xve-frame .xg-scroller {
  scrollbar-color: #c8ced7 transparent;
  scrollbar-width: thin;
}

.xve-frame .xg-scroller::-webkit-scrollbar {
  width: 11px;
  height: 11px;
}

.xve-frame .xg-scroller::-webkit-scrollbar-track {
  background: transparent;
}

.xve-frame .xg-scroller::-webkit-scrollbar-thumb {
  border: 3px solid #ffffff;
  border-radius: 8px;
  background: #c5ccd6;
}

.xve-frame .xg-scroller::-webkit-scrollbar-thumb:hover {
  background: #9ba5b3;
}

.xve-frame .xg-scroller::-webkit-scrollbar-corner {
  background: #f6f7f9;
}

/* Unified sheet and status footer, matching the Kdocs single-row layout. */
.xve-frame .xve-tabs-row.qy-sheet-footer {
  height: 43px;
  border-top: 1px solid #e3e7ec;
  background: linear-gradient(180deg, #ffffff 0%, #fafbfc 100%);
}

.qy-sheet-footer .xst {
  display: flex;
  align-items: center;
  gap: 4px;
  height: 43px;
  padding: 0 8px;
  border-top: 0;
  background: transparent;
  color: #596472;
  font-family: var(--office-font);
  overflow: hidden;
}

.qy-sheet-footer .xst-nav {
  display: flex;
  align-items: center;
  flex: none;
  height: 100%;
  gap: 1px;
  padding: 0;
  border-right: 0;
}

.qy-sheet-footer .xst-btn {
  position: relative;
  display: inline-grid;
  place-items: center;
  flex: none;
  width: 30px;
  height: 30px;
  border-radius: 6px;
  color: #7a8491;
  font-size: 0;
}

.qy-sheet-footer .xst-btn::before {
  content: "";
  position: absolute;
  inset: 0;
  margin: auto;
  display: block;
  width: 16px;
  height: 16px;
  background: currentColor;
  -webkit-mask: var(--qy-sheet-icon) center / contain no-repeat;
  mask: var(--qy-sheet-icon) center / contain no-repeat;
}

.qy-sheet-footer .xst-prev {
  --qy-sheet-icon: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 16 16'%3E%3Cpath d='M10 3.5 5.5 8 10 12.5' fill='none' stroke='black' stroke-width='1.6' stroke-linecap='round' stroke-linejoin='round'/%3E%3C/svg%3E");
}

.qy-sheet-footer .xst-next {
  --qy-sheet-icon: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 16 16'%3E%3Cpath d='M6 3.5 10.5 8 6 12.5' fill='none' stroke='black' stroke-width='1.6' stroke-linecap='round' stroke-linejoin='round'/%3E%3C/svg%3E");
}

.qy-sheet-footer .xst-add {
  --qy-sheet-icon: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 16 16'%3E%3Cpath d='M8 3.25v9.5M3.25 8h9.5' fill='none' stroke='black' stroke-width='1.6' stroke-linecap='round'/%3E%3C/svg%3E");
}

.qy-sheet-footer .xst-add {
  margin-left: 2px;
}

.qy-sheet-footer .xst-btn.qy-sheet-list::before {
  display: none;
}

.qy-sheet-footer .qy-sheet-list {
  color: #727d8b;
}

.qy-sheet-footer .qy-sheet-list-icon {
  display: contents;
}

.qy-sheet-footer .qy-sheet-list-icon svg {
  display: block;
  width: 18px;
  height: 18px;
  stroke: currentColor;
  stroke-width: 1.65;
}

.qy-sheet-footer .xst-btn:hover:not(:disabled) {
  background: #eef1f4;
  color: #394554;
}

.qy-sheet-footer .xst-btn:disabled {
  color: #c5cbd4;
}

.qy-sheet-footer .xst:not([data-qy-overflow="true"]) .xst-prev,
.qy-sheet-footer .xst:not([data-qy-overflow="true"]) .xst-next {
  display: none;
}

.qy-sheet-footer .xst-strip {
  flex: 0 1 auto;
  align-items: center;
  min-width: 0;
  gap: 3px;
  padding: 0;
  overflow-x: auto;
  scrollbar-width: none;
}

.qy-sheet-footer .xst-strip::-webkit-scrollbar {
  display: none;
}

.qy-sheet-footer .xst-tab {
  align-self: center;
  min-height: 0;
  height: 32px;
  min-width: 78px;
  max-width: 188px;
  padding: 0 16px;
  border: 1px solid transparent;
  border-radius: 6px;
  background: transparent;
  color: #5b6572;
  font: 500 13px/1 var(--office-font);
}

.qy-sheet-footer .xst-tab .xst-label {
  overflow: hidden;
  text-overflow: ellipsis;
}

.qy-sheet-footer .xst-tab:hover:not(.xst-active) {
  background: #f1f4f6;
  border-color: #e7eaee;
  color: #2f3946;
}

.qy-sheet-footer .xst-tab.xst-active {
  border-color: #dfe3e8;
  background: #ffffff;
  color: #00945b;
  font-weight: 600;
  box-shadow: 0 1px 2px rgba(15, 23, 42, 0.04);
}

.qy-sheet-footer .xst-tab::after {
  display: none;
}

.qy-sheet-footer .xst-rename {
  height: 26px;
  border-color: #0d9d67;
  border-radius: 4px;
  font-size: 13px;
}

.qy-sheet-footer .qy-sheet-spacer {
  flex: 1 1 auto;
  min-width: 8px;
  height: 1px;
}

.xve-frame .qy-sheet-footer .xve-status {
  flex: none;
  height: 43px;
  min-height: 43px;
  margin: 0;
  border-top: 0;
  background: transparent;
  color: #6f7987;
  --office-status-bar-height: 43px;
  --office-surface: transparent;
}

.xve-frame .qy-sheet-footer .xve-status-stats {
  max-width: 260px;
  margin: 0 4px 0 2px;
  overflow: hidden;
  color: #77818f;
  font-size: 12px;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.xve-frame .qy-sheet-footer .xve-status-stats:empty {
  display: none;
}

.xve-frame .qy-sheet-footer .xve-status office-ui-zoom-slider {
  --office-target-size: 26px;
  --office-control-height-xs: 30px;
  --office-zoom-slider-width: 0px;
  --office-zoom-slider-min-width: 0px;
  --office-zoom-value-width: 42px;
}

@media (min-width: 800px) {
  .xve-frame .qy-sheet-footer .xve-status {
    width: 480px;
    min-width: 480px;
  }

  .xve-frame .qy-sheet-footer .xve-status-stats:not(:empty) {
    max-width: 132px;
  }
}

.qy-sheet-list-popover {
  position: fixed;
  inset: auto;
  z-index: 80;
  display: none;
  width: 236px;
  max-width: calc(100vw - 16px);
  max-height: min(360px, 60vh);
  margin: 0;
  padding: 6px;
  overflow: auto;
  border: 1px solid #e0e4e9;
  border-radius: 10px;
  background: #ffffff;
  color: #2a313c;
  box-shadow: 0 10px 30px rgba(24, 38, 57, 0.16), 0 2px 7px rgba(24, 38, 57, 0.06);
  font: 13px/1.4 var(--office-font);
}

.qy-sheet-list-popover.is-open {
  display: block;
}

.qy-sheet-list-title {
  padding: 5px 8px 6px;
  color: #7a8492;
  font-size: 11px;
  font-weight: 600;
  letter-spacing: 0.04em;
}

.qy-sheet-list-item {
  display: flex;
  align-items: center;
  width: 100%;
  min-height: 34px;
  gap: 7px;
  padding: 5px 8px;
  border: 0;
  border-radius: 6px;
  background: transparent;
  color: #303945;
  cursor: pointer;
  font: 13px/20px var(--office-font);
  text-align: left;
}

.qy-sheet-list-item:hover,
.qy-sheet-list-item:focus-visible {
  background: #edf5f1;
  outline: 0;
}

.qy-sheet-list-item[aria-checked="true"] {
  background: #e7f5ee;
  color: #087f53;
  font-weight: 600;
}

.qy-sheet-list-check {
  display: inline-grid;
  place-items: center;
  flex: none;
  width: 16px;
  height: 16px;
  color: transparent;
}

.qy-sheet-list-item[aria-checked="true"] .qy-sheet-list-check {
  color: #0a9161;
}

.qy-sheet-list-check svg {
  width: 14px;
  height: 14px;
}

.qy-sheet-list-name {
  min-width: 0;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.qy-sheet-list-sep {
  height: 1px;
  margin: 5px 4px;
  background: #e7eaee;
}

@media (max-width: 700px) {
  .xve-frame .xve-formula-row .xfb {
    padding-right: var(--sheet-formula-space, 0);
  }

  .xve-frame .xfb-namebox {
    width: 76px;
    min-width: 76px;
  }
}

@media (max-width: 640px) {
  .qy-sheet-footer .xst {
    padding-inline: 5px;
  }
}

@media (pointer: coarse) {
  .xve-frame .xfb-btn,
  .xve-frame .xfb-name-toggle,
  .xve-frame .xfb-expand,
  .xve-frame .xst-btn {
    min-width: 36px;
    min-height: 36px;
  }

  .xve-frame .xfb-namebox,
  .xve-frame .xfb-input {
    height: 36px;
  }
}
`;

const STATUS_CSS = `
:host {
  display: inline-flex;
  align-items: center;
  height: 43px;
  min-height: 0;
  background: transparent;
  color: #6f7987;
  border: 0;
  font: 12px/1 var(--office-font);
}
:host([data-controlled]) {
  display: inline-flex;
  flex: none;
}
:host([data-controlled]) .bar {
  display: flex;
  align-items: center;
  gap: 2px;
  width: 100%;
  height: 43px;
  min-height: 0;
  padding: 0 4px 0 2px;
  color: #6f7987;
}
.items {
  flex: 0 1 auto;
  min-width: 0;
  overflow: hidden;
}
.item {
  color: #7a8492;
  font-size: 12px;
  line-height: 30px;
}
.item[data-item="mode"] {
  display: none;
}
.item + .item::before {
  display: none;
}
.item[data-item="readonly"] {
  padding: 0 7px;
  color: #9a5a16;
}
.spacer {
  flex: 1 1 auto;
  min-width: 0;
}
.toggles {
  display: flex;
  align-items: center;
}
.bar button.toggle {
  min-width: 28px;
  min-height: 30px;
  padding: 0 6px;
  border-radius: 5px;
  color: #7b8490;
}
.bar button.toggle:hover {
  background: #e9edf0;
  color: #33404f;
}
.group.views {
  display: flex;
  align-items: center;
  gap: 0;
  height: 43px;
  border-radius: 0;
  background: transparent;
}
.group.views button {
  width: 28px;
  height: 30px;
  min-width: 28px;
  min-height: 30px;
  padding: 0;
  border-radius: 5px;
  color: #7d8794;
}
.group.views button:hover {
  background: #e9edf0;
  color: #33404f;
}
.group.views button[aria-pressed="true"] {
  background: #e7f5ee;
  color: #0a9161;
}
.group.views svg {
  width: 16px;
  height: 16px;
  stroke-width: 1.5;
}
.sep {
  display: inline-block;
  flex: none;
  width: 1px;
  height: 16px;
  margin: 0 3px;
  background: #e1e5ea;
  opacity: 1;
}
.sep[hidden] {
  display: none;
}
@media (max-width: 640px) {
  .group.views {
    display: none !important;
  }
}
`;

const ZOOM_CSS = `
:host {
  display: inline-flex;
  align-items: center;
  height: 43px;
  gap: 0;
  color: #6d7785;
  font: 12px/1 var(--office-font);
}
button {
  display: inline-grid;
  place-items: center;
  width: 26px;
  min-width: 26px;
  height: 30px;
  min-height: 30px;
  padding: 0;
  border: 0;
  border-radius: 5px;
  color: #7d8794;
  font-size: 16px;
}
button:first-of-type {
  order: 0;
}
button:nth-of-type(2) {
  order: 3;
}
button:hover:not(:disabled) {
  background: #e9edf0;
  color: #33404f;
}
button:focus-visible,
input:focus-visible,
output:focus-visible {
  outline: 2px solid rgba(13, 157, 103, 0.55);
  outline-offset: 1px;
}
input {
  display: none;
}
output {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  order: 2;
  box-sizing: border-box;
  min-width: 42px;
  height: 30px;
  padding: 0 4px;
  border-radius: 5px;
  color: #4e5968;
  cursor: pointer;
  font-size: 12px;
  font-weight: 500;
  text-align: center;
  font-variant-numeric: tabular-nums;
}
output:hover {
  background: #edf0f3;
  color: #303a47;
}
button.fit {
  order: 4;
}
button.fit > svg {
  display: none;
}
button.fit > img {
  width: 16px;
  height: 16px;
}
svg {
  width: 16px;
  height: 16px;
}
`;

interface GridEditorHost extends HTMLElement {
  core?: {
    workbook?: { sheets?: Array<{ name?: string; state?: string }> };
    activeSheet?: number;
    commands?: { run(id: string, arg?: unknown): unknown };
  };
  setActiveSheet?(index: number): void;
  focusGrid?(): void;
}

const activeInstallers = new WeakMap<ShadowRoot, () => void>();

function appendStyle(shadow: ShadowRoot, id: string, css: string) {
  let style = shadow.querySelector<HTMLStyleElement>(`#${id}`);
  if (!style) {
    style = document.createElement('style');
    style.id = id;
  }
  if (style.textContent !== css) style.textContent = css;
  if (shadow.lastElementChild !== style) shadow.append(style);
  return style;
}

function syncZoomRange(slider: HTMLElement) {
  const input = slider.shadowRoot?.querySelector<HTMLInputElement>('input[type="range"]');
  if (!input) return;
  const min = Number(input.min || 10);
  const max = Number(input.max || 400);
  const value = Number(input.value || 100);
  const ratio = max > min ? Math.min(1, Math.max(0, (value - min) / (max - min))) : 0;
  input.style.setProperty('--qy-zoom-range', `${(ratio * 100).toFixed(1)}%`);
}

function setNavDisabled(button: HTMLButtonElement, disabled: boolean) {
  if (button.disabled !== disabled) button.disabled = disabled;
  button.dataset.qyGridNav = disabled ? 'disabled' : 'enabled';
}

export function installWorkbookGrid(root: ShadowRoot): () => void {
  activeInstallers.get(root)?.();

  const host = root.host as GridEditorHost;
  const doc = host.ownerDocument;
  const win = doc.defaultView;
  const style = appendStyle(root, STYLE_ID, GRID_CSS);
  const themedStatus = new Set<ShadowRoot>();
  const themedZoom = new Set<ShadowRoot>();
  const zoomBindings = new WeakSet<ShadowRoot>();
  const zoomCleanups: Array<() => void> = [];
  const lifecycle = new AbortController();
  let scheduled = false;
  let disposed = false;
  let footerRow: HTMLElement | undefined;
  let footerSpacer: HTMLDivElement | undefined;
  let sheetListButton: HTMLButtonElement | undefined;
  let sheetListIcon: HTMLElement | undefined;
  let sheetPopover: HTMLElement | undefined;
  let sheetPopoverCleanup: (() => void) | undefined;
  let addPlacement: { button: HTMLButtonElement; nav: HTMLElement } | undefined;
  let statusPlacement: {
    status: HTMLElement;
    parent: HTMLElement;
    nextSibling: ChildNode | null;
  } | undefined;

  const fullscreenTarget = () => host.closest('.office-shell') ? doc.documentElement : host;

  const syncFullscreenButtons = () => {
    const active = doc.fullscreenElement === fullscreenTarget();
    const label = active ? '退出全屏' : '全屏显示';
    for (const slider of root.querySelectorAll<HTMLElement>('office-ui-zoom-slider')) {
      const button = slider.shadowRoot?.querySelector<HTMLButtonElement>('button.fit');
      if (!button) continue;
      if (button.title !== label) button.title = label;
      if (button.getAttribute('aria-label') !== label) button.setAttribute('aria-label', label);
    }
  };

  const toggleFullscreen = async () => {
    const target = fullscreenTarget();
    try {
      if (doc.fullscreenElement === target) await doc.exitFullscreen();
      else if (typeof target.requestFullscreen === 'function') await target.requestFullscreen();
    } catch {
      // Browsers may reject fullscreen when the embedding page disallows it.
    }
    syncFullscreenButtons();
  };

  const closeSheetList = (restoreFocus = false) => {
    if (!sheetPopover) return;
    const popup = sheetPopover;
    sheetPopover = undefined;
    sheetPopoverCleanup?.();
    sheetPopoverCleanup = undefined;
    popup.remove();
    if (sheetListButton) {
      sheetListButton.setAttribute('aria-expanded', 'false');
      if (restoreFocus) sheetListButton.focus({ preventScroll: true });
    }
  };

  const showSheetList = (button: HTMLButtonElement) => {
    if (sheetPopover) {
      closeSheetList(true);
      return;
    }
    const sheets = host.core?.workbook?.sheets ?? [];
    if (!sheets.length) return;
    const activeIndex = host.core?.activeSheet ?? 0;
    const popup = doc.createElement('div');
    popup.className = 'qy-sheet-list-popover is-open';
    popup.setAttribute('role', 'menu');
    popup.setAttribute('aria-label', '工作表列表');

    const title = doc.createElement('div');
    title.className = 'qy-sheet-list-title';
    title.textContent = '工作表';
    popup.append(title);

    const checkMarkup =
      '<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="m3.5 8.3 2.8 2.8 6.2-6.2"/></svg>';
    const addMarkup =
      '<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" aria-hidden="true"><path d="M8 3.2v9.6M3.2 8h9.6"/></svg>';

    for (let index = 0; index < sheets.length; index++) {
      const sheet = sheets[index];
      if (!sheet || (sheet.state && sheet.state !== 'visible')) continue;
      const item = doc.createElement('button');
      item.type = 'button';
      item.className = 'qy-sheet-list-item';
      item.setAttribute('role', 'menuitemradio');
      item.setAttribute('aria-checked', String(index === activeIndex));

      const check = doc.createElement('span');
      check.className = 'qy-sheet-list-check';
      check.innerHTML = checkMarkup;
      const name = doc.createElement('span');
      name.className = 'qy-sheet-list-name';
      name.textContent = sheet.name || `工作表${index + 1}`;
      item.append(check, name);
      item.addEventListener('click', () => {
        closeSheetList(false);
        if (index !== host.core?.activeSheet) {
          if (host.setActiveSheet) host.setActiveSheet(index);
          else {
            root
              .querySelector<HTMLButtonElement>(`.xst-tab[data-sheet="${index}"]`)
              ?.click();
          }
        }
        requestAnimationFrame(() => host.focusGrid?.());
      });
      popup.append(item);
    }

    const add = root.querySelector<HTMLButtonElement>('.xst-add');
    if (add && !add.disabled) {
      const separator = doc.createElement('div');
      separator.className = 'qy-sheet-list-sep';
      separator.setAttribute('role', 'separator');
      const insert = doc.createElement('button');
      insert.type = 'button';
      insert.className = 'qy-sheet-list-item';
      insert.setAttribute('role', 'menuitem');
      const icon = doc.createElement('span');
      icon.className = 'qy-sheet-list-check';
      icon.style.color = '#667180';
      icon.innerHTML = addMarkup;
      const label = doc.createElement('span');
      label.className = 'qy-sheet-list-name';
      label.textContent = '新建工作表';
      insert.append(icon, label);
      insert.addEventListener('click', () => {
        closeSheetList(false);
        add.click();
        requestAnimationFrame(() => host.focusGrid?.());
      });
      popup.append(separator, insert);
    }

    sheetPopover = popup;
    button.setAttribute('aria-expanded', 'true');
    root.append(popup);
    const rect = button.getBoundingClientRect();
    if (win) {
      const left = Math.max(8, Math.min(rect.left, win.innerWidth - popup.offsetWidth - 8));
      const bottom = Math.max(8, win.innerHeight - rect.top + 6);
      popup.style.left = `${left}px`;
      popup.style.bottom = `${bottom}px`;
    }

    const events = new AbortController();
    sheetPopoverCleanup = () => events.abort();
    doc.addEventListener(
      'pointerdown',
      event => {
        const path = event.composedPath();
        if (path.includes(popup) || path.includes(button)) return;
        closeSheetList(false);
      },
      { capture: true, signal: events.signal }
    );
    doc.addEventListener(
      'keydown',
      event => {
        if (event.key === 'Escape') {
          event.preventDefault();
          event.stopPropagation();
          closeSheetList(true);
        }
      },
      { capture: true, signal: events.signal }
    );
    win?.addEventListener('resize', () => closeSheetList(false), { signal: events.signal });
    popup.addEventListener('keydown', event => {
      if (!['ArrowDown', 'ArrowUp', 'Home', 'End'].includes(event.key)) return;
      const items = Array.from(popup.querySelectorAll<HTMLButtonElement>('button'));
      if (!items.length) return;
      event.preventDefault();
      const at = items.indexOf(root.activeElement as HTMLButtonElement);
      const next =
        event.key === 'Home'
          ? 0
          : event.key === 'End'
            ? items.length - 1
            : at < 0
              ? 0
              : (at + (event.key === 'ArrowDown' ? 1 : -1) + items.length) % items.length;
      items[next]?.focus({ preventScroll: true });
    });
    const initial = popup.querySelector<HTMLButtonElement>('.qy-sheet-list-item[aria-checked="true"]');
    requestAnimationFrame(() => initial?.focus({ preventScroll: true }));
  };

  const onSheetListClick = () => {
    if (sheetListButton) showSheetList(sheetListButton);
  };

  const arrangeFooter = () => {
    const row = root.querySelector<HTMLElement>('.xve-tabs-row');
    const tabs = row?.querySelector<HTMLElement>('.xst');
    if (!row || !tabs) return;
    footerRow ??= row;
    row.classList.add('qy-sheet-footer');

    const nav = tabs.querySelector<HTMLElement>('.xst-nav');
    const strip = tabs.querySelector<HTMLElement>('.xst-strip');
    const add = root.querySelector<HTMLButtonElement>('.xst-add');
    if (nav && !sheetListButton) {
      sheetListButton = doc.createElement('button');
      sheetListButton.type = 'button';
      sheetListButton.className = 'xst-btn qy-sheet-list';
      sheetListButton.title = '工作表列表';
      sheetListButton.setAttribute('aria-label', '工作表列表');
      sheetListButton.setAttribute('aria-haspopup', 'menu');
      sheetListButton.setAttribute('aria-expanded', 'false');
      sheetListIcon = doc.createElement('span');
      sheetListIcon.className = 'qy-sheet-list-icon';
      render(h(Layers3, { size: 18, strokeWidth: 1.65 }), sheetListIcon);
      sheetListButton.append(sheetListIcon);
      sheetListButton.addEventListener('click', onSheetListClick);
    }
    if (nav && sheetListButton && sheetListButton.parentElement !== nav) {
      nav.prepend(sheetListButton);
    }
    if (add && strip && add.parentElement !== tabs) {
      addPlacement ??= { button: add, nav: nav ?? add.parentElement as HTMLElement };
      strip.after(add);
    }
    if (!footerSpacer) {
      footerSpacer = doc.createElement('div');
      footerSpacer.className = 'qy-sheet-spacer';
      footerSpacer.setAttribute('aria-hidden', 'true');
    }
    const status = root.querySelector<HTMLElement>('.xve-status');
    if (status && status.parentElement !== tabs) {
      if (!statusPlacement && status.parentElement) {
        statusPlacement = {
          status,
          parent: status.parentElement,
          nextSibling: status.nextSibling
        };
      }
      tabs.append(status);
    }
    if (footerSpacer) {
      if (status) {
        if (footerSpacer.parentElement !== tabs || footerSpacer.nextElementSibling !== status) {
          tabs.insertBefore(footerSpacer, status);
        }
      } else if (footerSpacer.parentElement !== tabs) {
        tabs.append(footerSpacer);
      }
    }
  };

  const sync = () => {
    scheduled = false;
    if (disposed) return;
    // Keep this layer after the engine chrome even when the host installs it
    // before appending workbookChrome.css.
    if (root.lastElementChild !== style) root.append(style);

    arrangeFooter();

    const formula = root.querySelector<HTMLElement>('.xfb');
    const expand = root.querySelector<HTMLButtonElement>('.xfb-expand');
    if (formula && expand) {
      const expanded = formula.classList.contains('xfb-expanded');
      const label = expanded ? '收起编辑栏' : '展开编辑栏';
      expand.setAttribute('aria-expanded', String(expanded));
      expand.setAttribute('aria-label', label);
      if (expand.title !== label) expand.title = label;
    }

    const tabs = root.querySelector<HTMLElement>('.xst');
    const strip = root.querySelector<HTMLElement>('.xst-strip');
    const previous = root.querySelector<HTMLButtonElement>('.xst-prev');
    const next = root.querySelector<HTMLButtonElement>('.xst-next');
    if (tabs && strip && previous && next) {
      const hasOverflow = strip.scrollWidth > strip.clientWidth + 1;
      tabs.dataset.qyOverflow = hasOverflow ? 'true' : 'false';
      const firstTab = strip.querySelector<HTMLElement>('.xst-tab');
      const startOffset = firstTab?.offsetLeft ?? 0;
      const atStart = strip.scrollLeft <= startOffset + 1;
      const atEnd = strip.scrollLeft + strip.clientWidth >= strip.scrollWidth - 1;
      setNavDisabled(previous, !hasOverflow || atStart);
      setNavDisabled(next, !hasOverflow || atEnd);
    }

    for (const status of root.querySelectorAll<HTMLElement>('.xve-status')) {
      if (status.shadowRoot && !themedStatus.has(status.shadowRoot)) {
        appendStyle(status.shadowRoot, STATUS_STYLE_ID, STATUS_CSS);
        themedStatus.add(status.shadowRoot);
      }
    }

    for (const slider of root.querySelectorAll<HTMLElement>('office-ui-zoom-slider')) {
      const shadow = slider.shadowRoot;
      if (shadow && !themedZoom.has(shadow)) {
        appendStyle(shadow, ZOOM_STYLE_ID, ZOOM_CSS);
        themedZoom.add(shadow);
      }
      syncZoomRange(slider);
      if (!shadow) continue;
      if (slider.getAttribute('fit') !== '全屏显示') slider.setAttribute('fit', '全屏显示');
      const fit = shadow.querySelector<HTMLButtonElement>('button.fit');
      if (fit) {
        const path = fit.querySelector<SVGPathElement>('path');
        if (path && path.getAttribute('d') !== FULLSCREEN_PATH) path.setAttribute('d', FULLSCREEN_PATH);
        if (!fit.querySelector('img[data-qy-fullscreen]')) {
          const source = workbookIcon('$full');
          if (source) {
            const image = doc.createElement('img');
            image.src = source;
            image.alt = '';
            image.width = image.height = 16;
            image.dataset.qyFullscreen = 'true';
            image.className = 'sheet-icon';
            fit.prepend(image);
          }
        }
      }
      if (!zoomBindings.has(shadow)) {
        zoomBindings.add(shadow);
        const events = new AbortController();
        const output = shadow.querySelector<HTMLOutputElement>('output');
        if (output) {
          output.setAttribute('role', 'button');
          output.tabIndex = 0;
          output.title = '显示比例';
          output.setAttribute('aria-label', '显示比例设置');
          const openZoom = () => {
            host.core?.commands?.run('view.zoom');
          };
          output.addEventListener('click', openZoom, { signal: events.signal });
          output.addEventListener(
            'keydown',
            event => {
              if (event.key !== 'Enter' && event.key !== ' ') return;
              event.preventDefault();
              openZoom();
            },
            { signal: events.signal }
          );
        }
        zoomCleanups.push(() => events.abort());
      }
    }
    syncFullscreenButtons();
  };

  const scheduleSync = () => {
    if (scheduled || disposed) return;
    scheduled = true;
    requestAnimationFrame(sync);
  };

  const observer = new MutationObserver(scheduleSync);
  observer.observe(root, {
    childList: true,
    subtree: true,
    attributes: true,
    attributeFilter: ['class', 'hidden', 'style', 'aria-selected', 'disabled', 'value']
  });

  const onScroll = (event: Event) => {
    const target = event.target;
    if (target instanceof Element && target.matches('.xst-strip')) scheduleSync();
  };
  const onInput = (event: Event) => {
    const target = event.target;
    if (target instanceof HTMLInputElement && target.type === 'range') scheduleSync();
  };
  const onResize = () => scheduleSync();
  const onFullscreen = () => syncFullscreenButtons();
  const onOfficeCommand = (event: Event) => {
    const command = (event as CustomEvent<{ command?: string }>).detail?.command;
    if (command !== 'zoom-fit') return;
    if (
      !event
        .composedPath()
        .some(node => node instanceof HTMLElement && node.matches('office-ui-zoom-slider'))
    )
      return;
    event.preventDefault();
    event.stopPropagation();
    void toggleFullscreen();
  };
  const onSheetChange = () => closeSheetList(false);

  root.addEventListener('scroll', onScroll, true);
  root.addEventListener('input', onInput, true);
  root.addEventListener('office-command', onOfficeCommand, true);
  doc.addEventListener('fullscreenchange', onFullscreen);
  host.addEventListener('sheet-change', onSheetChange, { signal: lifecycle.signal });
  win?.addEventListener('resize', onResize, { passive: true });

  const cleanup = () => {
    if (disposed) return;
    disposed = true;
    observer.disconnect();
    lifecycle.abort();
    root.removeEventListener('scroll', onScroll, true);
    root.removeEventListener('input', onInput, true);
    root.removeEventListener('office-command', onOfficeCommand, true);
    doc.removeEventListener('fullscreenchange', onFullscreen);
    win?.removeEventListener('resize', onResize);
    closeSheetList(false);
    if (sheetListButton) {
      sheetListButton.removeEventListener('click', onSheetListClick);
      sheetListButton.remove();
      sheetListButton = undefined;
    }
    if (sheetListIcon) {
      render(null, sheetListIcon);
      sheetListIcon = undefined;
    }
    if (addPlacement) {
      const { button, nav } = addPlacement;
      if (button.parentElement !== nav) nav.append(button);
      addPlacement = undefined;
    }
    if (statusPlacement) {
      const { status, parent, nextSibling } = statusPlacement;
      if (nextSibling?.parentNode === parent) parent.insertBefore(status, nextSibling);
      else parent.append(status);
      statusPlacement = undefined;
    }
    footerSpacer?.remove();
    footerSpacer = undefined;
    footerRow?.classList.remove('qy-sheet-footer');
    footerRow = undefined;
    for (const button of root.querySelectorAll<HTMLButtonElement>('.xst-prev,.xst-next')) {
      if (button.dataset.qyGridNav) {
        button.disabled = false;
        delete button.dataset.qyGridNav;
      }
    }
    root.querySelector<HTMLElement>('.xst')?.removeAttribute('data-qy-overflow');
    for (const undo of zoomCleanups) undo();
    zoomCleanups.length = 0;
    for (const shadow of themedStatus) shadow.querySelector(`#${STATUS_STYLE_ID}`)?.remove();
    for (const shadow of themedZoom) shadow.querySelector(`#${ZOOM_STYLE_ID}`)?.remove();
    style.remove();
    activeInstallers.delete(root);
  };

  activeInstallers.set(root, cleanup);
  sync();
  return cleanup;
}
