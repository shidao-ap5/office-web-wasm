import { enhanceWorkbookChartPicker, type WorkbookChartHost } from './workbookCharts';
import { enhancePageSetupDialogs } from './workbookPageSetup';

const STYLE_ATTRIBUTE = 'data-qy-workbook-dialogs';
const FONT_STACK =
  '-apple-system, BlinkMacSystemFont, "Segoe UI", "PingFang SC", "Hiragino Sans GB", "Microsoft YaHei", sans-serif';

const TOKENS = `
  --qy-accent: #009a66;
  --qy-accent-hover: #00865a;
  --qy-accent-soft: #eaf7f2;
  --qy-accent-border: #b9dfd0;
  --qy-ink: #252b36;
  --qy-ink-soft: #5f6875;
  --qy-ink-muted: #818a96;
  --qy-line: #e2e6eb;
  --qy-line-soft: #edf0f3;
  --qy-field-line: #d7dce3;
  --qy-danger: #d92d20;
  --qy-overlay: rgba(16, 24, 40, 0.4);
  --office-font: ${FONT_STACK};
  --office-accent: var(--qy-accent);
  --office-accent-foreground: #ffffff;
  --office-surface: #ffffff;
  --office-background: #ffffff;
  --office-foreground: var(--qy-ink);
  --office-muted-foreground: var(--qy-ink-muted);
  --office-border: var(--qy-line);
  --office-line: var(--qy-line);
  --office-field-border: var(--qy-field-line);
  --office-control-border: var(--qy-field-line);
  --office-field-background: #ffffff;
  --office-field-foreground: var(--qy-ink);
  --office-selected: #eef6f2;
  --office-overlay: var(--qy-overlay);
  --office-ring: rgba(0, 154, 102, 0.2);
  --office-danger: var(--qy-danger);
  --office-danger-foreground: #ffffff;
  --office-radius: 6px;
  --office-radius-sm: 5px;
  --office-radius-md: 6px;
  --office-radius-lg: 12px;
  --office-field-radius: 6px;
  --office-field-height: 32px;
  --office-control-height: 32px;
  --office-control-height-lg: 32px;
  --office-control-height-md: 32px;
  --office-target-size: 34px;
  --office-icon-size: 16px;
  --office-icon-size-sm: 14px;
  --office-icon-size-md: 18px;
  --office-icon-size-ml: 20px;
  --office-font-size: 13px;
  --office-font-size-sm: 13px;
  --office-font-size-xs: 12px;
  --office-font-size-2xs: 11px;
  --office-font-size-lg: 16px;
  --office-line-height: 1.5;
  --office-line-height-tight: 1.4;
  --office-popover: #ffffff;
  --office-popover-foreground: var(--qy-ink);
  --office-shadow: 0 8px 24px rgba(15, 23, 42, 0.13);
  --office-shadow-lg: 0 18px 48px rgba(15, 23, 42, 0.2);
`;

const ROOT_CSS = `
:host {
  ${TOKENS}
  color-scheme: light;
}

/* Modal host sizing and light-DOM dialog content. */
.xve-cmd-dialog {
  --office-dialog-width: min(520px, calc(100vw - 32px));
  --office-dialog-max-width: calc(100vw - 32px);
  --office-dialog-max-height: calc(100dvh - 32px);
}
.xve-cmd-dialog-wide {
  --office-dialog-width: min(660px, calc(100vw - 32px));
}
.xve-cmd-dialog[data-dialog="confirm"] {
  --office-dialog-width: min(440px, calc(100vw - 32px));
}
.xve-cmd-dialog .xve-dialog-body {
  display: flex;
  flex-direction: column;
  gap: 12px;
  min-width: min(380px, calc(100vw - 96px));
  color: var(--qy-ink);
  font: 400 13px/1.55 ${FONT_STACK};
}
.xve-cmd-dialog-wide .xve-dialog-body {
  min-width: min(560px, calc(100vw - 96px));
}
.xve-cmd-dialog[data-dialog="confirm"] .xve-dialog-body {
  gap: 4px;
  min-width: min(350px, calc(100vw - 96px));
}
.xve-cmd-dialog .xve-dialog-body :is(input, select, textarea, button) {
  font-family: inherit;
}

.xve-dialog-body .xve-message {
  margin: 0;
  color: #4f5966;
  font-size: 13px;
  line-height: 1.65;
  white-space: pre-wrap;
  overflow-wrap: anywhere;
}
.xve-dialog-body .xve-note {
  margin: 0;
  color: var(--qy-ink-muted);
  font-size: 12px;
  line-height: 1.55;
}
.xve-dialog-body .xve-field-label {
  color: var(--qy-ink-soft);
  font-size: 13px;
  line-height: 1.4;
}
.xve-dialog-body .xve-field {
  display: grid;
  grid-template-columns: minmax(104px, auto) minmax(0, 1fr);
  align-items: center;
  gap: 12px;
  min-width: 0;
}
.xve-dialog-body .xve-input {
  box-sizing: border-box;
  width: 100%;
  min-width: 0;
  height: 32px;
  min-height: 32px;
  padding: 0 10px;
  border: 1px solid var(--qy-field-line);
  border-radius: 6px;
  background: #ffffff;
  color: var(--qy-ink);
  font: 400 13px/1.4 ${FONT_STACK};
  transition: border-color 0.14s ease, box-shadow 0.14s ease, background-color 0.14s ease;
}
textarea.xve-input {
  height: auto;
  min-height: 78px;
  padding: 7px 10px;
  line-height: 1.55;
  resize: vertical;
}
.xve-dialog-body select.xve-input {
  padding-right: 30px;
  appearance: none;
  background-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='12' height='12' viewBox='0 0 12 12'%3E%3Cpath d='m3 4.5 3 3 3-3' fill='none' stroke='%236b7480' stroke-width='1.4' stroke-linecap='round' stroke-linejoin='round'/%3E%3C/svg%3E");
  background-repeat: no-repeat;
  background-position: right 10px center;
}
.xve-dialog-body .xve-input:hover:not(:disabled) {
  border-color: #bcc5cf;
}
.xve-dialog-body .xve-input:focus,
.xve-dialog-body .xve-input:focus-visible {
  border-color: var(--qy-accent);
  outline: none;
  box-shadow: 0 0 0 3px rgba(0, 154, 102, 0.14);
}
.xve-dialog-body .xve-input[aria-invalid="true"] {
  border-color: #e14c43;
  background: #fffafa;
  box-shadow: 0 0 0 3px rgba(217, 45, 32, 0.1);
}
.xve-dialog-body .xve-input:disabled {
  color: #9aa2ad;
  background: #f5f6f8;
  cursor: not-allowed;
}
.xve-dialog-body .xve-input-number {
  width: 120px;
}
.xve-dialog-body input[type="checkbox"],
.xve-dialog-body input[type="radio"] {
  width: 15px;
  height: 15px;
  margin: 0;
  accent-color: var(--qy-accent);
  cursor: pointer;
}
.xve-dialog-body .xve-check {
  display: inline-flex;
  align-items: center;
  gap: 8px;
  min-height: 24px;
  color: #3c4652;
  cursor: pointer;
}
.xve-dialog-body .xve-fieldset {
  display: flex;
  flex-direction: column;
  gap: 7px;
  min-width: 0;
  margin: 0;
  padding: 9px 12px 11px;
  border: 1px solid var(--qy-line);
  border-radius: 8px;
  background: #fcfdfd;
}
.xve-dialog-body .xve-fieldset legend {
  padding: 0 5px;
  color: #4f5966;
  font-size: 12.5px;
  font-weight: 600;
}
.xve-dialog-body .xve-row {
  display: flex;
  align-items: flex-start;
  flex-wrap: wrap;
  gap: 12px;
}
.xve-dialog-body .xve-row > * {
  flex: 1 1 160px;
  min-width: 0;
}
.xve-dialog-body .xve-font-row {
  display: grid;
  grid-template-columns: minmax(0, 5fr) minmax(0, 3fr) minmax(0, 2fr);
  gap: 10px;
}
.xve-dialog-body .xve-font-row > .xve-field {
  grid-template-columns: minmax(0, 1fr);
  gap: 5px;
}
.xve-dialog-body .xve-font-row :is(.xve-input, select) {
  width: 100%;
}

.xve-dialog-body .xve-tablist {
  display: flex;
  gap: 4px;
  overflow-x: auto;
  padding: 0 2px 2px;
  border-bottom: 1px solid #e8ebef;
  scrollbar-width: none;
}
.xve-dialog-body .xve-tablist::-webkit-scrollbar {
  display: none;
}
.xve-dialog-body .xve-tab {
  position: relative;
  flex: none;
  height: 32px;
  padding: 0 12px;
  border: 0;
  border-radius: 6px 6px 0 0;
  background: transparent;
  color: #606a76;
  font: 400 13px/1.4 ${FONT_STACK};
  cursor: pointer;
  transition: color 0.14s ease, background-color 0.14s ease;
}
.xve-dialog-body .xve-tab:hover {
  background: #f4f6f7;
  color: #303a46;
}
.xve-dialog-body .xve-tab[aria-selected="true"] {
  color: #007a50;
  font-weight: 600;
}
.xve-dialog-body .xve-tab[aria-selected="true"]::after {
  position: absolute;
  right: 8px;
  bottom: -3px;
  left: 8px;
  height: 2px;
  border-radius: 2px;
  background: var(--qy-accent);
  content: "";
}
.xve-dialog-body .xve-tab:focus-visible {
  outline: none;
  box-shadow: 0 0 0 3px rgba(0, 154, 102, 0.14);
}
.xve-dialog-body .xve-tabpanel {
  display: flex;
  flex-direction: column;
  gap: 12px;
  padding-top: 12px;
}
.xve-dialog-body .xve-tabpanel[hidden] {
  display: none;
}

.xve-dialog-body .xve-listbox {
  box-sizing: border-box;
  min-height: 140px;
  max-height: 230px;
  padding: 4px;
  overflow: auto;
  border: 1px solid var(--qy-field-line);
  border-radius: 7px;
  background: #ffffff;
  scrollbar-width: thin;
  scrollbar-color: #cfd5dc transparent;
  overscroll-behavior: contain;
}
.xve-dialog-body .xve-listbox:focus-visible {
  border-color: var(--qy-accent);
  outline: none;
  box-shadow: 0 0 0 3px rgba(0, 154, 102, 0.14);
}
.xve-dialog-body .xve-option {
  padding: 6px 9px;
  overflow: hidden;
  border-radius: 5px;
  color: #36404c;
  text-overflow: ellipsis;
  white-space: nowrap;
  cursor: pointer;
}
.xve-dialog-body .xve-option:hover {
  background: #f3f6f5;
}
.xve-dialog-body .xve-option[aria-selected="true"] {
  background: var(--qy-accent-soft);
  color: #00734c;
  font-weight: 500;
}

.xve-dialog-body .xve-sample,
.xve-dialog-body .xve-preview {
  border: 1px solid var(--qy-line);
  border-radius: 8px;
  background: #ffffff;
  box-shadow: inset 0 1px 2px rgba(15, 23, 42, 0.03);
}
.xve-dialog-body .xve-tiles {
  grid-template-columns: repeat(auto-fill, minmax(90px, 1fr));
  gap: 8px;
}
.xve-dialog-body .xve-tile {
  padding: 8px;
  border: 1px solid var(--qy-line);
  border-radius: 8px;
  background: #ffffff;
  color: #374151;
  cursor: pointer;
  transition: border-color 0.14s ease, background-color 0.14s ease, box-shadow 0.14s ease;
}
.xve-dialog-body .xve-tile:hover {
  border-color: var(--qy-accent-border);
  background: #f8fcfa;
}
.xve-dialog-body .xve-tile[aria-pressed="true"] {
  border-color: var(--qy-accent);
  background: var(--qy-accent-soft);
  color: #006c48;
  box-shadow: inset 0 0 0 1px var(--qy-accent);
}
.xve-dialog-body .xve-tile:focus-visible {
  outline: none;
  box-shadow: 0 0 0 3px rgba(0, 154, 102, 0.16);
}
.xve-dialog-body .xve-symbols {
  grid-template-columns: repeat(16, 30px);
  gap: 3px;
  max-height: 250px;
  padding: 2px;
}
.xve-dialog-body .xve-symbols button {
  width: 30px;
  height: 30px;
  border: 1px solid transparent;
  border-radius: 5px;
  background: transparent;
  color: var(--qy-ink);
  cursor: pointer;
}
.xve-dialog-body .xve-symbols button:hover,
.xve-dialog-body .xve-symbols button:focus-visible {
  border-color: var(--qy-accent-border);
  outline: none;
  background: var(--qy-accent-soft);
}
.xve-dialog-body .xve-results {
  border: 1px solid var(--qy-line);
  border-radius: 7px;
}
.xve-dialog-body .xve-results th,
.xve-dialog-body .xve-results td {
  padding: 6px 8px;
  border-bottom-color: var(--qy-line-soft);
}
.xve-dialog-body .xve-results th {
  background: #f8f9fb;
  color: #5e6875;
  font-weight: 500;
}
.xve-dialog-body .xve-results tr[aria-selected="true"] td {
  background: var(--qy-accent-soft);
  color: #006e49;
}
.xve-dialog-body .xve-mention-list {
  padding: 4px;
  border-color: var(--qy-field-line);
  border-radius: 7px;
  background: #ffffff;
  box-shadow: 0 7px 22px rgba(15, 23, 42, 0.1);
}
.xve-dialog-body .xve-mention-option {
  padding: 5px 8px;
  border-radius: 5px;
}
.xve-dialog-body .xve-mention-option[aria-selected="true"],
.xve-dialog-body .xve-mention-option:hover {
  background: var(--qy-accent-soft);
  color: #006e49;
}
.xve-dialog-body .xve-visually-hidden {
  position: absolute;
  width: 1px;
  height: 1px;
  overflow: hidden;
  clip: rect(0 0 0 0);
  white-space: nowrap;
}

.xve-dialog-footer {
  display: flex;
  flex-wrap: wrap;
  justify-content: flex-end;
  gap: 10px;
}
.xve-dialog-body .xve-btn {
  box-sizing: border-box;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  min-width: 74px;
  height: 32px;
  min-height: 32px;
  padding: 0 16px;
  border: 1px solid var(--qy-field-line);
  border-radius: 6px;
  background: #ffffff;
  color: #303a46;
  font: 500 13px/1.2 ${FONT_STACK};
  cursor: pointer;
  transition: border-color 0.14s ease, background-color 0.14s ease, box-shadow 0.14s ease, color 0.14s ease;
}
.xve-dialog-footer .xve-btn {
  box-sizing: border-box;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  min-width: 74px;
  height: 32px;
  min-height: 32px;
  padding: 0 16px;
  border: 1px solid var(--qy-field-line);
  border-radius: 6px;
  background: #ffffff;
  color: #303a46;
  font: 500 13px/1.2 ${FONT_STACK};
  cursor: pointer;
  transition: border-color 0.14s ease, background-color 0.14s ease, box-shadow 0.14s ease, color 0.14s ease;
}
.xve-dialog-footer .xve-btn:hover:not(:disabled),
.xve-dialog-body .xve-btn:hover:not(:disabled) {
  border-color: #c6ced8;
  background: #f5f7f8;
}
.xve-dialog-footer .xve-btn:active:not(:disabled),
.xve-dialog-body .xve-btn:active:not(:disabled) {
  background: #edf0f3;
}
.xve-dialog-footer .xve-btn:focus-visible,
.xve-dialog-body .xve-btn:focus-visible {
  outline: none;
  box-shadow: 0 0 0 3px rgba(0, 154, 102, 0.16);
}
.xve-dialog-footer .xve-btn-primary,
.xve-dialog-body .xve-btn-primary {
  border-color: var(--qy-accent);
  background: var(--qy-accent);
  color: #ffffff;
}
.xve-dialog-footer .xve-btn-primary:hover:not(:disabled),
.xve-dialog-body .xve-btn-primary:hover:not(:disabled) {
  border-color: var(--qy-accent-hover);
  background: var(--qy-accent-hover);
  color: #ffffff;
  filter: none;
}
.xve-dialog-footer .xve-btn-primary:active:not(:disabled),
.xve-dialog-body .xve-btn-primary:active:not(:disabled) {
  background: #00764f;
}
.xve-dialog-footer .xve-btn-danger,
.xve-dialog-body .xve-btn-danger {
  border-color: var(--qy-danger);
  background: var(--qy-danger);
  color: #ffffff;
}
.xve-dialog-footer .xve-btn:disabled,
.xve-dialog-body .xve-btn:disabled {
  opacity: 0.45;
  cursor: not-allowed;
}

/* Icon picker and other shared dialog bodies rendered in light DOM. */
.xve-cmd-dialog .office-icon-picker .icon-filters {
  gap: 10px;
  margin-bottom: 12px;
}
.xve-cmd-dialog .office-icon-picker input[type="search"] {
  min-height: 32px;
  padding: 0 10px;
  border: 1px solid var(--qy-field-line);
  border-radius: 6px;
  background: #ffffff;
  color: var(--qy-ink);
  font: 400 13px/1.4 ${FONT_STACK};
}
.xve-cmd-dialog .office-icon-picker input[type="search"]:focus-visible {
  border-color: var(--qy-accent);
  outline: none;
  box-shadow: 0 0 0 3px rgba(0, 154, 102, 0.14);
}
.xve-cmd-dialog .office-icon-picker input[type="color"] {
  width: 34px;
  height: 32px;
  padding: 2px;
  border: 1px solid var(--qy-field-line);
  border-radius: 6px;
  background: #ffffff;
  cursor: pointer;
}
.xve-cmd-dialog .office-icon-picker .icon-grid {
  grid-template-columns: repeat(auto-fill, minmax(48px, 1fr));
  gap: 6px;
}
.xve-cmd-dialog .office-icon-picker .icon-grid button {
  min-height: 46px;
  border: 1px solid var(--qy-line);
  border-radius: 7px;
  background: #ffffff;
  color: #344054;
  cursor: pointer;
  transition: border-color 0.14s ease, background-color 0.14s ease, box-shadow 0.14s ease;
}
.xve-cmd-dialog .office-icon-picker .icon-grid button:hover {
  border-color: var(--qy-accent-border);
  background: #f5fbf8;
}
.xve-cmd-dialog .office-icon-picker .icon-grid button[aria-pressed="true"] {
  border-color: var(--qy-accent);
  background: var(--qy-accent-soft);
  outline: none;
  box-shadow: inset 0 0 0 1px var(--qy-accent);
}

/* Shortcut help and other in-editor shell dialogs. */
.xve-frame .xve-dialog {
  position: fixed;
  z-index: 1100;
  top: 50%;
  left: 50%;
  box-sizing: border-box;
  display: grid;
  width: min(620px, calc(100vw - 32px));
  max-height: min(720px, calc(100dvh - 40px));
  gap: 12px;
  margin: 0;
  padding: 20px 22px;
  overflow: auto;
  border: 1px solid var(--qy-line);
  border-radius: 12px;
  background: #ffffff;
  color: var(--qy-ink);
  box-shadow: 0 20px 56px rgba(15, 23, 42, 0.24), 0 0 0 100vmax var(--qy-overlay);
  font: 400 13px/1.55 ${FONT_STACK};
  transform: translate(-50%, -50%);
  animation: qy-shell-dialog-in 0.16s cubic-bezier(0.2, 0.8, 0.2, 1);
}
.xve-frame .xve-dialog h2 {
  margin: 0;
  color: var(--qy-ink);
  font-size: 16px;
  font-weight: 600;
  line-height: 1.4;
}
.xve-frame .xve-dialog p {
  margin: 0;
  color: var(--qy-ink-muted);
  font-size: 12.5px;
}
.xve-frame .xve-dialog table {
  width: 100%;
  border-collapse: collapse;
}
.xve-frame .xve-dialog th,
.xve-frame .xve-dialog td {
  padding: 7px 10px;
  border-bottom: 1px solid var(--qy-line-soft);
  text-align: left;
}
.xve-frame .xve-dialog th {
  position: sticky;
  top: 0;
  background: #f8f9fb;
  color: #566170;
  font-weight: 600;
}
.xve-frame .xve-dialog tr:last-child td {
  border-bottom: 0;
}
.xve-frame .xve-dialog :is(kbd, code) {
  display: inline-block;
  padding: 1px 6px;
  border: 1px solid #dfe3e8;
  border-bottom-color: #cbd2da;
  border-radius: 4px;
  background: #f7f8fa;
  color: #3c4652;
  font: 500 12px/1.55 ui-monospace, SFMono-Regular, Menlo, Consolas, monospace;
}
.xve-frame .xve-dialog-actions {
  display: flex;
  justify-content: flex-end;
  gap: 10px;
  margin-top: 2px;
}
.xve-frame .xve-dialog-actions button {
  box-sizing: border-box;
  min-width: 74px;
  min-height: 32px;
  padding: 0 16px;
  border: 1px solid var(--qy-field-line);
  border-radius: 6px;
  background: #ffffff;
  color: #303a46;
  font: 500 13px/1.2 ${FONT_STACK};
  cursor: pointer;
}
.xve-frame .xve-dialog-actions button:hover {
  background: #f5f7f8;
}
.xve-frame .xve-dialog-actions button:focus-visible {
  outline: none;
  box-shadow: 0 0 0 3px rgba(0, 154, 102, 0.16);
}
.xve-frame .xve-dialog-actions .xve-dialog-primary {
  border-color: var(--qy-accent);
  background: var(--qy-accent);
  color: #ffffff;
}
.xve-frame .xve-dialog-actions .xve-dialog-primary:hover {
  border-color: var(--qy-accent-hover);
  background: var(--qy-accent-hover);
}

/* Ribbon popovers are nested menus and pickers rather than the ribbon itself. */
.ribbon-popover[class]:not([hidden]) {
  box-sizing: border-box;
  padding: 6px;
  max-width: calc(100vw - 16px);
  border: 1px solid var(--qy-line);
  border-radius: 10px;
  background: #ffffff;
  color: var(--qy-ink);
  box-shadow: 0 12px 34px rgba(15, 23, 42, 0.17), 0 2px 6px rgba(15, 23, 42, 0.06);
  font: 400 13px/1.45 ${FONT_STACK};
}
.ribbon-popover[popover] {
  inset: auto;
  margin: 0;
  overflow: visible;
}
.ribbon-popover.ribbon-menu-list[class],
.ribbon-popover.ribbon-list[class] {
  display: flex;
  min-width: 198px;
  max-height: min(480px, calc(100dvh - 40px));
  flex-direction: column;
  gap: 2px;
  padding: 6px;
  overflow-x: hidden;
  overflow-y: auto;
  overscroll-behavior: contain;
  scrollbar-width: thin;
  scrollbar-color: #cfd5dc transparent;
}
.ribbon-popover.ribbon-list[class] {
  min-width: 150px;
}
.ribbon-popover[class] :is([role="menuitem"], [role="menuitemcheckbox"], [role="option"]) {
  box-sizing: border-box;
  display: flex;
  align-items: center;
  gap: 9px;
  width: 100%;
  min-height: 32px;
  padding: 0 10px;
  border: 0;
  border-radius: 6px;
  background: transparent;
  color: #2d3744;
  font: inherit;
  line-height: 1.35;
  text-align: left;
  white-space: nowrap;
  cursor: pointer;
  transition: background-color 0.12s ease, color 0.12s ease;
}
.ribbon-popover.ribbon-list[class] [role="option"] {
  font-family: inherit;
}
.ribbon-popover[class] [role^="menuitem"]:hover:not(:disabled),
.ribbon-popover[class] [role^="menuitem"]:focus-visible,
.ribbon-popover[class] [role="option"]:hover,
.ribbon-popover[class] [role="option"]:focus-visible {
  outline: none;
  background: #eff6f3;
  color: #123d2d;
}
.ribbon-popover[class] [role^="menuitem"]:disabled {
  opacity: 0.42;
  cursor: default;
}
.ribbon-popover[class] [role="menuitemcheckbox"][aria-checked="true"],
.ribbon-popover[class] [aria-checked="true"],
.ribbon-popover[class] [role="option"][aria-selected="true"] {
  background: #e8f5ef;
  color: #00774e;
  font-weight: 500;
}
.ribbon-popover[class] .ribbon-menu-icon {
  display: inline-flex;
  width: 18px;
  flex: none;
  justify-content: center;
}
.ribbon-popover[class] .ribbon-menu-shortcut {
  margin-left: auto;
  padding-left: 24px;
  color: #8a929d;
  font-size: 12px;
  font-weight: 400;
}
.ribbon-popover[class] [role="separator"] {
  height: 1px;
  margin: 5px 6px;
  background: var(--qy-line-soft);
}
.ribbon-popover.ribbon-gallery-menu[class] {
  gap: 8px;
  padding: 8px;
  border-radius: 10px;
}
.ribbon-popover[class] .ribbon-gallery-heading {
  padding: 5px 4px 3px;
  color: #727b87;
  font-size: 12px;
  font-weight: 500;
}
.ribbon-popover[class] .ribbon-gallery-menu button {
  padding: 6px;
  border: 1px solid transparent;
  border-radius: 7px;
  background: transparent;
  color: var(--qy-ink);
  cursor: pointer;
}
.ribbon-popover[class] .ribbon-gallery-menu button:hover,
.ribbon-popover[class] .ribbon-gallery-menu button:focus-visible {
  border-color: var(--qy-accent-border);
  outline: none;
  background: #f4faf7;
}
.ribbon-popover.ribbon-overflow-panel[class] {
  padding: 8px;
}
.ribbon-popover[class] .ribbon-overflow-panel .ribbon-group {
  gap: 6px;
  padding: 6px;
  border: 0;
}
.ribbon-popover[class] .ribbon-overflow-panel .ribbon-group[data-label="Styles"] {
  min-height: 0;
}
.ribbon-popover[class] .ribbon-overflow-panel .ribbon-group[data-label="Styles"] button.ribbon-large {
  min-width: 84px;
  height: 72px;
  padding: 7px 4px 5px;
  border-radius: 8px;
  font-size: 12px;
  transition: border-color 0.14s ease, background-color 0.14s ease;
}
.ribbon-popover[class] .ribbon-overflow-panel .ribbon-group[data-label="Styles"] button.ribbon-large:hover {
  border-color: var(--qy-accent-border);
  background: #f2faf6;
}
.ribbon-popover[class] .ribbon-overflow-panel button[aria-pressed="true"],
.ribbon-popover[class] .ribbon-overflow-panel button[aria-expanded="true"] {
  border-color: var(--qy-accent-border);
  background: var(--qy-accent-soft);
  color: #00744c;
}
.ribbon-popover.color-grid[class] {
  padding: 6px;
}

/* Error layer: visible above modal dialogs, with consistent alert treatment. */
.xve-frame .xve-toasts,
:host .xve-toasts {
  position: fixed;
  z-index: 1200;
  right: 16px;
  bottom: 18px;
  display: flex;
  width: auto;
  max-width: min(430px, calc(100vw - 24px));
  flex-direction: column;
  align-items: flex-end;
  gap: 8px;
  pointer-events: none;
}
.xve-frame .xve-toasts.qy-with-dialog,
:host .xve-toasts.qy-with-dialog {
  top: 16px;
  right: auto;
  bottom: auto;
  left: 50%;
  align-items: center;
  transform: translateX(-50%);
}
.xve-frame .xve-toasts.qy-with-dialog .xve-toast,
:host .xve-toasts.qy-with-dialog .xve-toast {
  width: auto;
}
.xve-frame .xve-toasts .xve-toast,
:host .xve-toasts .xve-toast {
  box-sizing: border-box;
  display: flex;
  align-items: flex-start;
  gap: 9px;
  width: 100%;
  max-width: 430px;
  padding: 11px 10px 11px 12px;
  border: 1px solid #dce5df;
  border-left: 0;
  border-radius: 9px;
  background: #ffffff;
  color: #2f3b36;
  box-shadow: 0 10px 30px rgba(15, 23, 42, 0.16), 0 2px 6px rgba(15, 23, 42, 0.06);
  font: 400 13px/1.55 ${FONT_STACK};
  pointer-events: auto;
  animation: qy-toast-in 0.18s cubic-bezier(0.2, 0.8, 0.2, 1);
}
:is(.xve-frame .xve-toasts, :host .xve-toasts) .xve-toast::before {
  display: grid;
  width: 18px;
  height: 18px;
  flex: none;
  place-items: center;
  margin-top: 1px;
  border-radius: 50%;
  background: #e6f5ee;
  color: #00845a;
  content: "i";
  font: 700 11px/1 ui-sans-serif, system-ui, sans-serif;
}
:is(.xve-frame .xve-toasts, :host .xve-toasts) .xve-toast[data-kind="warning"] {
  border-color: #f0d9a8;
  background: #fffbf1;
  color: #67470a;
}
:is(.xve-frame .xve-toasts, :host .xve-toasts) .xve-toast[data-kind="warning"]::before {
  background: #f6d786;
  color: #6d4700;
  content: "!";
}
:is(.xve-frame .xve-toasts, :host .xve-toasts) .xve-toast[data-kind="error"] {
  border-color: #f1c5c1;
  background: #fff6f5;
  color: #9c241c;
}
:is(.xve-frame .xve-toasts, :host .xve-toasts) .xve-toast[data-kind="error"]::before {
  background: #f9d7d4;
  color: #c62d23;
  content: "!";
}
:is(.xve-frame .xve-toasts, :host .xve-toasts) .xve-toast-text {
  min-width: 0;
  flex: 1;
  overflow-wrap: anywhere;
}
:is(.xve-frame .xve-toasts, :host .xve-toasts) .xve-toast .xve-icon-button {
  display: inline-grid;
  width: 24px;
  height: 24px;
  flex: none;
  place-items: center;
  margin: -1px -1px 0 0;
  padding: 0;
  border: 0;
  border-radius: 6px;
  background: transparent;
  color: currentColor;
  opacity: 0.58;
  cursor: pointer;
  font-size: 0;
  transition: background-color 0.12s ease, opacity 0.12s ease;
}
:is(.xve-frame .xve-toasts, :host .xve-toasts) .xve-toast .xve-icon-button::after {
  content: "×";
  font: 400 18px/22px ui-sans-serif, system-ui, sans-serif;
}
:is(.xve-frame .xve-toasts, :host .xve-toasts) .xve-toast .xve-icon-button:hover {
  background: rgba(15, 23, 42, 0.07);
  opacity: 1;
}
:is(.xve-frame .xve-toasts, :host .xve-toasts) .xve-toast .xve-icon-button:focus-visible {
  outline: none;
  box-shadow: 0 0 0 2px currentColor;
  opacity: 1;
}

.xve-cmd-dialog[data-dialog] .range-error,
.xve-cmd-dialog[data-dialog] [role="alert"]:not(.xve-toast) {
  display: flex;
  grid-column: 1 / -1;
  align-items: flex-start;
  gap: 8px;
  padding: 9px 11px;
  border: 1px solid #f1c5c1;
  border-radius: 7px;
  background: #fff5f3;
  color: #a62a21;
  box-shadow: inset 3px 0 0 #df453b;
  font-size: 12.5px;
  line-height: 1.55;
  white-space: normal;
  overflow-wrap: anywhere;
}
.xve-cmd-dialog[data-dialog] .range-error::before,
.xve-cmd-dialog[data-dialog] [role="alert"]:not(.xve-toast)::before {
  display: grid;
  width: 16px;
  height: 16px;
  flex: none;
  place-items: center;
  margin-top: 1px;
  border-radius: 50%;
  background: #f6cfcb;
  color: #bc2d24;
  content: "!";
  font: 700 11px/1 ui-sans-serif, system-ui, sans-serif;
}

@keyframes qy-shell-dialog-in {
  from {
    opacity: 0;
    transform: translate(-50%, calc(-50% + 6px)) scale(0.985);
  }
  to {
    opacity: 1;
    transform: translate(-50%, -50%) scale(1);
  }
}
@keyframes qy-toast-in {
  from {
    opacity: 0;
    transform: translateY(7px);
  }
  to {
    opacity: 1;
    transform: translateY(0);
  }
}

/* Page Setup: keep the native controls and save logic, fix layout and labels. */
.xve-cmd-dialog[data-dialog="page-setup"] {
  --office-dialog-width: min(720px, calc(100vw - 28px));
}
.xve-cmd-dialog[data-dialog="page-setup"] .xve-dialog-body {
  box-sizing: border-box;
  min-width: min(660px, calc(100vw - 76px));
  max-height: min(72vh, 620px);
  padding-right: 4px;
  overflow-y: auto;
  scrollbar-width: thin;
  scrollbar-color: #cfd5dc transparent;
}
.xve-cmd-dialog[data-dialog="page-setup"] .xve-tabpanel {
  display: grid;
  grid-template-columns: repeat(2, minmax(0, 1fr));
  align-items: start;
  gap: 12px 14px;
  padding-top: 10px;
}
.xve-cmd-dialog[data-dialog="page-setup"] .xve-tabpanel > :is(
    .xve-note,
    .xve-field:has(textarea),
    .xve-fieldset.qy-margin-grid,
    .qy-page-hint,
    .qy-page-presets,
    .qy-page-error
  ) {
  grid-column: 1 / -1;
}
.xve-cmd-dialog[data-dialog="page-setup"] .qy-page-error {
  display: flex;
  align-items: flex-start;
  gap: 8px;
  margin: 0;
  padding: 8px 11px;
  border: 1px solid #f1c5c1;
  border-radius: 7px;
  background: #fff5f3;
  color: #a62a21;
  box-shadow: inset 3px 0 0 #df453b;
  font-size: 12.5px;
  line-height: 1.55;
}
.xve-cmd-dialog[data-dialog="page-setup"] .qy-page-error[hidden] {
  display: none !important;
}
.xve-cmd-dialog[data-dialog="page-setup"] .qy-page-error::before {
  display: grid;
  width: 16px;
  height: 16px;
  flex: none;
  place-items: center;
  margin-top: 1px;
  border-radius: 50%;
  background: #f6cfcb;
  color: #bc2d24;
  content: "!";
  font: 700 11px/1 ui-sans-serif, system-ui, sans-serif;
}
.xve-cmd-dialog[data-dialog="page-setup"] .xve-tabpanel > .xve-field {
  grid-template-columns: minmax(92px, auto) minmax(0, 1fr);
  gap: 8px;
}
.xve-cmd-dialog[data-dialog="page-setup"] .xve-tabpanel > .qy-page-scale-row {
  display: grid;
  grid-template-columns: repeat(3, minmax(0, 1fr));
  align-items: end;
  gap: 10px;
  padding: 10px 12px;
  border: 1px solid var(--qy-line);
  border-radius: 8px;
  background: #fcfdfd;
}
.xve-cmd-dialog[data-dialog="page-setup"] .qy-page-scale-row > .xve-field {
  grid-template-columns: minmax(0, 1fr);
  align-items: stretch;
  gap: 5px;
}
.xve-cmd-dialog[data-dialog="page-setup"] .qy-page-scale-row .xve-input-number {
  width: 100%;
}
.xve-cmd-dialog[data-dialog="page-setup"] .xve-tabpanel > .qy-page-header-row {
  display: block;
  padding: 0;
  border: 0;
  background: transparent;
}
.xve-cmd-dialog[data-dialog="page-setup"] .qy-page-header-row > .xve-field {
  grid-template-columns: minmax(0, 1fr);
  align-items: stretch;
  gap: 5px;
}
.xve-cmd-dialog[data-dialog="page-setup"] .qy-page-header-row .xve-input {
  box-sizing: border-box;
  width: 100%;
}
.xve-cmd-dialog[data-dialog="page-setup"] textarea.xve-input {
  box-sizing: border-box;
  min-height: 62px !important;
  height: 62px;
  padding: 7px 10px;
  line-height: 1.55;
  resize: vertical;
}
.xve-cmd-dialog[data-dialog="page-setup"] .xve-tabpanel.qy-page-margins {
  grid-template-columns: minmax(0, 1fr);
}
.xve-cmd-dialog[data-dialog="page-setup"] .qy-margin-grid {
  display: grid;
  grid-template-columns: repeat(2, minmax(0, 1fr));
  gap: 10px 18px;
  padding: 12px 14px 14px;
}
.xve-cmd-dialog[data-dialog="page-setup"] .qy-margin-grid legend {
  grid-column: 1 / -1;
}
.xve-cmd-dialog[data-dialog="page-setup"] .qy-margin-grid .xve-field {
  grid-template-columns: minmax(92px, 1fr) 120px auto;
  gap: 7px;
}
.xve-cmd-dialog[data-dialog="page-setup"] .qy-margin-grid .xve-field-label {
  line-height: 1.35;
}
.xve-cmd-dialog[data-dialog="page-setup"] .qy-margin-grid .xve-input-number {
  width: 120px;
  padding-inline: 10px 8px;
  text-align: right;
  font-variant-numeric: tabular-nums;
}
.xve-cmd-dialog[data-dialog="page-setup"] .qy-margin-grid .xve-field::after {
  content: "英寸";
  color: var(--qy-ink-muted);
  font-size: 12px;
  white-space: nowrap;
}
.xve-cmd-dialog[data-dialog="page-setup"] .qy-inactive .xve-field-label {
  color: #9aa2ad;
}
.xve-cmd-dialog[data-dialog="page-setup"] .qy-page-hint {
  margin: 0;
  padding: 8px 10px;
  border-radius: 6px;
  background: #f4f7f6;
  color: #606b78;
  font-size: 12px;
  line-height: 1.55;
}
.xve-cmd-dialog[data-dialog="page-setup"] .qy-page-presets {
  display: flex;
  align-items: center;
  flex-wrap: wrap;
  gap: 6px;
  margin-top: -2px;
}
.xve-cmd-dialog[data-dialog="page-setup"] .qy-page-presets-label {
  margin-right: 2px;
  color: #687280;
  font-size: 12px;
}
.xve-cmd-dialog[data-dialog="page-setup"] .qy-preset-btn {
  box-sizing: border-box;
  height: 28px;
  min-height: 28px;
  padding: 0 11px;
  border: 1px solid var(--qy-field-line);
  border-radius: 6px;
  background: #ffffff;
  color: #3d4753;
  font: 500 12px/1 var(--office-font);
  cursor: pointer;
  transition: border-color 0.12s ease, background-color 0.12s ease, color 0.12s ease;
}
.xve-cmd-dialog[data-dialog="page-setup"] .qy-preset-btn:hover {
  border-color: var(--qy-accent-border);
  background: #f5fbf8;
  color: #00734c;
}
.xve-cmd-dialog[data-dialog="page-setup"] .qy-preset-btn[aria-pressed="true"] {
  border-color: var(--qy-accent);
  background: var(--qy-accent-soft);
  color: #006e49;
}
.xve-cmd-dialog[data-dialog="page-setup"] .qy-preset-btn:focus-visible {
  outline: none;
  box-shadow: 0 0 0 3px rgba(0, 154, 102, 0.14);
}
.xve-cmd-dialog[data-dialog="page-setup"] .qy-page-margins .xve-fieldset:not(.qy-margin-grid) {
  display: flex;
  flex-wrap: wrap;
  gap: 8px 20px;
}
.xve-cmd-dialog[data-dialog="page-setup"] .qy-page-margins .xve-fieldset:not(.qy-margin-grid) legend {
  flex-basis: 100%;
}

@media (max-width: 600px) {
  .xve-dialog-body .xve-field {
    grid-template-columns: minmax(0, 1fr);
    gap: 5px;
  }
  .xve-dialog-body .xve-font-row {
    grid-template-columns: minmax(0, 1fr);
  }
  .xve-cmd-dialog[data-dialog="page-setup"] .xve-dialog-body {
    min-width: 0;
  }
  .xve-cmd-dialog[data-dialog="page-setup"] .xve-tabpanel,
  .xve-cmd-dialog[data-dialog="page-setup"] .xve-tabpanel > .qy-page-scale-row,
  .xve-cmd-dialog[data-dialog="page-setup"] .qy-margin-grid {
    grid-template-columns: minmax(0, 1fr);
  }
  .xve-cmd-dialog[data-dialog="page-setup"] .qy-margin-grid .xve-field {
    grid-template-columns: minmax(92px, 1fr) minmax(96px, 120px) auto;
  }
  .xve-cmd-dialog[data-dialog="page-setup"] .qy-margin-grid .xve-input-number {
    width: 100%;
  }
  .xve-dialog-body .xve-symbols {
    grid-template-columns: repeat(8, 30px);
  }
  :is(.xve-frame .xve-toasts, :host .xve-toasts) {
    right: 10px;
    bottom: 10px;
    left: 10px;
    max-width: none;
    align-items: stretch;
  }
  :is(.xve-frame .xve-toasts.qy-with-dialog, :host .xve-toasts.qy-with-dialog) {
    top: 8px;
    right: 10px;
    bottom: auto;
    left: 10px;
    transform: none;
  }
  :is(.xve-frame .xve-toasts, :host .xve-toasts) .xve-toast {
    max-width: none;
  }
  .xve-frame .xve-dialog {
    max-height: calc(100dvh - 20px);
    padding: 16px;
  }
}

@media (prefers-reduced-motion: reduce) {
  .xve-frame .xve-dialog,
  :is(.xve-frame .xve-toasts, :host .xve-toasts) .xve-toast {
    animation: none;
  }
  .xve-dialog-body :is(.xve-input, .xve-tab, .xve-btn, .xve-tile),
  .ribbon-popover[class] :is(button, [role^="menuitem"], [role="option"]) {
    transition: none;
  }
}
`;

const DIALOG_HOST_CSS = `
:host {
  ${TOKENS}
  z-index: 1000;
  font-family: var(--office-font);
  color: var(--qy-ink);
}
:host([open]) {
  display: flex;
}
:host .backdrop {
  background: var(--qy-overlay);
  backdrop-filter: blur(1px);
  animation: qy-backdrop-in 0.16s ease-out;
}
:host .box[part="box"] {
  position: relative;
  display: flex;
  max-width: calc(100vw - 32px);
  max-height: min(860px, calc(100dvh - 32px));
  flex-direction: column;
  overflow: hidden;
  border: 1px solid var(--qy-line);
  border-radius: 12px;
  background: #ffffff;
  color: var(--qy-ink);
  box-shadow: 0 22px 62px rgba(15, 24, 40, 0.24), 0 4px 12px rgba(15, 24, 40, 0.08);
  font: 400 13px/1.55 var(--office-font);
  animation: qy-box-in 0.17s cubic-bezier(0.2, 0.8, 0.2, 1);
}
:host .box[part="box"]:focus {
  outline: none;
}
:host header {
  display: flex;
  min-height: 54px;
  flex: none;
  align-items: center;
  justify-content: space-between;
  gap: 12px;
  box-sizing: border-box;
  padding: 0 16px 0 22px;
  border-bottom: 1px solid var(--qy-line-soft);
  background: #ffffff;
}
:host h2 {
  margin: 0;
  color: var(--qy-ink);
  font-size: 15.5px;
  font-weight: 600;
  line-height: 1.4;
  letter-spacing: 0;
}
:host .close {
  display: inline-grid;
  width: 30px;
  height: 30px;
  min-width: 30px;
  min-height: 30px;
  flex: none;
  place-items: center;
  padding: 0;
  border: 0;
  border-radius: 7px;
  background: transparent;
  color: #687280;
  cursor: pointer;
  transition: background-color 0.12s ease, color 0.12s ease;
}
:host .close:hover {
  background: #f1f3f5;
  color: #26303b;
}
:host .close:active {
  background: #e7ebef;
}
:host .close:focus-visible {
  outline: none;
  box-shadow: 0 0 0 3px rgba(0, 154, 102, 0.16);
}
:host .close svg {
  width: 16px;
  height: 16px;
  stroke-width: 1.7;
}
:host .body[part="body"] {
  min-height: 0;
  flex: 1 1 auto;
  padding: 18px 22px;
  overflow: auto;
  overscroll-behavior: contain;
  background: #ffffff;
  color: var(--qy-ink);
  font: 400 13px/1.55 var(--office-font);
  scrollbar-width: thin;
  scrollbar-color: #cfd5dc transparent;
}
:host .body::-webkit-scrollbar {
  width: 8px;
  height: 8px;
}
:host .body::-webkit-scrollbar-thumb {
  border: 2px solid transparent;
  border-radius: 8px;
  background: #cfd5dc;
  background-clip: padding-box;
}
:host footer {
  display: flex;
  min-height: 58px;
  flex: none;
  align-items: center;
  justify-content: flex-end;
  gap: 10px;
  box-sizing: border-box;
  padding: 11px 22px;
  border-top: 1px solid var(--qy-line-soft);
  background: #fafbfc;
}
:host footer[hidden] {
  display: none;
}

@keyframes qy-backdrop-in {
  from { opacity: 0; }
  to { opacity: 1; }
}
@keyframes qy-box-in {
  from {
    opacity: 0;
    transform: translateY(7px) scale(0.985);
  }
  to {
    opacity: 1;
    transform: translateY(0) scale(1);
  }
}
@media (max-width: 600px) {
  :host .box[part="box"] {
    max-width: calc(100vw - 16px);
    max-height: calc(100dvh - 16px);
    border-radius: 10px;
  }
  :host header {
    min-height: 50px;
    padding: 0 12px 0 16px;
  }
  :host .body[part="body"] {
    padding: 14px 16px;
  }
  :host footer {
    min-height: 54px;
    padding: 10px 16px;
  }
}
@media (prefers-reduced-motion: reduce) {
  :host .backdrop,
  :host .box[part="box"] {
    animation: none;
  }
}
`;

const MESSAGE_DIALOG_CSS = `
:host {
  ${TOKENS}
  z-index: 1200;
  background: var(--qy-overlay);
  backdrop-filter: blur(1px);
  font-family: var(--office-font);
  color: var(--qy-ink);
}
:host([data-modal]) {
  background: transparent;
  backdrop-filter: none;
}
:host dialog.box[role="alertdialog"] {
  width: min(420px, calc(100vw - 32px));
  max-width: calc(100vw - 32px);
  max-height: calc(100dvh - 32px);
  overflow: hidden;
  border: 1px solid var(--qy-line);
  border-radius: 12px;
  background: #ffffff;
  color: var(--qy-ink);
  box-shadow: 0 22px 62px rgba(15, 24, 40, 0.24), 0 4px 12px rgba(15, 24, 40, 0.08);
  font: 400 13px/1.55 var(--office-font);
  animation: qy-msg-in 0.17s cubic-bezier(0.2, 0.8, 0.2, 1);
}
:host dialog.box::backdrop {
  background: var(--qy-overlay);
  backdrop-filter: blur(1px);
}
:host .content {
  gap: 10px;
  padding: 22px 24px 18px;
  overflow: auto;
}
:host h2 {
  margin: 0;
  color: var(--qy-ink);
  font-size: 16px;
  font-weight: 600;
  line-height: 1.4;
  letter-spacing: 0;
}
:host .message {
  margin: 0;
  color: #596472;
  font-size: 13px;
  line-height: 1.65;
  white-space: pre-wrap;
  overflow-wrap: anywhere;
}
:host label {
  display: flex;
  flex-direction: column;
  gap: 6px;
  margin-top: 2px;
  color: #596472;
  font-size: 12.5px;
}
:host input {
  box-sizing: border-box;
  width: 100%;
  height: 34px;
  min-height: 34px;
  padding: 0 10px;
  border: 1px solid var(--qy-field-line);
  border-radius: 6px;
  background: #ffffff;
  color: var(--qy-ink);
  font: inherit;
  transition: border-color 0.14s ease, box-shadow 0.14s ease;
}
:host input:hover {
  border-color: #bcc5cf;
}
:host input:focus-visible {
  border-color: var(--qy-accent);
  outline: none;
  box-shadow: 0 0 0 3px rgba(0, 154, 102, 0.14);
}
:host .actions {
  display: flex;
  flex-wrap: wrap;
  justify-content: flex-end;
  gap: 10px;
  margin-top: 4px;
}
:host button {
  box-sizing: border-box;
  display: inline-flex;
  min-width: 76px;
  height: 34px;
  min-height: 34px;
  align-items: center;
  justify-content: center;
  padding: 0 16px;
  border: 1px solid var(--qy-field-line);
  border-radius: 6px;
  background: #ffffff;
  color: #303a46;
  font: 500 13px/1.2 var(--office-font);
  cursor: pointer;
  transition: border-color 0.14s ease, background-color 0.14s ease, box-shadow 0.14s ease;
}
:host button:hover {
  border-color: #c6ced8;
  background: #f5f7f8;
}
:host button.primary {
  border-color: var(--qy-accent);
  background: var(--qy-accent);
  color: #ffffff;
}
:host button.primary:hover {
  border-color: var(--qy-accent-hover);
  background: var(--qy-accent-hover);
  opacity: 1;
}
:host button.danger {
  border-color: var(--qy-danger);
  background: var(--qy-danger);
  color: #ffffff;
}
:host button.danger:hover {
  border-color: #bf241a;
  background: #bf241a;
  opacity: 1;
}
:host button:focus-visible {
  outline: none;
  box-shadow: 0 0 0 3px rgba(0, 154, 102, 0.16);
}
@keyframes qy-msg-in {
  from {
    opacity: 0;
    transform: translateY(7px) scale(0.985);
  }
  to {
    opacity: 1;
    transform: translateY(0) scale(1);
  }
}
@media (max-width: 600px) {
  :host dialog.box[role="alertdialog"] {
    width: calc(100vw - 16px);
    max-width: calc(100vw - 16px);
    max-height: calc(100dvh - 16px);
    border-radius: 10px;
  }
  :host .content {
    padding: 18px 18px 16px;
  }
}
@media (prefers-reduced-motion: reduce) {
  :host dialog.box[role="alertdialog"] {
    animation: none;
  }
}
`;

const DIALOG_FOOTER_CSS = `
:host {
  ${TOKENS}
  color: var(--qy-ink);
}
:host .footer {
  display: flex;
  flex-wrap: wrap;
  justify-content: flex-end;
  gap: 10px;
}
:host button {
  box-sizing: border-box;
  display: inline-flex;
  min-width: 74px;
  height: 32px;
  min-height: 32px;
  align-items: center;
  justify-content: center;
  gap: 6px;
  padding: 0 16px;
  border: 1px solid var(--qy-field-line);
  border-radius: 6px;
  background: #ffffff;
  color: #303a46;
  font: 500 13px/1.2 var(--office-font);
  cursor: pointer;
  transition: border-color 0.14s ease, background-color 0.14s ease, box-shadow 0.14s ease;
}
:host button:hover:not(:disabled) {
  border-color: #c6ced8;
  background: #f5f7f8;
}
:host button.primary {
  border-color: var(--qy-accent);
  background: var(--qy-accent);
  color: #ffffff;
}
:host button.primary:hover:not(:disabled) {
  border-color: var(--qy-accent-hover);
  background: var(--qy-accent-hover);
  opacity: 1;
}
:host button.danger {
  border-color: var(--qy-danger);
  background: var(--qy-danger);
  color: #ffffff;
}
:host button.danger:hover:not(:disabled) {
  border-color: #bf241a;
  background: #bf241a;
  opacity: 1;
}
:host button.warning {
  border-color: #d99524;
  background: #d99524;
  color: #ffffff;
}
:host button:focus-visible {
  outline: none;
  box-shadow: 0 0 0 3px rgba(0, 154, 102, 0.16);
}
:host button:disabled {
  opacity: 0.45;
  cursor: not-allowed;
}
:host svg {
  width: 16px;
  height: 16px;
}
@media (prefers-reduced-motion: reduce) {
  :host button {
    transition: none;
  }
}
`;

const CONTEXT_MENU_CSS = `
:host {
  ${TOKENS}
  --office-context-menu-min-width: 196px;
  --office-menu-min-width: 196px;
  color: var(--qy-ink);
  font: 400 13px/1.45 var(--office-font);
}
:host .panel {
  box-sizing: border-box;
  min-width: 196px;
  padding: 6px;
  border: 1px solid var(--qy-line);
  border-radius: 10px;
  background: #ffffff;
  color: var(--qy-ink);
  box-shadow: 0 12px 34px rgba(15, 23, 42, 0.17), 0 2px 6px rgba(15, 23, 42, 0.06);
  font: inherit;
  animation: qy-menu-in 0.12s ease-out;
}
:host .panel[hidden] {
  display: none;
}
:host .menu[role="menu"] {
  box-sizing: border-box;
  display: flex;
  min-width: max(196px, var(--office-menu-min-width));
  max-height: calc(100dvh - 16px);
  flex-direction: column;
  padding: 6px;
  overflow-x: hidden;
  overflow-y: auto;
  border: 1px solid var(--qy-line);
  border-radius: 10px;
  background: #ffffff;
  color: var(--qy-ink);
  box-shadow: 0 12px 34px rgba(15, 23, 42, 0.17), 0 2px 6px rgba(15, 23, 42, 0.06);
  font: inherit;
  scrollbar-width: thin;
  scrollbar-color: #cfd5dc transparent;
  overscroll-behavior: contain;
  animation: qy-menu-in 0.12s ease-out;
}
:host .menu[role="menu"] .item[role] {
  box-sizing: border-box;
  display: flex;
  width: 100%;
  min-height: 34px;
  align-items: center;
  gap: 8px;
  padding: 0 10px;
  border: 0;
  border-radius: 6px;
  background: transparent;
  color: inherit;
  font: inherit;
  line-height: 1.35;
  text-align: left;
  white-space: nowrap;
  cursor: pointer;
  transition: background-color 0.12s ease, color 0.12s ease, box-shadow 0.12s ease;
}
:host .menu[role="menu"] .item[role]:hover:not(:disabled),
:host .menu[role="menu"] .item[role]:focus:not(:disabled),
:host .menu[role="menu"] .item[role]:focus-visible:not(:disabled) {
  outline: none;
  background: #eef6f2;
  color: #143d2d;
  box-shadow: inset 0 0 0 1px rgba(0, 148, 102, 0.08);
}
:host .menu[role="menu"] .item[role][aria-checked="true"] {
  color: #00734c;
  font-weight: 500;
}
:host .menu[role="menu"] .item[role].danger {
  color: var(--qy-danger);
}
:host .menu[role="menu"] .item[role].danger:hover:not(:disabled),
:host .menu[role="menu"] .item[role].danger:focus-visible:not(:disabled) {
  background: #fff1f0;
  color: #b42318;
  box-shadow: inset 0 0 0 1px rgba(217, 45, 32, 0.08);
}
:host .menu[role="menu"] .item[role]:disabled {
  opacity: 0.4;
  cursor: default;
}
:host .menu[role="menu"] .item[role] svg {
  width: 17px;
  height: 17px;
  flex: none;
}
:host .menu[role="menu"] .check {
  width: 16px;
  flex: none;
  color: var(--qy-accent);
  font-weight: 700;
  text-align: center;
}
:host .menu[role="menu"] .shortcut {
  margin-left: auto;
  padding-left: 24px;
  color: #8b929d;
  font-size: 12px;
  font-weight: 400;
}
:host .menu[role="menu"] .separator {
  height: 1px;
  margin: 5px 6px;
  background: var(--qy-line-soft);
}
:host .menu[role="menu"] .heading {
  padding: 6px 10px 3px;
  color: #88919d;
  font-size: 11.5px;
  font-weight: 500;
  letter-spacing: 0;
  text-transform: none;
}
@keyframes qy-menu-in {
  from {
    opacity: 0;
    transform: translateY(-2px);
  }
  to {
    opacity: 1;
    transform: translateY(0);
  }
}
@media (prefers-reduced-motion: reduce) {
  :host .panel,
  :host .menu[role="menu"] {
    animation: none;
  }
  :host .menu[role="menu"] .item[role] {
    transition: none;
  }
}
`;

const MENU_ITEM_CSS = `
:host {
  color: var(--qy-ink, #252b36);
  font: 400 13px/1.45 var(--office-font, ${FONT_STACK});
}
:host button {
  min-height: 34px;
  gap: 8px;
  padding: 0 10px;
  border: 0;
  border-radius: 6px;
  background: transparent;
  color: inherit;
  font: inherit;
  cursor: pointer;
}
:host button:hover:not(:disabled),
:host button:focus-visible {
  outline: none;
  background: #eef6f2;
  color: #143d2d;
}
:host button:disabled {
  opacity: 0.42;
  cursor: not-allowed;
}
:host .check {
  width: 16px;
  color: #009a66;
  font-weight: 700;
  text-align: center;
}
:host svg {
  width: 17px;
  height: 17px;
}
:host #description {
  color: #7d8692;
  font-size: 11.5px;
}
`;

const MENU_BUTTON_CSS = `
:host {
  color: var(--qy-ink, #252b36);
  font: 400 13px/1.45 var(--office-font, ${FONT_STACK});
}
:host .wrap {
  border-radius: 6px;
}
:host button {
  min-height: 32px;
  border-radius: 6px;
  color: inherit;
  font: inherit;
}
:host button:hover:not(:disabled) {
  background: #eef6f2;
}
:host button:focus-visible {
  outline: none;
  box-shadow: 0 0 0 2px rgba(0, 154, 102, 0.16);
}
:host .panel {
  min-width: 196px;
  padding: 6px;
  border: 1px solid #e2e6eb;
  border-radius: 10px;
  background: #ffffff;
  color: #252b36;
  box-shadow: 0 12px 34px rgba(15, 23, 42, 0.17), 0 2px 6px rgba(15, 23, 42, 0.06);
}
`;

const SELECT_CSS = `
:host {
  ${TOKENS}
  color: var(--qy-ink);
  font-family: var(--office-font);
  font-size: 13px;
}
:host button[part="trigger"] {
  min-height: 32px;
  padding: 0 10px;
  border: 1px solid var(--qy-field-line);
  border-radius: 6px;
  background: #ffffff;
  color: var(--qy-ink);
  font: inherit;
  transition: border-color 0.14s ease, background-color 0.14s ease, box-shadow 0.14s ease;
}
:host button[part="trigger"]:hover:not(:disabled) {
  border-color: #bcc5cf;
  background: #fbfcfc;
}
:host button[part="trigger"]:focus-visible {
  border-color: var(--qy-accent);
  outline: none;
  box-shadow: 0 0 0 3px rgba(0, 154, 102, 0.14);
}
:host([variant^="ribbon-"]) button[part="trigger"] {
  border-color: #e0e4e9;
  border-radius: 6px;
  background: #ffffff;
}
:host([variant^="ribbon-"]) button[part="trigger"]:hover:not(:disabled) {
  border-color: #d3d9e0;
  background: #f3f6f5;
}
:host([variant^="ribbon-"]) button[part="trigger"][aria-expanded="true"] {
  border-color: var(--qy-accent-border);
  background: var(--qy-accent-soft);
  color: #00744c;
}
:host .menu[role="listbox"] {
  box-sizing: border-box;
  padding: 6px;
  border: 1px solid var(--qy-line);
  border-radius: 10px;
  background: #ffffff;
  color: var(--qy-ink);
  box-shadow: 0 12px 34px rgba(15, 23, 42, 0.17), 0 2px 6px rgba(15, 23, 42, 0.06);
  font: 400 13px/1.45 var(--office-font);
  max-height: min(400px, calc(100dvh - 24px));
  overscroll-behavior: contain;
  scrollbar-width: thin;
  scrollbar-color: #cfd5dc transparent;
}
:host .option[role="option"] {
  display: flex;
  min-height: 32px;
  align-items: center;
  justify-content: space-between;
  gap: 12px;
  padding: 0 10px;
  border-radius: 6px;
  color: #2f3945;
}
:host .option[role="option"]:not([aria-disabled="true"]):hover,
:host .option[role="option"][data-active]:not([aria-selected="true"]) {
  background: #eff6f3;
  color: #143d2d;
}
:host .option[role="option"][aria-selected="true"],
:host([variant^="ribbon-"]) .option[role="option"][aria-selected="true"] {
  background: #e8f5ef;
  color: #00744c;
  font-weight: 500;
}
:host .group {
  padding: 6px 10px 3px;
  color: #89919d;
  font-size: 11.5px;
  font-weight: 500;
  letter-spacing: 0;
  text-transform: none;
}
:host .description {
  color: #8b929d;
  font-size: 11.5px;
}
@media (prefers-reduced-motion: reduce) {
  :host button[part="trigger"] {
    transition: none;
  }
}
`;

const COLOR_GRID_CSS = `
:host {
  ${TOKENS}
  color: var(--qy-ink);
  font-family: var(--office-font);
}
:host .grid {
  gap: 5px;
  padding: 8px;
  background: #ffffff;
  color: var(--qy-ink);
}
:host .heading {
  padding: 3px 2px 2px;
  background: transparent;
  color: #747d89;
  font-size: 11.5px;
  font-weight: 500;
  letter-spacing: 0;
  text-transform: none;
}
:host .cells {
  gap: 3px;
}
:host .swatch {
  border: 1px solid rgba(15, 23, 42, 0.16);
  border-radius: 3px;
  transition: transform 0.1s ease, box-shadow 0.1s ease;
}
:host .swatch:hover:not(:disabled),
:host .swatch:focus-visible,
:host .swatch[aria-checked="true"] {
  z-index: 1;
  outline: 2px solid var(--qy-accent);
  outline-offset: 1px;
  transform: scale(1.08);
}
:host .command {
  min-height: 30px;
  margin-top: 2px;
  padding: 0 10px;
  border-radius: 6px;
  color: #2f3945;
  font: 400 13px/1.4 var(--office-font);
  cursor: pointer;
}
:host .command:hover:not(:disabled),
:host .command:focus-visible,
:host .command[aria-checked="true"] {
  background: #eef6f2;
  color: #00704a;
  outline: none;
}
@media (prefers-reduced-motion: reduce) {
  :host .swatch {
    transition: none;
  }
  :host .swatch:hover:not(:disabled),
  :host .swatch:focus-visible,
  :host .swatch[aria-checked="true"] {
    transform: none;
  }
}
`;

const COLOR_CUSTOM_CSS = `
:host {
  ${TOKENS}
  color: var(--qy-ink);
  font-family: var(--office-font);
}
:host input {
  height: 30px;
  padding: 0 6px;
  border: 1px solid var(--qy-field-line);
  border-radius: 6px;
  background: #ffffff;
  color: var(--qy-ink);
  font: 400 13px/1.4 var(--office-font);
}
:host input:focus-visible {
  border-color: var(--qy-accent);
  outline: none;
  box-shadow: 0 0 0 3px rgba(0, 154, 102, 0.14);
}
:host input[aria-invalid="true"] {
  border-color: var(--qy-danger);
}
:host .swatch {
  border-color: var(--qy-field-line);
  border-radius: 4px;
}
`;

const SYMBOL_PICKER_CSS = `
:host {
  ${TOKENS}
  color: var(--qy-ink);
  font-family: var(--office-font);
}
:host .grid {
  gap: 3px;
  padding: 2px;
}
:host .symbol {
  border: 1px solid #e4e8ec;
  border-radius: 5px;
  background: #ffffff;
  color: var(--qy-ink);
}
:host .symbol:hover:not(:disabled),
:host .symbol:focus-visible {
  border-color: var(--qy-accent-border);
  outline: none;
  background: var(--qy-accent-soft);
  color: #00704a;
}
:host select,
:host input,
:host .insert {
  height: 32px;
  border: 1px solid var(--qy-field-line);
  border-radius: 6px;
  background: #ffffff;
  color: var(--qy-ink);
  font: 400 13px/1.4 var(--office-font);
}
:host select:focus,
:host input:focus,
:host .insert:focus-visible {
  border-color: var(--qy-accent);
  outline: none;
  box-shadow: 0 0 0 3px rgba(0, 154, 102, 0.14);
}
:host .insert:hover:not(:disabled) {
  border-color: var(--qy-accent-border);
  background: var(--qy-accent-soft);
  color: #00704a;
}
`;

const GALLERY_CSS = `
:host {
  ${TOKENS}
}
:host [data-office-gallery] .popup {
  max-height: min(520px, calc(100dvh - 32px));
  padding: 8px;
  border: 1px solid var(--qy-line);
  border-radius: 10px;
  background: #ffffff;
  color: var(--qy-ink);
  box-shadow: 0 12px 34px rgba(15, 23, 42, 0.17), 0 2px 6px rgba(15, 23, 42, 0.06);
  overscroll-behavior: contain;
}
:host [data-office-gallery] .heading {
  color: #747d89;
  font-size: 12px;
  font-weight: 500;
  letter-spacing: 0;
  text-transform: none;
}
:host [data-office-gallery] .popup button {
  border-color: transparent;
  border-radius: 7px;
  background: transparent;
}
:host [data-office-gallery] .popup button:hover:not(:disabled),
:host [data-office-gallery] .popup button:focus-visible {
  border-color: var(--qy-accent-border);
  outline: none;
  background: #f4faf7;
}
:host [data-office-gallery] .popup button[aria-pressed="true"] {
  border-color: var(--qy-accent);
  background: var(--qy-accent-soft);
}
`;

const CHART_PICKER_CSS = `
:host {
  ${TOKENS}
  color: var(--qy-ink);
  font-family: var(--office-font);
}
:host .field > span,
:host .field small {
  color: var(--qy-ink-muted);
}
:host input,
:host select,
:host textarea {
  min-height: 32px;
  padding: 5px 10px;
  border: 1px solid var(--qy-field-line);
  border-radius: 6px;
  background: #ffffff;
  color: var(--qy-ink);
  font: inherit;
  transition: border-color 0.14s ease, box-shadow 0.14s ease;
}
:host input:focus-visible,
:host select:focus-visible,
:host textarea:focus-visible {
  border-color: var(--qy-accent);
  outline: none;
  box-shadow: 0 0 0 3px rgba(0, 154, 102, 0.14);
}
:host .preview {
  position: relative;
  overflow: hidden;
  border-color: var(--qy-line);
  border-radius: 8px;
}
:host([data-qy-chart-preview="example"]) .preview::after {
  content: "无数据示例：当前选区没有可绘制的数值，图形仅用于展示样式";
  position: absolute;
  right: 10px;
  bottom: 10px;
  left: 10px;
  padding: 5px 10px;
  border: 1px solid #cce4d9;
  border-radius: 6px;
  background: rgba(247, 251, 249, 0.94);
  color: #356253;
  font-size: 12px;
  font-weight: 500;
  line-height: 1.4;
  text-align: center;
  pointer-events: none;
}
:host([data-qy-chart-preview="example"]) .preview svg {
  width: 100%;
  height: 100%;
}
`;

const OPTIONS_DIALOG_CSS = `
:host {
  ${TOKENS}
  color: var(--qy-ink);
  font-family: var(--office-font);
}
:host .layout {
  border-radius: 0 0 12px 12px;
  background: #ffffff;
}
:host nav {
  padding: 10px 8px;
  border-inline-end-color: var(--qy-line-soft);
  background: #fafbfc;
}
:host nav button {
  min-height: 34px;
  padding: 0 10px;
  border-radius: 6px;
  color: #485260;
  font: inherit;
  transition: background-color 0.12s ease, color 0.12s ease;
}
:host nav button:hover {
  background: #f0f3f5;
}
:host nav button[aria-selected="true"] {
  background: var(--qy-accent-soft);
  color: #00734c;
  font-weight: 600;
}
:host nav button:focus-visible {
  outline: none;
  box-shadow: inset 0 0 0 2px rgba(0, 154, 102, 0.22);
}
:host [role="tabpanel"] {
  padding: 16px 20px;
  scrollbar-width: thin;
  scrollbar-color: #cfd5dc transparent;
}
:host h3 {
  margin-bottom: 6px;
  border-bottom: 0;
  color: #596472;
  font-size: 12px;
  font-weight: 600;
  letter-spacing: 0;
  text-transform: none;
}
:host .desc,
:host .unavailable,
:host .unit {
  color: var(--qy-ink-muted);
}
:host input[type="text"],
:host input[type="number"],
:host select {
  min-height: 30px;
  padding: 0 8px;
  border-color: var(--qy-field-line);
  border-radius: 6px;
  background: #ffffff;
  color: var(--qy-ink);
  font: inherit;
}
:host input[type="text"]:focus-visible,
:host input[type="number"]:focus-visible,
:host select:focus-visible {
  border-color: var(--qy-accent);
  outline: none;
  box-shadow: 0 0 0 3px rgba(0, 154, 102, 0.14);
}
:host input[type="checkbox"] {
  border-color: #c6ced8;
  border-radius: 4px;
}
:host input[type="checkbox"]:checked {
  border-color: #009a66;
  background: #009a66;
}
:host .actions button,
:host .ordered-list button,
:host .section-action {
  min-height: 32px;
  border: 1px solid var(--qy-field-line);
  border-radius: 6px;
  background: #ffffff;
  color: #303a46;
  font: 500 13px/1.2 var(--office-font);
  cursor: pointer;
}
:host .actions button:hover,
:host .section-action:hover,
:host .ordered-list button:hover:not(:disabled, [aria-disabled="true"]) {
  background: #f5f7f8;
}
:host .actions .primary {
  border-color: var(--qy-accent);
  background: var(--qy-accent);
  color: #ffffff;
}
:host .actions .primary:hover {
  background: var(--qy-accent-hover);
  filter: none;
}
:host .actions button:focus-visible,
:host .section-action:focus-visible,
:host .ordered-list button:focus-visible {
  outline: none;
  box-shadow: 0 0 0 3px rgba(0, 154, 102, 0.16);
}
@media (max-width: 767px) {
  :host nav {
    padding: 8px;
  }
}
`;

const SHADOW_THEMES: Record<string, string> = {
  'office-ui-dialog': DIALOG_HOST_CSS,
  'office-ui-message-dialog': MESSAGE_DIALOG_CSS,
  'office-ui-dialog-footer': DIALOG_FOOTER_CSS,
  'office-ui-context-menu': CONTEXT_MENU_CSS,
  'office-ui-menu-item': MENU_ITEM_CSS,
  'office-ui-menu-button': MENU_BUTTON_CSS,
  'office-ui-select': SELECT_CSS,
  'office-ui-color-grid': COLOR_GRID_CSS,
  'office-ui-color-custom': COLOR_CUSTOM_CSS,
  'office-ui-symbol-picker': SYMBOL_PICKER_CSS,
  'office-ui-gallery': GALLERY_CSS,
  'office-ui-chart-picker': CHART_PICKER_CSS,
  'office-ui-options-dialog': OPTIONS_DIALOG_CSS
};

const installed = new WeakMap<ShadowRoot, () => void>();

function closestComposed(element: Element, selector: string): Element | null {
  let current: Element | null = element;
  while (current) {
    const match = current.closest(selector);
    if (match) return match;
    const root = current.getRootNode();
    current = root instanceof ShadowRoot ? root.host : null;
  }
  return null;
}

function labelCloseButtons(shadow: ShadowRoot) {
  if (shadow.host?.localName === 'office-ui-dialog') {
    for (const button of shadow.querySelectorAll<HTMLButtonElement>('.close')) {
      if (!button.getAttribute('aria-label') || button.getAttribute('aria-label') === 'Close') {
        button.setAttribute('aria-label', '关闭');
      }
      if (!button.title) button.title = '关闭';
    }
  }
}

export function installWorkbookDialogs(root: ShadowRoot): () => void {
  installed.get(root)?.();

  const documentRef = root.ownerDocument;
  const windowRef = documentRef.defaultView;
  const observers = new Map<ShadowRoot, MutationObserver>();
  const styledShadows = new WeakSet<ShadowRoot>();
  const styledShadowList: ShadowRoot[] = [];
  const toastOrigins = new Map<HTMLElement, { parent: Node; next: Node | null }>();
  const visited = new WeakSet<Node>();
  let stopped = false;
  let frame = 0;

  const relocateToastLayers = () => {
    for (const layer of root.querySelectorAll<HTMLElement>('.xve-toasts')) {
      if (layer.parentNode === root) continue;
      const parent = layer.parentNode;
      if (!parent) continue;
      if (!toastOrigins.has(layer)) {
        toastOrigins.set(layer, { parent, next: layer.nextSibling });
      }
      root.append(layer);
    }
  };

  const syncToastLayout = () => {
    const hasModal = Boolean(
      root.querySelector(
        'office-ui-dialog[open], .xve-dialog:not([hidden]), office-ui-message-dialog, office-ui-options-dialog[open]'
      )
    );
    for (const layer of root.querySelectorAll<HTMLElement>('.xve-toasts')) {
      layer.classList.toggle('qy-with-dialog', hasModal);
    }
  };

  const enhanceRoot = (scope: ParentNode) => {
    relocateToastLayers();
    syncToastLayout();
    for (const toast of scope.querySelectorAll<HTMLElement>('.xve-toast')) {
      const kind = toast.dataset.kind;
      const close = toast.querySelector<HTMLButtonElement>('.xve-icon-button');
      if (!close) continue;
      close.type = 'button';
      close.setAttribute('aria-label', kind === 'error' ? '关闭错误提示' : '关闭提示');
      close.title = '关闭';
    }
    for (const alert of scope.querySelectorAll<HTMLElement>('.range-error')) {
      if (!alert.getAttribute('role')) alert.setAttribute('role', 'alert');
    }
    for (const dialog of scope.querySelectorAll<HTMLElement>('.xve-dialog')) {
      if (!dialog.getAttribute('role')) dialog.setAttribute('role', 'dialog');
      dialog.setAttribute('aria-modal', 'true');
      if (!dialog.hasAttribute('tabindex')) dialog.tabIndex = -1;
    }
    enhancePageSetupDialogs(scope, root);
  };

  const clampFloatingLayers = () => {
    if (stopped || !windowRef) return;
    const viewportWidth = windowRef.innerWidth;
    const viewportHeight = windowRef.innerHeight;
    const margin = 8;

    for (const host of root.querySelectorAll<HTMLElement>('office-ui-context-menu')) {
      const shadow = host.shadowRoot;
      const flyout = shadow?.querySelector<HTMLElement>('.menu, .panel');
      if (!flyout || flyout.hidden || host.hidden) continue;
      const rect = flyout.getBoundingClientRect();
      if (!rect.width || !rect.height) continue;

      let deltaX = 0;
      let deltaY = 0;
      if (rect.right > viewportWidth - margin) deltaX = viewportWidth - margin - rect.right;
      if (rect.left + deltaX < margin) deltaX = margin - rect.left;
      if (rect.bottom > viewportHeight - margin) deltaY = viewportHeight - margin - rect.bottom;
      if (rect.top + deltaY < margin) deltaY = margin - rect.top;
      if (Math.abs(deltaX) < 0.5 && Math.abs(deltaY) < 0.5) continue;

      const target = host.hasAttribute('data-controlled') ? host : flyout;
      const currentLeft = Number.parseFloat(target.style.left) || rect.left;
      const currentTop = Number.parseFloat(target.style.top) || rect.top;
      target.style.left = Math.max(margin, currentLeft + deltaX) + 'px';
      target.style.top = Math.max(margin, currentTop + deltaY) + 'px';
    }

    for (const popover of root.querySelectorAll<HTMLElement>('.ribbon-popover')) {
      const rect = popover.getBoundingClientRect();
      if (!rect.width || !rect.height) continue;
      const currentLeft = Number.parseFloat(popover.style.left);
      const currentTop = Number.parseFloat(popover.style.top);
      if (!Number.isFinite(currentLeft) || !Number.isFinite(currentTop)) continue;
      let left = currentLeft;
      let top = currentTop;
      if (rect.right > viewportWidth - margin) left -= rect.right - viewportWidth + margin;
      if (rect.bottom > viewportHeight - margin) top -= rect.bottom - viewportHeight + margin;
      left = Math.max(margin, left);
      top = Math.max(margin, top);
      if (left !== currentLeft) popover.style.left = left + 'px';
      if (top !== currentTop) popover.style.top = top + 'px';
    }
  };

  const scheduleClamp = () => {
    if (stopped) return;
    frame ||= (windowRef?.requestAnimationFrame ?? requestAnimationFrame)(() => {
      frame = 0;
      if (!stopped) clampFloatingLayers();
    });
  };

  const ensureVisible = (element: Element) => {
    if (!element.matches('[aria-invalid="true"]')) return;
    const inDialog = closestComposed(element, 'office-ui-dialog, .xve-dialog');
    if (!inDialog) return;
    requestAnimationFrame(() => {
      if (!stopped && element.isConnected) {
        element.scrollIntoView({ block: 'nearest', inline: 'nearest' });
      }
    });
  };

  const enhanceElement = (element: Element) => {
    if (element.matches('.xve-toast, .range-error, .xve-dialog')) {
      enhanceRoot(element.parentElement ?? root);
    }
    if (element.localName === 'office-ui-chart-picker') {
      enhanceWorkbookChartPicker(element, root.host as unknown as WorkbookChartHost);
    }
    if (element.matches('button.close')) {
      const closeLabel = element.getAttribute('aria-label');
      if (!closeLabel || closeLabel === 'Close') element.setAttribute('aria-label', '关闭');
      if (!element.getAttribute('title')) element.setAttribute('title', '关闭');
    }
    if (element.matches('[aria-invalid="true"]')) ensureVisible(element);
  };

  const observeShadow = (shadow: ShadowRoot) => {
    if (observers.has(shadow)) return;
    const observer = new MutationObserver(records => {
      if (stopped) return;
      let shouldEnhance = false;
      let shouldClamp = shadow.host?.localName === 'office-ui-context-menu';
      for (const record of records) {
        if (record.type === 'childList') {
          for (const node of record.addedNodes) {
            if (node instanceof Element && node.hasAttribute(STYLE_ATTRIBUTE)) continue;
            visit(node);
          }
          if (shadow.host?.localName === 'office-ui-context-menu') shouldClamp = true;
        } else if (record.type === 'attributes') {
          shouldEnhance = true;
          if (record.target instanceof Element) {
            if (record.target.matches('[aria-invalid="true"]')) ensureVisible(record.target);
            if (record.target.matches('.xve-toast')) enhanceElement(record.target);
            if (record.target.matches('office-ui-context-menu')) shouldClamp = true;
          }
        }
      }
      if (shouldEnhance) enhanceRoot(shadow);
      if (shouldClamp) scheduleClamp();
    });
    observer.observe(shadow, {
      childList: true,
      subtree: true,
      attributes: true,
      attributeFilter: ['aria-invalid', 'data-kind', 'hidden']
    });
    observers.set(shadow, observer);
  };

  const addStyle = (shadow: ShadowRoot) => {
    if (styledShadows.has(shadow)) return;
    styledShadows.add(shadow);
    styledShadowList.push(shadow);
    const isEditorRoot = shadow === root;
    const css = isEditorRoot ? ROOT_CSS : SHADOW_THEMES[shadow.host?.localName ?? ''];
    if (!css) return;
    const style = documentRef.createElement('style');
    style.setAttribute(STYLE_ATTRIBUTE, 'true');
    style.textContent = css;
    shadow.append(style);
  };

  const ensureShadow = (shadow: ShadowRoot) => {
    if (stopped) return;
    addStyle(shadow);
    labelCloseButtons(shadow);
    observeShadow(shadow);
    for (const child of Array.from(shadow.children)) visit(child);
    if (shadow.host?.localName === 'office-ui-context-menu' || shadow.host?.localName === 'office-ui-select') {
      scheduleClamp();
    }
  };

  function visit(node: Node) {
    if (stopped) return;
    if (node.nodeType === Node.ELEMENT_NODE) {
      const element = node as Element;
      if (visited.has(element)) {
        if (element.shadowRoot) ensureShadow(element.shadowRoot);
        return;
      }
      visited.add(element);
      enhanceElement(element);
      for (const child of Array.from(element.children)) visit(child);
      if (element.shadowRoot) ensureShadow(element.shadowRoot);
      return;
    }
    if (node instanceof ShadowRoot) {
      ensureShadow(node);
      return;
    }
    if (node.nodeType === Node.DOCUMENT_FRAGMENT_NODE) {
      for (const child of Array.from(node.childNodes)) visit(child);
    }
  }

  const onInvalidMutation = (record: MutationRecord) => {
    if (record.type === 'attributes' && record.attributeName === 'aria-invalid' && record.target instanceof Element) {
      ensureVisible(record.target);
    }
  };

  const rootObserver = new MutationObserver(records => {
    if (stopped) return;
    let shouldEnhance = false;
    let shouldClamp = false;
    for (const record of records) {
      onInvalidMutation(record);
      if (record.type === 'childList') {
        for (const node of record.addedNodes) {
          if (node instanceof Element && node.hasAttribute(STYLE_ATTRIBUTE)) continue;
          visit(node);
        }
        if (record.target instanceof Element || record.target === root) shouldEnhance = true;
      } else if (record.type === 'attributes') {
        shouldEnhance = true;
        if (record.target instanceof Element && record.target.matches('office-ui-context-menu')) {
          shouldClamp = true;
        }
      }
    }
    if (shouldEnhance) enhanceRoot(root);
    if (shouldClamp) scheduleClamp();
  });

  // Install the root theme first, then discover all current shadow roots.
  addStyle(root);
  enhanceRoot(root);
  rootObserver.observe(root, {
    childList: true,
    subtree: true,
    attributes: true,
    attributeFilter: ['aria-invalid', 'data-kind', 'hidden', 'open']
  });
  for (const child of Array.from(root.children)) visit(child);

  const onResize = () => scheduleClamp();
  windowRef?.addEventListener('resize', onResize, { passive: true });
  scheduleClamp();

  const cleanup = () => {
    if (stopped) return;
    stopped = true;
    if (frame && windowRef) windowRef.cancelAnimationFrame(frame);
    windowRef?.removeEventListener('resize', onResize);
    rootObserver.disconnect();
    for (const observer of observers.values()) observer.disconnect();
    observers.clear();
    for (const shadow of styledShadowList) {
      shadow.querySelectorAll(':scope > style[' + STYLE_ATTRIBUTE + ']').forEach(style => style.remove());
    }
    styledShadowList.length = 0;
    for (const [layer, origin] of toastOrigins) {
      const next = origin.next?.parentNode === origin.parent ? origin.next : null;
      if (layer.isConnected && origin.parent.isConnected) origin.parent.insertBefore(layer, next);
    }
    toastOrigins.clear();
  };

  installed.set(root, cleanup);
  return () => {
    cleanup();
    if (installed.get(root) === cleanup) installed.delete(root);
  };
}
