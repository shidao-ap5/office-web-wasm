/**
 * Visual and interaction layer for workbook ribbon popovers.
 *
 * The editor underneath exposes its commands through ordinary popover buttons.
 * This module keeps those command handlers intact while replacing the flat
 * overflow lists with WPS-style grouped menus, nested flyouts and palettes.
 */

const installedRoots = new WeakMap<ShadowRoot, () => void>();

const MENU_STYLE = `
.ribbon-popover {
  box-sizing: border-box;
  border: 1px solid #e4e7eb;
  border-radius: 10px;
  background: #fff;
  color: #242933;
  box-shadow: 0 10px 32px #1a2b4021, 0 2px 6px #1a2b4010;
  font: 13px/1.45 -apple-system, BlinkMacSystemFont, "PingFang SC", "Microsoft YaHei", sans-serif;
}
.ribbon-popover.ribbon-menu-list,
.ribbon-popover.ribbon-list,
.ribbon-popover.ribbon-gallery-menu,
.ribbon-popover.ribbon-overflow-panel {
  scrollbar-width: thin;
  scrollbar-color: #d3d8dd transparent;
}
.ribbon-popover.ribbon-menu-list {
  display: flex;
  flex-direction: column;
  gap: 1px;
  min-width: 214px;
  max-width: min(390px, calc(100vw - 16px));
  max-height: min(72vh, 480px);
  padding: 6px;
  overflow-x: hidden;
  overflow-y: auto;
}
.ribbon-popover.ribbon-menu-list [role^="menuitem"] {
  box-sizing: border-box;
  min-height: 34px;
  height: 34px;
  flex: 0 0 34px;
  gap: 9px;
  padding: 0 8px;
  border: 0;
  border-radius: 6px;
  background: transparent;
  color: #252a31;
  font: inherit;
  text-align: left;
  white-space: nowrap;
  cursor: pointer;
}
.ribbon-popover.ribbon-menu-list [role^="menuitem"]:hover:not(:disabled),
.ribbon-popover.ribbon-menu-list [role^="menuitem"]:focus-visible,
.ribbon-popover.ribbon-menu-list [aria-expanded="true"] {
  background: #edf4f1;
  color: #087c52;
  outline: none;
}
.ribbon-popover.ribbon-menu-list [role^="menuitem"]:disabled {
  opacity: .42;
  cursor: default;
}
.ribbon-popover.ribbon-menu-list .ribbon-menu-icon {
  display: grid;
  place-items: center;
  width: 18px;
  height: 18px;
  flex: 0 0 18px;
  color: #4d5662;
}
.ribbon-popover.ribbon-menu-list .ribbon-menu-icon svg {
  width: 18px;
  height: 18px;
  display: block;
}
.ribbon-menu-list .ribbon-menu-shortcut {
  margin-left: auto;
  padding-left: 22px;
  color: #9096a0;
  font-size: 12px;
}
.ribbon-menu-list [role="separator"],
.qy-menu-separator {
  height: 1px;
  flex: 0 0 1px;
  margin: 5px 4px;
  background: #edf0f2;
}
.qy-svg-icon {
  display: grid;
  place-items: center;
  width: 18px;
  height: 18px;
  flex: 0 0 18px;
  color: #4d5662;
}
.qy-svg-icon svg {
  width: 18px;
  height: 18px;
  display: block;
}

/* Font and size lists */
.ribbon-popover.ribbon-list {
  display: flex;
  flex-direction: column;
  gap: 1px;
  width: 212px;
  min-width: 212px;
  max-width: min(280px, calc(100vw - 16px));
  max-height: min(72vh, 470px);
  padding: 6px;
  overflow-x: hidden;
  overflow-y: auto;
}
.ribbon-popover.ribbon-list.qy-size-list {
  width: 88px;
  min-width: 88px;
  padding: 5px;
}
.ribbon-list [role="option"] {
  position: relative;
  box-sizing: border-box;
  display: flex;
  align-items: center;
  width: 100%;
  min-height: 32px;
  height: 32px;
  padding: 0 28px 0 9px;
  border: 0;
  border-radius: 6px;
  background: transparent;
  color: #252a31;
  font: inherit;
  text-align: left;
  white-space: nowrap;
  cursor: pointer;
}
.ribbon-popover.qy-size-list [role="option"] {
  justify-content: center;
  padding: 0 10px;
}
.ribbon-list [role="option"]:hover,
.ribbon-list [role="option"]:focus-visible {
  background: #f1f4f6;
  outline: none;
}
.ribbon-list [role="option"][aria-selected="true"] {
  background: #e7f5ee;
  color: #087c52;
  font-weight: 600;
}
.ribbon-list:not(.qy-size-list) [role="option"][aria-selected="true"]::after {
  content: "✓";
  position: absolute;
  right: 9px;
  top: 50%;
  transform: translateY(-50%);
  font-size: 12px;
  font-weight: 700;
}
.qy-list-search {
  position: sticky;
  top: -6px;
  z-index: 3;
  margin: -1px -1px 4px;
  padding: 0 0 6px;
  background: #fff;
  border-bottom: 1px solid #eef0f2;
}
.qy-list-search-box {
  position: relative;
  display: flex;
  align-items: center;
}
.qy-list-search-box .qy-svg-icon {
  position: absolute;
  left: 8px;
  width: 16px;
  height: 16px;
  color: #9096a0;
  pointer-events: none;
}
.qy-list-search input {
  box-sizing: border-box;
  width: 100%;
  height: 32px;
  padding: 0 8px 0 29px;
  border: 1px solid #e1e5ea;
  border-radius: 7px;
  outline: none;
  background: #fafbfc;
  color: #252a31;
  font: 13px/1.4 inherit;
}
.qy-list-search input:focus {
  border-color: #51ae8b;
  background: #fff;
  box-shadow: 0 0 0 2px #10996816;
}
.qy-option-hidden {
  display: none !important;
}
.qy-list-empty {
  padding: 16px 8px;
  color: #9096a0;
  font-size: 12px;
  text-align: center;
}

/* Rich, grouped ribbon menus */
.ribbon-popover.qy-rich-menu.ribbon-menu-list {
  display: block !important;
  min-width: 0 !important;
  width: auto !important;
  max-width: none !important;
  max-height: none !important;
  padding: 0 !important;
  overflow: visible !important;
}
.qy-rich-main {
  box-sizing: border-box;
  display: flex;
  flex-direction: column;
  gap: 1px;
  width: 244px;
  max-width: calc(100vw - 16px);
  max-height: min(72vh, 480px);
  padding: 6px;
  overflow: auto;
  scrollbar-width: thin;
}
.qy-menu-row,
.qy-menu-action,
.qy-submenu-item,
.qy-function-item,
.qy-menu-footer-action {
  box-sizing: border-box;
  display: flex;
  align-items: center;
  gap: 9px;
  width: 100%;
  min-height: 34px;
  height: 34px;
  padding: 0 8px;
  border: 0;
  border-radius: 6px;
  background: transparent;
  color: #252a31;
  font: inherit;
  text-align: left;
  white-space: nowrap;
  cursor: pointer;
}
.qy-menu-row:hover,
.qy-menu-row:focus-visible,
.qy-menu-row[aria-expanded="true"],
.qy-menu-action:hover,
.qy-menu-action:focus-visible,
.qy-submenu-item:hover,
.qy-submenu-item:focus-visible,
.qy-function-item:hover,
.qy-function-item:focus-visible,
.qy-menu-footer-action:hover,
.qy-menu-footer-action:focus-visible {
  background: #edf4f1;
  color: #087c52;
  outline: none;
}
.qy-menu-row .qy-row-label,
.qy-menu-action .qy-row-label,
.qy-submenu-item .qy-row-label {
  min-width: 0;
  flex: 1;
  overflow: hidden;
  text-overflow: ellipsis;
}
.qy-row-chevron {
  margin-left: auto;
  color: #8b929c;
  display: grid;
  place-items: center;
  width: 14px;
  height: 14px;
  flex: 0 0 14px;
}
.qy-row-chevron svg {
  width: 14px;
  height: 14px;
}
.qy-submenu {
  position: fixed;
  z-index: 2;
  box-sizing: border-box;
  max-width: min(392px, calc(100vw - 16px));
  max-height: min(74vh, 500px);
  padding: 6px;
  overflow: auto;
  border: 1px solid #e4e7eb;
  border-radius: 10px;
  background: #fff;
  color: #242933;
  box-shadow: 0 10px 32px #1a2b4021, 0 2px 6px #1a2b4010;
  scrollbar-width: thin;
}
.qy-submenu.qy-list {
  width: 264px;
}
.qy-submenu.qy-visual {
  width: 352px;
}
.qy-submenu.qy-icons {
  width: 386px;
}
.qy-submenu[hidden] {
  display: none;
}
.qy-submenu-head {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 12px;
  padding: 5px 8px 8px;
  color: #4f5661;
  font-size: 12px;
  font-weight: 600;
}
.qy-submenu-head span:last-child {
  color: #989ea7;
  font-weight: 400;
}
.qy-submenu-grid {
  display: grid;
  grid-template-columns: minmax(0, 1fr);
  gap: 2px;
}
.qy-submenu-grid.qy-two-col {
  grid-template-columns: repeat(2, minmax(0, 1fr));
  gap: 3px;
}
.qy-submenu-item,
.qy-leaf-card {
  box-sizing: border-box;
  display: flex;
  align-items: center;
  gap: 8px;
  width: 100%;
  min-height: 32px;
  height: 32px;
  padding: 0 8px;
  border: 0;
  border-radius: 6px;
  background: transparent;
  color: #252a31;
  font: inherit;
  text-align: left;
  white-space: nowrap;
  cursor: pointer;
}
.qy-leaf-card {
  min-width: 0;
}
.qy-leaf-card:hover,
.qy-leaf-card:focus-visible {
  background: #edf4f1;
  color: #087c52;
  outline: none;
}
.qy-leaf-label {
  min-width: 0;
  overflow: hidden;
  text-overflow: ellipsis;
}
.qy-rule-badge {
  display: grid;
  place-items: center;
  width: 21px;
  height: 21px;
  flex: 0 0 21px;
  border-radius: 5px;
  background: #f0f3f5;
  color: #3d4652;
  font-size: 12px;
  font-weight: 600;
}
.qy-leaf-card:hover .qy-rule-badge,
.qy-submenu-item:hover .qy-rule-badge {
  background: #dff1e9;
  color: #087c52;
}
.qy-databar-track {
  position: relative;
  display: block;
  width: 52px;
  height: 7px;
  flex: 0 0 52px;
  overflow: hidden;
  border-radius: 4px;
  background: #eef1f4;
}
.qy-databar-track i {
  display: block;
  height: 100%;
  border-radius: inherit;
  background: var(--qy-bar);
}
.qy-color-scale {
  display: block;
  width: 52px;
  height: 18px;
  flex: 0 0 52px;
  border-radius: 4px;
  border: 1px solid #00000016;
  background: var(--qy-scale);
}
.qy-iconset-preview {
  display: inline-flex;
  align-items: center;
  gap: 2px;
  width: 46px;
  flex: 0 0 46px;
  font-size: 10px;
  line-height: 1;
  letter-spacing: -1px;
}
.qy-iconset-preview i {
  font-style: normal;
}
.qy-iconset-preview i:nth-child(1) { color: #d85b5b; }
.qy-iconset-preview i:nth-child(2) { color: #d79b2c; }
.qy-iconset-preview i:nth-child(3) { color: #36a16d; }

/* Formula function explorer */
.qy-formula-main {
  box-sizing: border-box;
  width: 244px;
  max-width: calc(100vw - 16px);
  max-height: min(72vh, 500px);
  padding: 6px;
  overflow: auto;
  scrollbar-width: thin;
}
.qy-formula-heading {
  display: flex;
  align-items: center;
  gap: 8px;
  padding: 4px 8px 7px;
  border-bottom: 1px solid #eef0f2;
  color: #303640;
  font-size: 13px;
  font-weight: 600;
}
.qy-formula-heading .qy-category-icon {
  width: 20px;
  height: 20px;
  color: var(--qy-accent, #109968);
}
.qy-function-search {
  position: relative;
  margin: 8px 2px 6px;
}
.qy-function-search .qy-svg-icon {
  position: absolute;
  left: 8px;
  top: 50%;
  transform: translateY(-50%);
  width: 16px;
  height: 16px;
  color: #8c939d;
  pointer-events: none;
}
.qy-function-search input {
  box-sizing: border-box;
  width: 100%;
  height: 33px;
  padding: 0 9px 0 29px;
  border: 1px solid #e1e5ea;
  border-radius: 7px;
  outline: none;
  background: #fafbfc;
  color: #252a31;
  font: 13px/1.4 inherit;
}
.qy-function-search input:focus {
  border-color: #51ae8b;
  background: #fff;
  box-shadow: 0 0 0 2px #10996816;
}
.qy-formula-groups {
  display: flex;
  flex-direction: column;
  gap: 1px;
}
.qy-menu-footer {
  margin-top: 6px;
  padding-top: 6px;
  border-top: 1px solid #edf0f2;
}
.qy-menu-footer-action {
  justify-content: flex-start;
}
.qy-menu-footer-action .qy-shortcut {
  margin-left: auto;
  color: #9298a1;
  font-size: 12px;
}
.qy-function-flyout {
  width: 364px;
}
.qy-function-flyout.qy-narrow {
  width: 236px;
}
.qy-function-grid {
  display: grid;
  grid-template-columns: repeat(2, minmax(0, 1fr));
  gap: 3px;
}
.qy-function-grid.qy-one-col {
  grid-template-columns: minmax(0, 1fr);
}
.qy-function-item {
  min-width: 0;
  height: 32px;
  min-height: 32px;
  padding: 0 7px;
  gap: 7px;
}
.qy-fx-mark {
  display: grid;
  place-items: center;
  width: 21px;
  height: 21px;
  flex: 0 0 21px;
  border-radius: 5px;
  background: #f0f3f5;
  color: var(--qy-accent, #11885f);
  font: italic 700 12px/1 Georgia, "Times New Roman", serif;
  letter-spacing: -.4px;
}
.qy-function-item:hover .qy-fx-mark,
.qy-function-item:focus-visible .qy-fx-mark {
  background: #dff1e9;
}
.qy-function-name {
  min-width: 0;
  overflow: hidden;
  text-overflow: ellipsis;
  font-family: "SFMono-Regular", Consolas, "Liberation Mono", monospace;
  font-size: 12.5px;
  letter-spacing: 0;
}
.qy-menu-empty {
  grid-column: 1 / -1;
  padding: 18px 10px;
  color: #8c939d;
  font-size: 12px;
  text-align: center;
}

/* Colour palettes: styles live inside office-ui-color-grid's shadow tree */
.ribbon-popover.color-grid {
  padding: 0;
  overflow: hidden;
}
.ribbon-popover.color-grid office-ui-color-grid {
  display: block;
}

/* Cell styles gallery */
.xve-frame office-ui-gallery[data-office-gallery] .popup[data-gallery-popup] {
  box-sizing: border-box;
  max-width: calc(100vw - 32px) !important;
  max-height: min(74vh, 540px) !important;
  padding: 10px !important;
  overflow: auto !important;
  border: 1px solid #e4e7eb !important;
  border-radius: 10px !important;
  background: #fff !important;
  color: #242933 !important;
  box-shadow: 0 10px 32px #1a2b4021, 0 2px 6px #1a2b4010 !important;
  scrollbar-width: thin;
  font: 13px/1.45 -apple-system, BlinkMacSystemFont, "PingFang SC", "Microsoft YaHei", sans-serif !important;
}
.xve-frame .ribbon-panel .qy-style-panel .qy-style-tile {
  box-sizing: border-box !important;
  display: flex !important;
  align-items: center !important;
  justify-content: center !important;
  width: 100% !important;
  min-width: 0 !important;
  max-width: none !important;
  height: 34px !important;
  min-height: 0 !important;
  padding: 3px 4px !important;
  flex: 1 1 auto !important;
  border: 1px solid transparent !important;
  border-radius: 6px !important;
  background: #fff !important;
  color: inherit !important;
  cursor: pointer;
}
.xve-frame .ribbon-panel .qy-style-panel .qy-style-tile:hover,
.xve-frame .ribbon-panel .qy-style-panel .qy-style-tile:focus-visible {
  border-color: #b8d7ca !important;
  background: #eff7f4 !important;
  outline: none;
}
.xve-frame .ribbon-panel .qy-style-panel .qy-style-tile svg {
  display: block !important;
  width: 100% !important;
  min-width: 0 !important;
  max-width: 100% !important;
  height: 26px !important;
  max-height: 26px !important;
  flex: none !important;
  overflow: visible;
}
.qy-native-hidden {
  display: none !important;
}
.qy-style-panel {
  width: 444px;
  max-width: calc(100vw - 52px);
}
.qy-style-section + .qy-style-section {
  margin-top: 10px;
}
.qy-style-heading {
  margin: 0 2px 5px;
  color: #626a75;
  font-size: 12px;
  font-weight: 600;
  line-height: 18px;
}
.qy-style-grid {
  display: grid;
  grid-template-columns: repeat(4, minmax(0, 1fr));
  gap: 5px;
}
.qy-style-tile {
  box-sizing: border-box;
  display: flex;
  align-items: center;
  justify-content: center;
  min-width: 0;
  height: 34px;
  padding: 3px 4px;
  border: 1px solid transparent;
  border-radius: 6px;
  background: #fff;
  cursor: pointer;
}
.qy-style-tile:hover,
.qy-style-tile:focus-visible {
  border-color: #b8d7ca;
  background: #eff7f4;
  outline: none;
}
.qy-style-tile svg {
  display: block;
  width: 100%;
  height: 26px;
  max-width: 100%;
  overflow: visible;
}

/* Table style gallery */
.ribbon-popover.ribbon-gallery-menu {
  display: grid;
  gap: 5px;
  max-height: min(72vh, 480px);
  padding: 8px;
  overflow: auto;
}
.ribbon-popover.qy-table-gallery {
  display: block;
  box-sizing: border-box;
  width: min(416px, calc(100vw - 16px));
  max-height: min(76vh, 600px) !important;
  padding: 9px 10px;
}
.qy-table-gallery-panel {
  display: grid;
  gap: 8px;
}
.qy-table-gallery-section + .qy-table-gallery-section {
  padding-top: 8px;
  border-top: 1px solid #edf0f2;
}
.qy-table-gallery-heading {
  margin: 0 2px 5px;
  color: #626a75;
  font-size: 12px;
  font-weight: 600;
}
.qy-table-gallery-grid {
  display: grid;
  grid-template-columns: repeat(6, minmax(0, 1fr));
  gap: 5px;
}
.ribbon-popover.qy-table-gallery .ribbon-gallery-item {
  box-sizing: border-box;
  display: grid;
  place-items: center;
  width: auto;
  min-width: 0;
  height: 42px;
  padding: 3px 4px;
  border: 1px solid transparent;
  border-radius: 6px;
  background: #fff;
  cursor: pointer;
}
.ribbon-popover.qy-table-gallery .ribbon-gallery-item:hover,
.ribbon-popover.qy-table-gallery .ribbon-gallery-item:focus-visible {
  border-color: #b8d7ca;
  background: #eff7f4;
  outline: none;
}
.ribbon-popover.qy-table-gallery .ribbon-gallery-preview {
  display: grid;
  place-items: center;
  width: 100%;
  height: 34px;
}
.ribbon-popover.qy-table-gallery .ribbon-gallery-preview svg {
  display: block;
  width: 100%;
  max-width: 56px;
  height: 32px;
}

/* Formula bar autocomplete */
.xve-frame .xg-assist {
  overflow: hidden;
  border: 1px solid #e4e7eb !important;
  border-radius: 10px !important;
  background: #fff !important;
  box-shadow: 0 10px 30px #1a2b4021, 0 2px 6px #1a2b4010 !important;
  color: #252a31 !important;
  font: 13px/1.45 -apple-system, BlinkMacSystemFont, "PingFang SC", "Microsoft YaHei", sans-serif !important;
}
.xve-frame .xg-assist-list {
  box-sizing: border-box;
  min-width: 224px !important;
  max-height: 260px !important;
  margin: 0 !important;
  padding: 6px !important;
  border: 0 !important;
  border-radius: 0 !important;
  background: transparent !important;
  box-shadow: none !important;
  scrollbar-width: thin;
}
.xve-frame .xg-assist-option {
  display: flex !important;
  align-items: center;
  gap: 8px;
  min-height: 32px;
  padding: 0 9px !important;
  border-radius: 6px;
  color: #252a31;
  cursor: pointer !important;
}
.xve-frame .xg-assist-option::before {
  content: "fx";
  display: grid;
  place-items: center;
  width: 21px;
  height: 21px;
  flex: 0 0 21px;
  border-radius: 5px;
  background: #f0f3f5;
  color: #11885f;
  font: italic 700 12px/1 Georgia, "Times New Roman", serif;
  letter-spacing: -.4px;
}
.xve-frame .xg-assist-option:hover {
  background: #f1f4f6 !important;
}
.xve-frame .xg-assist-option[aria-selected="true"] {
  background: #e7f5ee !important;
  color: #087c52 !important;
  font-weight: 600;
}
.xve-frame .xg-assist-option[aria-selected="true"]::before {
  background: #d9efe5;
}
.xve-frame .xg-assist-desc {
  box-sizing: border-box;
  max-width: 370px !important;
  padding: 8px 10px !important;
  border: 0 !important;
  border-top: 1px solid #edf0f2 !important;
  border-radius: 0 !important;
  background: #fafbfc !important;
  color: #67707c !important;
  box-shadow: none !important;
  line-height: 1.5;
}
.xve-frame .xg-assist-tip {
  padding: 8px 10px !important;
  border: 0 !important;
  background: #fff !important;
  box-shadow: none !important;
  color: #303640 !important;
  font-size: 13px;
}
`;

const COLOR_GRID_STYLE = `
:host {
  display: block;
  color: #252a31;
  font: 13px/1.45 -apple-system, BlinkMacSystemFont, "PingFang SC", "Microsoft YaHei", sans-serif;
}
.grid {
  box-sizing: border-box;
  display: grid !important;
  gap: 0 !important;
  width: 254px !important;
  max-width: none !important;
  padding: 7px 10px 8px !important;
}
.heading {
  padding: 9px 2px 5px !important;
  background: transparent !important;
  color: #7a818c !important;
  font-size: 12px !important;
  font-weight: 500 !important;
  line-height: 18px;
}
.cells {
  grid-template-columns: repeat(var(--_columns, 10), 20px) !important;
  gap: 4px !important;
}
.variants {
  gap: 4px !important;
}
.swatch {
  box-sizing: border-box;
  width: 20px !important;
  height: 20px !important;
  aspect-ratio: auto !important;
  padding: 0 !important;
  border: 1px solid #00000025 !important;
  border-radius: 4px !important;
  background: var(--swatch) !important;
  box-shadow: inset 0 0 0 1px #ffffff66;
  cursor: pointer;
  transition: transform .08s ease, box-shadow .08s ease;
}
.swatch:hover:not(:disabled),
.swatch:focus-visible,
.swatch[aria-checked="true"] {
  z-index: 2;
  outline: none !important;
  transform: scale(1.14);
  box-shadow: 0 0 0 1px #fff, 0 0 0 2px #109968 !important;
}
.command {
  box-sizing: border-box;
  display: flex !important;
  align-items: center;
  gap: 8px;
  width: 100%;
  min-height: 32px !important;
  height: 32px;
  margin: 2px 0;
  padding: 0 7px !important;
  border: 0;
  border-radius: 6px;
  background: transparent;
  color: #252a31;
  font: inherit;
  text-align: left;
  cursor: pointer;
}
.command:hover:not(:disabled),
.command:focus-visible {
  background: #edf4f1;
  color: #087c52;
  outline: none;
}
.command::before {
  content: "";
  box-sizing: border-box;
  display: block;
  width: 19px;
  height: 19px;
  flex: 0 0 19px;
  border: 1px solid #c9cfd6;
  border-radius: 4px;
  background: #fff;
}
.command[data-qy-kind="none"]::before {
  background:
    linear-gradient(135deg, transparent 43%, #e05257 44%, #e05257 56%, transparent 57%),
    #fff;
}
.command[data-qy-kind="automatic"]::before {
  content: "A";
  display: grid;
  place-items: center;
  color: #303640;
  font: 700 12px/1 Georgia, serif;
  border-bottom: 3px solid #e05257;
}
.command[data-qy-kind="more"]::before {
  background:
    radial-gradient(circle at 30% 30%, #ed7d31 0 2px, transparent 2.5px),
    radial-gradient(circle at 70% 32%, #4472c4 0 2px, transparent 2.5px),
    radial-gradient(circle at 50% 70%, #70ad47 0 2px, transparent 2.5px),
    #fff;
}
`;

type IconName =
  | 'chevronRight'
  | 'search'
  | 'rule'
  | 'rank'
  | 'dataBar'
  | 'colorScale'
  | 'iconSet'
  | 'newRule'
  | 'clearRule'
  | 'manageRule'
  | 'finance'
  | 'logic'
  | 'text'
  | 'calendar'
  | 'lookup'
  | 'math'
  | 'other'
  | 'fxPlus'
  | 'comment'
  | 'edit'
  | 'trash'
  | 'filter'
  | 'sortAsc'
  | 'sortDesc'
  | 'freeze'
  | 'eraser'
  | 'format'
  | 'dimension'
  | 'eyeOff'
  | 'eye'
  | 'sheet'
  | 'lock'
  | 'image'
  | 'fill'
  | 'pageBreak'
  | 'print'
  | 'database'
  | 'whatIf'
  | 'calculator'
  | 'align'
  | 'arrowLeft'
  | 'arrowRight'
  | 'locate'
  | 'replace';

const ICONS: Record<IconName, string> = {
  chevronRight: '<path d="m7.5 4.7 5.2 5.3-5.2 5.3"/>',
  search: '<circle cx="8.5" cy="8.5" r="4.7"/><path d="m12.1 12.1 4.4 4.4"/>',
  rule:
    '<rect x="3" y="3.5" width="14" height="13" rx="2"/><path d="M3 8h14M7.5 13h5M12.3 10.7 14 13l-1.7 2.3"/>',
  rank:
    '<rect x="3" y="3.5" width="14" height="13" rx="2"/><path d="M6.2 15V7m0 0L4.4 8.8M6.2 7l1.8 1.8M13.8 5v8m0 0 1.8-1.8M13.8 13l-1.8-1.8"/>',
  dataBar:
    '<rect x="3" y="3.5" width="14" height="13" rx="2"/><path d="M5.5 7.5h3M5.5 10h7M5.5 12.5h10" stroke="#2f8ddb"/>',
  colorScale:
    '<rect x="3" y="3.5" width="14" height="13" rx="2"/><rect x="4.8" y="5.3" width="3" height="9.4" rx=".7" fill="#5cb978" stroke="none"/><rect x="8.5" y="5.3" width="3" height="9.4" fill="#ffd75c" stroke="none"/><rect x="12.2" y="5.3" width="3" height="9.4" rx=".7" fill="#f36c6f" stroke="none"/>',
  iconSet:
    '<rect x="3" y="3.5" width="14" height="13" rx="2"/><circle cx="6.2" cy="10" r="1.75" fill="#d85b5b" stroke="none"/><circle cx="10" cy="10" r="1.75" fill="#d79b2c" stroke="none"/><circle cx="13.8" cy="10" r="1.75" fill="#36a16d" stroke="none"/>',
  newRule:
    '<rect x="3" y="3.5" width="14" height="13" rx="2"/><path d="M10 6.5v7M6.5 10h7" stroke="#109968"/>',
  clearRule:
    '<path d="m4 12.7 7.4-7.9 4.7 4.2L9.2 17H5.6L4 15.5zM8.7 9l4.7 4.2"/>',
  manageRule:
    '<path d="M4 6h12M4 10h12M4 14h12"/><circle cx="7.2" cy="6" r="1.7" fill="#fff"/><circle cx="12.7" cy="10" r="1.7" fill="#fff"/><circle cx="8.8" cy="14" r="1.7" fill="#fff"/>',
  finance:
    '<rect x="3" y="5" width="14" height="10" rx="2"/><circle cx="10" cy="10" r="2.1"/><path d="M6 8v4M14 8v4"/>',
  logic:
    '<circle cx="10" cy="10" r="6.1"/><path d="M7 8.2h6M7 11.8h6M11.2 8.2v3.6"/>',
  text: '<path d="M4 5h12M10 5v11M7.2 16h5.6"/>',
  calendar:
    '<rect x="3" y="4.5" width="14" height="12" rx="2"/><path d="M3 8.5h14M7 3v3M13 3v3M6.5 11.5h2M10 11.5h2M13.5 11.5h0"/>',
  lookup:
    '<circle cx="8.5" cy="8.5" r="4.6"/><path d="m12 12 4.5 4.5M6.3 8.5h4.4M8.5 6.3v4.4"/>',
  math: '<path d="M13.5 4H5.7l4.2 6-4.2 6h7.8M5.7 4h7.8"/>',
  other:
    '<rect x="3" y="3" width="6" height="6" rx="1.5"/><rect x="11" y="3" width="6" height="6" rx="1.5"/><rect x="3" y="11" width="6" height="6" rx="1.5"/><rect x="11" y="11" width="6" height="6" rx="1.5"/>',
  fxPlus:
    '<path d="M12.2 3.5H10A2 2 0 0 0 8 5.5v9a2 2 0 0 1-2 2H4.2M5.3 8h5.8M14.3 13v4M12.3 15h4"/>',
  comment:
    '<path d="M4 4.5h12A1.5 1.5 0 0 1 17.5 6v7A1.5 1.5 0 0 1 16 14.5H9l-4.5 3v-3A1.5 1.5 0 0 1 3 13V6A1.5 1.5 0 0 1 4.5 4.5z"/>',
  edit: '<path d="m4 16 1-4.2L13.5 3.3a1.4 1.4 0 0 1 2 0l1.2 1.2a1.4 1.4 0 0 1 0 2L8.2 15zM11.8 5l3.2 3.2"/>',
  trash:
    '<path d="M4.5 6h11M8 6V4h4v2M6 6l.6 10h6.8L14 6M8.5 9v4M11.5 9v4"/>',
  filter: '<path d="M3.5 4.5h13l-5 6v5l-3 1.2v-6.2z"/>',
  sortAsc: '<path d="M7 5v11M4 13l3 3 3-3M12 6h4M12 10h3M12 14h2"/>',
  sortDesc: '<path d="M7 16V5M4 8l3-3 3 3M12 6h2M12 10h3M12 14h4"/>',
  freeze:
    '<rect x="3" y="3.5" width="14" height="13" rx="1.8"/><path d="M3 7.5h14M7.5 3.5v13M11 11l4 4M15 11l-4 4"/>',
  eraser:
    '<path d="m4 12.7 7.4-7.9 4.7 4.2L9.2 17H5.6L4 15.5zM8.7 9l4.7 4.2M10.5 17H17"/>',
  format:
    '<rect x="3.5" y="3.5" width="13" height="13" rx="2"/><path d="M7 13 10 7l3 6M8 11h4M6.5 16h7" stroke="#109968"/>',
  dimension:
    '<path d="M4 5h12M4 15h12M7 3v4M13 3v4M7 13v4M13 13v4M10 7v6m0 0-2-2m2 2 2-2"/>',
  eyeOff:
    '<path d="M3 10s2.6-4.5 7-4.5c1.2 0 2.2.3 3.2.8M17 10s-2.6 4.5-7 4.5c-1.2 0-2.2-.3-3.2-.8M4 4l12 12"/><path d="M8.2 8.2a2.6 2.6 0 0 0 3.6 3.6"/>',
  eye: '<path d="M3 10s2.6-4.5 7-4.5 7 4.5 7 4.5-2.6 4.5-7 4.5S3 10 3 10z"/><circle cx="10" cy="10" r="2.4"/>',
  sheet:
    '<rect x="4" y="3" width="12" height="14" rx="2"/><path d="M4 8h12M4 12h12M8 3v14M12 3v14"/>',
  lock:
    '<rect x="4.5" y="8.5" width="11" height="8" rx="1.8"/><path d="M7 8.5V6a3 3 0 0 1 6 0v2.5M10 11.5v2"/>',
  image:
    '<rect x="3" y="3.5" width="14" height="13" rx="2"/><circle cx="13" cy="7.2" r="1.2"/><path d="m3 14 4-4 3 3 2-2 5 5"/>',
  fill:
    '<path d="m4.5 14 6-9c.5-.7 1.5-.7 2 0l3 4.4c.5.7.3 1.7-.4 2.2l-5.3 4.2a1.6 1.6 0 0 1-2 0L4.5 14zM3 16.5h14"/>',
  pageBreak:
    '<path d="M5 3h10v5H5zM5 12h10v5H5zM2.5 10h3M8 10h4M14.5 10h3"/>',
  print:
    '<path d="M6 3h8v4H6zM4 7h12a2 2 0 0 1 2 2v5h-4M4 14H2v-5a2 2 0 0 1 2-2M6 12h8v5H6z"/>',
  database:
    '<ellipse cx="10" cy="5" rx="6" ry="2.3"/><path d="M4 5v5c0 1.3 2.7 2.3 6 2.3s6-1 6-2.3V5M4 10v5c0 1.3 2.7 2.3 6 2.3s6-1 6-2.3v-5"/>',
  whatIf:
    '<path d="M4 15V9M10 15V5M16 15v-3M3 16h14"/><path d="m3.5 7 3-2 3 3 3-4 4 3"/>',
  calculator:
    '<rect x="4.5" y="2.8" width="11" height="14.4" rx="2"/><path d="M7 6h6v2.5H7zM7.2 11h.1M10 11h.1M12.8 11h.1M7.2 14h.1M10 14h.1M12.8 14h.1"/>',
  align:
    '<path d="M3.5 5h13M3.5 10h9M3.5 15h13M6 10l2-2m-2 2 2 2"/>',
  arrowLeft: '<path d="m15 10-9 0M9.5 6.5 6 10l3.5 3.5"/>',
  arrowRight: '<path d="M5 10h9M10.5 6.5 14 10l-3.5 3.5"/>',
  locate:
    '<circle cx="10" cy="10" r="5"/><circle cx="10" cy="10" r="1.3" fill="currentColor" stroke="none"/><path d="M10 2.5v2M10 15.5v2M2.5 10h2M15.5 10h2"/>',
  replace:
    '<path d="M5 7.5h9M11.5 5 14 7.5 11.5 10M15 12.5H6M8.5 10 6 12.5 8.5 15"/>'
};

const BASELINE_ICONS: Partial<Record<IconName, string>> = {
  rule: '#109968',
  rank: '#337fc9',
  dataBar: '#2f8ddb',
  colorScale: '#d38d20',
  iconSet: '#3a9a65',
  newRule: '#109968',
  clearRule: '#7d8794',
  manageRule: '#109968',
  finance: '#16875d',
  logic: '#4b78c9',
  text: '#c27a2b',
  calendar: '#a55796',
  lookup: '#368b96',
  math: '#d06445',
  other: '#7464a8',
  fxPlus: '#109968',
  comment: '#2d8e9f',
  edit: '#337fc9',
  trash: '#c65454',
  filter: '#2d8e9f',
  sortAsc: '#337fc9',
  sortDesc: '#337fc9',
  freeze: '#2d8e9f',
  eraser: '#c47d25',
  format: '#109968',
  dimension: '#64748b',
  eyeOff: '#64748b',
  eye: '#64748b',
  sheet: '#16875d',
  lock: '#64748b',
  image: '#3b8a73',
  fill: '#c27a2b',
  pageBreak: '#c65454',
  print: '#64748b',
  database: '#337fc9',
  whatIf: '#7464a8',
  calculator: '#64748b',
  align: '#64748b',
  arrowLeft: '#64748b',
  arrowRight: '#64748b',
  locate: '#337fc9',
  replace: '#337fc9'
};

function createIcon(doc: Document, name: IconName, size = 18): SVGSVGElement {
  const svg = doc.createElementNS('http://www.w3.org/2000/svg', 'svg');
  svg.setAttribute('viewBox', '0 0 20 20');
  svg.setAttribute('width', String(size));
  svg.setAttribute('height', String(size));
  svg.setAttribute('fill', 'none');
  svg.setAttribute('stroke', 'currentColor');
  svg.setAttribute('stroke-width', '1.5');
  svg.setAttribute('stroke-linecap', 'round');
  svg.setAttribute('stroke-linejoin', 'round');
  svg.setAttribute('aria-hidden', 'true');
  svg.innerHTML = ICONS[name];
  const accent = BASELINE_ICONS[name];
  if (accent) {
    const first = svg.firstElementChild;
    if (first && !first.hasAttribute('stroke') && name !== 'iconSet' && name !== 'dataBar' && name !== 'colorScale') {
      first.setAttribute('stroke', accent);
    }
  }
  return svg;
}

function iconWrap(doc: Document, name: IconName, size = 18): HTMLElement {
  const span = doc.createElement('span');
  span.className = 'qy-svg-icon';
  span.append(createIcon(doc, name, size));
  return span;
}

function buttonLabel(button: HTMLButtonElement): string {
  const explicit = button.querySelector<HTMLElement>(
    ':scope > span:not(.ribbon-menu-icon):not(.ribbon-menu-shortcut)'
  );
  const text = explicit?.textContent || button.textContent || '';
  return text.replace(/\s+/g, ' ').trim();
}

function buttonShortcut(button: HTMLButtonElement): string {
  return button.querySelector<HTMLElement>('.ribbon-menu-shortcut')?.textContent?.trim() || '';
}

function buttonByLabel(buttons: HTMLButtonElement[]): Map<string, HTMLButtonElement> {
  const map = new Map<string, HTMLButtonElement>();
  for (const button of buttons) {
    const label = buttonLabel(button);
    if (label && !map.has(label)) map.set(label, button);
  }
  return map;
}

function preventFocusLoss(button: HTMLElement) {
  button.addEventListener('mousedown', event => event.preventDefault());
}

function triggerOriginal(button: HTMLButtonElement) {
  button.click();
}

function activeElementIn(node: Node): Element | null {
  const root = node.getRootNode();
  return root instanceof ShadowRoot ? root.activeElement : (root as Document).activeElement;
}

function clampFloatingPanel(panel: HTMLElement, width?: number) {
  const view = panel.ownerDocument.defaultView;
  if (!view) return;
  const apply = () => {
    if (!panel.isConnected) return;
    const rect = panel.getBoundingClientRect();
    if (!rect.width || !rect.height) return;
    if (rect.right > view.innerWidth - 8) {
      panel.style.left = Math.max(8, view.innerWidth - Math.max(width || rect.width, rect.width) - 8) + 'px';
    } else if (rect.left < 8) {
      panel.style.left = '8px';
    }
    const next = panel.getBoundingClientRect();
    if (next.bottom > view.innerHeight - 8) {
      panel.style.top = Math.max(8, view.innerHeight - Math.min(next.height, view.innerHeight - 16) - 8) + 'px';
    } else if (next.top < 8) {
      panel.style.top = '8px';
    }
  };
  requestAnimationFrame(apply);
}

function positionFlyout(panel: HTMLElement, holder: HTMLElement, row: HTMLElement) {
  const view = holder.ownerDocument.defaultView;
  if (!view) return;
  const holderRect = holder.getBoundingClientRect();
  const rowRect = row.getBoundingClientRect();
  const panelRect = panel.getBoundingClientRect();
  const gap = 5;
  const fitsRight = holderRect.right + gap + panelRect.width <= view.innerWidth - 8;
  const left = fitsRight
    ? holderRect.right + gap
    : Math.max(8, holderRect.left - gap - panelRect.width);
  panel.style.left = Math.round(left) + 'px';
  panel.style.top =
    Math.round(Math.max(8, Math.min(rowRect.top, view.innerHeight - panelRect.height - 8))) + 'px';
  panel.style.right = 'auto';
}

const CONDITIONAL_GROUPS: {
  key: string;
  title: string;
  icon: IconName;
  labels: string[];
  layout: 'list' | 'visual' | 'icons';
}[] = [
  {
    key: 'highlight',
    title: '突出显示单元格规则',
    icon: 'rule',
    layout: 'list',
    labels: ['大于...', '小于...', '介于...', '等于...', '文本包含...', '发生日期...', '重复值...']
  },
  {
    key: 'top',
    title: '最前/最后规则',
    icon: 'rank',
    layout: 'list',
    labels: ['前 10 项...', '前 10%...', '最后 10 项...', '最后 10%...', '高于平均值...', '低于平均值...']
  },
  {
    key: 'dataBar',
    title: '数据条',
    icon: 'dataBar',
    layout: 'visual',
    labels: ['蓝色数据条', '绿色数据条', '红色数据条', '橙色数据条', '浅蓝色数据条', '紫色数据条']
  },
  {
    key: 'colorScale',
    title: '色阶',
    icon: 'colorScale',
    layout: 'visual',
    labels: [
      '绿-黄-红色阶',
      '红-黄-绿色阶',
      '绿-白-红色阶',
      '红-白-绿色阶',
      '蓝-白-红色阶',
      '红-白-蓝色阶',
      '白-红色阶',
      '红-白色阶',
      '绿-白色阶',
      '白-绿色阶',
      '绿-黄色阶',
      '黄-绿色阶'
    ]
  },
  {
    key: 'iconSet',
    title: '图标集',
    icon: 'iconSet',
    layout: 'icons',
    labels: [
      '三向箭头(彩色)',
      '三向箭头(灰色)',
      '3 个三角形',
      '四向箭头(彩色)',
      '五向箭头(彩色)',
      '三色交通灯(无边框)',
      '三色交通灯(有边框)',
      '三标志',
      '四色交通灯',
      '三个符号(有圆圈)',
      '三个符号(无圆圈)',
      '三色旗',
      '3 个星形',
      '四等级',
      '五等级',
      '五象限图'
    ]
  },
  {
    key: 'clear',
    title: '清除规则',
    icon: 'clearRule',
    layout: 'list',
    labels: ['清除所选单元格的规则', '清除整个工作表的规则']
  }
];

const DATA_BAR_COLORS: Record<string, string> = {
  蓝色数据条: '#3b82f6',
  绿色数据条: '#16a36a',
  红色数据条: '#e75b5f',
  橙色数据条: '#ee9b2f',
  浅蓝色数据条: '#78c6ee',
  紫色数据条: '#8b6bd9'
};

const COLOR_SCALES: Record<string, string> = {
  '绿-黄-红色阶': 'linear-gradient(90deg,#63be7b,#ffeb84,#f8696b)',
  '红-黄-绿色阶': 'linear-gradient(90deg,#f8696b,#ffeb84,#63be7b)',
  '绿-白-红色阶': 'linear-gradient(90deg,#63be7b,#fff,#f8696b)',
  '红-白-绿色阶': 'linear-gradient(90deg,#f8696b,#fff,#63be7b)',
  '蓝-白-红色阶': 'linear-gradient(90deg,#5d8fe8,#fff,#f8696b)',
  '红-白-蓝色阶': 'linear-gradient(90deg,#f8696b,#fff,#5d8fe8)',
  '白-红色阶': 'linear-gradient(90deg,#fff,#f8696b)',
  '红-白色阶': 'linear-gradient(90deg,#f8696b,#fff)',
  '绿-白色阶': 'linear-gradient(90deg,#63be7b,#fff)',
  '白-绿色阶': 'linear-gradient(90deg,#fff,#63be7b)',
  '绿-黄色阶': 'linear-gradient(90deg,#63be7b,#ffeb84)',
  '黄-绿色阶': 'linear-gradient(90deg,#ffeb84,#63be7b)'
};

function quickRuleBadge(label: string): string {
  if (label.startsWith('大于')) return '>';
  if (label.startsWith('小于')) return '<';
  if (label.startsWith('介于')) return '↔';
  if (label.startsWith('等于')) return '=';
  if (label.includes('文本')) return '文';
  if (label.includes('日期')) return '日';
  if (label.includes('重复')) return '≋';
  if (label.startsWith('前') || label.startsWith('高于')) return '↑';
  if (label.startsWith('最后') || label.startsWith('低于')) return '↓';
  return '≠';
}

function enhanceConditionalFormatting(pop: HTMLElement, doc: Document) {
  const originalButtons = Array.from(pop.querySelectorAll<HTMLButtonElement>('button[role^="menuitem"]'));
  const byLabel = buttonByLabel(originalButtons);
  if (byLabel.size < 20) return;

  pop.dataset.qyEnhanced = 'true';
  pop.classList.add('qy-rich-menu');
  pop.replaceChildren();

  const main = doc.createElement('div');
  main.className = 'qy-rich-main';
  const flyout = doc.createElement('div');
  flyout.className = 'qy-submenu';
  flyout.setAttribute('role', 'menu');
  flyout.hidden = true;
  const rows: HTMLButtonElement[] = [];
  let activeRow: HTMLButtonElement | undefined;
  let activeGroup: (typeof CONDITIONAL_GROUPS)[number] | undefined;
  let closeTimer = 0;

  const closeFlyout = () => {
    flyout.hidden = true;
    activeGroup = undefined;
    for (const row of rows) row.setAttribute('aria-expanded', 'false');
  };

  const openGroup = (group: (typeof CONDITIONAL_GROUPS)[number], row: HTMLButtonElement) => {
    const items = group.labels
      .map(label => ({ label, button: byLabel.get(label) }))
      .filter((item): item is { label: string; button: HTMLButtonElement } => !!item.button);
    if (!items.length) return;
    activeRow = row;
    activeGroup = group;
    for (const item of rows) item.setAttribute('aria-expanded', String(item === row));
    flyout.replaceChildren();
    flyout.className = `qy-submenu qy-cf-flyout qy-${group.layout}`;

    const head = doc.createElement('div');
    head.className = 'qy-submenu-head';
    const title = doc.createElement('span');
    title.textContent = group.title;
    const count = doc.createElement('span');
    count.textContent = `${items.length} 项`;
    head.append(title, count);

    const grid = doc.createElement('div');
    grid.className = 'qy-submenu-grid';
    if (group.layout === 'visual') grid.classList.add('qy-two-col');
    if (group.layout === 'icons') grid.classList.add('qy-two-col');

    for (const item of items) {
      const leaf = doc.createElement('button');
      leaf.type = 'button';
      leaf.setAttribute('role', 'menuitem');
      leaf.title = item.label;
      leaf.setAttribute('aria-label', item.label);

      if (group.layout === 'visual') {
        leaf.className = 'qy-leaf-card';
        const preview = doc.createElement('span');
        if (group.key === 'dataBar') {
          preview.className = 'qy-databar-track';
          preview.style.setProperty('--qy-bar', DATA_BAR_COLORS[item.label] || '#3b82f6');
          const bar = doc.createElement('i');
          const index = Math.max(0, items.findIndex(rowItem => rowItem.label === item.label));
          bar.style.width = [54, 68, 82, 62, 72, 88][index % 6] + '%';
          preview.append(bar);
        } else {
          preview.className = 'qy-color-scale';
          preview.style.setProperty('--qy-scale', COLOR_SCALES[item.label] || '#edf1f4');
        }
        const label = doc.createElement('span');
        label.className = 'qy-leaf-label';
        label.textContent = item.label;
        leaf.append(preview, label);
      } else if (group.layout === 'icons') {
        leaf.className = 'qy-leaf-card';
        const preview = doc.createElement('span');
        preview.className = 'qy-iconset-preview';
        preview.innerHTML = '<i>▲</i><i>●</i><i>▼</i>';
        const label = doc.createElement('span');
        label.className = 'qy-leaf-label';
        label.textContent = item.label;
        leaf.append(preview, label);
      } else {
        leaf.className = 'qy-submenu-item';
        const badge = doc.createElement('span');
        badge.className = 'qy-rule-badge';
        badge.textContent = group.key === 'clear' ? '×' : quickRuleBadge(item.label);
        const label = doc.createElement('span');
        label.className = 'qy-row-label';
        label.textContent = item.label;
        leaf.append(badge, label);
      }

      preventFocusLoss(leaf);
      leaf.addEventListener('click', () => {
        closeTimer = window.setTimeout(() => {
          if (pop.isConnected) triggerOriginal(item.button);
        }, 0);
      });
      grid.append(leaf);
    }

    flyout.append(head, grid);
    flyout.hidden = false;
    requestAnimationFrame(() => positionFlyout(flyout, pop, row));
  };

  for (const group of CONDITIONAL_GROUPS) {
    if (!group.labels.some(label => byLabel.has(label))) continue;
    const row = doc.createElement('button');
    row.type = 'button';
    row.className = 'qy-menu-row';
    row.setAttribute('role', 'menuitem');
    row.setAttribute('aria-haspopup', 'menu');
    row.setAttribute('aria-expanded', 'false');
    const icon = iconWrap(doc, group.icon);
    const label = doc.createElement('span');
    label.className = 'qy-row-label';
    label.textContent = group.title;
    const chevron = doc.createElement('span');
    chevron.className = 'qy-row-chevron';
    chevron.append(createIcon(doc, 'chevronRight', 14));
    row.append(icon, label, chevron);
    preventFocusLoss(row);
    row.addEventListener('pointerenter', event => {
      if (event.pointerType === 'touch') return;
      window.clearTimeout(closeTimer);
      openGroup(group, row);
    });
    row.addEventListener('focus', () => {
      if (!flyout.hidden) openGroup(group, row);
    });
    row.addEventListener('click', () => {
      if (activeGroup === group && !flyout.hidden) closeFlyout();
      else openGroup(group, row);
    });
    rows.push(row);
    main.append(row);
  }

  const separator = doc.createElement('div');
  separator.className = 'qy-menu-separator';
  separator.setAttribute('role', 'separator');
  main.append(separator);

  const directSpecs: { label: string; icon: IconName }[] = [
    { label: '新建规则...', icon: 'newRule' },
    { label: '管理规则...', icon: 'manageRule' }
  ];
  for (const spec of directSpecs) {
    const original = byLabel.get(spec.label);
    if (!original) continue;
    const action = doc.createElement('button');
    action.type = 'button';
    action.className = 'qy-menu-action';
    action.setAttribute('role', 'menuitem');
    action.append(iconWrap(doc, spec.icon));
    const label = doc.createElement('span');
    label.className = 'qy-row-label';
    label.textContent = spec.label;
    action.append(label);
    preventFocusLoss(action);
    action.addEventListener('click', () => triggerOriginal(original));
    main.append(action);
  }

  main.addEventListener('keydown', event => {
    const index = rows.indexOf(activeElementIn(pop) as HTMLButtonElement);
    if (event.key === 'ArrowDown' || event.key === 'ArrowUp') {
      event.preventDefault();
      event.stopPropagation();
      const next = index < 0 ? 0 : (index + (event.key === 'ArrowDown' ? 1 : -1) + rows.length) % rows.length;
      rows[next]?.focus();
    } else if (event.key === 'Home' || event.key === 'End') {
      event.preventDefault();
      event.stopPropagation();
      (event.key === 'Home' ? rows[0] : rows.at(-1))?.focus();
    } else if (event.key === 'ArrowRight' && index >= 0) {
      event.preventDefault();
      event.stopPropagation();
      rows[index].click();
      window.setTimeout(() => flyout.querySelector<HTMLButtonElement>('button:not(:disabled)')?.focus(), 0);
    }
  });
  flyout.addEventListener('keydown', event => {
    const items = Array.from(flyout.querySelectorAll<HTMLButtonElement>('button:not(:disabled)'));
    const index = items.indexOf(activeElementIn(pop) as HTMLButtonElement);
    if (event.key === 'ArrowDown' || event.key === 'ArrowUp') {
      event.preventDefault();
      event.stopPropagation();
      const next = index < 0 ? 0 : (index + (event.key === 'ArrowDown' ? 1 : -1) + items.length) % items.length;
      items[next]?.focus();
    } else if (event.key === 'Home' || event.key === 'End') {
      event.preventDefault();
      event.stopPropagation();
      (event.key === 'Home' ? items[0] : items.at(-1))?.focus();
    } else if (event.key === 'ArrowLeft') {
      event.preventDefault();
      event.stopPropagation();
      closeFlyout();
      activeRow?.focus();
    }
  });

  pop.append(main, flyout);
  requestAnimationFrame(() => {
    if (!pop.isConnected) return;
    const active = activeElementIn(pop);
    if (!active || !pop.contains(active)) rows[0]?.focus({ preventScroll: true });
  });
}

const FUNCTION_GROUPS: Record<string, { title: string; names: string[] }[]> = {
  财务: [
    {
      title: '常用财务',
      names: ['FV', 'PV', 'PMT', 'PPMT', 'IPMT', 'RATE', 'NPER', 'NPV', 'IRR', 'XIRR', 'XNPV', 'MIRR']
    },
    {
      title: '证券与折现',
      names: [
        'PRICE',
        'PRICEDISC',
        'PRICEMAT',
        'YIELD',
        'YIELDDISC',
        'YIELDMAT',
        'DISC',
        'INTRATE',
        'RECEIVED',
        'TBILLPRICE',
        'TBILLYIELD',
        'TBILLEQ',
        'COUPDAYBS',
        'COUPDAYS',
        'COUPDAYSNC',
        'COUPNCD',
        'COUPNUM',
        'COUPPCD',
        'ACCRINT',
        'ACCRINTM',
        'DURATION',
        'MDURATION',
        'PDURATION'
      ]
    },
    {
      title: '折旧与收益率',
      names: [
        'DB',
        'DDB',
        'SLN',
        'SYD',
        'VDB',
        'AMORDEGRC',
        'AMORLINC',
        'EFFECT',
        'NOMINAL',
        'FVSCHEDULE',
        'CUMIPMT',
        'CUMPRINC',
        'RRI',
        'STOCKHISTORY',
        'EUROCONVERT'
      ]
    }
  ],
  逻辑: [
    { title: '条件判断', names: ['IF', 'IFS', 'SWITCH', 'IFERROR', 'IFNA'] },
    { title: '布尔与组合', names: ['AND', 'OR', 'NOT', 'XOR', 'TRUE', 'FALSE'] },
    { title: '数组与 Lambda', names: ['LAMBDA', 'LET', 'BYROW', 'BYCOL', 'MAP', 'REDUCE', 'SCAN', 'MAKEARRAY'] },
    { title: '其他逻辑函数', names: ['ISOMITTED'] }
  ],
  文本: [
    {
      title: '基础文本',
      names: [
        'LEFT',
        'LEFTB',
        'RIGHT',
        'RIGHTB',
        'MID',
        'MIDB',
        'LEN',
        'LENB',
        'LOWER',
        'UPPER',
        'PROPER',
        'TRIM',
        'CLEAN',
        'CONCAT',
        'CONCATENATE',
        'TEXTJOIN',
        'REPT'
      ]
    },
    {
      title: '查找与替换',
      names: [
        'FIND',
        'FINDB',
        'SEARCH',
        'SEARCHB',
        'SUBSTITUTE',
        'REPLACE',
        'REPLACEB',
        'TEXTBEFORE',
        'TEXTAFTER',
        'TEXTSPLIT'
      ]
    },
    {
      title: '格式化与转换',
      names: [
        'TEXT',
        'FIXED',
        'DOLLAR',
        'NUMBERVALUE',
        'VALUE',
        'VALUETOTEXT',
        'ARRAYTOTEXT',
        'CHAR',
        'CODE',
        'UNICHAR',
        'UNICODE',
        'ASC',
        'DBCS'
      ]
    },
    { title: '正则表达式', names: ['REGEXTEST', 'REGEXEXTRACT', 'REGEXREPLACE'] },
    { title: '语言与其他', names: ['BAHTTEXT', 'PHONETIC', 'DETECTLANGUAGE', 'TRANSLATE', 'ENCODEURL', 'TTEST'] }
  ],
  日期与时间: [
    { title: '当前日期与时间', names: ['TODAY', 'NOW', 'DATE', 'TIME', 'DATEVALUE', 'TIMEVALUE'] },
    { title: '日期提取', names: ['YEAR', 'MONTH', 'DAY', 'HOUR', 'MINUTE', 'SECOND', 'WEEKDAY', 'WEEKNUM', 'ISOWEEKNUM'] },
    {
      title: '工作日与周期',
      names: [
        'WORKDAY',
        'WORKDAY.INTL',
        'NETWORKDAYS',
        'NETWORKDAYS.INTL',
        'EDATE',
        'EOMONTH',
        'DAYS',
        'DAYS360',
        'DATEDIF',
        'YEARFRAC'
      ]
    }
  ],
  查找与引用: [
    { title: '查找与匹配', names: ['VLOOKUP', 'HLOOKUP', 'XLOOKUP', 'LOOKUP', 'MATCH', 'XMATCH'] },
    {
      title: '引用与地址',
      names: [
        'INDEX',
        'OFFSET',
        'INDIRECT',
        'ADDRESS',
        'ROW',
        'ROWS',
        'COLUMN',
        'COLUMNS',
        'AREAS',
        'CHOOSE',
        'FORMULATEXT',
        'HYPERLINK',
        'IMAGE',
        'RTD'
      ]
    },
    {
      title: '动态数组',
      names: [
        'FILTER',
        'SORT',
        'SORTBY',
        'UNIQUE',
        'SEQUENCE',
        'RANDARRAY',
        'TAKE',
        'DROP',
        'CHOOSECOLS',
        'CHOOSEROWS',
        'TOCOL',
        'TOROW',
        'HSTACK',
        'VSTACK',
        'WRAPROWS',
        'WRAPCOLS',
        'EXPAND',
        'TRIMRANGE',
        'ANCHORARRAY',
        'SINGLE',
        'PIVOTBY',
        'GROUPBY',
        'FIELDVALUE',
        'COPILOT'
      ]
    }
  ],
  数学与三角函数: [
    {
      title: '求和与取舍',
      names: [
        'SUM',
        'SUMIF',
        'SUMIFS',
        'SUMPRODUCT',
        'SUMSQ',
        'SUMX2MY2',
        'SUMX2PY2',
        'SUMXMY2',
        'PRODUCT',
        'ABS',
        'SIGN',
        'MOD',
        'QUOTIENT',
        'INT',
        'TRUNC',
        'ROUND',
        'ROUNDUP',
        'ROUNDDOWN',
        'MROUND',
        'EVEN',
        'ODD',
        'CEILING',
        'CEILING.MATH',
        'CEILING.PRECISE',
        'FLOOR',
        'FLOOR.MATH',
        'FLOOR.PRECISE',
        'ISO.CEILING'
      ]
    },
    { title: '聚合运算', names: ['SUBTOTAL', 'AGGREGATE', 'MIN', 'MAX'] },
    {
      title: '幂、对数与数论',
      names: [
        'POWER',
        'EXP',
        'LN',
        'LOG',
        'LOG10',
        'SQRT',
        'SQRTPI',
        'FACT',
        'FACTDOUBLE',
        'COMBIN',
        'COMBINA',
        'PERMUT',
        'PERMUTATIONA',
        'MULTINOMIAL',
        'GCD',
        'LCM',
        'PI',
        'RADIANS',
        'DEGREES',
        'ARABIC',
        'ROMAN',
        'BASE',
        'DECIMAL',
        'SERIESSUM',
        'RAND',
        'RANDBETWEEN'
      ]
    },
    {
      title: '三角函数',
      names: [
        'SIN',
        'COS',
        'TAN',
        'ASIN',
        'ACOS',
        'ATAN',
        'ATAN2',
        'SINH',
        'COSH',
        'TANH',
        'ASINH',
        'ACOSH',
        'ATANH',
        'SEC',
        'SECH',
        'CSC',
        'CSCH',
        'COT',
        'COTH',
        'ACOT',
        'ACOTH'
      ]
    },
    { title: '矩阵运算', names: ['MDETERM', 'MINVERSE', 'MMULT', 'MUNIT'] }
  ],
  其他函数: [
    {
      title: '描述统计',
      names: [
        'AVERAGE',
        'AVERAGEA',
        'AVERAGEIF',
        'AVERAGEIFS',
        'COUNT',
        'COUNTA',
        'COUNTBLANK',
        'COUNTIF',
        'COUNTIFS',
        'MAX',
        'MAXA',
        'MAXIFS',
        'MIN',
        'MINA',
        'MINIFS',
        'MEDIAN',
        'MODE',
        'MODE.MULT',
        'MODE.SNGL',
        'LARGE',
        'SMALL',
        'RANK',
        'RANK.AVG',
        'RANK.EQ',
        'PERCENTILE',
        'PERCENTILE.EXC',
        'PERCENTILE.INC',
        'PERCENTRANK',
        'PERCENTRANK.EXC',
        'PERCENTRANK.INC',
        'QUARTILE',
        'QUARTILE.EXC',
        'QUARTILE.INC',
        'STDEV',
        'STDEV.P',
        'STDEV.S',
        'STDEVA',
        'STDEVP',
        'STDEVPA',
        'VAR',
        'VAR.P',
        'VAR.S',
        'VARA',
        'VARP',
        'VARPA',
        'DEVSQ',
        'GEOMEAN',
        'HARMEAN',
        'TRIMMEAN',
        'AVEDEV',
        'KURT',
        'SKEW',
        'SKEW.P',
        'STANDARDIZE'
      ]
    },
    {
      title: '分布与检验',
      names: [
        'NORM.DIST',
        'NORM.INV',
        'NORM.S.DIST',
        'NORM.S.INV',
        'NORMDIST',
        'NORMINV',
        'NORMSDIST',
        'NORMSINV',
        'BINOM.DIST',
        'BINOM.DIST.RANGE',
        'BINOM.INV',
        'BINOMDIST',
        'CHISQ.DIST',
        'CHISQ.DIST.RT',
        'CHISQ.INV',
        'CHISQ.INV.RT',
        'CHISQ.TEST',
        'CHIDIST',
        'CHIINV',
        'CHITEST',
        'T.DIST',
        'T.DIST.2T',
        'T.DIST.RT',
        'T.INV',
        'T.INV.2T',
        'T.TEST',
        'TDIST',
        'TINV',
        'TTEST',
        'F.DIST',
        'F.DIST.RT',
        'F.INV',
        'F.INV.RT',
        'F.TEST',
        'FDIST',
        'FINV',
        'FTEST',
        'POISSON',
        'POISSON.DIST',
        'GAMMA',
        'GAMMA.DIST',
        'GAMMA.INV',
        'GAMMADIST',
        'GAMMAINV',
        'GAMMALN',
        'GAMMALN.PRECISE',
        'BETA.DIST',
        'BETA.INV',
        'BETADIST',
        'BETAINV',
        'EXPON.DIST',
        'EXPONDIST',
        'LOGNORM.DIST',
        'LOGNORM.INV',
        'LOGNORMDIST',
        'LOGINV',
        'WEIBULL',
        'WEIBULL.DIST',
        'HYPGEOM.DIST',
        'HYPGEOMDIST',
        'NEGBINOM.DIST',
        'NEGBINOMDIST',
        'CONFIDENCE',
        'CONFIDENCE.NORM',
        'CONFIDENCE.T',
        'CRITBINOM',
        'FISHER',
        'FISHERINV'
      ]
    },
    {
      title: '预测与相关性',
      names: [
        'FORECAST',
        'FORECAST.ETS',
        'FORECAST.LINEAR',
        'TREND',
        'GROWTH',
        'LINEST',
        'LOGEST',
        'SLOPE',
        'INTERCEPT',
        'CORREL',
        'COVAR',
        'COVARIANCE.P',
        'COVARIANCE.S',
        'PEARSON',
        'RSQ',
        'STEYX',
        'FREQUENCY',
        'PROB'
      ]
    }
  ]
};

const FUNCTION_ALIASES: Record<string, string> = {
  SUM: '求和 合计 加总',
  AVERAGE: '平均 均值',
  IF: '如果 条件 判断',
  IFS: '多条件 判断',
  IFERROR: '错误处理 出错',
  SUMIF: '条件求和',
  SUMIFS: '多条件求和',
  COUNT: '计数 个数',
  COUNTA: '非空计数',
  COUNTIF: '条件计数',
  COUNTIFS: '多条件计数',
  MAX: '最大 最大值',
  MIN: '最小 最小值',
  VLOOKUP: '纵向查找 表格查找 匹配',
  HLOOKUP: '横向查找',
  XLOOKUP: '查找 匹配',
  MATCH: '匹配 位置',
  INDEX: '索引 引用',
  LEFT: '左边 截取 文本',
  RIGHT: '右边 截取 文本',
  MID: '中间 截取 文本',
  LEN: '长度 字符数',
  CONCAT: '连接 合并文本',
  TEXTJOIN: '连接 合并文本 分隔符',
  TEXT: '格式化 文本 格式',
  VALUE: '转数字 数值',
  DATE: '日期 年月日',
  TODAY: '今天 当前日期',
  NOW: '现在 当前时间',
  YEAR: '年',
  MONTH: '月',
  DAY: '日',
  ROUND: '四舍五入 舍入',
  ROUNDUP: '向上舍入 进位',
  ROUNDDOWN: '向下舍入',
  PMT: '贷款 月供 还款',
  NPV: '净现值 折现',
  IRR: '内部收益率',
  AND: '并且 与 逻辑',
  OR: '或者 或 逻辑',
  NOT: '非 取反 逻辑',
  UNIQUE: '唯一值 去重',
  FILTER: '筛选 过滤',
  SORT: '排序',
  SEQUENCE: '序列 连续数字',
  SUBTOTAL: '分类汇总 小计',
  AGGREGATE: '聚合 汇总',
  RANK: '排名 名次',
  TRIM: '去空格 清理文本',
  SUBSTITUTE: '替换 文本',
  FIND: '查找 文本',
  SEARCH: '搜索 查找 文本',
  WEEKDAY: '星期 周几'
};

const FUNCTION_DESCRIPTIONS_ZH: Record<string, string> = {
  SUM: '将所有参数相加。',
  AVERAGE: '返回所有参数的平均值。',
  IF: '根据条件返回不同的结果。',
  IFS: '依次检查多个条件，返回第一个成立条件对应的结果。',
  IFERROR: '公式出错时返回指定的替代值。',
  VLOOKUP: '在区域第一列中查找值，并返回同一行指定列的值。',
  HLOOKUP: '在区域第一行中查找值，并返回同一列指定行的值。',
  XLOOKUP: '在区域或数组中查找匹配项，并返回对应的项目。',
  INDEX: '返回区域或数组中指定位置的值或引用。',
  MATCH: '返回指定项在区域或数组中的相对位置。',
  COUNT: '计算区域中数字的个数。',
  COUNTA: '计算区域中非空单元格的个数。',
  COUNTIF: '计算满足给定条件的单元格个数。',
  COUNTIFS: '计算同时满足多个条件的单元格个数。',
  SUMIF: '按给定条件对单元格求和。',
  SUMIFS: '按多个条件对单元格求和。',
  MAX: '返回一组值中的最大值。',
  MIN: '返回一组值中的最小值。',
  LEFT: '返回文本左侧指定数量的字符。',
  RIGHT: '返回文本右侧指定数量的字符。',
  MID: '从文本指定位置开始返回一段字符。',
  LEN: '返回文本中的字符数。',
  CONCAT: '连接多个文本项。',
  CONCATENATE: '将多个文本项连接成一个文本。',
  TEXTJOIN: '使用分隔符连接文本区域或列表。',
  TEXT: '将数值转换为指定数字格式的文本。',
  VALUE: '将表示数字的文本转换为数字。',
  DATE: '根据年、月、日返回日期。',
  TODAY: '返回当前日期。',
  NOW: '返回当前日期和时间。',
  YEAR: '从日期中提取年份。',
  MONTH: '从日期中提取月份。',
  DAY: '从日期中提取天数。',
  WEEKDAY: '将日期转换为星期几。',
  ROUND: '将数字四舍五入到指定的小数位数。',
  ROUNDUP: '将数字向远离零的方向舍入。',
  ROUNDDOWN: '将数字向零的方向舍入。',
  TRIM: '删除文本首尾空格，并将连续空格保留为一个。',
  SUBSTITUTE: '用新文本替换文本中的指定内容。',
  PMT: '计算贷款的每期付款额。',
  NPV: '按折现率计算一系列现金流的净现值。',
  IRR: '计算一系列现金流的内部收益率。',
  AND: '所有参数为真时返回 TRUE。',
  OR: '任一参数为真时返回 TRUE。',
  NOT: '对逻辑值取反。',
  CHOOSE: '根据位置从值列表中返回一项。',
  UNIQUE: '返回列表或区域中的唯一值。',
  FILTER: '根据条件筛选数组并返回匹配项。',
  SORT: '对区域或数组的内容进行排序。',
  SEQUENCE: '生成连续数字序列。',
  SUBTOTAL: '返回列表或数据库中的分类汇总。',
  AGGREGATE: '返回列表或数据库中的聚合结果。',
  RANK: '返回数字在列表中的排名。',
  AVEDEV: '返回数据点与其平均值之间的平均绝对偏差。',
  AVERAGEA: '返回平均值，文本按 0 计算，逻辑值计入计算。',
  AVERAGEIF: '返回满足给定条件的单元格平均值。',
  AVERAGEIFS: '返回同时满足多个条件的单元格平均值。',
  COUNTBLANK: '计算区域中空白单元格的个数。',
  LARGE: '返回数据集中第 k 个最大值。',
  SMALL: '返回数据集中第 k 个最小值。',
  MEDIAN: '返回一组数字的中位数。',
  MODE: '返回数据集中出现频率最高的值。',
  'MODE.SNGL': '返回数据集中出现频率最高的值。',
  'MODE.MULT': '返回数据集中所有出现频率最高的值。',
  PRODUCT: '将所有参数相乘。',
  SUMPRODUCT: '返回对应数组元素乘积之和。',
  SUMSQ: '返回所有参数的平方和。',
  ABS: '返回数字的绝对值。',
  SIGN: '返回数字的正负号，结果为 1、0 或 -1。',
  INT: '将数字向下舍入到最接近的整数。',
  TRUNC: '将数字截断为整数。',
  MOD: '返回两数相除后的余数。',
  POWER: '返回数字的乘幂。',
  SQRT: '返回正平方根。',
  EXP: '返回 e 的指定次幂。',
  LN: '返回数字的自然对数。',
  LOG: '按指定底数返回数字的对数，默认底数为 10。',
  LOG10: '返回以 10 为底的对数。',
  PI: '返回圆周率 π 的值。',
  FACT: '返回数字的阶乘。',
  GCD: '返回两个或多个整数的最大公约数。',
  LCM: '返回两个或多个整数的最小公倍数。',
  RAND: '返回 0 到 1 之间的随机数。',
  RANDBETWEEN: '返回两个指定数之间的随机整数。',
  SIN: '返回角度的正弦值。',
  COS: '返回角度的余弦值。',
  TAN: '返回角度的正切值。',
  ASIN: '返回数字的反正弦值。',
  ACOS: '返回数字的反余弦值。',
  ATAN: '返回数字的反正切值。',
  ATAN2: '根据 x、y 坐标返回反正切值。',
  RADIANS: '将角度转换为弧度。',
  DEGREES: '将弧度转换为角度。',
  EXACT: '区分大小写比较两个文本是否完全相同。',
  FIND: '区分大小写查找文本在另一文本中的位置。',
  SEARCH: '不区分大小写查找文本在另一文本中的位置。',
  REPLACE: '用新文本替换文本中指定位置的内容。',
  REPT: '将文本重复指定次数。',
  LOWER: '将文本转换为小写。',
  UPPER: '将文本转换为大写。',
  PROPER: '将文本中每个单词的首字母转换为大写。',
  CLEAN: '删除文本中的不可打印字符。',
  CHAR: '返回指定字符编码对应的字符。',
  CODE: '返回文本首字符的编码。',
  UNICHAR: '返回 Unicode 编码对应的字符。',
  UNICODE: '返回文本首字符的 Unicode 编码。',
  FIXED: '将数字按指定小数位数格式化为文本。',
  DOLLAR: '将数字转换为带货币符号的文本。',
  NUMBERVALUE: '按指定分隔符将文本转换为数字。',
  TEXTAFTER: '返回分隔符之后的文本。',
  TEXTBEFORE: '返回分隔符之前的文本。',
  TEXTSPLIT: '按指定分隔符拆分文本。',
  ARRAYTOTEXT: '将数组转换为文本。',
  VALUETOTEXT: '将任意值转换为文本。',
  REGEXTEST: '检查文本是否匹配正则表达式。',
  REGEXEXTRACT: '提取文本中匹配正则表达式的内容。',
  REGEXREPLACE: '使用正则表达式替换文本内容。',
  DETECTLANGUAGE: '识别文本所使用的语言。',
  TRANSLATE: '将文本翻译为指定语言。',
  ENCODEURL: '对文本进行 URL 编码。',
  SWITCH: '将表达式与多个值比较并返回对应结果。',
  IFNA: '结果值为 #N/A 时返回指定的替代值。',
  TRUE: '返回逻辑值 TRUE。',
  FALSE: '返回逻辑值 FALSE。',
  XOR: '当为真的参数个数为奇数时返回 TRUE。',
  LAMBDA: '创建可重复使用的自定义函数。',
  LET: '为计算结果指定名称并在公式中复用。',
  BYROW: '对数组的每一行应用 LAMBDA 并返回结果列。',
  BYCOL: '对数组的每一列应用 LAMBDA 并返回结果行。',
  MAP: '对数组中的每个值应用 LAMBDA。',
  REDUCE: '将数组归约为一个累计值。',
  SCAN: '返回数组归约过程的中间累计值。',
  MAKEARRAY: '通过调用 LAMBDA 创建指定大小的数组。',
  ISOMITTED: '判断 LAMBDA 参数是否被省略。',
  DATEVALUE: '将日期文本转换为日期序列号。',
  TIME: '根据时、分、秒返回时间。',
  TIMEVALUE: '将时间文本转换为时间序列号。',
  HOUR: '从时间中提取小时。',
  MINUTE: '从时间中提取分钟。',
  SECOND: '从时间中提取秒数。',
  DAYS: '返回两个日期之间的天数。',
  DAYS360: '按一年 360 天计算两个日期之间的天数。',
  DATEDIF: '计算两个日期之间的年数、月数或天数。',
  EDATE: '返回指定月份数之前或之后的日期。',
  EOMONTH: '返回指定月份之前或之后最后一天的日期。',
  WEEKNUM: '返回日期在一年中的周数。',
  ISOWEEKNUM: '返回日期对应的 ISO 周数。',
  WORKDAY: '返回指定工作日之前或之后的日期。',
  'WORKDAY.INTL': '使用自定义周末规则返回工作日日期。',
  NETWORKDAYS: '返回两个日期之间的工作日天数。',
  'NETWORKDAYS.INTL': '使用自定义周末规则计算工作日天数。',
  YEARFRAC: '返回两个日期之间天数占全年的比例。',
  ADDRESS: '以文本形式返回单元格地址。',
  AREAS: '返回引用中包含的区域个数。',
  ROW: '返回引用的行号。',
  ROWS: '返回引用或数组的行数。',
  COLUMN: '返回引用的列号。',
  COLUMNS: '返回引用或数组的列数。',
  OFFSET: '返回以指定引用为基准偏移后的引用。',
  INDIRECT: '返回由文本指定的引用。',
  LOOKUP: '在向量或数组中查找值。',
  XMATCH: '返回项目在数组中的位置，支持灵活匹配。',
  SORTBY: '按其他数组中的值对数组排序。',
  RANDARRAY: '返回指定大小的随机数数组。',
  TAKE: '返回数组开头或末尾指定数量的行或列。',
  DROP: '删除数组开头或末尾指定数量的行或列。',
  CHOOSECOLS: '返回数组中指定的列。',
  CHOOSEROWS: '返回数组中指定的行。',
  TOCOL: '将数组转换为单列。',
  TOROW: '将数组转换为单行。',
  HSTACK: '将多个数组按列水平堆叠。',
  VSTACK: '将多个数组按行垂直堆叠。',
  WRAPROWS: '将向量按行换行组成二维数组。',
  WRAPCOLS: '将向量按列换行组成二维数组。',
  TRANSPOSE: '返回数组的转置结果。',
  EXPAND: '按指定行列数扩展数组。',
  TRIMRANGE: '删除区域开头或末尾的空白行列。',
  ANCHORARRAY: '返回动态数组的溢出区域。',
  SINGLE: '返回数组的单个值，相当于隐式交集。',
  FORMULATEXT: '以文本形式返回单元格中的公式。',
  HYPERLINK: '创建可单击跳转的链接。',
  IMAGE: '插入由网址指定的图片。',
  GROUPBY: '按行字段对数据分组并汇总。',
  PIVOTBY: '按行列字段对数据分组并生成汇总表。',
  'STDEV': '返回样本标准差。',
  'STDEV.S': '返回样本标准差。',
  'STDEV.P': '返回总体标准差。',
  'STDEVA': '计算样本标准差，文本计为 0，逻辑值计入。',
  'STDEVP': '返回总体标准差。',
  'STDEVPA': '计算总体标准差，文本计为 0，逻辑值计入。',
  'VAR': '返回样本方差。',
  'VAR.S': '返回样本方差。',
  'VAR.P': '返回总体方差。',
  'VARA': '计算样本方差，文本计为 0，逻辑值计入。',
  'VARP': '返回总体方差。',
  'VARPA': '计算总体方差，文本计为 0，逻辑值计入。',
  'DEVSQ': '返回各数据点与平均值偏差的平方和。',
  'GEOMEAN': '返回数据的几何平均值。',
  'HARMEAN': '返回数据的调和平均值。',
  'TRIMMEAN': '返回去除首尾极端值后的平均值。',
  'STANDARDIZE': '将数值转换为指定平均值和标准差下的标准分数。',
  'PERCENTILE.INC': '返回数据集中第 k 个百分位数。',
  'QUARTILE.INC': '返回数据的四分位数。',
  'NORM.DIST': '返回正态分布的概率。',
  'NORM.INV': '返回正态累积分布的反函数值。',
  'NORM.S.DIST': '返回标准正态分布的概率。',
  'NORM.S.INV': '返回标准正态累积分布的反函数值。',
  'CORREL': '返回两组数据的相关系数。',
  'COVARIANCE.P': '返回总体协方差。',
  'COVARIANCE.S': '返回样本协方差。',
  'PEARSON': '返回两组数据的皮尔逊相关系数。',
  'FORECAST': '根据线性趋势预测值。',
  'FORECAST.LINEAR': '根据线性趋势预测值。',
  'TREND': '返回沿线性趋势的预测值。',
  'GROWTH': '返回沿指数趋势的预测值。',
  'SLOPE': '返回线性回归直线的斜率。',
  'INTERCEPT': '返回线性回归直线的截距。',
  'RSQ': '返回皮尔逊相关系数的平方。',
  'FREQUENCY': '返回数据在各区间出现的频率。',
  'PROB': '返回数值落在指定范围内的概率。',
  'FV': '计算投资的未来值。',
  'PV': '计算投资的现值。',
  'PPMT': '计算给定期间的本金偿还额。',
  'IPMT': '计算给定期间的利息偿还额。',
  'RATE': '计算年金的每期利率。',
  'NPER': '计算投资或贷款的总期数。',
  'XIRR': '计算不规则现金流的内部收益率。',
  'XNPV': '计算不规则现金流的净现值。',
  'MIRR': '计算修正内部收益率。',
  'SLN': '返回资产在一个期间内的直线折旧额。',
  'SYD': '返回资产按年限总和法计算的折旧额。',
  'DB': '返回资产按固定余额递减法计算的折旧额。',
  'DDB': '返回资产按双倍余额递减法计算的折旧额。',
  'EFFECT': '返回实际年利率。',
  'NOMINAL': '返回名义年利率。'
};

const CATEGORY_META: Record<string, { icon: IconName; accent: string }> = {
  财务: { icon: 'finance', accent: '#16875d' },
  逻辑: { icon: 'logic', accent: '#4b78c9' },
  文本: { icon: 'text', accent: '#c27a2b' },
  日期与时间: { icon: 'calendar', accent: '#a55796' },
  查找与引用: { icon: 'lookup', accent: '#368b96' },
  数学与三角函数: { icon: 'math', accent: '#d06445' },
  其他函数: { icon: 'other', accent: '#7464a8' }
};

function matchesFunction(name: string, query: string): boolean {
  if (!query) return true;
  const lower = query.toLowerCase();
  return name.toLowerCase().includes(lower) || (FUNCTION_ALIASES[name] || '').includes(query);
}

function enhanceFormulaMenu(pop: HTMLElement, doc: Document, category: string) {
  const originalButtons = Array.from(pop.querySelectorAll<HTMLButtonElement>('button[role^="menuitem"]'));
  const byName = new Map<string, HTMLButtonElement>();
  let insertFunction: HTMLButtonElement | undefined;
  for (const button of originalButtons) {
    const label = buttonLabel(button);
    if (/^[A-Z][A-Z0-9._]*$/.test(label)) {
      if (!byName.has(label)) byName.set(label, button);
    } else if (label.includes('插入函数')) {
      insertFunction = button;
    }
  }
  if (byName.size < 3) return;

  const allNames = [...byName.keys()];
  const groups: { title: string; names: string[] }[] = [];
  const used = new Set<string>();
  for (const spec of FUNCTION_GROUPS[category] ?? []) {
    const names = spec.names.filter(name => byName.has(name) && !used.has(name));
    if (!names.length) continue;
    names.forEach(name => used.add(name));
    groups.push({ title: spec.title, names });
  }
  const remaining = allNames.filter(name => !used.has(name));
  if (remaining.length) {
    groups.push({
      title: category === '其他函数' ? '工程与其他函数' : `其他${category}函数`,
      names: remaining
    });
  }

  pop.dataset.qyEnhanced = 'true';
  pop.classList.add('qy-rich-menu');
  const meta = CATEGORY_META[category] ?? { icon: 'fxPlus' as IconName, accent: '#109968' };
  pop.style.setProperty('--qy-accent', meta.accent);
  pop.replaceChildren();

  const main = doc.createElement('div');
  main.className = 'qy-formula-main';
  const heading = doc.createElement('div');
  heading.className = 'qy-formula-heading';
  heading.append(iconWrap(doc, meta.icon));
  const headingLabel = doc.createElement('span');
  headingLabel.textContent = `${category}函数`;
  heading.append(headingLabel);

  const search = doc.createElement('label');
  search.className = 'qy-function-search';
  search.append(iconWrap(doc, 'search', 16));
  const input = doc.createElement('input');
  input.type = 'search';
  input.autocomplete = 'off';
  input.spellcheck = false;
  input.placeholder = '搜索函数';
  input.setAttribute('aria-label', '搜索函数');
  search.append(input);

  const groupList = doc.createElement('div');
  groupList.className = 'qy-formula-groups';
  const rows: HTMLButtonElement[] = [];
  const flyout = doc.createElement('div');
  flyout.className = 'qy-submenu qy-function-flyout';
  flyout.setAttribute('role', 'menu');
  flyout.hidden = true;
  let activeGroup: { title: string; names: string[] } | undefined;
  let activeRow: HTMLButtonElement | undefined;

  const positionCurrentFlyout = () => {
    if (!flyout.hidden && activeRow) {
      requestAnimationFrame(() => {
        if (!flyout.hidden && activeRow) positionFlyout(flyout, pop, activeRow);
      });
    }
  };

  const renderFunctions = (title: string, names: string[]) => {
    flyout.replaceChildren();
    flyout.classList.toggle('qy-narrow', names.length <= 8);
    const head = doc.createElement('div');
    head.className = 'qy-submenu-head';
    const titleSpan = doc.createElement('span');
    titleSpan.textContent = title;
    const count = doc.createElement('span');
    count.textContent = `${names.length} 个`;
    head.append(titleSpan, count);

    const grid = doc.createElement('div');
    grid.className = 'qy-function-grid';
    if (names.length <= 8) grid.classList.add('qy-one-col');
    for (const name of names) {
      const button = byName.get(name);
      if (!button) continue;
      const item = doc.createElement('button');
      item.type = 'button';
      item.className = 'qy-function-item';
      item.setAttribute('role', 'menuitem');
      item.title = name;
      const mark = doc.createElement('span');
      mark.className = 'qy-fx-mark';
      mark.textContent = 'fx';
      const text = doc.createElement('span');
      text.className = 'qy-function-name';
      text.textContent = name;
      item.append(mark, text);
      preventFocusLoss(item);
      item.addEventListener('click', () => triggerOriginal(button));
      grid.append(item);
    }
    if (!grid.childElementCount) {
      const empty = doc.createElement('div');
      empty.className = 'qy-menu-empty';
      empty.textContent = '未找到匹配函数';
      grid.append(empty);
    }
    flyout.append(head, grid);
    flyout.hidden = false;
    positionCurrentFlyout();
  };

  const openGroup = (group: { title: string; names: string[] }, row: HTMLButtonElement) => {
    activeGroup = group;
    activeRow = row;
    for (const item of rows) item.setAttribute('aria-expanded', String(item === row));
    renderFunctions(group.title, group.names);
  };

  input.addEventListener('input', () => {
    const query = input.value.trim();
    if (!query) {
      if (activeGroup && activeRow) openGroup(activeGroup, activeRow);
      else {
        flyout.hidden = true;
        activeGroup = undefined;
      }
      return;
    }
    const matches = allNames.filter(name => matchesFunction(name, query));
    activeRow = activeRow || rows[0];
    renderFunctions('搜索结果', matches);
  });
  input.addEventListener('keydown', event => {
    if (['ArrowDown', 'ArrowUp', 'Home', 'End'].includes(event.key)) {
      event.preventDefault();
      event.stopPropagation();
      if (event.key === 'ArrowDown') {
        if (flyout.hidden && activeGroup && activeRow) openGroup(activeGroup, activeRow);
        flyout.querySelector<HTMLButtonElement>('button:not(:disabled)')?.focus();
      }
    } else if (event.key === 'Enter') {
      const first = flyout.querySelector<HTMLButtonElement>('button:not(:disabled)');
      if (first) {
        event.preventDefault();
        event.stopPropagation();
        first.click();
      } else if (activeGroup && activeRow) {
        event.preventDefault();
        openGroup(activeGroup, activeRow);
      }
    }
  });

  for (const group of groups) {
    const row = doc.createElement('button');
    row.type = 'button';
    row.className = 'qy-menu-row';
    row.setAttribute('role', 'menuitem');
    row.setAttribute('aria-haspopup', 'menu');
    row.setAttribute('aria-expanded', 'false');
    row.append(iconWrap(doc, meta.icon));
    const label = doc.createElement('span');
    label.className = 'qy-row-label';
    label.textContent = group.title;
    const chevron = doc.createElement('span');
    chevron.className = 'qy-row-chevron';
    chevron.append(createIcon(doc, 'chevronRight', 14));
    row.append(label, chevron);
    preventFocusLoss(row);
    row.addEventListener('pointerenter', event => {
      if (event.pointerType === 'touch') return;
      if (!input.value.trim()) openGroup(group, row);
    });
    row.addEventListener('click', () => openGroup(group, row));
    rows.push(row);
    groupList.append(row);
  }

  const footer = doc.createElement('div');
  footer.className = 'qy-menu-footer';
  if (insertFunction) {
    const button = doc.createElement('button');
    button.type = 'button';
    button.className = 'qy-menu-footer-action';
    button.setAttribute('role', 'menuitem');
    button.append(iconWrap(doc, 'fxPlus'));
    const label = doc.createElement('span');
    label.className = 'qy-row-label';
    label.textContent = buttonLabel(insertFunction) || '插入函数';
    button.append(label);
    const shortcut = buttonShortcut(insertFunction);
    if (shortcut) {
      const keys = doc.createElement('span');
      keys.className = 'qy-shortcut';
      keys.textContent = shortcut;
      button.append(keys);
    }
    preventFocusLoss(button);
    button.addEventListener('click', () => triggerOriginal(insertFunction!));
    footer.append(button);
  }

  const navigate = (event: KeyboardEvent, container: HTMLElement) => {
    const buttons = Array.from(container.querySelectorAll<HTMLButtonElement>('button:not(:disabled)'));
    const index = buttons.indexOf(activeElementIn(pop) as HTMLButtonElement);
    if (event.key === 'ArrowDown' || event.key === 'ArrowUp') {
      event.preventDefault();
      event.stopPropagation();
      const step = event.key === 'ArrowDown' ? 1 : -1;
      const next = index < 0 ? 0 : (index + step + buttons.length) % buttons.length;
      buttons[next]?.focus();
    } else if (event.key === 'Home' || event.key === 'End') {
      event.preventDefault();
      event.stopPropagation();
      (event.key === 'Home' ? buttons[0] : buttons.at(-1))?.focus();
    } else if (event.key === 'ArrowLeft' && container === flyout) {
      event.preventDefault();
      event.stopPropagation();
      flyout.hidden = true;
      for (const item of rows) item.setAttribute('aria-expanded', 'false');
      activeRow?.focus();
    }
  };
  groupList.addEventListener('keydown', event => navigate(event, groupList));
  groupList.addEventListener('keydown', event => {
    if (event.key !== 'ArrowRight') return;
    const row = rows.find(item => item === activeElementIn(pop));
    if (!row) return;
    event.preventDefault();
    event.stopPropagation();
    row.click();
    flyout.querySelector<HTMLButtonElement>('button:not(:disabled)')?.focus();
  });
  flyout.addEventListener('keydown', event => navigate(event, flyout));

  main.append(heading, search, groupList);
  if (insertFunction) main.append(footer);
  pop.append(main, flyout);
  requestAnimationFrame(() => {
    if (!pop.isConnected) return;
    const active = activeElementIn(pop);
    if (!active || !pop.contains(active)) rows[0]?.focus({ preventScroll: true });
  });
}

const MENU_SEPARATORS: Record<string, string[]> = {
  清除: ['清除格式'],
  排序和筛选: ['筛选', '清除'],
  图片: ['转换为单元格图片'],
  冻结窗格: ['取消冻结窗格'],
  查找和选择: ['公式'],
  方向: ['设置单元格对齐方式'],
  填充: ['序列...'],
  格式: ['隐藏行', '重命名工作表', '保护工作表', '设置单元格格式...'],
  分页符: ['删除行分页符', '重置所有分页符'],
  批注: ['上一条批注', '显示/隐藏批注', '转换为注释'],
  大小: ['其他纸张大小...']
};

function menuIconFor(label: string): IconName | undefined {
  if (/新建批注|添加批注/.test(label)) return 'comment';
  if (/删除|清除超链接/.test(label) && !/清除规则/.test(label)) return 'trash';
  if (/编辑/.test(label)) return 'edit';
  if (/查找|搜索/.test(label)) return 'search';
  if (/替换/.test(label)) return 'replace';
  if (/转到|定位/.test(label)) return 'locate';
  if (/筛选|重新应用/.test(label)) return 'filter';
  if (/升序/.test(label)) return 'sortAsc';
  if (/降序|排序/.test(label)) return 'sortDesc';
  if (/取消冻结/.test(label)) return 'freeze';
  if (/冻结/.test(label)) return 'freeze';
  if (/清除/.test(label)) return 'eraser';
  if (/设置单元格格式|格式/.test(label)) return 'format';
  if (/行高|列宽|自动调整|默认宽度/.test(label)) return 'dimension';
  if (/取消隐藏|显示所有/.test(label)) return 'eye';
  if (/隐藏/.test(label)) return 'eyeOff';
  if (/重命名|工作表|移动或复制/.test(label)) return 'sheet';
  if (/保护|锁定/.test(label)) return 'lock';
  if (/图片|置于|转换/.test(label)) return 'image';
  if (/序列|填充/.test(label)) return 'fill';
  if (/分页/.test(label)) return 'pageBreak';
  if (/打印/.test(label)) return 'print';
  if (/数据库|数据表|获取数据|从文本|从工作簿|网站/.test(label)) return 'database';
  if (/模拟|方案|变量求解/.test(label)) return 'whatIf';
  if (/自动|手动|计算/.test(label)) return 'calculator';
  if (/对齐|方向|旋转|文字/.test(label)) return 'align';
  if (/上一条|向左|逆时针/.test(label)) return 'arrowLeft';
  if (/下一条|向右|顺时针/.test(label)) return 'arrowRight';
  return undefined;
}

function enhanceStandardMenu(pop: HTMLElement, doc: Document) {
  pop.dataset.qyEnhanced = 'true';
  pop.classList.add('qy-standard-menu');
  const buttons = Array.from(pop.querySelectorAll<HTMLButtonElement>('button[role^="menuitem"]'));
  const byLabel = new Map<string, HTMLButtonElement>();
  for (const button of buttons) {
    const clean = buttonLabel(button);
    if (clean && !byLabel.has(clean)) byLabel.set(clean, button);
    const iconName = menuIconFor(clean);
    if (!iconName) continue;
    const holder = button.querySelector<HTMLElement>('.ribbon-menu-icon');
    const icon = iconWrap(doc, iconName);
    if (holder) holder.replaceWith(icon);
    else button.prepend(icon);
  }
  const title = (pop.getAttribute('aria-label') || '').trim();
  const breaks = MENU_SEPARATORS[title] ?? [];
  for (const beforeLabel of breaks) {
    const target = byLabel.get(beforeLabel);
    if (!target || target.previousElementSibling?.classList.contains('qy-menu-separator')) continue;
    const separator = doc.createElement('div');
    separator.className = 'qy-menu-separator';
    separator.setAttribute('role', 'separator');
    target.before(separator);
  }
}

function enhanceTableGallery(pop: HTMLElement, doc: Document) {
  const items = Array.from(pop.querySelectorAll<HTMLButtonElement>(':scope > .ribbon-gallery-item'));
  if (items.length < 10) return;
  pop.dataset.qyEnhanced = 'true';
  pop.classList.add('qy-table-gallery');
  pop.replaceChildren();

  const sections: { title: string; match: RegExp; items: HTMLButtonElement[] }[] = [
    { title: '浅色', match: /^浅色样式/, items: [] },
    { title: '中等深浅', match: /^中样式/, items: [] },
    { title: '深色', match: /^深色样式/, items: [] }
  ];
  for (const item of items) {
    const label = item.getAttribute('aria-label') || item.title || '';
    const section = sections.find(entry => entry.match.test(label));
    if (section) section.items.push(item);
  }
  const panel = doc.createElement('div');
  panel.className = 'qy-table-gallery-panel';
  for (const section of sections) {
    if (!section.items.length) continue;
    const wrapper = doc.createElement('section');
    wrapper.className = 'qy-table-gallery-section';
    const heading = doc.createElement('div');
    heading.className = 'qy-table-gallery-heading';
    heading.textContent = section.title;
    const grid = doc.createElement('div');
    grid.className = 'qy-table-gallery-grid';
    grid.append(...section.items);
    wrapper.append(heading, grid);
    panel.append(wrapper);
  }
  pop.append(panel);
  clampFloatingPanel(pop, 416);
}

function filterFontList(pop: HTMLElement) {
  const input = pop.querySelector<HTMLInputElement>('.qy-list-search input');
  const empty = pop.querySelector<HTMLElement>('.qy-list-empty');
  const options = Array.from(pop.querySelectorAll<HTMLButtonElement>(':scope > [role="option"]'));
  if (!input) return;
  const query = input.value.trim().toLocaleLowerCase();
  let visible = 0;
  for (const option of options) {
    const matched = !query || (option.textContent || '').toLocaleLowerCase().includes(query);
    option.classList.toggle('qy-option-hidden', !matched);
    if (matched) visible++;
  }
  if (empty) empty.hidden = visible > 0;
}

function enhanceRibbonList(pop: HTMLElement, doc: Document) {
  const options = Array.from(pop.querySelectorAll<HTMLButtonElement>(':scope > [role="option"]'));
  if (!options.length) return;
  const sizeList = options.length >= 6 && options.every(option => /^\d+(?:\.\d+)?$/.test((option.textContent || '').trim()));
  pop.classList.toggle('qy-size-list', sizeList);
  if (sizeList) {
    pop.dataset.qyEnhanced = 'true';
    return;
  }

  let search = pop.querySelector<HTMLElement>('.qy-list-search');
  if (!search) {
    search = doc.createElement('div');
    search.className = 'qy-list-search';
    const box = doc.createElement('div');
    box.className = 'qy-list-search-box';
    box.append(iconWrap(doc, 'search', 16));
    const input = doc.createElement('input');
    input.type = 'search';
    input.autocomplete = 'off';
    input.spellcheck = false;
    input.placeholder = '搜索字体';
    input.setAttribute('aria-label', '搜索字体');
    box.append(input);
    search.append(box);
    pop.prepend(search);
    const empty = doc.createElement('div');
    empty.className = 'qy-list-empty';
    empty.textContent = '未找到匹配字体';
    empty.hidden = true;
    pop.append(empty);
    input.addEventListener('input', () => filterFontList(pop));
    input.addEventListener('keydown', event => {
      if (event.key === 'ArrowDown') {
        const first = pop.querySelector<HTMLButtonElement>(':scope > [role="option"]:not(.qy-option-hidden)');
        if (first) {
          event.preventDefault();
          event.stopPropagation();
          first.focus();
        }
      } else if (event.key === 'Enter') {
        const first = pop.querySelector<HTMLButtonElement>(':scope > [role="option"]:not(.qy-option-hidden)');
        if (first) {
          event.preventDefault();
          first.click();
        }
      }
    });
  }
  if (pop.firstElementChild !== search) pop.prepend(search);
  pop.dataset.qyEnhanced = 'true';
  filterFontList(pop);
}

const CELL_STYLE_GROUPS: { title: string; items: string[] }[] = [
  { title: '好、差和适中', items: ['Normal', 'Bad', 'Good', 'Neutral'] },
  {
    title: '数据和模型',
    items: ['Calculation', 'Check Cell', 'Explanatory Text', 'Input', 'Linked Cell', 'Note', 'Output', 'Warning Text']
  },
  { title: '标题', items: ['Heading 1', 'Heading 2', 'Heading 3', 'Heading 4', 'Title'] },
  {
    title: '主题单元格样式',
    items: [
      'Total',
      'Accent1',
      '20% - Accent1',
      '40% - Accent1',
      '60% - Accent1',
      'Accent2',
      '20% - Accent2',
      '40% - Accent2',
      '60% - Accent2',
      'Accent3',
      '20% - Accent3',
      '40% - Accent3',
      '60% - Accent3',
      'Accent4',
      '20% - Accent4',
      '40% - Accent4',
      '60% - Accent4',
      'Accent5',
      '20% - Accent5',
      '40% - Accent5',
      '60% - Accent5',
      'Accent6',
      '20% - Accent6',
      '40% - Accent6',
      '60% - Accent6'
    ]
  },
  {
    title: '数字格式',
    items: ['Comma', 'Comma [0]', 'Currency', 'Currency [0]', 'Percent', 'Hyperlink', 'Followed Hyperlink']
  }
];

function enhanceCellStylesPopup(pop: HTMLElement, doc: Document) {
  if (pop.dataset.qyEnhanced === 'true') return;
  const items = Array.from(pop.querySelectorAll<HTMLButtonElement>('button[data-gallery-item]'));
  if (!items.length) return;
  pop.dataset.qyEnhanced = 'true';

  const native = pop.querySelector<HTMLElement>(':scope > .section');
  native?.classList.add('qy-native-hidden');

  const panel = doc.createElement('div');
  panel.className = 'qy-style-panel';
  panel.setAttribute('role', 'group');
  panel.setAttribute('aria-label', '单元格样式');
  const byId = new Map(items.map(item => [item.dataset.galleryItem || '', item]));
  const used = new Set<string>();

  const addSection = (title: string, originals: HTMLButtonElement[]) => {
    if (!originals.length) return;
    const section = doc.createElement('section');
    section.className = 'qy-style-section';
    const heading = doc.createElement('div');
    heading.className = 'qy-style-heading';
    heading.textContent = title;
    const grid = doc.createElement('div');
    grid.className = 'qy-style-grid';
    for (const original of originals) {
      const button = doc.createElement('button');
      button.type = 'button';
      button.className = 'qy-style-tile';
      button.title = original.getAttribute('aria-label') || original.title || '';
      button.setAttribute('aria-label', button.title);
      const preview = original.querySelector('svg');
      if (preview) button.append(preview.cloneNode(true));
      preventFocusLoss(button);
      button.addEventListener('click', () => triggerOriginal(original));
      grid.append(button);
    }
    section.append(heading, grid);
    panel.append(section);
  };

  for (const group of CELL_STYLE_GROUPS) {
    const originals: HTMLButtonElement[] = [];
    for (const id of group.items) {
      const original = byId.get(id);
      if (!original || used.has(id)) continue;
      used.add(id);
      originals.push(original);
    }
    addSection(group.title, originals);
  }
  const leftovers = items.filter(item => !used.has(item.dataset.galleryItem || ''));
  addSection('其他样式', leftovers);
  pop.append(panel);
  clampFloatingPanel(pop, 474);
}

function enhanceColorGrid(pop: HTMLElement) {
  const grid = pop.querySelector<HTMLElement>('office-ui-color-grid');
  if (!grid) return;
  if (!grid.hasAttribute('aria-label') || grid.getAttribute('aria-label') === 'Colors') {
    grid.setAttribute('aria-label', '颜色');
  }
  const root = grid.shadowRoot;
  if (!root) return;
  if (!root.querySelector('style[data-qy-color-grid]')) {
    const style = grid.ownerDocument.createElement('style');
    style.dataset.qyColorGrid = 'true';
    style.textContent = COLOR_GRID_STYLE;
    root.append(style);
  }
  for (const command of root.querySelectorAll<HTMLButtonElement>('.command')) {
    if (command.dataset.qyKind) continue;
    const text = (command.textContent || command.getAttribute('aria-label') || '').trim();
    if (/无填充|none/i.test(text)) command.dataset.qyKind = 'none';
    else if (/自动|automatic/i.test(text)) command.dataset.qyKind = 'automatic';
    else command.dataset.qyKind = 'more';
  }
  clampFloatingPanel(pop, 254);
}

function localizeFunctionAssist(el: HTMLElement) {
  const list = el.querySelector<HTMLElement>('.xg-assist-list');
  if (list && list.getAttribute('aria-label') === 'Functions') list.setAttribute('aria-label', '函数');
  const option = el.querySelector<HTMLElement>('.xg-assist-option[aria-selected="true"]');
  const desc = el.querySelector<HTMLElement>('.xg-assist-desc');
  if (!option || !desc) return;
  const name = option.dataset.name || '';
  const zh = FUNCTION_DESCRIPTIONS_ZH[name];
  if (zh && desc.textContent !== zh) desc.textContent = zh;
}

function enhancePopover(pop: HTMLElement, doc: Document) {
  if (pop.matches('.xg-assist')) {
    localizeFunctionAssist(pop);
    return;
  }
  if (pop.matches('.popup[data-gallery-popup]')) {
    if (pop.getAttribute('data-gallery-popup') === 'home.cell-styles') enhanceCellStylesPopup(pop, doc);
    return;
  }
  if (pop.matches('.ribbon-popover.color-grid')) {
    enhanceColorGrid(pop);
    return;
  }
  if (pop.matches('.ribbon-popover.ribbon-list')) {
    enhanceRibbonList(pop, doc);
    return;
  }
  if (pop.matches('.ribbon-popover.ribbon-gallery-menu')) {
    if (pop.dataset.qyEnhanced === 'true') return;
    const label = (pop.getAttribute('aria-label') || '').trim();
    if (label === '套用表格格式') enhanceTableGallery(pop, doc);
    else {
      pop.dataset.qyEnhanced = 'true';
      pop.classList.add('qy-gallery-menu');
    }
    return;
  }
  if (!pop.matches('.ribbon-popover.ribbon-menu-list')) return;
  if (pop.dataset.qyEnhanced === 'true') return;

  const label = (pop.getAttribute('aria-label') || '').trim();
  if (label === '条件格式') {
    enhanceConditionalFormatting(pop, doc);
    clampFloatingPanel(pop, 244);
    return;
  }
  if (CATEGORY_META[label]) {
    enhanceFormulaMenu(pop, doc, label);
    clampFloatingPanel(pop, 244);
    return;
  }
  enhanceStandardMenu(pop, doc);
  clampFloatingPanel(pop, 240);
}

export function installWorkbookMenus(root: ShadowRoot): () => void {
  const existing = installedRoots.get(root);
  if (existing) return existing;

  const doc = root.ownerDocument;
  const style = doc.createElement('style');
  style.dataset.qyWorkbookMenus = 'true';
  style.textContent = MENU_STYLE;
  root.append(style);

  let scheduled = false;
  const run = () => {
    scheduled = false;
    if (!root.host.isConnected) return;
    for (const pop of Array.from(
      root.querySelectorAll<HTMLElement>(
        '.ribbon-popover.ribbon-menu-list, .ribbon-popover.ribbon-list, .ribbon-popover.color-grid, .ribbon-popover.ribbon-gallery-menu, .popup[data-gallery-popup], .xg-assist'
      )
    )) {
      enhancePopover(pop, doc);
    }
  };
  const schedule = () => {
    if (scheduled) return;
    scheduled = true;
    requestAnimationFrame(run);
  };

  const observer = new MutationObserver(schedule);
  observer.observe(root, { childList: true, subtree: true });
  run();

  const cleanup = () => {
    observer.disconnect();
    style.remove();
    installedRoots.delete(root);
  };
  installedRoots.set(root, cleanup);
  return cleanup;
}
