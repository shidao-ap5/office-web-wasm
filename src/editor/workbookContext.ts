import { MAX_COL, MAX_ROW, createGridMetrics } from 'ooxml-core/xlsx';
import { GridGeometry, columnHeaderHeight, rowHeaderWidth } from 'ooxml-core/xlsx/ui';

type ContextKind = 'cell' | 'row' | 'column' | 'tab';

interface ContextMenuItemModel {
  id: string;
  label: string;
  command?: string;
  enabled: boolean;
  checked?: boolean;
  shortcut?: string;
  separatorBefore?: boolean;
}

interface ContextMenuRequestModel {
  menu: ContextKind;
  menuSheet?: number;
  sheet?: number;
  items: ContextMenuItemModel[];
  execute(id: string): Promise<boolean>;
  x: number;
  y: number;
}

type ContextMenuHandler = (request: ContextMenuRequestModel) => boolean | void;

interface EditorCommandDefinition {
  id: string;
  shortcut?: string;
}

interface EditorCommandRegistry {
  run(id: string, arg?: unknown): boolean | Promise<boolean>;
  isEnabled(id: string): boolean;
  get?(id: string): EditorCommandDefinition | undefined;
}

interface SelectionRangeModel {
  start: { row: number; col: number };
  end: { row: number; col: number };
}

interface SelectionStateModel {
  ranges: SelectionRangeModel[];
}

interface EditorSelectionModel {
  get?: () => SelectionStateModel | undefined;
  set?: (selection: {
    sheet: number;
    active: { row: number; col: number };
    anchor: { row: number; col: number };
    ranges: SelectionRangeModel[];
  }) => void;
}

interface EditorSessionModel {
  insertRows?(sheet: number, at: number, count: number): void;
  insertColumns?(sheet: number, at: number, count: number): void;
}

interface EditorCoreModel {
  commands?: EditorCommandRegistry;
  session?: EditorSessionModel;
  activeSheet?: number;
  selection?: EditorSelectionModel;
}

interface WorkbookEditorElement extends HTMLElement {
  core?: EditorCoreModel;
  surfaceActions?: {
    onContextMenu?: ContextMenuHandler;
    [key: string]: unknown;
  };
  workbook?: {
    sheets?: Array<{
      tabColor?: { rgb?: string };
      view?: { zoom?: number; freeze?: unknown };
    }>;
  };
  readOnly?: boolean;
  focusGrid?: () => void;
}

interface MenuItemDef {
  kind: 'item';
  id: string;
  label: string;
  icon: string;
  color?: string;
  shortcut?: string;
  enabled: boolean;
  checked?: boolean;
  command?: string;
  arg?: unknown;
  action?: () => unknown;
  children?: MenuNode[];
}

interface MenuSeparatorDef {
  kind: 'separator';
}

type MenuNode = MenuItemDef | MenuSeparatorDef;

interface ActiveSubmenu {
  panel: HTMLDivElement;
  owner: HTMLButtonElement;
}

interface ActiveMenu {
  layer: HTMLDivElement;
  main: HTMLDivElement;
  submenu?: ActiveSubmenu;
  defs: WeakMap<HTMLButtonElement, MenuItemDef>;
  previousFocus: HTMLElement | null;
  pointerAnchor: { x: number; y: number } | null;
  pointerMoved: boolean;
}

const STYLE_SELECTOR = 'style[data-qy-workbook-context-style]';

const MENU_LABELS: Record<ContextKind, string> = {
  cell: '单元格快捷菜单',
  row: '整行快捷菜单',
  column: '整列快捷菜单',
  tab: '工作表标签快捷菜单'
};

const LABEL_OVERRIDES: Record<string, string> = {
  'Show Data Type Card': '显示数据类型卡片',
  'Place over Cells': '置于单元格上方',
  'Alt Text': '替换文字',
  'Edit Comment': '编辑批注',
  'Delete Comment': '删除批注',
  'New Comment': '新建批注',
  'Edit Hyperlink': '编辑超链接',
  'Remove Hyperlink': '取消超链接',
  Link: '插入超链接',
  'Format Cells...': '设置单元格格式...',
  'Pick From Drop-down List...': '从下拉列表中选择...',
  'Define Name...': '定义名称...',
  'Custom Sort...': '自定义排序...',
  'Sort A to Z': '升序排序',
  'Sort Z to A': '降序排序',
  'Insert...': '插入...',
  'Delete...': '删除...',
  'Clear Contents': '清除内容',
  Filter: '筛选',
  Cut: '剪切',
  Copy: '复制',
  Paste: '粘贴',
  'Paste Special...': '选择性粘贴...',
  Rename: '重命名',
  'Tab Color': '标签颜色',
  Hide: '隐藏',
  Unhide: '取消隐藏',
  'Protect Sheet...': '保护工作表...',
  'Unprotect Sheet': '取消工作表保护'
};

const TAB_COLORS: Array<[string, string]> = [
  ['109968', '绿色'],
  ['4f7cff', '蓝色'],
  ['f2b01e', '黄色'],
  ['f28a30', '橙色'],
  ['d9554d', '红色'],
  ['8b5cf6', '紫色'],
  ['0ea5a4', '青色'],
  ['ed78a6', '粉色'],
  ['7c8798', '灰色'],
  ['2f3542', '黑色'],
  ['2563eb', '深蓝'],
  ['0f6b45', '深绿']
];

const ICON_PATHS: Record<string, string> = {
  cut: '<circle cx="5.5" cy="14.5" r="2.2"/><circle cx="14.5" cy="14.5" r="2.2"/><path d="M7.1 12.8 14.2 3.8M12.9 12.8 5.8 3.8"/>',
  copy: '<rect x="7" y="7" width="9" height="10" rx="1.5"/><path d="M13 7V5a1.5 1.5 0 0 0-1.5-1.5h-7A1.5 1.5 0 0 0 3 5v8a1.5 1.5 0 0 0 1.5 1.5H7"/>',
  paste: '<rect x="5" y="4" width="10" height="13" rx="1.5"/><path d="M7.5 4v-1h5v1M7 8h6M7 11h6M7 14h3.5"/><path d="M7.5 2.5h5" stroke="#109968"/>',
  'paste-values': '<rect x="5" y="4" width="10" height="13" rx="1.5"/><path d="M7.5 4v-1h5v1M7 8h1M10 8h1M13 8h1M7 11h1M10 11h1M13 11h1M7 14h1M10 14h1" stroke="#109968"/>',
  'paste-formulas': '<rect x="5" y="4" width="10" height="13" rx="1.5"/><path d="M7.5 4v-1h5v1M7.3 13c-.2-1.2.1-1.9.8-2.2h1M6.5 10.7h3M10.4 9.6l3.2 4.2M13.6 9.6l-3.2 4.2" stroke="#3b82c4"/>',
  'paste-formatting': '<path d="M13.8 3.5 16.5 6.2 9.2 13.5l-3.5.8.8-3.5z"/><path d="M11.5 6.3 13.8 8.6"/><path d="M5 14.2c-1.6.6-2.1 1.8-2.4 3.1 1.5-.2 2.8-.7 3.6-2.1" stroke="#d58a18"/>',
  'paste-special': '<rect x="5" y="4" width="10" height="13" rx="1.5"/><path d="M7.5 4v-1h5v1"/><circle cx="10" cy="11" r="2.2"/><path d="M10 7.8v.9M10 13.3v.9M6.7 11h.9M12.4 11h.9" stroke="#109968"/>',
  insert: '<rect x="3.5" y="4" width="13" height="12" rx="1.7"/><path d="M3.5 8h13M3.5 12h13"/><path d="M15.2 13.5v5M12.7 16h5" stroke="#109968" stroke-width="1.7"/>',
  'insert-cells': '<rect x="3.5" y="3.5" width="13" height="13" rx="1.6"/><path d="M3.5 8h13M3.5 12h13M8 3.5v13M12 3.5v13"/><path d="M15.2 13.5v5M12.7 16h5" stroke="#109968" stroke-width="1.7"/>',
  'insert-row': '<rect x="3" y="5" width="10.5" height="3.2" rx=".8"/><rect x="3" y="11.5" width="10.5" height="3.2" rx=".8"/><path d="M16.1 12.2v5M13.6 14.7h5" stroke="#109968" stroke-width="1.7"/>',
  'insert-col': '<rect x="5" y="3" width="3.2" height="10.5" rx=".8"/><rect x="11.5" y="3" width="3.2" height="10.5" rx=".8"/><path d="M12.2 16.1h5M14.7 13.6v5" stroke="#109968" stroke-width="1.7"/>',
  delete: '<rect x="3.5" y="4" width="13" height="12" rx="1.7"/><path d="M3.5 8h13M3.5 12h13"/><path d="m13.6 13.6 2.7 2.7m0-2.7-2.7 2.7" stroke="#d95a4e" stroke-width="1.7"/>',
  'delete-cells': '<rect x="3.5" y="3.5" width="13" height="13" rx="1.6"/><path d="M3.5 8h13M3.5 12h13M8 3.5v13M12 3.5v13"/><path d="m13.6 13.6 2.7 2.7m0-2.7-2.7 2.7" stroke="#d95a4e" stroke-width="1.7"/>',
  'delete-row': '<rect x="3" y="5" width="10.5" height="3.2" rx=".8"/><rect x="3" y="11.5" width="10.5" height="3.2" rx=".8"/><path d="m13.9 13.8 2.5 2.5m0-2.5-2.5 2.5" stroke="#d95a4e" stroke-width="1.7"/>',
  'delete-col': '<rect x="5" y="3" width="3.2" height="10.5" rx=".8"/><rect x="11.5" y="3" width="3.2" height="10.5" rx=".8"/><path d="m13.9 13.8 2.5 2.5m0-2.5-2.5 2.5" stroke="#d95a4e" stroke-width="1.7"/>',
  clear: '<path d="m7.2 4.2 8.6 8.6-5 5H6.2l-3.5-3.5a1.5 1.5 0 0 1 0-2.1z"/><path d="m9.3 6.3-6 6M6.2 17.8h9.5"/><path d="m12.8 11.2 2.2 2.2" stroke="#d58a18"/>',
  'clear-formats': '<path d="m4.8 12.6 4-8.8 4 8.8M6.1 9.8h5.4"/><path d="M12.7 10.8 16.1 14.2l-3.6 3.6h-2.2l-3-3a1 1 0 0 1 0-1.4z" stroke="#d58a18"/>',
  'clear-comments': '<path d="M3.5 4.5h13v9h-7l-3.7 3v-3H3.5z"/><path d="m8 7 4 4m0-4-4 4" stroke="#d95a4e"/>',
  'clear-links': '<path d="M8.2 9.8 6 12a3 3 0 0 1-4.2-4.2l2.2-2.2A3 3 0 0 1 8 5.4M11.8 10.2 14 8a3 3 0 0 1 4.2 4.2L16 14.4a3 3 0 0 1-4.4.2M4.5 4.5l11 11" stroke="#d95a4e"/>',
  'clear-all': '<path d="M5 6h10M8 6V4h4v2M6.5 6l.6 10h5.8l.6-10M8.5 9v4.5M11.5 9v4.5"/>',
  filter: '<path d="M3.5 4.5h13l-5 6v5l-3 1.3v-6.3z"/><circle cx="15.5" cy="15.5" r="1.2" fill="#109968" stroke="none"/>',
  sort: '<path d="M3.5 5.5h5M3.5 10h4M3.5 14.5h6"/><path d="M15 4.5v11m-2.4-2.4L15 15.5l2.4-2.4" stroke="#109968"/>',
  'sort-asc': '<path d="M3.5 5.5h5M3.5 10h4M3.5 14.5h6.5"/><path d="M15 4.5v11m-2.5-2.5L15 15.5l2.5-2.5" stroke="#109968"/>',
  'sort-desc': '<path d="M3.5 5.5h6.5M3.5 10h4M3.5 14.5h5"/><path d="M15 15.5v-11m-2.5 2.5L15 4.5l2.5 2.5" stroke="#d58a18"/>',
  'sort-custom': '<path d="M4 5h7M4 10h5M4 15h7"/><path d="M15 4v11m-2-3 2 3 2-3M2.5 15.5h3" stroke="#109968"/>',
  'format-cells': '<rect x="3.5" y="3.5" width="13" height="13" rx="1.8"/><path d="M3.5 8h13M8 3.5v13"/><path d="M11 11h3M12.5 9.5v3" stroke="#d58a18"/>',
  'format-painter': '<path d="M13.8 3.5 16.5 6.2 9.2 13.5l-3.5.8.8-3.5z"/><path d="M5 14.2c-1.6.6-2.1 1.8-2.4 3.1 1.5-.2 2.8-.7 3.6-2.1" stroke="#d58a18"/>',
  'row-height': '<path d="M3 5h9M3 15h9M15.5 4v12M13.2 6.3 15.5 4l2.3 2.3M13.2 13.7l2.3 2.3 2.3-2.3"/>',
  'column-width': '<path d="M5 3v9M15 3v9M4 15.5h12M6.3 13.2 4 15.5l2.3 2.3M13.7 13.2 16 15.5l-2.3 2.3"/>',
  'autofit-row': '<path d="M3 5h7M3 12h7M15 4v12M13 6l2-2 2 2M13 14l2 2 2-2"/><path d="M11.5 8.5h2" stroke="#109968"/>',
  'autofit-col': '<path d="M5 3v7M12 3v7M4 15.5h12M6 13.2l-2 2.3 2 2.3M14 13.2l2 2.3-2 2.3"/><path d="M8.5 10.5v2" stroke="#109968"/>',
  hide: '<path d="M3 10s2.7-4 7-4 7 4 7 4-2.7 4-7 4-7-4-7-4z"/><circle cx="10" cy="10" r="1.8"/><path d="m4 4 12 12" stroke="#d95a4e"/>',
  unhide: '<path d="M3 10s2.7-4 7-4 7 4 7 4-2.7 4-7 4-7-4-7-4z"/><circle cx="10" cy="10" r="1.8" stroke="#109968"/>',
  comment: '<path d="M3.5 4h13v9.5h-7.2l-3.3 2.8v-2.8H3.5z"/><path d="M10 6.5v4M8 8.5h4" stroke="#109968"/>',
  'edit-comment': '<path d="M3.5 4h11v9.5h-5.2l-3.3 2.8v-2.8H3.5z"/><path d="m12.5 10.5 3.4-3.4 1.7 1.7-3.4 3.4-2.1.4z" stroke="#d58a18"/>',
  'delete-comment': '<path d="M3.5 4h13v9.5h-7.2l-3.3 2.8v-2.8H3.5z"/><path d="m8 7 4 4m0-4-4 4" stroke="#d95a4e"/>',
  link: '<path d="M8.3 11.7a3.8 3.8 0 0 0 5.4 0l2.1-2.1a3.8 3.8 0 0 0-5.4-5.4L9.2 5.4"/><path d="M11.7 8.3a3.8 3.8 0 0 0-5.4 0l-2.1 2.1a3.8 3.8 0 0 0 5.4 5.4l1.2-1.2"/>',
  'edit-link': '<path d="M7.2 11.4a3.2 3.2 0 0 0 4.6 0l1.6-1.6a3.2 3.2 0 0 0-4.5-4.5"/><path d="M10.8 8.6a3.2 3.2 0 0 0-4.6 0L4.6 10.2a3.2 3.2 0 0 0 4.5 4.5"/><path d="m13.4 10.4 2.7-2.7 1.6 1.6-2.7 2.7-2 .4z" stroke="#d58a18"/>',
  'remove-link': '<path d="M8.3 11.7a3.8 3.8 0 0 0 5.4 0l2.1-2.1a3.8 3.8 0 0 0-5.4-5.4L9.2 5.4"/><path d="M11.7 8.3a3.8 3.8 0 0 0-5.4 0l-2.1 2.1a3.8 3.8 0 0 0 5.4 5.4l1.2-1.2"/><path d="m13.5 13.5 3 3m0-3-3 3" stroke="#d95a4e"/>',
  name: '<path d="M3.5 10.2V4.5h5.7l7.3 7.3-5.2 5.2z"/><circle cx="7.1" cy="7.1" r="1.1" fill="currentColor" stroke="none"/>',
  'pick-list': '<path d="M4 5h9M4 9h7M4 13h5"/><path d="m12.5 10.5 4 4-2.9.5-.8 2.8-2.2-4.3z" stroke="#109968"/>',
  'data-card': '<rect x="3" y="4" width="14" height="12" rx="1.8"/><path d="M3 8h14M7 8v8M10 11h4M10 14h3" stroke="#3b82c4"/>',
  picture: '<rect x="2.5" y="4" width="15" height="12" rx="1.8"/><circle cx="7" cy="8" r="1.4" stroke="#d58a18"/><path d="m4.5 14 4-3.3 2.6 2.1 2-1.6 2.6 2.8" stroke="#109968"/>',
  text: '<path d="M4 5h12M10 5v11M7.5 16h5"/><path d="M14 10h3m-1.5-1.5v5" stroke="#3b82c4"/>',
  'sheet-insert': '<path d="M5 3.5h7l3 3V11M5 3.5v13h7"/><path d="M12 3.5v3h3"/><path d="M15.2 13v5M12.7 15.5h5" stroke="#109968" stroke-width="1.7"/>',
  'sheet-delete': '<path d="M5 3.5h7l3 3v7.5M5 3.5v13h7"/><path d="M12 3.5v3h3"/><path d="m13.8 13.8 2.5 2.5m0-2.5-2.5 2.5" stroke="#d95a4e" stroke-width="1.7"/>',
  'sheet-rename': '<path d="M5 3.5h7l3 3v10h-10z"/><path d="M12 3.5v3h3"/><path d="m7.5 12 4.5-4.5 1.8 1.8-4.5 4.5-2.3.5z" stroke="#d58a18"/>',
  'sheet-move-copy': '<rect x="3.5" y="4" width="7" height="9" rx="1.2"/><path d="M7.5 7h8v9h-8z"/><path d="M12.5 10h-3m1.3-1.3L9.5 10l1.3 1.3" stroke="#3b82c4"/>',
  'tab-color': '<path d="M4 4.5h12v10H4z"/><path d="M4 12h12v3H4z" fill="#109968" stroke="none"/><path d="M6.5 7.5h4M6.5 10h7"/>',
  palette: '<path d="M10 3.2a6.8 6.8 0 1 0 0 13.6c1.2 0 1.7-.7 1.7-1.5 0-1.1.7-1.7 1.7-1.7h1.2a2.2 2.2 0 0 0 2.2-2.2c0-4.4-3-8.2-6.8-8.2z"/><circle cx="7" cy="8" r=".8" fill="#d95a4e" stroke="none"/><circle cx="10" cy="6.6" r=".8" fill="#3b82c4" stroke="none"/><circle cx="13" cy="8.2" r=".8" fill="#d58a18" stroke="none"/>',
  protect: '<path d="M10 2.8 16 5v4.7c0 3.6-2.3 6.1-6 7.5-3.7-1.4-6-3.9-6-7.5V5z"/><rect x="7.5" y="8.5" width="5" height="4.2" rx=".8"/><path d="M8.5 8.5V7.2a1.5 1.5 0 0 1 3 0v1.3"/>',
  check: '<path d="m4.5 10.2 3.4 3.4 7.4-7.4" stroke="#109968" stroke-width="1.8"/>',
  chevron: '<path d="m7.5 4.5 5.5 5.5-5.5 5.5"/>',
  more: '<circle cx="4" cy="10" r="1.2" fill="currentColor" stroke="none"/><circle cx="10" cy="10" r="1.2" fill="currentColor" stroke="none"/><circle cx="16" cy="10" r="1.2" fill="currentColor" stroke="none"/>'
};

const CONTEXT_STYLES = `
.qy-context-layer {
  position: fixed;
  inset: 0;
  z-index: 2147483000;
  pointer-events: none;
  color: #252b36;
  font-family: var(--office-font, -apple-system, BlinkMacSystemFont, "PingFang SC", "Microsoft YaHei", sans-serif);
  font-size: 13px;
  line-height: 1.35;
  text-align: left;
  -webkit-font-smoothing: antialiased;
}
.qy-context-menu {
  position: fixed;
  box-sizing: border-box;
  min-width: 232px;
  max-width: min(300px, calc(100vw - 16px));
  max-height: calc(100vh - 16px);
  margin: 0;
  padding: 5px;
  overflow-x: hidden;
  overflow-y: auto;
  pointer-events: auto;
  outline: none;
  background: #ffffff;
  border: 1px solid #e2e6ec;
  border-radius: 10px;
  box-shadow: 0 12px 32px rgba(18, 38, 63, 0.17), 0 2px 8px rgba(18, 38, 63, 0.07);
  scrollbar-width: thin;
  animation: qy-context-enter 0.11s ease-out;
}
.qy-context-menu[data-submenu="true"] {
  min-width: 208px;
  max-width: min(276px, calc(100vw - 16px));
  box-shadow: 0 9px 26px rgba(18, 38, 63, 0.16), 0 2px 6px rgba(18, 38, 63, 0.06);
  animation-duration: 0.08s;
}
.qy-context-item {
  display: flex;
  align-items: center;
  gap: 8px;
  box-sizing: border-box;
  width: 100%;
  min-height: 34px;
  margin: 0;
  padding: 0 8px 0 7px;
  border: 0;
  border-radius: 6px;
  outline: none;
  background: transparent;
  color: #252b36;
  font: inherit;
  text-align: left;
  white-space: nowrap;
  cursor: default;
  -webkit-tap-highlight-color: transparent;
  user-select: none;
}
.qy-context-item:hover:not(:disabled),
.qy-context-item:focus-visible:not(:disabled),
.qy-context-item.is-open:not(:disabled) {
  background: #eef7f2;
  color: #086f4b;
}
.qy-context-item:focus-visible {
  box-shadow: inset 0 0 0 1px rgba(16, 153, 104, 0.28);
}
.qy-context-item:active:not(:disabled) {
  background: #e2f1e9;
}
.qy-context-item:disabled {
  color: #b1b7c0;
  opacity: 0.76;
  cursor: default;
}
.qy-context-icon {
  flex: 0 0 20px;
  width: 20px;
  height: 20px;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  color: #596472;
}
.qy-context-icon svg {
  width: 18px;
  height: 18px;
  display: block;
  overflow: visible;
}
.qy-context-item:hover:not(:disabled) .qy-context-icon,
.qy-context-item:focus-visible:not(:disabled) .qy-context-icon,
.qy-context-item.is-open:not(:disabled) .qy-context-icon {
  color: currentColor;
}
.qy-context-item:disabled .qy-context-icon {
  color: #b8bec7;
}
.qy-context-label {
  flex: 1 1 auto;
  min-width: 0;
  overflow: hidden;
  text-overflow: ellipsis;
}
.qy-context-tail {
  flex: 0 0 auto;
  display: inline-flex;
  align-items: center;
  gap: 7px;
  margin-left: 8px;
}
.qy-context-shortcut {
  color: #9199a5;
  font-size: 11.5px;
  line-height: 1;
  letter-spacing: 0;
  font-variant-numeric: tabular-nums;
  white-space: nowrap;
}
.qy-context-item:hover:not(:disabled) .qy-context-shortcut,
.qy-context-item:focus-visible:not(:disabled) .qy-context-shortcut,
.qy-context-item.is-open:not(:disabled) .qy-context-shortcut {
  color: #678b7c;
}
.qy-context-item:disabled .qy-context-shortcut {
  color: #c3c8cf;
}
.qy-context-arrow,
.qy-context-check {
  width: 14px;
  height: 14px;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  flex: none;
}
.qy-context-arrow {
  color: #9da5b0;
  margin-right: -3px;
}
.qy-context-arrow svg,
.qy-context-check svg {
  width: 14px;
  height: 14px;
  display: block;
}
.qy-context-item:hover:not(:disabled) .qy-context-arrow,
.qy-context-item:focus-visible:not(:disabled) .qy-context-arrow,
.qy-context-item.is-open:not(:disabled) .qy-context-arrow {
  color: #087650;
}
.qy-context-check {
  color: #109968;
}
.qy-context-sep {
  height: 1px;
  margin: 4px 8px;
  background: #edf0f3;
}
.qy-context-swatch {
  width: 15px;
  height: 15px;
  display: block;
  box-sizing: border-box;
  border: 1px solid rgba(15, 23, 42, 0.16);
  border-radius: 50%;
  box-shadow: inset 0 0 0 1px rgba(255, 255, 255, 0.28);
}
.qy-context-swatch[data-none="true"] {
  background:
    linear-gradient(to top right, transparent 45%, #d95a4e 47%, #d95a4e 53%, transparent 55%),
    #ffffff;
}
@keyframes qy-context-enter {
  from {
    opacity: 0;
  }
  to {
    opacity: 1;
  }
}
@media (prefers-reduced-motion: reduce) {
  .qy-context-menu {
    animation: none;
  }
}
`;

function getEditorCore(editor: WorkbookEditorElement): EditorCoreModel | undefined {
  return editor?.core;
}

function iconMarkup(name: string): string {
  const paths = ICON_PATHS[name] ?? ICON_PATHS.more;
  return `<svg viewBox="0 0 20 20" fill="none" stroke="currentColor" stroke-width="1.45" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true" focusable="false">${paths}</svg>`;
}

function translateLabel(id: string, label: string): string {
  return LABEL_OVERRIDES[label] ?? LABEL_OVERRIDES[id] ?? label;
}

function menuItemEnabled(node: MenuNode | undefined): boolean {
  return !!node && node.kind === 'item' && node.enabled;
}

function makeSubmenu(id: string, label: string, icon: string, children: MenuNode[]): MenuItemDef {
  return {
    kind: 'item',
    id,
    label,
    icon,
    enabled: children.some(menuItemEnabled),
    children
  };
}

function buildContextMenu(editor: WorkbookEditorElement, request: ContextMenuRequestModel): MenuNode[] {
  const items = request.items ?? [];
  const byId = new Map(items.map(item => [item.id, item]));
  const core = getEditorCore(editor);
  const commands = core?.commands;

  const sep = (): MenuSeparatorDef => ({ kind: 'separator' });

  const commandShortcut = (command: string): string | undefined => commands?.get?.(command)?.shortcut;

  const enabledForCommand = (command: string, fallback = true): boolean => {
    if (commands?.get && commands.isEnabled) {
      if (!commands.get(command)) return fallback;
      return commands.isEnabled(command);
    }
    return fallback;
  };

  const commandNode = (
    id: string,
    label: string,
    icon: string,
    command: string,
    options: {
      shortcut?: string;
      enabled?: boolean;
      checked?: boolean;
      arg?: unknown;
    } = {}
  ): MenuItemDef => {
    const shortcut = options.shortcut ?? byId.get(id)?.shortcut ?? commandShortcut(command);
    return {
      kind: 'item',
      id,
      label,
      icon,
      command,
      arg: options.arg,
      enabled: options.enabled ?? enabledForCommand(command, byId.get(id)?.enabled ?? true),
      checked: options.checked ?? byId.get(id)?.checked,
      shortcut
    };
  };

  const modelNode = (
    id: string,
    label: string,
    icon: string,
    options: { shortcut?: string; enabled?: boolean } = {}
  ): MenuItemDef | null => {
    const base = byId.get(id);
    if (!base) return null;
    const shortcut = options.shortcut ?? base.shortcut ?? (base.command ? commandShortcut(base.command) : undefined);
    return {
      kind: 'item',
      id,
      label,
      icon,
      enabled: options.enabled ?? base.enabled,
      checked: base.checked,
      shortcut,
      action: () => request.execute(id)
    };
  };

  const clipboard = (): MenuNode[] => [
    commandNode('cut', '剪切', 'cut', 'home.cut', {
      shortcut: 'Ctrl+X',
      enabled: enabledForCommand('home.cut', byId.get('cut')?.enabled ?? true)
    }),
    commandNode('copy', '复制', 'copy', 'home.copy', {
      shortcut: 'Ctrl+C',
      enabled: enabledForCommand('home.copy', byId.get('copy')?.enabled ?? true)
    }),
    commandNode('paste', '粘贴', 'paste', 'home.paste', {
      shortcut: 'Ctrl+V',
      enabled: enabledForCommand('home.paste', byId.get('paste')?.enabled ?? true)
    }),
    makeSubmenu('paste-special', '选择性粘贴', 'paste-special', [
      commandNode('paste-special-dialog', '选择性粘贴...', 'paste-special', 'home.paste-special', {
        shortcut: 'Ctrl+Alt+V'
      }),
      sep(),
      commandNode('paste-values', '仅粘贴数值', 'paste-values', 'home.paste-values'),
      commandNode('paste-formulas', '粘贴公式', 'paste-formulas', 'home.paste-formulas'),
      commandNode('paste-formatting', '粘贴格式', 'paste-formatting', 'home.paste-formatting'),
      commandNode('paste-transpose', '转置粘贴', 'paste-values', 'home.paste-transpose')
    ])
  ];

  const clearContents = (): MenuNode | null =>
    modelNode('clear-contents', '清除内容', 'clear') ??
    commandNode('clear-contents', '清除内容', 'clear', 'edit.delete');

  const relativeInsert = (
    id: string,
    label: string,
    icon: string,
    axis: 'row' | 'column',
    after: boolean
  ): MenuItemDef => ({
    kind: 'item',
    id,
    label,
    icon,
    enabled: enabledForCommand(axis === 'row' ? 'cells.insert-rows' : 'cells.insert-columns', true),
    action: () => insertRelative(editor, axis, after)
  });

  const dynamicNodes: MenuNode[] = items
    .filter(item => !isKnownContextItem(item.id))
    .map(item => ({
      kind: 'item',
      id: `dynamic:${item.id}`,
      label: translateLabel(item.id, item.label),
      icon:
        item.id === 'linked-data-card'
          ? 'data-card'
          : item.id.startsWith('picture.')
            ? 'picture'
            : 'more',
      enabled: item.enabled,
      checked: item.checked,
      shortcut: item.shortcut,
      action: () => request.execute(item.id)
    }));

  if (request.menu === 'tab') {
    const nodes: MenuNode[] = [];
    const insert = modelNode('insert', '插入工作表', 'sheet-insert');
    const remove = modelNode('delete', '删除工作表', 'sheet-delete');
    const rename = modelNode('rename', '重命名', 'sheet-rename');
    const moveCopy = modelNode('move-copy', '移动或复制...', 'sheet-move-copy');
    nodes.push(...[insert, remove, rename, moveCopy].filter((node): node is MenuItemDef => !!node));

    const tabColorEnabled = enabledForCommand('sheet.tab-color', byId.get('tab-color')?.enabled ?? true);
    const sheetIndex = request.menuSheet ?? request.sheet ?? editor.workbook?.sheets?.findIndex(() => true) ?? 0;
    const currentColor = editor.workbook?.sheets?.[sheetIndex]?.tabColor?.rgb?.toUpperCase();
    const colorChildren: MenuNode[] = TAB_COLORS.map(([hex, name]) => ({
      kind: 'item',
      id: `tab-color-${hex}`,
      label: name,
      icon: 'swatch',
      color: `#${hex}`,
      enabled: tabColorEnabled,
      checked: currentColor === `FF${hex.toUpperCase()}`,
      command: 'sheet.tab-color',
      arg: { rgb: `FF${hex.toUpperCase()}` }
    }));
    colorChildren.push(
      sep(),
      {
        kind: 'item',
        id: 'tab-color-none',
        label: '无颜色',
        icon: 'swatch-none',
        enabled: tabColorEnabled,
        command: 'sheet.tab-color',
        arg: { auto: true }
      },
      {
        kind: 'item',
        id: 'tab-color-more',
        label: '其他颜色...',
        icon: 'palette',
        enabled: tabColorEnabled,
        command: 'sheet.tab-color'
      }
    );
    nodes.push(makeSubmenu('tab-color', '标签颜色', 'tab-color', colorChildren));

    const hide = modelNode('hide', '隐藏', 'hide');
    const unhide = modelNode('unhide', '取消隐藏...', 'unhide');
    if (hide || unhide) nodes.push(sep(), ...[hide, unhide].filter((node): node is MenuItemDef => !!node));

    const protectBase = byId.get('protect');
    const protectLabel =
      protectBase?.label && /Unprotect|取消/.test(protectBase.label) ? '取消工作表保护' : '保护工作表...';
    const protect = modelNode('protect', protectLabel, 'protect');
    if (protect) nodes.push(sep(), protect);
    return nodes;
  }

  const nodes: MenuNode[] = [];
  if (dynamicNodes.length) nodes.push(...dynamicNodes, sep());

  nodes.push(...clipboard());

  if (request.menu === 'cell') {
    nodes.push(
      sep(),
      makeSubmenu('insert', '插入', 'insert', [
        commandNode('insert-cell', '插入单元格...', 'insert-cells', 'cells.insert'),
        commandNode('insert-row', '插入整行', 'insert-row', 'cells.insert-rows'),
        commandNode('insert-column', '插入整列', 'insert-col', 'cells.insert-columns')
      ]),
      makeSubmenu('delete', '删除', 'delete', [
        commandNode('delete-cell', '删除单元格...', 'delete-cells', 'cells.delete'),
        commandNode('delete-row', '删除整行', 'delete-row', 'cells.delete-rows'),
        commandNode('delete-column', '删除整列', 'delete-col', 'cells.delete-columns')
      ])
    );
    const clear = clearContents();
    if (clear) nodes.push(clear);

    nodes.push(
      sep(),
      modelNode('filter', '筛选', 'filter') ?? commandNode('filter', '筛选', 'filter', 'data.filter'),
      makeSubmenu('sort', '排序', 'sort', [
        commandNode('sort-asc', '升序排序', 'sort-asc', 'data.sort-asc'),
        commandNode('sort-desc', '降序排序', 'sort-desc', 'data.sort-desc'),
        sep(),
        commandNode('sort-custom', '自定义排序...', 'sort-custom', 'data.sort-custom')
      ])
    );

    const hasComment = byId.has('edit-comment') || byId.has('delete-comment');
    const commentMainId = hasComment && byId.has('edit-comment') ? 'edit-comment' : 'new-comment';
    const commentMain = modelNode(
      commentMainId,
      commentMainId === 'edit-comment' ? '编辑批注' : '新建批注',
      commentMainId === 'edit-comment' ? 'edit-comment' : 'comment'
    );
    const commentDelete = modelNode('delete-comment', '删除批注', 'delete-comment');
    const misc: MenuNode[] = [];
    if (commentMain && commentDelete) {
      misc.push(makeSubmenu('comment', '批注', 'comment', [commentMain, commentDelete]));
    } else if (commentMain) {
      misc.push(commentMain);
    }

    const editLink = modelNode('edit-link', '编辑超链接', 'edit-link');
    const removeLink = modelNode('remove-link', '取消超链接', 'remove-link');
    if (editLink && removeLink) {
      misc.push(makeSubmenu('link-menu', '超链接', 'link', [editLink, removeLink]));
    } else {
      const link = modelNode('link', '插入超链接', 'link');
      if (link) misc.push(link);
    }

    const defineName = modelNode('define-name', '定义名称...', 'name');
    if (defineName) misc.push(defineName);
    const pickList = modelNode('pick-from-list', '从下拉列表中选择...', 'pick-list');
    if (pickList) misc.push(pickList);

    if (misc.length) nodes.push(sep(), ...misc);

    const formatCells = modelNode('format-cells', '设置单元格格式...', 'format-cells');
    if (formatCells) nodes.push(sep(), formatCells);
    return nodes;
  }

  if (request.menu === 'row') {
    nodes.push(
      sep(),
      makeSubmenu('insert', '插入', 'insert', [
        commandNode('insert-above', '在上方插入行', 'insert-row', 'cells.insert-rows'),
        relativeInsert('insert-below', '在下方插入行', 'insert-row', 'row', true)
      ]),
      commandNode('delete-row', '删除行', 'delete-row', 'cells.delete-rows')
    );
    const clear = clearContents();
    if (clear) nodes.push(clear);

    const formatting: MenuNode[] = [
      commandNode('row-height', '行高...', 'row-height', 'format.row-height'),
      commandNode('autofit-row', '自动调整行高', 'autofit-row', 'format.autofit-rows'),
      commandNode('hide-row', '隐藏行', 'hide', 'format.hide-rows'),
      commandNode('unhide-row', '取消隐藏行', 'unhide', 'format.unhide-rows', {
        enabled: byId.get('unhide')?.enabled ?? enabledForCommand('format.unhide-rows')
      })
    ];
    const formatCells = modelNode('format-cells', '设置单元格格式...', 'format-cells');
    if (formatCells) formatting.push(sep(), formatCells);
    nodes.push(sep(), ...formatting);
    return nodes;
  }

  nodes.push(
    sep(),
    makeSubmenu('insert', '插入', 'insert', [
      commandNode('insert-left', '在左侧插入列', 'insert-col', 'cells.insert-columns'),
      relativeInsert('insert-right', '在右侧插入列', 'insert-col', 'column', true)
    ]),
    commandNode('delete-column', '删除列', 'delete-col', 'cells.delete-columns')
  );
  const clear = clearContents();
  if (clear) nodes.push(clear);

  const widthChildren: MenuNode[] = [
    commandNode('column-width', '列宽...', 'column-width', 'format.column-width'),
    commandNode('autofit-column', '自动调整列宽', 'autofit-col', 'format.autofit-columns'),
    commandNode('default-width', '默认列宽...', 'column-width', 'format.default-width')
  ];
  const formatting: MenuNode[] = [
    makeSubmenu('column-width-menu', '列宽', 'column-width', widthChildren),
    commandNode('hide-column', '隐藏列', 'hide', 'format.hide-columns'),
    commandNode('unhide-column', '取消隐藏列', 'unhide', 'format.unhide-columns', {
      enabled: byId.get('unhide')?.enabled ?? enabledForCommand('format.unhide-columns')
    })
  ];
  const formatCells = modelNode('format-cells', '设置单元格格式...', 'format-cells');
  if (formatCells) formatting.push(sep(), formatCells);
  nodes.push(sep(), ...formatting);
  return nodes;
}

const KNOWN_CONTEXT_IDS = new Set([
  'cut',
  'copy',
  'paste',
  'paste-special',
  'insert-cells',
  'delete-cells',
  'clear-contents',
  'filter',
  'sort-ascending',
  'sort-descending',
  'custom-sort',
  'new-comment',
  'edit-comment',
  'delete-comment',
  'format-cells',
  'pick-from-list',
  'define-name',
  'link',
  'edit-link',
  'remove-link',
  'insert',
  'delete',
  'row-height',
  'column-width',
  'hide',
  'unhide',
  'rename',
  'move-copy',
  'tab-color',
  'protect'
]);

function isKnownContextItem(id: string): boolean {
  return KNOWN_CONTEXT_IDS.has(id) || id.startsWith('picture.') || id === 'linked-data-card';
}

function insertRelative(
  editor: WorkbookEditorElement,
  axis: 'row' | 'column',
  after: boolean
): boolean {
  const core = getEditorCore(editor);
  const session = core?.session;
  const ranges = core?.selection?.get?.()?.ranges ?? [];
  if (!core || !session || !ranges.length) return false;
  const sheet = core.activeSheet ?? 0;
  if (axis === 'row') {
    if (!session.insertRows) return false;
    const start = Math.min(...ranges.map(range => range.start.row));
    const end = Math.max(...ranges.map(range => range.end.row));
    const count = Math.max(
      1,
      ranges.reduce((total, range) => total + range.end.row - range.start.row + 1, 0)
    );
    session.insertRows(sheet, after ? end + 1 : start, count);
  } else {
    if (!session.insertColumns) return false;
    const start = Math.min(...ranges.map(range => range.start.col));
    const end = Math.max(...ranges.map(range => range.end.col));
    const count = Math.max(
      1,
      ranges.reduce((total, range) => total + range.end.col - range.start.col + 1, 0)
    );
    session.insertColumns(sheet, after ? end + 1 : start, count);
  }
  editor.focusGrid?.();
  return true;
}

function normalizeHeaderSelection(
  editor: WorkbookEditorElement,
  root: ShadowRoot,
  request: ContextMenuRequestModel
): void {
  if (request.menu !== 'row' && request.menu !== 'column') return;
  const core = getEditorCore(editor);
  const selection = core?.selection?.get?.();
  const sheetIndex = core?.activeSheet ?? 0;
  const sheet = editor.workbook?.sheets?.[sheetIndex];
  if (!core || !selection?.ranges?.length || !sheet) return;

  const fullRows = selection.ranges.every(
    range => range.start.col === 0 && range.end.col === MAX_COL
  );
  const fullColumns = selection.ranges.every(
    range => range.start.row === 0 && range.end.row === MAX_ROW
  );
  if ((request.menu === 'row' && fullRows) || (request.menu === 'column' && fullColumns)) return;

  const scroller = root.querySelector<HTMLElement>('.xg-scroller');
  const view = root.querySelector<HTMLElement>('.xg-view');
  if (!scroller || !view) return;

  const metrics = createGridMetrics(sheet as never, { zoom: sheet.view?.zoom ?? 100 });
  const geometry = new GridGeometry({
    metrics,
    freeze: sheet.view?.freeze as never,
    headerW: rowHeaderWidth(metrics.lastRow, metrics.zoom),
    headerH: columnHeaderHeight(metrics.zoom),
    width: scroller.clientWidth || 800,
    height: scroller.clientHeight || 600,
    scrollLeft: scroller.scrollLeft,
    scrollTop: scroller.scrollTop
  });
  const rect = view.getBoundingClientRect();
  const hit = geometry.hit(request.x - rect.left, request.y - rect.top);
  if (request.menu === 'column' && hit.area === 'col-header') {
    const range = {
      start: { row: 0, col: hit.col },
      end: { row: MAX_ROW, col: hit.col }
    };
    core.selection?.set?.({
      sheet: sheetIndex,
      active: range.start,
      anchor: range.start,
      ranges: [range]
    });
  } else if (request.menu === 'row' && hit.area === 'row-header') {
    const range = {
      start: { row: hit.row, col: 0 },
      end: { row: hit.row, col: MAX_COL }
    };
    core.selection?.set?.({
      sheet: sheetIndex,
      active: range.start,
      anchor: range.start,
      ranges: [range]
    });
  }
}

function runMenuNode(editor: WorkbookEditorElement, node: MenuItemDef): unknown {
  const commands = getEditorCore(editor)?.commands;
  if (node.command && commands) return commands.run(node.command, node.arg);
  if (node.action) return node.action();
  return false;
}

function menuButtons(panel: HTMLElement): HTMLButtonElement[] {
  return Array.from(panel.children).filter(
    (child): child is HTMLButtonElement =>
      child instanceof HTMLButtonElement && child.classList.contains('qy-context-item') && !child.disabled
  );
}

function focusFirstEnabled(panel: HTMLElement): void {
  const first = menuButtons(panel)[0];
  first?.focus({ preventScroll: true });
}

function clampPosition(value: number, viewport: number, size: number): number {
  const max = Math.max(8, viewport - size - 8);
  return Math.min(Math.max(8, value), max);
}

export function installWorkbookContext(root: ShadowRoot): () => void {
  const editor = root.host as unknown as WorkbookEditorElement;
  const doc = root.ownerDocument;
  const win = doc.defaultView;
  if (!doc || !win) return () => {};

  let existingStyle = root.querySelector<HTMLStyleElement>(STYLE_SELECTOR);
  const ownsStyle = !existingStyle;
  if (!existingStyle) {
    existingStyle = doc.createElement('style');
    existingStyle.setAttribute('data-qy-workbook-context-style', 'true');
    existingStyle.textContent = CONTEXT_STYLES;
    root.append(existingStyle);
  }

  let active: ActiveMenu | null = null;
  let openTimer = 0;
  let closeTimer = 0;
  let lastPointer: { x: number; y: number } | null = null;
  let lastInput: 'pointer' | 'keyboard' | null = null;

  const clearTimers = () => {
    if (openTimer) win.clearTimeout(openTimer);
    if (closeTimer) win.clearTimeout(closeTimer);
    openTimer = 0;
    closeTimer = 0;
  };

  const closeSubmenu = (refocusOwner = false) => {
    if (!active?.submenu) return;
    const { owner, panel } = active.submenu;
    panel.remove();
    owner.classList.remove('is-open');
    owner.setAttribute('aria-expanded', 'false');
    active.submenu = undefined;
    if (refocusOwner && owner.isConnected) owner.focus({ preventScroll: true });
  };

  const closeActiveMenu = (restoreFocus = false) => {
    clearTimers();
    if (!active) return;
    const state = active;
    active = null;
    state.submenu?.panel.remove();
    state.layer.remove();
    if (restoreFocus) {
      const target = state.previousFocus;
      if (target?.isConnected && typeof target.focus === 'function') {
        target.focus({ preventScroll: true });
      } else {
        editor.focusGrid?.();
      }
    }
  };

  const openSubmenu = (owner: HTMLButtonElement, focusFirst: boolean) => {
    if (!active || owner.disabled) return;
    if (active.submenu?.owner === owner) {
      if (focusFirst) focusFirstEnabled(active.submenu.panel);
      return;
    }
    const def = active.defs.get(owner);
    if (!def?.children?.length) return;
    clearTimers();
    closeSubmenu(false);
    const { panel } = renderPanel(def.children, true, def.label, active.defs);
    panel.style.visibility = 'hidden';
    active.layer.append(panel);

    const ownerRect = owner.getBoundingClientRect();
    const panelRect = panel.getBoundingClientRect();
    let left = ownerRect.right + 4;
    if (left + panelRect.width > win.innerWidth - 8) {
      left = ownerRect.left - panelRect.width - 4;
    }
    left = clampPosition(left, win.innerWidth, panelRect.width);
    let top = ownerRect.top - 5;
    if (top + panelRect.height > win.innerHeight - 8) {
      top = win.innerHeight - panelRect.height - 8;
    }
    top = clampPosition(top, win.innerHeight, panelRect.height);

    panel.style.left = `${left}px`;
    panel.style.top = `${top}px`;
    panel.style.visibility = '';
    owner.classList.add('is-open');
    owner.setAttribute('aria-expanded', 'true');
    active.submenu = { panel, owner };
    panel.addEventListener('pointerenter', () => {
      if (closeTimer) win.clearTimeout(closeTimer);
      closeTimer = 0;
    });
    if (focusFirst) focusFirstEnabled(panel);
  };

  const scheduleSubmenuOpen = (owner: HTMLButtonElement) => {
    if (!active || owner.disabled) return;
    if (openTimer) win.clearTimeout(openTimer);
    openTimer = win.setTimeout(() => {
      openTimer = 0;
      openSubmenu(owner, false);
    }, 90);
  };

  const scheduleSubmenuClose = () => {
    if (closeTimer) win.clearTimeout(closeTimer);
    closeTimer = win.setTimeout(() => {
      closeTimer = 0;
      closeSubmenu(false);
    }, 170);
  };

  const executeNode = (node: MenuItemDef, previousFocus: HTMLElement | null) => {
    closeActiveMenu(false);
    let result: unknown;
    try {
      result = runMenuNode(editor, node);
    } catch (error) {
      console.error('Workbook context menu action failed', error);
      result = false;
    }
    Promise.resolve(result).finally(() => {
      win.requestAnimationFrame(() => {
        const focused = root.activeElement;
        if (focused && focused !== editor && focused.isConnected) return;
        if (previousFocus?.isConnected && typeof previousFocus.focus === 'function') {
          previousFocus.focus({ preventScroll: true });
        } else {
          editor.focusGrid?.();
        }
      });
    });
  };

  const renderPanel = (
    nodes: MenuNode[],
    submenu: boolean,
    label: string,
    defs: WeakMap<HTMLButtonElement, MenuItemDef>
  ): { panel: HTMLDivElement } => {
    const panel = doc.createElement('div');
    panel.className = 'qy-context-menu';
    panel.setAttribute('role', 'menu');
    panel.setAttribute('aria-label', label);
    panel.tabIndex = -1;
    if (submenu) panel.dataset.submenu = 'true';

    let emitted = false;
    let pendingSeparator = false;
    for (const node of nodes) {
      if (node.kind === 'separator') {
        if (emitted) pendingSeparator = true;
        continue;
      }
      if (pendingSeparator && emitted) {
        const line = doc.createElement('div');
        line.className = 'qy-context-sep';
        line.setAttribute('role', 'separator');
        panel.append(line);
      }
      pendingSeparator = false;

      const button = doc.createElement('button');
      button.type = 'button';
      button.className = 'qy-context-item';
      button.dataset.itemId = node.id;
      button.tabIndex = -1;
      button.disabled = !node.enabled;
      button.setAttribute('role', node.checked === undefined ? 'menuitem' : 'menuitemcheckbox');
      if (node.checked !== undefined) {
        button.setAttribute('aria-checked', String(!!node.checked));
      }
      if (!node.enabled) button.setAttribute('aria-disabled', 'true');
      if (node.children?.length) {
        button.setAttribute('aria-haspopup', 'menu');
        button.setAttribute('aria-expanded', 'false');
      }
      defs.set(button, node);

      const icon = doc.createElement('span');
      icon.className = 'qy-context-icon';
      if (node.color || node.icon === 'swatch-none') {
        const swatch = doc.createElement('span');
        swatch.className = 'qy-context-swatch';
        if (node.color) swatch.style.background = node.color;
        else swatch.dataset.none = 'true';
        icon.append(swatch);
      } else {
        icon.innerHTML = iconMarkup(node.icon);
      }

      const text = doc.createElement('span');
      text.className = 'qy-context-label';
      text.textContent = node.label;

      const tail = doc.createElement('span');
      tail.className = 'qy-context-tail';
      if (node.checked) {
        const check = doc.createElement('span');
        check.className = 'qy-context-check';
        check.innerHTML = iconMarkup('check');
        tail.append(check);
      }
      if (node.shortcut) {
        const shortcut = doc.createElement('span');
        shortcut.className = 'qy-context-shortcut';
        shortcut.textContent = node.shortcut;
        tail.append(shortcut);
      }
      if (node.children?.length) {
        const arrow = doc.createElement('span');
        arrow.className = 'qy-context-arrow';
        arrow.innerHTML = iconMarkup('chevron');
        tail.append(arrow);
      }

      button.append(icon, text);
      if (tail.childNodes.length) button.append(tail);

      button.addEventListener('pointerenter', event => {
        if (!active || button.disabled) return;
        if (!active.pointerMoved) {
          const anchor = active.pointerAnchor;
          const moved =
            !anchor ||
            Math.abs(event.clientX - anchor.x) > 1 ||
            Math.abs(event.clientY - anchor.y) > 1;
          if (!moved) return;
          active.pointerMoved = true;
        }
        if (closeTimer) win.clearTimeout(closeTimer);
        closeTimer = 0;
        if (node.children?.length) {
          if (active.submenu?.owner !== button) scheduleSubmenuOpen(button);
        } else {
          if (openTimer) win.clearTimeout(openTimer);
          openTimer = 0;
          if (active.submenu && active.submenu.owner !== button) scheduleSubmenuClose();
        }
      });

      button.addEventListener('click', event => {
        event.preventDefault();
        event.stopPropagation();
        if (!active || button.disabled) return;
        if (node.children?.length) {
          openSubmenu(button, lastInput === 'keyboard');
          return;
        }
        executeNode(node, active.previousFocus);
      });

      panel.append(button);
      emitted = true;
    }

    return { panel };
  };

  const openMenu = (request: ContextMenuRequestModel): boolean => {
    normalizeHeaderSelection(editor, root, request);
    const nodes = buildContextMenu(editor, request);
    if (!nodes.some(node => node.kind === 'item')) return false;
    closeActiveMenu(false);

    const defs = new WeakMap<HTMLButtonElement, MenuItemDef>();
    const layer = doc.createElement('div');
    layer.className = 'qy-context-layer';
    const { panel: main } = renderPanel(nodes, false, MENU_LABELS[request.menu], defs);
    main.style.visibility = 'hidden';
    layer.append(main);
    root.append(layer);
    active = {
      layer,
      main,
      defs,
      previousFocus: null,
      pointerAnchor: lastPointer ? { ...lastPointer } : null,
      pointerMoved: false
    };

    const rect = main.getBoundingClientRect();
    let left = request.x + 2;
    let top = request.y + 2;
    if (request.menu === 'tab') {
      top = request.y - rect.height - 6;
      if (top < 8) top = request.y + 8;
    }
    left = clampPosition(left, win.innerWidth, rect.width);
    top = clampPosition(top, win.innerHeight, rect.height);
    main.style.left = `${left}px`;
    main.style.top = `${top}px`;
    main.style.visibility = '';

    layer.addEventListener('pointerleave', () => {
      if (!active || active.layer !== layer) return;
      scheduleSubmenuClose();
    });

    win.queueMicrotask(() => {
      if (!active || active.layer !== layer) return;
      const focused = root.activeElement;
      active.previousFocus =
        focused && typeof (focused as HTMLElement).focus === 'function' && !layer.contains(focused)
          ? (focused as HTMLElement)
          : null;
      if (lastInput === 'pointer') main.focus({ preventScroll: true });
      else focusFirstEnabled(main);
    });
    return true;
  };

  const onDocumentPointerDown = (event: PointerEvent) => {
    lastInput = 'pointer';
    if (!active) return;
    if (event.composedPath().includes(active.layer)) return;
    closeActiveMenu(false);
  };

  const onDocumentPointerMove = (event: PointerEvent) => {
    lastPointer = { x: event.clientX, y: event.clientY };
  };

  const onDocumentKeyDown = (event: KeyboardEvent) => {
    if (!event.isComposing) lastInput = 'keyboard';
    if (!active || event.isComposing) return;
    const focused = root.activeElement as HTMLElement | null;
    const inSubmenu = !!active.submenu && !!focused && active.submenu.panel.contains(focused);
    const panel = inSubmenu ? active.submenu!.panel : active.main;

    const stop = () => {
      event.preventDefault();
      event.stopImmediatePropagation();
    };

    if (event.key === 'Escape') {
      stop();
      if (active.submenu) {
        closeSubmenu(true);
      } else {
        closeActiveMenu(true);
      }
      return;
    }
    if (event.key === 'Tab') {
      stop();
      closeActiveMenu(true);
      return;
    }

    if (event.key === 'ArrowDown' || event.key === 'ArrowUp' || event.key === 'Home' || event.key === 'End') {
      if (!inSubmenu) closeSubmenu(false);
      const buttons = menuButtons(panel);
      if (!buttons.length) return;
      stop();
      const current = focused instanceof HTMLButtonElement ? buttons.indexOf(focused) : -1;
      let next = current;
      if (event.key === 'Home') next = 0;
      else if (event.key === 'End') next = buttons.length - 1;
      else if (event.key === 'ArrowDown') next = current < 0 ? 0 : (current + 1) % buttons.length;
      else next = current < 0 ? buttons.length - 1 : (current - 1 + buttons.length) % buttons.length;
      const item = buttons[next];
      item?.focus({ preventScroll: true });
      if (item) {
        const bounds = panel.getBoundingClientRect();
        const row = item.getBoundingClientRect();
        if (row.top < bounds.top + 5) panel.scrollTop -= bounds.top + 5 - row.top;
        else if (row.bottom > bounds.bottom - 5) panel.scrollTop += row.bottom - bounds.bottom + 5;
      }
      return;
    }

    if (event.key === 'ArrowRight') {
      if (focused instanceof HTMLButtonElement) {
        const def = active.defs.get(focused);
        if (def?.children?.length && !focused.disabled) {
          stop();
          openSubmenu(focused, true);
        }
      }
      return;
    }

    if (event.key === 'ArrowLeft') {
      if (active.submenu) {
        stop();
        closeSubmenu(true);
      }
      return;
    }

    if (event.key === 'Enter' || event.key === ' ') {
      if (!(focused instanceof HTMLButtonElement) || !panel.contains(focused) || focused.disabled) return;
      stop();
      const def = active.defs.get(focused);
      if (!def) return;
      if (def.children?.length) {
        openSubmenu(focused, true);
      } else {
        executeNode(def, active.previousFocus);
      }
    }
  };

  const onDocumentScroll = (event: Event) => {
    if (!active) return;
    if (event.composedPath().includes(active.layer)) return;
    closeActiveMenu(false);
  };

  const onWindowResize = () => closeActiveMenu(false);
  const onWindowBlur = () => closeActiveMenu(false);

  const handler: ContextMenuHandler = request => {
    if (!request || !request.items?.length) return false;
    return openMenu(request);
  };

  const previousSurfaceActions = { ...editor.surfaceActions };
  const previousHandler = previousSurfaceActions.onContextMenu;
  editor.surfaceActions = { ...previousSurfaceActions, onContextMenu: handler };

  doc.addEventListener('pointerdown', onDocumentPointerDown, true);
  doc.addEventListener('pointermove', onDocumentPointerMove, true);
  doc.addEventListener('keydown', onDocumentKeyDown, true);
  doc.addEventListener('scroll', onDocumentScroll, true);
  win.addEventListener('resize', onWindowResize);
  win.addEventListener('blur', onWindowBlur);

  return () => {
    closeActiveMenu(false);
    doc.removeEventListener('pointerdown', onDocumentPointerDown, true);
    doc.removeEventListener('pointermove', onDocumentPointerMove, true);
    doc.removeEventListener('keydown', onDocumentKeyDown, true);
    doc.removeEventListener('scroll', onDocumentScroll, true);
    win.removeEventListener('resize', onWindowResize);
    win.removeEventListener('blur', onWindowBlur);
    if (editor.surfaceActions?.onContextMenu === handler) {
      const next = { ...editor.surfaceActions };
      if (previousHandler) next.onContextMenu = previousHandler;
      else delete next.onContextMenu;
      editor.surfaceActions = next;
    }
    if (ownsStyle) existingStyle?.remove();
  };
}
