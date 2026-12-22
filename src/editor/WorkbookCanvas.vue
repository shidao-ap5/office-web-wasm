<template>
  <div ref="host" class="workbook-canvas" :class="{ folded }" data-office-theme="light" @keydown.esc.stop>
    <button
      class="sheet-fold"
      :aria-expanded="!folded"
      :title="folded ? '展开工具栏' : '收起工具栏'"
      @mousedown.prevent
      @click="folded = !folded"
    >
      <img
        :src="workbookIcon('fold')"
        width="16"
        height="16"
        alt=""
        :style="{ transform: folded ? 'rotate(180deg)' : 'none' }"
      />
    </button>
    <RibbonScroll v-if="!folded" :host="host" :panel="panel" :tab="tabs.find(t => t.active)?.id || ''" />
    <Teleport v-if="home" :to="home">
      <div class="sheet-history" @mousedown.prevent>
        <button
          v-for="action in historyActions"
          :key="action.name"
          :title="action.name"
          :disabled="action.disabled"
          @click="action.button.click()"
        >
          <img :src="workbookIcon(action.name === '撤销' ? 'undo' : 'redo')" width="16" height="16" alt="" />
        </button>
      </div>
    </Teleport>
    <Teleport v-if="target" :to="target">
      <RibbonTabs kind="xlsx" label="表格工具" :tabs="labels" :active="primaryTabs.find(t => t.active)?.id || ''"
        @select="selectTab"/>
    </Teleport>
  </div>
</template>

<script setup lang="ts">
import RibbonTabs from '../toolbar/RibbonTabs.vue';
import type { CollaborationOptions, CollaborationState } from 'ooxml-core/collab';
import { defineXlsxEditor, type XlsxEditorElement } from 'ooxml-ui/xlsx';
import { computed, onBeforeUnmount, onMounted, ref, shallowRef, watch } from 'vue';
import { chineseFamilies, localFamilies } from './officeFonts';
import RibbonScroll from './RibbonScroll.vue';
import chrome from './workbookChrome.css?raw';
import { installWorkbookContext } from './workbookContext';
import { installWorkbookDialogs } from './workbookDialogs';
import { installWorkbookGrid } from './workbookGrid';
import { workbookIcon } from './workbookIcon';
import { installWorkbookMenus } from './workbookMenus';
import { installWorkbookPainter } from './workbookPainter';
import { installWorkbookScroll } from './workbookScroll';
import { installWorkbookRibbon } from './workbookRibbon';
import { syncWorkbookSurfaces } from './workbookSurfaces';
import { attachXlsxZhLocalizer } from './xlsxZhPatch';
const panel = shallowRef<HTMLElement>();
const props = withDefaults(
  defineProps<{ live?: CollaborationOptions; source: ArrayBuffer; name: string; author: string; canDownload?: boolean }>(),
  { canDownload: false }
);
const emit = defineEmits<{
  liveState: [state: CollaborationState];
  ready: [];
  position: [position: string];
  change: [];
  save: [];
  error: [message: string];
  warning: [message: string];
}>();

const host = ref<HTMLElement>();
let editor: XlsxEditorElement;
let stopLocalizer: (() => void) | undefined;
const cleanup: Array<() => void> = [];
let ready = false;
let checkingSync = false;
const target = shallowRef<HTMLElement>();
const folded = ref(false);
const home = shallowRef<HTMLElement>();
const historyActions = shallowRef<{ name: string; disabled: boolean; button: HTMLButtonElement }[]>([]);
const tabNames: Record<string, string> = {
  Home: '开始',
  Insert: '插入',
  Draw: '绘图',
  'Page Layout': '页面布局',
  Formulas: '公式',
  Data: '数据',
  Review: '审阅',
  View: '视图',
  Help: '帮助',
  Developer: '开发工具',
  Automate: '自动化'
};

const tabs = shallowRef<{ id: string; label: string; active: boolean; button: HTMLButtonElement }[]>([]);
const order = ['home', 'insert', 'page-layout', 'draw', 'data', 'formulas', 'review', 'view', 'help'];
const primaryTabs = computed(() =>
  tabs.value
    .toSorted((a, b) => (order.indexOf(a.id) + 1 || 99) - (order.indexOf(b.id) + 1 || 99))
);
const labels = computed(() => primaryTabs.value.map(({id, label}) => ({
  id, label: id === 'help' ? '效率' : id === 'review' ? '协作' : label
})));
function selectTab(id: string) {
  folded.value = false;
  primaryTabs.value.find(t => t.id === id)?.button.click();
}
const headStyle = document.createElement('style');
let surfaceObserver: MutationObserver | undefined;
let observer: MutationObserver | undefined;
function applyDownloadPolicy() {
  if (!editor) return;
  const canDownload = props.canDownload === true;
  editor.customization = {
    ribbon: { hiddenTabs: ['file'] },
    capabilities: { share: false, export: canDownload, print: canDownload }
  };
  editor.hiddenActions = canDownload ? [] : ['drawing.download-embedded', 'page.preview'];
}
function mountTools() {
  const root = editor.shadowRoot;
  const ribbon = root?.querySelector('.xve-ribbon')?.shadowRoot;
  const slot = host.value?.closest('.is-sheet')?.querySelector<HTMLElement>('.deck-tabs-slot');
  if (!slot || !root || !ribbon) return;
  const rail = installWorkbookRibbon(root);
  cleanup.push(
    rail.dispose,
    installWorkbookGrid(root),
    installWorkbookScroll(root),
    installWorkbookPainter(root),
    installWorkbookContext(root),
    installWorkbookDialogs(root),
    installWorkbookMenus(root)
  );
  const sync = () => {
    panel.value = root.querySelector<HTMLElement>('.ribbon-panel:not([hidden])') ?? undefined;

    rail.update(panel.value);
    tabs.value = Array.from(ribbon.querySelectorAll<HTMLButtonElement>('button[data-tab]'), button => ({
      id: button.dataset.tab!,
      label: tabNames[button.textContent?.trim() || ''] || button.textContent?.trim() || '',
      active: button.getAttribute('aria-selected') === 'true',
      button
    }));
  };
  sync();
  if (!tabs.value.length) return;
  target.value = slot;
  const style = document.createElement('style');
  style.textContent = chrome;
  root.append(style);
  headStyle.textContent = '.head{display:none!important}';
  ribbon.append(headStyle);
  const historySlot = document.createElement('div');
  historySlot.style.display = 'contents';
  home.value = historySlot;
  function attachHistory() {
    const panelHome = root?.querySelector('#xve-panel-home');
    if (panelHome && historySlot.parentNode !== panelHome) panelHome.prepend(historySlot);
  }
  attachHistory();
  const title = root.querySelector('.xve-titlebar')?.shadowRoot;
  function syncHistory() {
    historyActions.value = Array.from(
      title?.querySelectorAll<HTMLButtonElement>('[data-command=undo],[data-command=redo]') ?? [],
      button => ({
        name: button.dataset.command === 'undo' ? '撤销' : '重做',

        disabled: button.disabled,
        button
      })
    );
  }
  syncHistory();
  observer = new MutationObserver(() => {
    sync();
    syncHistory();
  });
  surfaceObserver = new MutationObserver(() => {
    attachHistory();
    panel.value = root.querySelector<HTMLElement>('.ribbon-panel:not([hidden])') ?? undefined;
    rail.update(panel.value);
    syncWorkbookSurfaces(root, [...chineseFamilies, ...localFamilies.value]);
  });
  syncWorkbookSurfaces(root, [...chineseFamilies, ...localFamilies.value]);
  rail.update(panel.value);
  surfaceObserver.observe(root, { childList: true, subtree: true });
  if (title) observer.observe(title, { subtree: true, childList: true, attributeFilter: ['disabled'] });
  observer.observe(ribbon, { subtree: true, childList: true, attributeFilter: ['aria-selected'] });
}

onMounted(async () => {
  try {
    defineXlsxEditor();
    editor = document.createElement('xlsx-editor');
    editor.locale = 'zh-CN';
    editor.theme = 'light';
    editor.authorName = props.author;
    editor.googleFonts = false;
    applyDownloadPolicy();
    editor.addEventListener('file-command', event => {
      if (['open', 'new', 'save', 'share'].includes(event.detail.command)) {
        event.preventDefault();
        if (event.detail.command === 'save') emit('save');
      }
    });
    editor.addEventListener('selection-change', ({ detail }) => {
      emit('position', '工作表 ' + (detail.sheet + 1) + ' · ' + detail.active);
    });
    editor.addEventListener('sheet-change', ({ detail }) => {
      emit('position', '工作表 ' + (detail.index + 1) + ' · ' + (editor.getSelection().split(/[,:]/)[0] || 'A1'));
    });
    // Initial room hydration can emit a change even when the workbook is identical.
    let initialBytes: Uint8Array | undefined;
    let revision = 0;
    editor.addEventListener('workbook-change', async () => {
      if (!ready) return;
      const current = ++revision;
      const baseline = initialBytes;
      initialBytes = undefined;
      if (baseline) {
        checkingSync = true;
        const bytes = await editor.saveBytes('xlsx').catch(() => undefined);
        checkingSync = false;
        if (!ready || current !== revision) return;
        if (bytes && bytes.length === baseline.length && bytes.every((value, i) => value === baseline[i])) {
          editor.markClean();
          return;
        }
      }
      emit('change');
    });
    editor.addEventListener('office-vba-command', () => emit('warning', '当前网页版暂不支持编辑或运行 VBA 宏。'));
    editor.addEventListener('workbook-warning', e => emit('warning', e.detail.warnings.join(' · ')));
    editor.addEventListener('workbook-error', e =>
      ready || /WebSocket/i.test(e.detail.message) ? emit('warning', e.detail.message) : emit('error', e.detail.message)
    );
    host.value!.append(editor);
    stopLocalizer = attachXlsxZhLocalizer(editor);
    await editor.load(props.source.slice(0), props.name);
    applyDownloadPolicy();
    if (props.live) {
      if (props.source.byteLength <= 4 * 1024 * 1024) {
        initialBytes = await editor.saveBytes('xlsx').catch(() => undefined);
        if (!editor.isConnected) return;
      }
      editor.addEventListener('collaboration-change', event => {
        emit('liveState', event.detail);
        if (event.detail.synced) setTimeout(() => { initialBytes = undefined; }, 0);
      });
      try {
        await editor.startCollaboration(props.live);
      } catch {
        editor.stopCollaboration();
        emit('warning', 'WebSocket failed to start');
      }
    }
    mountTools();
    ready = true;
    emit('position', '工作表 ' + (editor.activeSheet + 1) + ' · ' + (editor.getSelection().split(/[,:]/)[0] || 'A1'));
    emit('ready');
  } catch {
    emit('error', '无法打开此工作簿，请检查文件格式。');
  }
});

watch(
  () => props.canDownload,
  () => {
    if (ready) applyDownloadPolicy();
  }
);

onBeforeUnmount(() => {
  ready = false;
  if (props.live) editor?.stopCollaboration();
  surfaceObserver?.disconnect();
  observer?.disconnect();
  stopLocalizer?.();
  cleanup.forEach(dispose => dispose());
});

function commit() {
  if (checkingSync) throw new Error('正在核对同步内容，请稍后重试');
  if (ready && !editor.commitEdit()) throw new Error('请先完成单元格输入并检查数据验证规则');
}

async function exportFile(name: string) {
  if (!ready) throw new Error('工作簿尚未就绪');
  const bytes = await editor.saveBytes('xlsx');
  return new File([new Uint8Array(bytes)], name, {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
  });
}

function follow(position: string) {
  const match = /^工作表 (\d+) · ([A-Z]{1,3}[1-9]\d{0,6})$/.exec(position);
  if (!ready || !match || !editor.commitEdit()) return;
  const index = Number(match[1]) - 1;
  if (index < 0 || index >= (editor.workbook?.sheets.length ?? 0)) {
    return emit('warning', '当前版本没有这个工作表');
  }
  editor.setActiveSheet(index);
  if (editor.activeSheet === index) editor.select(match[2]);
}

defineExpose({ follow, exportFile, commit, markSaved: () => editor.markClean() });
</script>

<style scoped>
.workbook-canvas {
  position: relative;
  height: 100%;
  min-height: 0;
  --office-accent: #109968;
  --xve-primary: #109968;
  --office-font: -apple-system, BlinkMacSystemFont, 'PingFang SC', 'Microsoft YaHei', sans-serif;
  background: #f3f5f7;
}
.workbook-canvas :deep(xlsx-editor) {
  display: block;
  height: 100%;
  width: 100%;
  font-family: var(--office-font);
}
.sheet-fold {
  position: absolute;
  top: 8px;
  right: 12px;
  width: 30px;
  height: 28px;
  display: grid;
  place-items: center;
  color: #667085;
  background: white;
  border: 0;
  border-left: 1px solid #e4e7eb;
  cursor: pointer;
  z-index: 24;
}
.sheet-fold:hover {
  background: #f2f4f6;
}
.folded {
  --sheet-formula-space: 35px;
  --sheet-ribbon-display: none;
}
.folded .sheet-fold {
  top: 4px;
  right: 5px;
}
</style>
