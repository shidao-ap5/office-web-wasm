<template>
  <div
    class="deck-shell"
    :style="{ '--deck-slide': JSON.stringify('幻灯片 【' + slideNumber + '】 的评论') }"
    :class="{ expanded, 'efficiency-mode': current === 'efficiency' }"
    :data-format-painter="painterMode"
    @keydown.esc.stop
  >
    <Teleport v-if="status" :to="status">
      <div class="slide-pages" aria-label="幻灯片导航">
        <button title="上一张" :disabled="slideNumber <= 1" @click="viewer?.goTo(slideNumber - 2)"><ChevronLeft :size="15" /></button>
        <span>{{ slideNumber }} / {{ totalSlides }}</span>
        <button title="下一张" :disabled="slideNumber >= totalSlides" @click="viewer?.goTo(slideNumber)"><ChevronRight :size="15" /></button>
      </div>
    </Teleport>
    <Teleport v-if="target && quickSlot" :to="target">
      <RibbonTabs kind="pptx" label="演示工具" :tabs="primaryTabs" :active="current" :expanded="expanded"
        @select="choose" @density="toggleExpanded"/>
    </Teleport>
    <div
      v-if="ready && current === 'efficiency'"
      class="deck-efficiency"
      role="toolbar"
      aria-label="效率工具"
      @mousedown.prevent
    >
      <button
        v-for="action in efficiencyActions"
        :key="action.label"
        type="button"
        :title="action.title"
        :data-deck-icon="action.iconKey"
        @click="action.run()"
      >
        <component :is="action.icon" :size="17" :stroke-width="1.65" />
        <span>{{ action.label }}</span>
      </button>
    </div>
    <div ref="host" class="presentation-canvas" data-office-theme="light" />
    <Teleport v-if="quickSlot" :to="quickSlot">
      <div v-if="ready && !expanded" class="deck-quick" @mousedown.prevent>
        <button title="撤销" data-deck-icon="undo" :disabled="!undoable" @click="viewer?.undo()">
          <Undo2 :size="17" />
        </button>
        <button title="重做" data-deck-icon="redo" :disabled="!redoable" @click="viewer?.redo()">
          <Redo2 :size="17" />
        </button>
        <button title="从当前幻灯片开始播放" data-deck-icon="present" @click="startPresent">
          <Presentation :size="17" />
        </button>
      </div>
    </Teleport>
    <RibbonScroll
      v-if="!expanded && current !== 'efficiency'"
      :host="host"
      :panel="quickSlot"
      :tab="current"
    />
    <aside v-if="ready" class="deck-rail" aria-label="演示快捷工具">
      <button
        v-for="item in tools"
        :key="item.label"
        type="button"
        :title="item.label"
        :aria-label="item.label"
        :data-deck-icon="item.iconKey"
        :aria-pressed="item.active()"
        @mousedown.prevent
        @click="item.run()"
      >
        <component :is="item.icon" :size="17" :stroke-width="1.65" />
        <span>{{ item.label }}</span>
      </button>
    </aside>
    <span class="deck-sr-only" role="status" aria-live="polite">{{ liveMessage }}</span>
  </div>
</template>

<script setup lang="ts">
import RibbonTabs from '../toolbar/RibbonTabs.vue';
import { installDeckIcons } from './officeRibbonIcon';
import RibbonScroll from './RibbonScroll.vue';
import {
  Undo2,
  Redo2,
  Presentation,
  Settings,
  PanelsTopLeft,
  ListVideo,
  MessageSquareText,
  StickyNote,
  ChevronLeft,
  ChevronRight,

  GalleryHorizontalEnd,
  Search,
  Replace,
  MousePointer2,
  Keyboard
} from 'lucide-vue-next';
import { PowerPointViewer, type PowerPointViewerExpose, type PowerPointViewerProps } from 'pptx-vue-viewer';
import { toVueI18nSyntax, translationsEn } from 'pptx-vue-viewer/i18n';
import { translationsZhCN } from 'pptx-vue-viewer/i18n/zh-CN';
import { createApp, h, nextTick, onBeforeUnmount, onMounted, ref, shallowRef, watch } from 'vue';
import { createI18n } from 'vue-i18n';
import 'pptx-vue-viewer/styles';
import { attachPptxZhLocalizer, PPTX_EXTRA_ZH_CN } from './pptxZhPatch';
import { preparePlayback } from './deckPlayback';
import { installDeckChrome } from './deckChrome';
import {
  installDeckPainter,
  type DeckPainterHandle,
  type DeckPainterMode
} from './deckFormatPainter';

import type { CollaborationOptions, CollaborationState } from 'ooxml-core/collab';
const props = withDefaults(
  defineProps<{ live?: CollaborationOptions; source: ArrayBuffer; name: string; author: string; canDownload?: boolean }>(),
  { canDownload: false }
);
const emit = defineEmits<{
  liveState: [state: CollaborationState];
  ready: [];
  position: [position: string];
  change: [];
  error: [message: string];
  warning: [message: string];
}>();

const host = ref<HTMLElement>();
const viewer = shallowRef<PowerPointViewerExpose>();
let stopLocalizer: (() => void) | undefined;

const target = shallowRef<HTMLElement>();
const ready = ref(false);
const expanded = ref(false);
const current = ref('home');
const inspector = ref(false);
const notesOpen = ref(false);
const painterMode = ref<DeckPainterMode>('idle');
const liveMessage = ref('');
const quickSlot = shallowRef<HTMLElement>();
let painter: DeckPainterHandle | undefined;

const primaryTabs = [
  { id: 'home', label: '开始' },
  { id: 'insert', label: '插入' },
  { id: 'draw', label: '绘图' },
  { id: 'design', label: '设计' },
  { id: 'transitions', label: '切换' },
  { id: 'animations', label: '动画' },
  { id: 'slideShow', label: '播放' },
  { id: 'record', label: '录制' },
  { id: 'review', label: '审阅' },
  { id: 'view', label: '视图' },
  { id: 'efficiency', label: '效率' },
  { id: 'help', label: '帮助' }
];

const find = (selector: string) => host.value?.querySelector<HTMLElement>(selector);
const internalTab = (id: string) =>
  find('pptx-ui-ribbon-tabs')?.shadowRoot?.querySelector<HTMLButtonElement>(`button[data-tab="${id}"]`);
const selectedInternalTab = () => find('pptx-ui-ribbon-tabs')?.getAttribute('selected') || '';

// The viewer exposes slide commands but ribbon navigation lives in its web components.
function choose(id: string) {
  if (id === 'efficiency') {
    enterEfficiency();
    return;
  }
  activate(id);
}
function enterEfficiency() {
  current.value = 'efficiency';
  if (selectedInternalTab() !== 'home') internalTab('home')?.click();
  find('[data-pptx-chrome=ribbon-content]')?.scrollTo(0, 0);
  requestAnimationFrame(syncChrome);
}
function activate(id: string) {
  const tab = internalTab(id);
  if (!tab) {
    emit('warning', '当前版本没有这个演示工具页签');
    return;
  }
  if (selectedInternalTab() !== id) tab.click();
  current.value = id;
  nextTick(() => {
    find('[data-pptx-chrome=ribbon-content]')?.scrollTo(0, 0);
    syncChrome();
  });
}
function clickControl(selector: string) {
  const control = find(selector);
  const candidate =
    control instanceof HTMLButtonElement
      ? control
      : control?.shadowRoot?.querySelector<HTMLButtonElement>('button') ??
        control?.querySelector<HTMLButtonElement>('button') ??
        (control as HTMLButtonElement | null);
  if (!candidate || candidate.disabled || candidate.matches(':disabled')) {
    emit('warning', '当前状态下无法使用此工具');
    return false;
  }
  candidate.click();
  return true;
}
function command(tab: string, selector: string) {
  activate(tab);
  requestAnimationFrame(() => {
    clickControl(selector);
    requestAnimationFrame(syncChrome);
  });
}
function runHiddenControl(selector: string, fallbackTab?: string) {
  if (find(selector)) {
    if (clickControl(selector)) requestAnimationFrame(syncChrome);
    return;
  }
  if (fallbackTab) command(fallbackTab, selector);
  else emit('warning', '当前状态下无法使用此工具');
}
function toggleInspector() {
  find('[data-pptx-chrome=ribbon-primary] button[title*="属性面板"]')?.click();
  requestAnimationFrame(syncChrome);
}
function toggleNotes() {
  find('[data-pptx-chrome="notes-header"]')?.click();
  requestAnimationFrame(syncChrome);
}
function startPresent() {
  if (!viewer.value) return;
  viewer.value.setMode('present');
}
function selectAllElements() {
  const active = viewer.value?.getActiveSlide();
  if (!viewer.value || !active?.elements.length) {
    emit('warning', '当前幻灯片没有可选对象');
    return;
  }
  viewer.value.selectElements(active.elements.map(element => element.id));
}
function openShortcuts() {
  if (clickControl('button[title="设置和快捷键"]')) return;
  command('help', 'button[title="键盘快捷键"]');
}
function toggleExpanded() {
  expanded.value = !expanded.value;
  nextTick(() => {
    styleRibbon();
    requestAnimationFrame(syncChrome);
  });
}
const tools = [
  {
    label: '属性',
    iconKey: 'format',
    icon: Settings,
    active: () => inspector.value,
    run: toggleInspector
  },
  {
    label: '模板',
    iconKey: 'template',
    icon: PanelsTopLeft,
    active: () => current.value === 'design',
    run: () => activate('design')
  },
  {
    label: '切换',
    iconKey: 'transition',
    icon: GalleryHorizontalEnd,
    active: () => current.value === 'transitions',
    run: () => activate('transitions')
  },
  {
    label: '动画',
    iconKey: 'animation',
    icon: ListVideo,
    active: () => current.value === 'animations',
    run: () => activate('animations')
  },
  {
    label: '评论',
    iconKey: 'comment',
    icon: MessageSquareText,
    active: () => !!comments.value,
    run: () => command('review', '[data-ribbon-control="review.comments.showComments"]')
  },
  {
    label: '备注',
    iconKey: 'notes',
    icon: StickyNote,
    active: () => notesOpen.value,
    run: toggleNotes
  }
];
const efficiencyActions = [
  {
    label: '查找',
    title: '在演示文稿中查找',
    iconKey: 'search',
    icon: Search,
    run: () => runHiddenControl('[data-ribbon-control="home.editing.find"]', 'home')
  },
  {
    label: '替换',
    title: '替换演示文稿中的文字',
    iconKey: 'replace',
    icon: Replace,
    run: () => runHiddenControl('[data-ribbon-control="home.editing.replace"]', 'home')
  },
  {
    label: '备注',
    title: '显示或隐藏演讲者备注',
    iconKey: 'notes',
    icon: StickyNote,
    run: toggleNotes
  },
  {
    label: '属性',
    title: '显示或隐藏属性面板',
    iconKey: 'format',
    icon: Settings,
    run: toggleInspector
  },
  {
    label: '全选对象',
    title: '选择当前幻灯片中的全部对象',
    iconKey: 'select-all',
    icon: MousePointer2,
    run: selectAllElements
  },
  {
    label: '快捷键',
    title: '查看快捷键与设置',
    iconKey: 'keyboard',
    icon: Keyboard,
    run: openShortcuts
  }
];
const undoable = ref(false);
const redoable = ref(false);
const comments = ref(false);
const slideNumber = ref(1);
const totalSlides = ref(0);
const status = shallowRef<HTMLElement>();
// Ribbon groups and commands use separate shadow trees. Share one sheet across them.
const compactSheet = new CSSStyleSheet();
compactSheet.replaceSync(`
@media(min-width:768px){
:host-context(.deck-shell:not(.expanded)) :is(.group,.body,.controls,.row,.stack,.section,.column){
 display:flex!important;align-items:center!important;flex-flow:row nowrap!important;min-height:0!important;height:32px!important;width:max-content!important;gap:4px!important;padding-block:0!important
}
:host-context(.deck-shell:not(.expanded)) :is(.face,.foot){display:none!important}
:host-context(.deck-shell:not(.expanded)) button[part=button]{
 display:inline-flex!important;align-items:center!important;justify-content:center!important;flex-direction:row!important;height:30px!important;min-height:0!important;width:max-content!important;max-width:none!important;padding:0 6px!important;gap:5px!important;border-radius:5px
}
:host-context(.deck-shell:not(.expanded)) .glyph{width:17px!important;height:17px!important;color:#343434}
:host-context(.deck-shell:not(.expanded)) .label{font-size:13px!important;white-space:nowrap!important;max-width:none!important;width:auto!important}
}`);
function styleRibbon() {
  const editor = host.value?.querySelector<HTMLElement>('.pptx-vue-viewer') ?? host.value ?? null;
  installDeckIcons(editor);
  installDeckChrome(editor);
  status.value = find('pptx-ui-status-bar') ?? undefined;
  totalSlides.value = viewer.value?.getSlideCount() ?? 0;
  // The viewer collapses whole groups on resize. RibbonScroll handles overflow instead.
  quickSlot.value?.querySelectorAll('[data-ribbon-group][data-collapsed], pptx-ui-ribbon-group[data-collapsed]')
    .forEach(group => group.removeAttribute('data-collapsed'));
  quickSlot.value
    ?.querySelectorAll(
      'pptx-ui-ribbon-group,pptx-ui-ribbon-command,pptx-ui-ribbon-section,pptx-ui-slide-show-options'
    )
    .forEach(element => {
      const root = element.shadowRoot;
      if (root && !root.adoptedStyleSheets.includes(compactSheet)) {
        root.adoptedStyleSheets.push(compactSheet);
      }
    });
}
function syncChrome() {
  if (!host.value) return;
  const selected = selectedInternalTab();
  if (current.value !== 'efficiency' && selected && selected !== current.value) {
    current.value = selected;
  }
  quickSlot.value = find('[data-pptx-chrome=ribbon-content]') ?? host.value.querySelector<HTMLElement>('[data-pptx-chrome=ribbon-content]') ?? undefined;
  if (!quickSlot.value) current.value = selected || 'home';
  styleRibbon();
  undoable.value = viewer.value?.canUndo() ?? false;
  redoable.value = viewer.value?.canRedo() ?? false;
  inspector.value = !!find('[data-pptx-chrome=inspector]');
  comments.value = !!find('[data-pptx-comments-panel]');
  const notes = find('[data-pptx-chrome=notes]');
  notesOpen.value = !!notes && notes.getAttribute('data-collapsed') === 'false';
  painter?.sync();
}
const observer = new MutationObserver(() => {
  syncChrome();
});
function updatePainterMode(mode: DeckPainterMode) {
  painterMode.value = mode;
  if (mode === 'locked') {
    liveMessage.value = '格式刷连续模式已开启，按 Esc 或再次点击格式刷退出';
  } else if (mode === 'once') {
    liveMessage.value = '格式刷已启用，请选择要应用格式的对象';
  } else {
    liveMessage.value = '格式刷已关闭';
  }
}

let restorePlayback: (() => void) | undefined;
const mergedZhMessages = {
  ...toVueI18nSyntax(translationsZhCN),
  ...PPTX_EXTRA_ZH_CN
};

import { fallbackFaces, localFaces } from './officeFonts';
const settings: PowerPointViewerProps = {
  content: new Uint8Array(props.source.slice(0)),
  canEdit: true,
  authorName: props.author,
  fileName: props.name,
  defaultLocale: 'zh-CN',
  defaultThemeKey: 'vermilionLight',
  googleFonts: false,
  allowExternalContent: false,
  autosave: false,
  inspectorInitiallyOpen: false,
  ribbonDisplay: 'always',
  customization: {
    hiddenPanels: ['titleBar', 'quickAccessToolbar'],
    disabledFeatures: props.live ? ['ai'] : ['ai', 'collaboration'],
    ribbon: { hiddenTabs: ['file'] },
    capabilities: {
      export: props.canDownload === true,
      print: props.canDownload === true
    }
  }
};

// Keep the presentation's locale and dictionary independent of the admin app.
const app = createApp({
  render: () =>
    h(PowerPointViewer, {
      ...settings,
      fonts: [...fallbackFaces, ...localFaces.value],
      collaboration: props.live,
      onCollaborationChange: (state: CollaborationState) => emit('liveState', state),
      ref: viewer,
      onLoad: () => {
        viewer.value?.setMode('edit');
        viewer.value?.setCapability('export', props.canDownload === true);
        viewer.value?.setCapability('print', props.canDownload === true);
        reportSlide(viewer.value?.getActiveSlideIndex() ?? 0);
        ready.value = true;
        emit('ready');
        nextTick(() => {
          syncChrome();
          requestAnimationFrame(syncChrome);
        });
      },
      onModeChange: (mode: string) => {
        restorePlayback?.();
        restorePlayback = mode === 'present' ? preparePlayback(viewer.value?.getSlides() ?? []) : undefined;
      },
      onActiveSlideChange: (index: number) => {
        reportSlide(index);
        requestAnimationFrame(syncChrome);
      },
      onSelectionChange: (ids: string[]) => {
        painter?.onSelectionChange(ids);
        requestAnimationFrame(syncChrome);
      },
      onChange: () => {
        emit('change');
        requestAnimationFrame(syncChrome);
      },
      onError: (message: string) => (ready.value || /WebSocket/i.test(message) ? emit('warning', message) : emit('error', message))
    })
});

onMounted(() => {
  app
    .use(
      createI18n({
        legacy: false,
        locale: 'zh-CN',
        fallbackLocale: 'en',
        messages: { 'zh-CN': mergedZhMessages, en: translationsEn }
      })
    )
    .mount(host.value!);
  if (host.value) {
    target.value = host.value.closest('.is-deck')?.querySelector<HTMLElement>('.deck-tabs-slot') ?? undefined;
    observer.observe(host.value, {
      childList: true,
      subtree: true,
      attributes: true,
      attributeFilter: ['selected', 'data-collapsed']
    });
    stopLocalizer = attachPptxZhLocalizer(host.value);
    const shell = host.value.closest<HTMLElement>('.deck-shell') ?? host.value;
    painter = installDeckPainter({
      editor: host.value,
      shell,
      viewer: () => viewer.value,
      onModeChange: updatePainterMode,
      onWarning: message => emit('warning', message)
    });
    styleRibbon();
    requestAnimationFrame(syncChrome);
  }
});

onBeforeUnmount(() => {
  restorePlayback?.();
  painter?.dispose();
  observer.disconnect();
  stopLocalizer?.();
  app.unmount();
});

watch(
  () => props.canDownload,
  allowed => {
    viewer.value?.setCapability('export', allowed === true);
    viewer.value?.setCapability('print', allowed === true);
  }
);

let revision = -1;
async function exportFile(name: string, automatic = false) {
  if (!viewer.value) throw new Error('演示文稿尚未就绪');
  const snapshot = await viewer.value.getSaveSnapshot();
  revision = snapshot.revision;
  if (automatic && snapshot.keepOriginal) {
    throw new Error('此演示文稿含无法完整导出的内容，已暂停自动保存。');
  }
  if (snapshot.keepOriginal) {
    emit('warning', '此演示文稿包含无法完整导出的特性，请保留原文件版本。');
  }
  return new File([new Uint8Array(snapshot.content)], name, {
    type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation'
  });
}

function reportSlide(index: number) {
  slideNumber.value = index + 1;
  emit('position', '幻灯片 ' + (index + 1));
}

function follow(position: string) {
  const match = /^幻灯片 (\d+)(?: · \d+)?$/.exec(position);
  if (!match || !viewer.value) return;
  const index = Number(match[1]) - 1;
  if (index < 0 || index >= viewer.value.getSlideCount()) {
    return emit('warning', '当前版本没有这张幻灯片');
  }
  viewer.value.goTo(index);
}

defineExpose({ follow, exportFile, markSaved: () => viewer.value?.acknowledgeSave(revision) });
</script>

<style scoped>
.presentation-canvas {
  height: 100%;
  min-height: 0;
  --office-accent: #e1691c;
  --pptx-primary: #c05310;
  --pptx-ring: #c05310;
  --pptx-background: #f0f0f0;
  --pptx-card: #ffffff;
  --pptx-popover: #ffffff;
  --pptx-border: #e2e4e9;
  --office-font: -apple-system, BlinkMacSystemFont, 'PingFang SC', 'Microsoft YaHei', sans-serif;
  background: #f0f0f0;
  font-family: var(--office-font);
}
.presentation-canvas :deep(> div) {
  height: 100%;
}
.presentation-canvas :deep([role='tablist'] [role='tab'][aria-selected='true']) {
  color: #c05310;
  font-weight: 600;
}
.presentation-canvas :deep(button) {
  font-family: var(--office-font);
}
</style>

<style>
/* Ensure teleported pptx-vue-viewer modals/menus/options appear above DraftEditor (z-index: 2150) */
body:has(.presentation-canvas) > .fixed,
body:has(.presentation-canvas) > div[class*='pptx'],
body:has(.presentation-canvas) > [data-pptx-scope]:not(.contents) {
  z-index: 3320 !important;
}
body:has(.presentation-canvas) > [data-pptx-scope].contents > pptx-ui-options-dialog {
  position: fixed !important;
  inset: 0 !important;
  display: block !important;
  z-index: 3320 !important;
  --office-z-dialog: 3320;
  --office-z-popover: 3320;
  --office-background: #ffffff;
  --office-foreground: #1f2329;
  --office-accent: #c05310;
  --office-accent-foreground: #ffffff;
  --office-border: #e2e4e9;
  --office-selected: #f3ece7;
  --office-muted: #f5f5f5;
  --office-muted-foreground: #666c75;
}
body:has(.presentation-canvas) > [data-pptx-scope].contents > pptx-ui-context-menu {
  --office-z-popover: 3320;
  --office-background: #ffffff;
  --office-foreground: #1f2329;
  --office-selected: #f3ece7;
  --office-popover: #ffffff;
  --office-popover-foreground: #1f2329;
}
</style>

<style scoped>
.deck-shell {
  height: 100%;
  display: flex;
  position: relative;
  background: #efefef;
  color: #252525;
}
.presentation-canvas {
  flex: 1;
  min-width: 0;
}
.deck-rail {
  display: flex;
  align-items: center;
}
.deck-rail button {
  display: flex;
  align-items: center;
  justify-content: center;
  background: none;
  border: 0;
  font:
    13px/1.4 -apple-system,
    'PingFang SC',
    sans-serif;
  color: #252525;
  cursor: pointer;
  border-radius: 5px;
}
.deck-rail button:hover {
  background: #e5e5e5;
}
.deck-rail {
  position: absolute;
  top: 56px;
  right: 8px;
  flex-direction: column;
  background: white;
  border: 1px solid #ddd;
  border-radius: 8px;
  padding: 4px;
  gap: 3px;
  max-height: calc(100% - 105px);
  overflow: auto;
  z-index: 5;
}
.deck-rail button {
  width: 42px;
  min-height: 49px;
  flex-direction: column;
  gap: 4px;
  font-size: 12px;
}
.deck-rail button[aria-pressed='true'] {
  background: #fce4d6;
  color: #c55007;
}
.deck-shell :deep(.pptx-comments-panel) {
  background: #f7f7f7;
  border: 1px solid #ddd;
  border-radius: 9px;
}
.deck-shell :deep(.pptx-comments-panel__header) {
  justify-content: flex-start;
  gap: 6px;
  border: 0;
  padding: 18px;
}
.deck-shell :deep(.pptx-comments-panel__title) {
  font-size: 0;
}
.deck-shell :deep(.pptx-comments-panel__title::before) {
  content: var(--deck-slide);
  font-size: 16px;
}
.deck-shell :deep(.pptx-comments-panel__count) {
  font-size: 15px;
  font-weight: 600;
  color: #222;
}
.deck-shell :deep(.pptx-comments-panel__empty) {
  display: flex;
  flex-direction: column;
  align-items: center;
  justify-content: center;
  font-size: 14px;
  color: #333;
}
.deck-shell :deep(.pptx-comments-panel__empty::before) {
  content: '暂无评论';
  font-size: 16px;
  font-weight: 600;
  margin-bottom: 6px;
}
.deck-shell :deep(.pptx-comments-panel__compose) {
  border: 0;
  padding: 20px;
}
.deck-shell :deep(.pptx-comments-panel__textarea) {
  background: white;
  border-radius: 7px;
}
.deck-shell :deep(.pptx-comments-panel__submit) {
  background: #2064e3;
  color: white;
  border-radius: 6px;
}
.deck-shell :deep(.pptx-vue-selection-box),
.deck-shell :deep(.pptx-vue-resize-handle) {
  --pptx-selection-outline-color: #e76b16 !important;
}
.deck-shell :deep([data-pptx-handle-artwork]) {
  background: #e76b16 !important;
  border-radius: 50%;
  box-shadow:
    0 0 0 2px white,
    0 1px 5px #0004;
}
.deck-shell :deep(.pptx-vue-viewer) {
  --pptx-background: #efefef !important;
  --pptx-primary: #db600f !important;
  --pptx-border: #dedede !important;
}
.deck-shell :deep([data-pptx-chrome='body']) {
  margin-right: 68px;
  background: #efefef;
}
.deck-shell :deep([data-pptx-chrome='slides']) {
  background: #efefef;
}
.deck-shell :deep([data-pptx-chrome='slide-frame']) {
  border-radius: 4px;
  box-shadow: 0 1px 3px #0001;
}
.deck-shell :deep([data-pptx-chrome='slide-row'][aria-current='true'] [data-pptx-chrome='slide-frame']) {
  outline: 2px solid #d75d0b;
}
.deck-shell :deep([data-pptx-chrome='inspector']) {
  margin: 10px 0;
  background: #f7f7f7;
  border: 1px solid #ddd;
  border-radius: 9px;
  overflow: hidden;
}
.deck-shell :deep([data-pptx-chrome='ribbon']) {
  background: white;
  margin: 0 7px 5px;
  border: 1px solid #ddd;
  border-radius: 9px;
  box-shadow: 0 1px 3px #0001;
}
@media (min-width: 768px) {
  .deck-shell:not(.expanded) :deep([data-pptx-chrome='font-controls']::after),
  .deck-shell:not(.expanded) :deep([data-pptx-chrome='paragraph-controls']::after) {
    display: none !important;
    content: none !important;
  }
  .deck-shell :deep(pptx-ui-ribbon-animations .gallery) {
    overflow: hidden !important;
    flex: none;
  }
  .deck-shell :deep(pptx-ui-ribbon-animations .strip) {
    overflow-x: auto !important;
    scrollbar-width: thin;
    min-width: 0;
    max-width: 100%;
  }
  .deck-shell :deep(pptx-ui-ribbon-animations .column) {
    flex: none !important;
    width: max-content !important;
    display: flex !important;
  }
  .deck-shell :deep(pptx-ui-ribbon-animations .preset) {
    flex: none !important;
    width: auto !important;
    min-width: 58px !important;
    padding-inline: 6px !important;
    white-space: nowrap;
  }
  .deck-shell:not(.expanded) :deep([data-pptx-chrome='font-controls']) {
    display: contents !important;
  }
  .deck-shell:not(.expanded) :deep([data-pptx-chrome='slides-controls'] div) {
    flex-direction: row !important;
  }
  .deck-shell:not(.expanded)
    :deep([data-pptx-chrome='ribbon-content']:has(.home) :is(.group, .flex-col, [data-pptx-chrome='ribbon-collapse'])) {
    min-height: 0 !important;
    height: 36px !important;
    padding-block: 0 !important;
    justify-content: center !important;
  }
  .deck-shell:not(.expanded) :deep([data-pptx-chrome='ribbon-collapse'] svg) {
    width: 17px !important;
    height: 17px !important;
  }
  .deck-shell:not(.expanded) :deep([data-pptx-chrome='ribbon-collapse'] span) {
    display: none !important;
  }
  .deck-shell:not(.expanded) :deep([data-pptx-chrome='paragraph-controls']) {
    display: contents !important;
  }
  .deck-shell:not(.expanded)
    :deep([data-pptx-chrome='ribbon-content'] > div:has(> [data-pptx-chrome='paragraph-controls'])) {
    flex-direction: row !important;
  }
  .deck-shell:not(.expanded)
    :deep([data-pptx-chrome='ribbon-content']:has(.home) :is(.group, .flex-col, .row, .cluster, .home)) {
    width: max-content !important;
    min-width: max-content !important;
    max-width: none !important;
    flex-shrink: 0 !important;
  }
  .deck-shell:not(.expanded) :deep([data-pptx-chrome='ribbon-collapse']) {
    flex-direction: row !important;
    gap: 4px !important;
  }
  .deck-shell:not(.expanded)
    :deep([data-pptx-chrome='ribbon-content'] > div:has(> [data-pptx-chrome='font-controls'])) {
    display: contents !important;
  }
  .deck-quick {
    display: flex;
    order: -1;
    align-items: center;
    gap: 3px;
    padding-right: 6px;
    border-right: 1px solid #ddd;
  }
  .deck-quick button {
    display: grid;
    place-items: center;
    width: 31px;
    height: 31px;
    background: white;
    border: 0;
    cursor: pointer;
    border-radius: 5px;
  }
  .deck-quick button:disabled {
    color: #bbb;
    cursor: default;
  }
  .deck-quick button:enabled:hover {
    background: #eee;
  }
  .deck-shell:has(.deck-quick) :deep([data-pptx-chrome='ribbon']) {
    padding-left: 0;
  }
  .deck-shell:not(.expanded) :deep([data-pptx-chrome='ribbon-content'] .home .split) {
    flex-direction: row !important;
  }
  .deck-shell.expanded .deck-rail {
    top: 175px;
    max-height: calc(100% - 220px);
  }
  .deck-shell:not(.expanded):not(:has(.deck-quick)) .deck-rail {
    top: 107px;
    max-height: calc(100% - 155px);
  }
  .deck-shell:not(.expanded) :deep([data-pptx-chrome='ribbon-primary']),
  .deck-shell:not(.expanded) :deep(pptx-ui-ribbon-tabs) {
    display: none !important;
  }
  .deck-shell:not(.expanded) :deep([data-pptx-chrome='ribbon-content']) {
    justify-content: safe center;
  }
  .deck-shell:not(.expanded):has([data-pptx-chrome='ribbon-tabs'][selected='home'])
    :deep([data-pptx-chrome='ribbon-content']) {
    min-height: 42px;
    height: 42px;
    padding: 0 10px;
    overflow-y: hidden;
  }
  .deck-shell:not(.expanded)
    :deep(
      [data-pptx-chrome='ribbon-content']
        :is(
          .home,
          .row,
          .cluster,
          [data-pptx-chrome='home-group'],
          [data-pptx-chrome='slides-controls'],
          [data-pptx-chrome='font-picker-fields']
        )
    ) {
    display: flex !important;
    align-items: center !important;
    flex-flow: row nowrap !important;
    height: auto !important;
    gap: 4px !important;
  }
  .deck-shell:not(.expanded) :deep([data-pptx-chrome='ribbon-content'] [data-pptx-chrome$='-controls']) {
    height: auto !important;
  }
  .deck-shell:not(.expanded)
    :deep(
      [data-pptx-chrome='ribbon-content']
        :is([data-pptx-chrome='ribbon-group-label'])
    ) {
    display: none !important;
  }
  .deck-shell:not(.expanded) :deep(.home button:not([role='menuitem'])) {
    height: 30px !important;
    min-height: 0 !important;
    min-width: 31px !important;
    padding: 4px !important;
    font-size: 0 !important;
    flex-direction: row !important;
  }
  .deck-shell:not(.expanded) :deep(.home button svg) {
    width: 17px !important;
    height: 17px !important;
  }
}
@media (max-width: 767px) {
  .deck-rail,
  .deck-quick {
    display: none;
  }
  .deck-shell :deep([data-pptx-chrome='body']) {
    margin-right: 0;
  }
}
</style>

<style scoped>
@media(min-width:768px){
.deck-shell:not(.expanded) :deep([data-pptx-chrome=ribbon-content]){
 height:42px!important;min-height:42px!important;box-sizing:border-box;padding:0 32px!important;overflow-x:auto;overflow-y:hidden;scrollbar-width:none;align-items:center
}
.deck-shell:not(.expanded) :deep(pptx-ui-ribbon-group){flex:none!important;width:max-content!important;height:32px!important;min-height:0!important}
.deck-shell:not(.expanded) :deep(pptx-ui-ribbon-command){flex:none!important;width:max-content!important;min-height:0!important;height:30px!important}
.deck-shell:not(.expanded) :deep(pptx-ui-ribbon-group :is(.stack,.settings,.timing,.timing-reorder,.tools,.palette,.advanced-row,.strip,.column,.gallery)){
 display:flex!important;align-items:center!important;flex-flow:row nowrap!important;min-height:0!important;height:32px!important;gap:5px!important
}
.deck-shell:not(.expanded) :deep(pptx-ui-ribbon-group .preset){display:flex!important;flex-direction:row!important;height:30px!important;align-items:center;gap:4px}
.deck-shell:not(.expanded) :deep(pptx-ui-ribbon-group .preset svg){height:17px!important;width:17px!important}
.deck-shell:not(.expanded) :deep(pptx-ui-ribbon-group .gallery){overflow-x:auto!important;scrollbar-width:thin}
.deck-shell:not(.expanded) :deep(pptx-ui-ribbon-group .strip){overflow:visible!important;width:max-content!important;max-width:none!important}
.deck-shell.expanded :deep([data-pptx-chrome=ribbon-content]){height:108px;box-sizing:border-box;overflow:auto}
}
</style>
<style scoped>
@media(min-width:768px){
.deck-shell:not(.expanded) :deep(pptx-ui-ribbon-insert :is(.menu,.primary,.trigger.large)),
.deck-shell:not(.expanded) :deep(pptx-ui-ribbon-draw :is(details,summary,label[data-ribbon-control])),
.deck-shell:not(.expanded) :deep(pptx-ui-slide-show-options){
 display:flex!important;align-items:center!important;flex-flow:row nowrap!important;width:max-content!important;gap:5px;min-height:0!important;height:30px!important;padding-block:0!important;white-space:nowrap;font-size:13px
}
.deck-shell:not(.expanded) :deep(pptx-ui-ribbon-insert .menu>button svg){height:17px!important;width:17px!important;color:#333}
.deck-shell:not(.expanded) :deep(pptx-ui-ribbon-gallery .tile){zoom:.52}
.deck-shell:not(.expanded) :deep(pptx-ui-slide-show-options .contents){display:flex!important;align-items:center;gap:6px;height:30px!important;min-height:0!important}
.deck-shell:not(.expanded) :deep(pptx-ui-ribbon-group .column){width:max-content!important}
.deck-shell:not(.expanded) :deep(pptx-ui-ribbon-animations .gallery){max-width:none!important;width:max-content!important;overflow:visible!important}
}
</style>
<style scoped>
@media (min-width: 768px) {
  .deck-shell:not(.expanded) :deep(:is(pptx-ui-ribbon-draw, pptx-ui-ribbon-transitions) :is(.advanced-row, .settings, .timing, .tools, label) > *) {
    flex: none !important;
    white-space: nowrap;
  }
  .deck-shell:not(.expanded) :deep(pptx-ui-ribbon-draw input[type='range']) {
    width: 88px;
    margin-inline: 4px;
  }
  .deck-shell:not(.expanded) :deep(:is(pptx-ui-ribbon-draw, pptx-ui-ribbon-transitions) :is(button, select, input[type='number'])) {
    box-sizing: border-box;
    line-height: 1.2;
    font-family: inherit;
    font-size: 13px;
    height: 28px;
    padding-inline: 6px;
    border-radius: 5px;
  }
  .deck-shell:not(.expanded) :deep(:is(pptx-ui-ribbon-draw .advanced-row, pptx-ui-ribbon-transitions .timing) :is(button, select, input[type='number'])) {
    border: 1px solid #dedfe3;
    background: #fff;
  }
  .deck-shell:not(.expanded) :deep(pptx-ui-ribbon-draw .advanced-row button:enabled:hover) {
    background: #fff2e9;
  }
}
</style>

<style scoped>
.deck-shell {
  display: flex;
  flex-direction: column;
  height: 100%;
  min-height: 0;
  position: relative;
  background: #efefef;
  color: #252525;
}
.deck-shell > .presentation-canvas {
  flex: 1 1 0;
  width: 100%;
  height: auto;
  min-width: 0;
  min-height: 0;
}
.deck-efficiency {
  box-sizing: border-box;
  display: flex;
  align-items: center;
  flex: none;
  gap: 3px;
  height: 44px;
  margin: 0 7px 5px;
  padding: 0 8px;
  overflow-x: auto;
  overflow-y: hidden;
  border: 1px solid #e4e7eb;
  border-radius: 9px;
  background: #ffffff;
  box-shadow: 0 1px 2px rgba(15, 23, 42, 0.05);
  scrollbar-width: none;
}
.deck-efficiency::-webkit-scrollbar {
  display: none;
}
.deck-efficiency button {
  box-sizing: border-box;
  display: inline-flex;
  align-items: center;
  flex: none;
  gap: 5px;
  height: 30px;
  padding: 0 9px;
  border: 0;
  border-radius: 5px;
  background: transparent;
  color: #353d47;
  cursor: pointer;
  font: 13px/1 var(--office-font, -apple-system, BlinkMacSystemFont, 'PingFang SC', sans-serif);
  white-space: nowrap;
}
.deck-efficiency button:hover,
.deck-efficiency button:focus-visible {
  background: #fff3ea;
  color: #b84a08;
  outline: none;
}
.deck-efficiency button svg {
  width: 17px;
  height: 17px;
  color: #606b78;
}
.deck-efficiency button:hover svg,
.deck-efficiency button:focus-visible svg {
  color: currentColor;
}
.deck-shell.efficiency-mode :deep([data-pptx-chrome='ribbon']) {
  display: none !important;
}
.deck-shell.efficiency-mode :deep([data-pptx-chrome='ribbon-content']) {
  display: none !important;
}
.deck-shell :deep(pptx-ui-ribbon-tabs) {
  display: none !important;
}
.deck-shell :deep([data-pptx-chrome='notes'][data-collapsed='true']) {
  display: none !important;
}
.deck-shell :deep([data-pptx-chrome='notes']) {
  background: #ffffff;
  border-top: 1px solid #e5e8ec;
}
.deck-shell :deep([data-pptx-chrome='notes-header']) {
  min-height: 30px;
  padding: 5px 12px;
  color: #626c79;
  font-size: 12px;
}
.deck-shell :deep([data-pptx-chrome='body']) {
  margin-right: 64px;
  background: #efefef;
}
.deck-shell :deep([data-pptx-chrome='ribbon']) {
  border-color: #e3e6ea;
  border-radius: 9px;
  box-shadow: 0 1px 2px rgba(15, 23, 42, 0.05);
}
.deck-shell.expanded :deep([data-pptx-chrome='ribbon-content']) {
  height: 108px;
  min-height: 108px;
  overflow: auto;
}
.deck-rail {
  top: 58px;
  right: 8px;
  width: 48px;
  padding: 4px;
  gap: 2px;
  border: 1px solid #e1e5e9;
  border-radius: 10px;
  background: rgba(255, 255, 255, 0.96);
  box-shadow: 0 3px 12px rgba(15, 23, 42, 0.08);
  max-height: calc(100% - 108px);
  z-index: 6;
}
.deck-rail button {
  width: 38px;
  min-height: 46px;
  padding: 4px 0;
  gap: 3px;
  border-radius: 7px;
  color: #5d6774;
  font-size: 11px;
  line-height: 1.15;
}
.deck-rail button:hover {
  background: #f4f6f8;
  color: #2d3540;
}
.deck-rail button[aria-pressed='true'] {
  background: #fff1e6;
  color: #bd4d0a;
}
.deck-rail button svg {
  width: 17px;
  height: 17px;
}
.deck-shell.expanded .deck-rail {
  top: 158px;
  max-height: calc(100% - 208px);
}
.deck-shell {
  --qy-deck-brush-cursor: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='24' height='24' viewBox='0 0 24 24'%3E%3Cpath d='M13.5 3.5 20.5 10.5 12 19l-3.5.8.8-3.5z' fill='%23fff3e9' stroke='%23c75610' stroke-width='1.7' stroke-linejoin='round'/%3E%3Cpath d='M5 14c-1.6.7-2.2 1.9-2.5 3.2 1.6-.1 3-.7 3.8-2.2' fill='none' stroke='%23c75610' stroke-width='1.7' stroke-linecap='round'/%3E%3C/svg%3E") 3 19, crosshair;
}
.deck-shell[data-painter] :deep([data-pptx-chrome='body']),
.deck-shell[data-painter] :deep([data-pptx-chrome='body'] *) {
  cursor: var(--qy-deck-brush-cursor) !important;
}
.deck-shell
  :deep(
    [data-testid='format-painter-toggle'][data-qy-painter-mode='once'],
    [data-testid='format-painter-toggle'][data-qy-painter-mode='locked'],
    [data-ribbon-control='home.clipboard.formatPainter'][data-qy-painter-mode='once'],
    [data-ribbon-control='home.clipboard.formatPainter'][data-qy-painter-mode='locked']
  ) {
  position: relative !important;
  background: #fff0e5 !important;
  color: #b84a08 !important;
  box-shadow: inset 0 0 0 1px #df864f !important;
}
.deck-shell
  :deep(
    [data-testid='format-painter-toggle'][data-qy-painter-mode='locked']::after,
    [data-ribbon-control='home.clipboard.formatPainter'][data-qy-painter-mode='locked']::after
  ) {
  content: '∞';
  position: absolute;
  right: 0;
  bottom: 0;
  display: grid;
  place-items: center;
  width: 13px;
  height: 12px;
  border-radius: 4px 0 4px 0;
  background: #c3510a;
  color: #ffffff;
  font: 700 11px/1 Georgia, 'Times New Roman', serif;
  pointer-events: none;
}
.deck-sr-only {
  position: absolute;
  width: 1px;
  height: 1px;
  margin: -1px;
  padding: 0;
  overflow: hidden;
  clip-path: inset(50%);
  border: 0;
  white-space: nowrap;
}
@media (max-width: 767px) {
  .deck-efficiency {
    margin-inline: 4px;
  }
}
</style>

<style scoped>
.deck-shell :deep(.pptx-vue-main) { position: relative; }
.slide-pages {
  display: flex;
  align-items: center;
  height: 24px;
  background: #eef1f5;
  border-radius: 5px;
  font: 12px/1 var(--office-font, sans-serif);
  font-variant-numeric: tabular-nums;
  color: #434d5c;
  white-space: nowrap;
}
.slide-pages button {
  display: grid;
  place-items: center;
  width: 24px;
  height: 24px;
  padding: 0;
  border: 0;
  border-radius: 5px;
  background: transparent;
  color: inherit;
  cursor: pointer;
}
.slide-pages button:enabled:hover { background: #e4e8ee; }
.slide-pages button:disabled { opacity: .4; cursor: default; }
.deck-shell :deep([data-pptx-chrome='ribbon-collapse']) { display: none !important; }
.deck-shell:not(.expanded) :deep([data-pptx-chrome='group-launcher']) {
  position: static !important;
  flex: none;
  align-self: center;
}
.deck-shell:not(.expanded) :deep(.preset) { min-width: max-content !important; padding: 0 7px !important; }
.deck-shell:not(.expanded) :deep(.preset .name) {
  font-size: 12px !important;
  white-space: nowrap;
  max-width: none !important;
  width: auto !important;
}
.deck-shell:not(.expanded) :deep(pptx-ui-ribbon-gallery .tile svg) {
  width: 88px !important;
  height: 50px !important;
}
.deck-shell:not(.expanded) :deep(.home .split button + button) { min-width: 16px !important; }
.deck-shell:not(.expanded) :deep([data-pptx-chrome='ribbon-content'] > div:has(pptx-ui-ribbon-home-drawing)),
.deck-shell:not(.expanded) :deep([data-pptx-chrome='ribbon-content'] :is([data-ribbon-group='home.drawing'], div:has(> pptx-ui-ribbon-home-drawing))) {
  display: flex !important;
  flex-flow: row nowrap !important;
  align-items: center !important;
  height: 30px !important;
}
.deck-shell:not(.expanded) :deep(.home .slot) { align-items: center; }
.deck-shell:not(.expanded) :deep([data-ribbon-control="home.drawing.quickStyles"]) { height: 30px !important; min-height: 0 !important; }
.deck-shell :deep(.ribbon-scroll) { right: 10px; }
.deck-shell :deep(.ribbon-scroll button) { background: white; }
.deck-shell:not(.expanded) :deep([data-pptx-chrome='ribbon-content'] .home button svg[data-ribbon-src]) { width: 16px !important; height: 16px !important; }
.deck-shell:not(.expanded) :deep(.home .cluster) { align-items: center !important; height: 30px !important; }
.deck-shell:not(.expanded) :deep(.home button.b:has(> svg[data-ribbon-src])) { position: relative; }
.deck-shell:not(.expanded) :deep(.home button.b > svg[data-ribbon-src] + span:empty) {
  position: absolute;
  inset: auto auto 3px 50%;
  transform: translateX(-50%);
  width: 16px !important;
}

.deck-shell:not(.expanded) :deep(.home button.b) { justify-content: center !important; gap: 2px !important; }
.deck-shell:not(.expanded) :deep(.home button.b > svg + svg) { width: 10px !important; height: 10px !important; }
.deck-shell:not(.expanded) :deep(.home button.b > svg:first-child) { flex-shrink: 0; }
</style>
