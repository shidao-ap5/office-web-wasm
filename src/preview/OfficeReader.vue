<template>
  <div v-loading="busy" class="office-reader" element-loading-text="正在排版">
    <PreviewControls v-if="showToolbar" :page="currentPage" :pages="totalPages" :zoom="zoomPercent"
      :slides="kind==='pptx'" :min="MIN_ZOOM" :max="MAX_ZOOM" @page="turnPage($event-currentPage)"
      @zoom="commitZoom($event, 'none')" @fit="fitWidth" />
    <div ref="viewportRef" class="office-viewport" :data-kind="kind">
      <div ref="renderHostRef" class="office-render-host" :data-kind="kind" :style="zoomStyle">
        <component
          :is="renderer"
          v-if="renderer"
          :key="renderKey"
          :src="input"
          :options="options"
          style="height: 100%"
          v-on="renderEvents"
        />
      </div>
    </div>
  </div>
</template>
<script setup lang="ts">
import { vLoading } from 'element-plus';
import PreviewControls from '../toolbar/PreviewControls.vue';
import {
  computed,
  nextTick,
  onBeforeUnmount,
  onErrorCaptured,
  onMounted,
  ref,
  shallowRef,
  watch,
  type Component,
  type CSSProperties
} from 'vue';
import { PreviewError, inspectOffice } from './preview';
import { pptxPreviewBuffer } from '../editor/pptxStyles';
import {
  captureReadingPosition,
  getPageBaseWidth,
  getPptxScroller,
  getRenderedPages,
  getVisiblePage,
  prefersReducedMotion,
  restoreReadingPosition,
  scrollToPage,
  type OfficeReaderKind
} from './officeReaderLayout';

type FitMode = 'none' | 'auto' | 'exact';

const MIN_ZOOM = 25;
const MAX_ZOOM = 300;

const LOAD_TIMEOUT_MS = 20_000;
const DOCX_WRAPPER_PADDING = 24;

const props = defineProps<{ kind: OfficeReaderKind; source: Blob; reading?: boolean }>();
const emit = defineEmits<{ error: [message: string]; ready: [] }>();

const viewportRef = ref<HTMLElement>();
const renderHostRef = ref<HTMLElement>();
const input = shallowRef<Blob | ArrayBuffer>(props.source);
const renderer = shallowRef<Component>();
const options = shallowRef<Record<string, unknown>>({});
const busy = ref(true);
const ready = ref(false);
const renderKey = ref(0);
const totalPages = ref(0);
const currentPage = ref(0);
const zoomPercent = ref(100);
const fitMode = ref<FitMode>('none');

const showToolbar = computed(() => !props.reading && ready.value && props.kind !== 'xlsx');
const zoomStyle = computed<CSSProperties>(() => ({
  '--office-zoom': String(zoomPercent.value / 100)
}));
const renderEvents = computed(() => {
  const key = renderKey.value;
  return {
    rendered: () => handleRendered(key),
    error: () => fail(key)
  };
});

let mounted = false;
let disposed = false;
let failed = false;
let loadId = 0;
let loadTimer: number | undefined;
let resizeObserver: ResizeObserver | undefined;
let boundScroller: HTMLElement | null = null;
let pageFrame = 0;
let resizeFrame = 0;
let zoomSequence = 0;

function clearLoadTimer() {
  if (loadTimer !== undefined) {
    window.clearTimeout(loadTimer);
    loadTimer = undefined;
  }
}

function fail(key?: number, reason = '无法预览此文件，请检查格式或加密状态。') {
  if (disposed || failed || (key !== undefined && key !== renderKey.value)) return;
  failed = true;
  ready.value = false;
  busy.value = false;
  clearLoadTimer();
  unbindScroller();
  renderer.value = undefined;
  emit('error', reason);
}

function nextFrame(): Promise<void> {
  return new Promise(resolve => {
    let settled = false;
    let timer = 0;
    const done = () => {
      if (settled) return;
      settled = true;
      if (timer) window.clearTimeout(timer);
      resolve();
    };
    timer = window.setTimeout(done, 100);
    window.requestAnimationFrame(done);
  });
}

function clampZoom(value: number) {
  return Math.min(MAX_ZOOM, Math.max(MIN_ZOOM, Math.round(value)));
}

function renderedPages(): HTMLElement[] {
  const root = renderHostRef.value;
  return root ? getRenderedPages(root, props.kind) : [];
}

function activeScroller(): HTMLElement | null {
  if (props.kind === 'docx') return viewportRef.value || null;
  if (props.kind === 'pptx') {
    const root = renderHostRef.value;
    return root ? getPptxScroller(root) : null;
  }
  return null;
}

function updateCurrentPage() {
  if (!ready.value || props.kind === 'xlsx') {
    totalPages.value = 0;
    currentPage.value = 0;
    return;
  }
  const pages = renderedPages();
  totalPages.value = pages.length;
  if (!pages.length) {
    currentPage.value = 0;
    return;
  }
  const scroller = activeScroller();
  const visible = scroller ? getVisiblePage(scroller, pages) : null;
  currentPage.value = visible === null ? 0 : visible + 1;
}

function schedulePageUpdate() {
  if (pageFrame !== 0) return;
  pageFrame = window.requestAnimationFrame(() => {
    pageFrame = 0;
    updateCurrentPage();
  });
}

function unbindScroller() {
  boundScroller?.removeEventListener('scroll', schedulePageUpdate);
  boundScroller = null;
}

function bindScroller() {
  unbindScroller();
  const scroller = activeScroller();
  if (!scroller || props.kind === 'xlsx') return;
  boundScroller = scroller;
  boundScroller.addEventListener('scroll', schedulePageUpdate, { passive: true });
}

async function computeFitPercent(mode: Exclude<FitMode, 'none'>): Promise<number | null> {
  if (!ready.value || props.kind === 'xlsx') return null;
  await nextTick();
  if (!ready.value) return null;
  const pages = renderedPages();
  const scroller = activeScroller();
  if (!pages.length || !scroller || scroller.clientWidth <= 0) return null;
  const baseWidth = getPageBaseWidth(pages, zoomPercent.value / 100);
  if (baseWidth <= 0) return null;
  const extra = props.kind === 'docx' ? DOCX_WRAPPER_PADDING : 0;
  let percent = (scroller.clientWidth / (baseWidth + extra)) * 100;
  if (mode === 'auto' && props.kind === 'pptx') {
    // 首次打开时让一整张幻灯片可见，手动“适应宽度”仍可铺满横向空间。
    const inset = parseFloat(getComputedStyle(scroller).paddingTop) || 0;
    const availableHeight = scroller.clientHeight - inset * 2;
    const baseHeight = pages[0].getBoundingClientRect().height / (zoomPercent.value / 100);
    if (availableHeight > 0 && baseHeight > 0) {
      percent = Math.floor(Math.min(percent, (availableHeight / baseHeight) * 100));
    }
  } else if (mode === 'auto') {
    percent = Math.min(100, percent);
  }
  return clampZoom(percent);
}

async function commitZoom(value: number, mode: FitMode) {
  if (props.kind === 'xlsx' || !ready.value) return;
  const next = clampZoom(value);
  if (next === zoomPercent.value) {
    fitMode.value = mode;
    return;
  }
  const scroller = activeScroller();
  const previous = scroller ? captureReadingPosition(scroller, renderedPages()) : null;
  const sequence = ++zoomSequence;
  zoomPercent.value = next;
  fitMode.value = mode;
  await nextTick();
  await nextFrame();
  if (disposed || sequence !== zoomSequence) return;
  const currentScroller = activeScroller();
  if (currentScroller === scroller && currentScroller && previous) {
    restoreReadingPosition(currentScroller, renderedPages(), previous);
  }
  updateCurrentPage();
}

async function applyFit(mode: Exclude<FitMode, 'none'>) {
  const fit = await computeFitPercent(mode);
  if (fit === null) return;
  await commitZoom(fit, mode);
}

function fitWidth() {
  void applyFit('exact');
}

function turnPage(delta: number) {
  const scroller = activeScroller();
  const pages = renderedPages();
  if (!scroller || !pages.length || currentPage.value <= 0) return;
  const target = Math.min(pages.length, Math.max(1, currentPage.value + delta));
  if (target === currentPage.value) return;
  scrollToPage(scroller, pages[target - 1], !prefersReducedMotion());
  currentPage.value = target;
}

function hasRenderedContent(key: number) {
  if (key !== renderKey.value || disposed || failed) return false;
  const root = renderHostRef.value;
  if (!root) return false;
  if (props.kind === 'docx') return Boolean(root.querySelector('.docx-wrapper > section.docx'));
  if (props.kind === 'xlsx') {
    return Boolean(root.querySelector('canvas.x-spreadsheet-table, .x-spreadsheet-menu, .x-spreadsheet-sheet'));
  }
  return Boolean(root.querySelector('.pptx-preview-wrapper > .pptx-preview-slide-wrapper'));
}

async function initializeLayout() {
  if (props.kind === 'xlsx') return;
  await nextTick();
  await nextFrame();
  if (!ready.value || disposed) return;
  bindScroller();
  updateCurrentPage();
  fitMode.value = 'auto';
  await applyFit('auto');
}

async function handleRendered(key: number) {
  if (disposed || failed || key !== renderKey.value) return;
  await nextTick();
  await nextFrame();
  await nextFrame();
  if (!hasRenderedContent(key)) {
    if (key === renderKey.value) fail(key);
    return;
  }
  clearLoadTimer();
  ready.value = true;
  busy.value = false;
  await initializeLayout();
  if (!disposed && key === renderKey.value && ready.value) emit('ready');
}

async function importRenderer(kind: OfficeReaderKind): Promise<Component> {
  if (kind === 'docx') {
    return (await import('@vue-office/docx/lib/v3/vue-office-docx.mjs')).default;
  }
  if (kind === 'xlsx') {
    await import('@vue-office/excel/lib/v3/index.css');
    return (await import('@vue-office/excel/lib/v3/vue-office-excel.mjs')).default;
  }
  return (await import('@vue-office/pptx/lib/v3/vue-office-pptx.mjs')).default;
}

async function load() {
  const id = ++loadId;
  const kind = props.kind;
  const source = props.source;
  clearLoadTimer();
  unbindScroller();
  failed = false;
  ready.value = false;
  busy.value = true;
  renderer.value = undefined;
  totalPages.value = 0;
  currentPage.value = 0;
  zoomPercent.value = 100;
  fitMode.value = 'none';
  zoomSequence += 1;
  renderKey.value += 1;
  const key = renderKey.value;
  loadTimer = window.setTimeout(() => {
    if (id === loadId && key === renderKey.value) fail(key);
  }, LOAD_TIMEOUT_MS);

  try {
    const entries = await inspectOffice(source, kind);
    if (id !== loadId || disposed || failed) return;
    const component = await importRenderer(kind);
    if (id !== loadId || disposed || failed) return;
    await nextTick();

    if (kind === 'docx') {
      input.value = source;
      options.value = { renderAltChunks: false, useBase64URL: true };
    } else if (kind === 'xlsx') {
      input.value = source;
      options.value = { showContextmenu: false, mode: "read", showToolbar: false };
    } else {
      input.value = await pptxPreviewBuffer(source, entries);
      if (id !== loadId || disposed || failed) return;
      const viewport = viewportRef.value;
      options.value = {
        width: Math.max(1, Math.floor(viewport?.clientWidth || 960)),
        height: Math.max(1, Math.floor(viewport?.clientHeight || 540))
      };
    }
    renderer.value = component;
  } catch (error) {
    if (id === loadId) fail(key, error instanceof PreviewError ? error.message : undefined);
  }
}

function handleResize() {
  if (!ready.value || disposed || props.kind === 'xlsx') return;
  if (resizeFrame !== 0) return;
  resizeFrame = window.requestAnimationFrame(() => {
    resizeFrame = 0;
    if (!ready.value || disposed) return;
    updateCurrentPage();
    if (fitMode.value !== 'none') void applyFit(fitMode.value);
    else if ((activeScroller()?.clientWidth ?? Infinity) < 600) void applyFit('auto');
  });
}

onErrorCaptured(() => {
  fail();
  return false;
});

onMounted(() => {
  mounted = true;
  if (viewportRef.value && typeof ResizeObserver !== 'undefined') {
    resizeObserver = new ResizeObserver(handleResize);
    resizeObserver.observe(viewportRef.value);
  }
  void load();
});

watch([() => props.kind, () => props.source], () => {
  if (mounted) void load();
});

watch(
  () => props.reading,
  () => {
    if (mounted) {
      void nextTick().then(() => nextFrame()).then(handleResize);
    }
  }
);

onBeforeUnmount(() => {
  disposed = true;
  loadId += 1;
  clearLoadTimer();
  resizeObserver?.disconnect();
  resizeObserver = undefined;
  unbindScroller();
  if (pageFrame !== 0) window.cancelAnimationFrame(pageFrame);
  if (resizeFrame !== 0) window.cancelAnimationFrame(resizeFrame);
  pageFrame = 0;
  resizeFrame = 0;
});
</script>
<style scoped>
.office-reader {
  --paper-scale: 1;
  position: relative;
  flex: 1;
  display: flex;
  flex-direction: column;
  height: 100%;
  min-height: 0;
  overflow: hidden;
  background: var(--ow-workspace, #edf1f6);
  color: #1f2937;
}

.office-viewport {
  position: relative;
  flex: 1;
  width: 100%;
  min-height: 0;
  overflow: auto;
  overscroll-behavior: contain;
  scrollbar-gutter: stable;
}

.office-viewport[data-kind='pptx'],
.office-viewport[data-kind='xlsx'] {
  overflow: hidden;
  scrollbar-gutter: auto;
}

.office-render-host {
  width: 100%;
  height: 100%;
  min-width: 0;
  min-height: 0;
}

.office-render-host[data-kind='docx'] :deep(.vue-office-docx) {
  height: auto !important;
  overflow: visible !important;
}

.office-render-host[data-kind='docx'] :deep(.docx-wrapper) {
  min-width: max-content;
  padding: 22px 12px 36px !important;
  box-sizing: border-box;
  background: var(--ow-workspace, #edf1f6) !important;
  zoom: var(--office-zoom, 1);
}

.office-render-host[data-kind='docx'] :deep(.docx-wrapper > section.docx) {
  margin-bottom: 22px !important;
  box-shadow: 0 0 0 1px #1628420c, 0 5px 18px #16284212 !important;
}

.office-render-host[data-kind='pptx'] :deep(.vue-office-pptx) {
  height: 100% !important;
  min-height: 0;
}

.office-render-host[data-kind='pptx'] :deep(.vue-office-pptx-main) {
  width: 100% !important;
  height: 100% !important;
  min-height: 0;
}

.office-render-host[data-kind='pptx'] :deep(.pptx-preview-wrapper) {
  width: 100% !important;
  height: 100% !important;
  padding: 22px 0 36px;
  box-sizing: border-box;
  overflow: auto !important;
  overscroll-behavior: contain;
  scrollbar-gutter: stable;
  background: var(--ow-workspace, #edf1f6) !important;
}

.office-render-host[data-kind='pptx'] :deep(.pptx-preview-slide-wrapper) {
  margin: 0 auto 22px !important;
  box-shadow: 0 0 0 1px #1628420c, 0 5px 18px #16284212;
  zoom: var(--office-zoom, 1);
}

.office-render-host[data-kind='xlsx'] {
  overflow: hidden;
}

.office-render-host[data-kind='xlsx'] :deep(.vue-office-excel),
.office-render-host[data-kind='xlsx'] :deep(.vue-office-excel-main) {
  width: 100%;
  height: 100%;
  min-height: 0;
}

</style>
