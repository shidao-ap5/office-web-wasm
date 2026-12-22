<script setup lang="ts">
import { defineAsyncComponent, onMounted, onBeforeUnmount, ref, shallowRef, onErrorCaptured, watch } from 'vue';
import { ElMessage, ElMessageBox } from 'element-plus';
import { OfficeToolbar, RibbonTabs, saveBlob } from './toolbar';
import { DRAFT_KIND_OPTIONS, MAX_DRAFT_BYTES, type DraftKind } from './editor/drafts';

import { exportName } from './toolbar/fileName';
import { inspectOffice } from './preview/preview';
import OfficePreview from './OfficePreview.vue';
const wordTabs = ['开始','插入','页面','审阅','视图','效率'].map(id => ({ id, label: id }));

const props = withDefaults(defineProps<{ file: File; author?: string; closable?: boolean; downloadOnSave?: boolean; persist?: (output: File) => Promise<void> }>(),
  { author: '本地用户', downloadOnSave: true });
const emit = defineEmits<{ close: []; ready: []; change: []; save: [file: File, acknowledge: () => void]; error: [message: string] }>();
const snapshot = shallowRef<File>();
const root = ref<HTMLElement>();
const editors = {
  docx: defineAsyncComponent(() => import('./editor/WordCanvas.vue')),
  xlsx: defineAsyncComponent(() => import('./editor/WorkbookCanvas.vue')),
  pptx: defineAsyncComponent(() => import('./editor/PresentationCanvas.vue'))
};
const file = shallowRef<{ kind: DraftKind; name: string; source: ArrayBuffer }>();
const canvas = shallowRef<{ exportFile(name: string): Promise<File>; commit?(): void; markSaved?(): void }>();
const tab = ref('开始');
const zoom = ref(100);
const pending = ref(false);
const ready = ref(false);
const saving = ref(false);

const edits = ref(0);
let changeSerial = 0;
const failure = ref('');

function fail(message: string) {
  failure.value = message;
  emit('error', message);
  ready.value = false;
}
onErrorCaptured((error) => {
  console.error(error);
  if (!ready.value) fail('无法打开此文件，请确认文件完整、未加密且格式正确。');
  else ElMessage.error('操作失败，请保留原件。');
  return false;
});


let loadId = 0;
watch(() => props.file, async doc => {
  const id = ++loadId;
  file.value = snapshot.value = undefined;
  edits.value = 0;
  pending.value = false;
  saving.value = false;
  ready.value = false;
  failure.value = '';
  try {
    const option = DRAFT_KIND_OPTIONS.find(item => doc.name.toLowerCase().endsWith(item.extension));
    if (!option) throw new Error('请使用 DOCX、XLSX 或 PPTX 文件。旧版文件请先另存为新版格式。');
    if (!doc.size || doc.size > MAX_DRAFT_BYTES) throw new Error('请选择非空且不超过 20 MB 的文件。');
    await inspectOffice(doc, option.kind);
    if (id !== loadId) return;
    const source = await doc.arrayBuffer();
    if (id !== loadId) return;
    tab.value = '开始';
    zoom.value = 100;
    failure.value = '';
    edits.value = 0;
    pending.value = ready.value = false;
    file.value = { kind: option.kind, name: doc.name, source };
  } catch (error) {
    if (id === loadId) fail(error instanceof Error ? error.message : '无法打开文件');
  }
}, { immediate: true });

async function rename() {
  const current = file.value;
  if (!current || saving.value) return;
  const result = await ElMessageBox.prompt('只更改导出副本的名称，保留原格式。', '重命名副本', {
    inputValue: current.name.slice(0, current.name.lastIndexOf('.')),
    confirmButtonText: '确定',
    cancelButtonText: '取消',
    inputValidator(value) {
      try { exportName(value ?? '', current.name); return true; }
      catch (error) { return (error as Error).message; }
    }
  }).catch(() => null);
  if (!result || current !== file.value) return;
  const name = exportName(result.value, current.name);
  if (name === current.name) return;
  file.value = { ...current, name };
  changed();
}

function changed() {
  changeSerial++;
  edits.value++;
  emit('change');
}

async function exportFile() {
  if (!file.value || !canvas.value || !ready.value) throw new Error('编辑器尚未就绪');
  if (pending.value) throw new Error('请先提交或取消评论草稿');
  canvas.value.commit?.();
  return canvas.value.exportFile(file.value.name);
}
defineExpose({ exportFile });

async function save(preview = false) {
  if (!file.value || !canvas.value || !ready.value || saving.value) return;
  if (pending.value) return ElMessage.warning('请先提交或取消评论草稿');
  const id = loadId;
  saving.value = true;
  try {
    canvas.value.commit?.();
    const revision = changeSerial;
    const output = await canvas.value.exportFile(file.value.name);
    if (id !== loadId) return;
    if (preview) {
      snapshot.value = output;
      return;
    }
    const acknowledge = () => {
      if (id !== loadId || revision !== changeSerial) return;
      canvas.value?.markSaved?.();
      edits.value = 0;
    };
    if (props.persist) {
      await props.persist(output);
      if (id !== loadId) return;
      acknowledge();
    } else if (props.downloadOnSave) {
      saveBlob(output, output.name);
      acknowledge();
    }
    emit('save', output, acknowledge);
  } catch (error) {
    if (id !== loadId) return;
    const message = error instanceof Error ? error.message : '保存失败，请重试';
    emit('error', message);
    ElMessage.error(message);
  } finally {
    if (id === loadId) saving.value = false;
  }
}

function close() {
  if (saving.value) return;
  if ((edits.value || pending.value) && !confirm('有尚未导出的修改，仍要关闭文件吗？')) return;
  emit('close');
}
function shortcut(event: KeyboardEvent) {
  if (!snapshot.value && root.value?.contains(event.target as Node) && file.value && (event.metaKey || event.ctrlKey) && event.code === 'KeyS') {
    event.preventDefault();
    event.stopPropagation();
    void save();
  }
}
function guard(event: BeforeUnloadEvent) {
  if (edits.value || pending.value || saving.value) event.preventDefault();
}
onMounted(() => {
  window.addEventListener('keydown', shortcut, true);
  window.addEventListener('beforeunload', guard);
});
onBeforeUnmount(() => {
  loadId++;
  window.removeEventListener('keydown', shortcut, true);
  window.removeEventListener('beforeunload', guard);
});
</script>
<template>
  <section ref="root" class="editor-root">
    <OfficePreview v-if="snapshot" :file="snapshot" snapshot editable @edit="snapshot=undefined"/>
    <div v-if="!file" class="notice">{{ failure || '正在读取文件…' }}
      <button v-if="closable" @click="close">返回</button>
    </div>
  <div v-else v-show="!snapshot" class="workspace office-shell" :class="[file.kind, { 'is-sheet': file.kind==='xlsx', 'is-deck': file.kind==='pptx' }]">
    <OfficeToolbar mode="edit" :file="props.file" renamable :display-name="file.name" @rename="rename" :closable="closable" :dirty="!!edits || pending" :ready="ready"
      :busy="saving" :download-on-save="!persist && downloadOnSave" @close="close" @preview="save(true)" @save="save()"/>
    <RibbonTabs v-if="file.kind==='docx'" kind="docx" :tabs="wordTabs" :active="tab" label="文档工具" @select="tab=$event"/>
    <div v-else class="deck-tabs-slot"></div>
    <div class="surface">
      <component v-if="!failure" :is="editors[file.kind]" ref="canvas" :source="file.source" :name="file.name" :author="author"
        :can-download="true" :zoom="zoom" :tab="tab" @zoom="zoom=$event" @tab="tab=$event" @change="changed"
        @pending="pending=$event" @ready="ready=true; emit('ready')" @save="save()" @warning="ElMessage.warning($event)" @error="fail"/>
      <div v-if="!ready" class="notice">{{ failure || '正在打开文件…' }}</div>
    </div>
  </div>
  </section>
</template>
<style scoped>
.editor-root,.workspace{height:100%;min-height:0;position:relative;color:#1c3046;font:14px system-ui,sans-serif}
.docx{--accent:#245cca}.xlsx{--accent:#087952}.pptx{--accent:#bb461c}
.workspace{display:flex;flex-direction:column;overflow:hidden}
.deck-tabs-slot{min-width:0;flex:none}
.surface{flex:1;min-height:0;position:relative}
.notice{position:absolute;inset:0;display:grid;place-items:center;background:#f6f8fc;z-index:50}
</style>
