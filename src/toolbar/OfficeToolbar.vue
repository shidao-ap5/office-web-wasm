<script setup lang="ts">
import { computed, ref, onMounted, onBeforeUnmount } from 'vue';
import { ArrowLeft, FileText, Sheet, Presentation, Download, Maximize, Minimize, Pencil, Eye, Save } from 'lucide-vue-next';
import { saveBlob } from './save';

const props = withDefaults(defineProps<{
  file: File;
  displayName?: string;
  renamable?: boolean;
  mode?: 'preview' | 'edit' | 'snapshot';
  closable?: boolean;
  editable?: boolean;
  downloadable?: boolean;
  downloadOnSave?: boolean;
  dirty?: boolean;
  busy?: boolean;
  ready?: boolean;
  fullscreenTarget?: HTMLElement;
}>(), { mode: 'preview', downloadable: true, downloadOnSave: true, ready: true });
const emit = defineEmits<{
  close: [];
  rename: [];
  edit: [];
  preview: [];
  save: [];
  download: [file: File];
  fullscreen: [enabled: boolean];
  error: [error: unknown];
}>();
const icons = { docx: FileText, xlsx: Sheet, pptx: Presentation };
const kind = computed(() => {
  const ext = props.file.name.split('.').pop()?.toLowerCase();
  return ext && Object.hasOwn(icons, ext) ? ext as keyof typeof icons : 'docx';
});
const size = computed(() => props.file.size >= 1048576
  ? (props.file.size / 1048576).toFixed(1) + ' MB' : Math.ceil(props.file.size / 1024) + ' KB');
const fullscreen = ref(false);
const available = ref(false);
function sync() {
  const active = document.fullscreenElement === props.fullscreenTarget;
  if (active !== fullscreen.value) emit('fullscreen', active);
  fullscreen.value = active;
}
async function expand() {
  try {
    if (fullscreen.value) await document.exitFullscreen();
    else await props.fullscreenTarget?.requestFullscreen();
  } catch (error) { emit('error', error); }
}
function download() {
  saveBlob(props.file, props.file.name);
  emit('download', props.file);
}
onMounted(() => {
  available.value = document.fullscreenEnabled;
  document.addEventListener('fullscreenchange', sync);
});
onBeforeUnmount(() => document.removeEventListener('fullscreenchange', sync));
</script>

<template>
  <div class="ow-toolbar" :class="kind">
    <header aria-label="文件操作">
      <button v-if="closable" type="button" :disabled="busy" :aria-label="mode==='snapshot' ? '返回编辑' : '返回首页'" @click="emit('close')"><ArrowLeft /></button>
      <span class="symbol"><component :is="icons[kind]" /></span>
      <div class="info">
        <button v-if="mode==='edit' && renamable" type="button" class="name" title="重命名副本"
          :disabled="busy || !ready" @click="emit('rename')">
          <strong>{{ displayName || file.name }}</strong><Pencil/>
        </button>
        <strong v-else :title="displayName || file.name">{{ displayName || file.name }}</strong>
        <small v-if="mode==='edit'" aria-live="polite">{{ busy ? '正在处理…' : dirty ? '有未保存的修改' : '编辑模式' }}</small>
        <small v-else>{{ mode==='snapshot' ? '当前修改预览' : '只读预览' }} · {{ size }}</small>
      </div>
      <slot name="actions" />
      <button v-if="available && fullscreenTarget" type="button" :title="fullscreen ? '退出全屏' : '全屏阅读'" @click="expand">
        <Minimize v-if="fullscreen"/><Maximize v-else/>
      </button>
      <template v-if="mode==='edit'">
        <button type="button" class="view" title="预览" :disabled="!ready || busy" @click="emit('preview')"><Eye/><span>预览</span></button>
        <button v-if="downloadable || !downloadOnSave" type="button" class="primary download" :disabled="!ready || busy" @click="emit('save')">
          <Download v-if="downloadOnSave"/><Save v-else/>{{ downloadOnSave ? '下载副本' : '保存' }}
        </button>
      </template>
      <template v-else>
        <button v-if="downloadable" type="button" title="下载副本" :disabled="busy" @click="download"><Download/><span>下载</span></button>
        <button v-if="editable" type="button" class="primary" :disabled="busy || !ready" @click="emit('edit')"><Pencil/>{{ mode==='snapshot' ? '返回编辑' : '编辑' }}</button>
      </template>
    </header>
    <slot/>
  </div>
</template>

<style scoped>
.ow-toolbar{--preview-accent:var(--ow-accent,#255bc6);container-type:inline-size;flex:none;color:#1c2c43;font:14px/1.4 system-ui,sans-serif;background:white}
.xlsx{--preview-accent:var(--ow-accent,#087652)}.pptx{--preview-accent:var(--ow-accent,#b94518)}
button:disabled{opacity:.45;cursor:default}
button:focus-visible{outline:2px solid var(--preview-accent);outline-offset:1px}
header{display:flex;align-items:center;gap:10px;background:white;padding:10px 18px;border-bottom:1px solid #e1e7ef}
.symbol,button{display:inline-flex;align-items:center;justify-content:center;flex:none;gap:7px;height:35px;border:0;border-radius:8px;background:transparent;color:inherit;font:inherit;padding:0 9px;cursor:pointer}
.symbol{background:color-mix(in srgb,var(--preview-accent) 10%,white);color:var(--preview-accent);cursor:default}
header :deep(svg){width:18px;height:18px}
button:enabled:hover{background:#edf2f9}
button.primary{background:var(--preview-accent);padding:0 15px;color:white}
button.primary:hover{filter:brightness(.9)}
.info{min-width:0;flex:1}
button.name{height:auto;max-width:100%;padding:0;gap:5px}
button.name :deep(svg){width:13px;height:13px;color:#62748c;flex:none}
strong,small{display:block;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
small{color:#617089;font-size:12px;margin-top:2px}
@container (max-width:560px){
  header{padding:8px;gap:3px}
  .symbol,button span,.primary :deep(svg){display:none}
  button.primary{padding:0 9px}
}
</style>
