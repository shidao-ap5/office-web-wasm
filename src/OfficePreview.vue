<script setup lang="ts">
import { computed, ref, watch } from 'vue';
import { FileWarning } from 'lucide-vue-next';
import OfficeReader from './preview/OfficeReader.vue';
import OfficeToolbar from './toolbar/OfficeToolbar.vue';
import type { DraftKind } from './editor/drafts';

const props = withDefaults(defineProps<{
  file: File;
  editable?: boolean;
  downloadable?: boolean;
  closable?: boolean;
  snapshot?: boolean;
}>(), { downloadable: true });
const emit = defineEmits<{ close: []; edit: []; ready: []; error: [message: string] }>();
const kind = computed(() => {
  const ext = props.file.name.split('.').pop()?.toLowerCase();
  return ext && ['docx','xlsx','pptx'].includes(ext) ? ext as DraftKind : undefined;
});
const root = ref<HTMLElement>();
const failure = ref('');
const ready = ref(false);
function fail(message: string) {
  ready.value = false;
  failure.value = message;
  emit('error', message);
}
watch(() => props.file, () => {
  ready.value = false;
  failure.value = '';
  if (!kind.value) fail('仅支持 DOCX、XLSX 和 PPTX 文件。');
}, { immediate: true });
</script>

<template>
  <section ref="root" class="preview" :class="kind" aria-label="只读预览">
    <OfficeToolbar :file="file" :mode="snapshot ? 'snapshot' : 'preview'" :fullscreen-target="root"
      :ready="snapshot || ready" :editable="editable" :downloadable="downloadable" :closable="closable" @close="emit('close')" @edit="emit('edit')"/>
    <div v-if="failure" class="failure" role="alert">
      <FileWarning :size="38"/><strong>无法显示预览</strong>{{ failure }}
    </div>
    <OfficeReader v-else-if="kind" :kind="kind" :source="file" @error="fail" @ready="ready = true; emit('ready')"/>
  </section>
</template>

<style scoped>
.preview{--preview-accent:#255bc6;--ow-workspace:#edf1f6;display:flex;flex-direction:column;min-height:0;height:100%;width:100%;overflow:hidden;background:var(--ow-workspace);color:#1c2c43;font:14px/1.4 system-ui,sans-serif;container-type:inline-size}
.xlsx{--preview-accent:#087652}.pptx{--preview-accent:#b94518}
.failure{margin:auto;display:grid;justify-items:center;text-align:center;gap:10px;padding:20px;color:#52637a}
.failure strong{font-size:18px;color:#263957}
</style>
