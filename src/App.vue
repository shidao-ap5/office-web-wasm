<script setup lang="ts">
import { ref, shallowRef } from 'vue';
import { ElMessage } from 'element-plus';
import { FolderOpen, FileText, Sheet, Presentation } from 'lucide-vue-next';
import { createDraftFile, DRAFT_KIND_OPTIONS, MAX_DRAFT_BYTES, type DraftKind } from './editor/drafts';
import OfficeEditor from './OfficeEditor.vue';
import OfficePreview from './OfficePreview.vue';

const file = shallowRef<File>();
const editing = ref(false);
const busy = ref(false);
const icons = { docx: FileText, xlsx: Sheet, pptx: Presentation };
const picker = ref<HTMLInputElement>();
async function open(input?: File | DraftKind) {
  if (!input || file.value || busy.value) return;
  busy.value = true;
  try {
    const doc = typeof input === 'string' ? await createDraftFile(input, '未命名') : input;
    const option = DRAFT_KIND_OPTIONS.find(item => doc.name.toLowerCase().endsWith(item.extension));
    if (!option) throw new Error('请使用 DOCX、XLSX 或 PPTX 文件。旧版文件请先另存为新版格式。');
    if (!doc.size || doc.size > MAX_DRAFT_BYTES) throw new Error('请选择非空且不超过 20 MB 的文件。');
    editing.value = typeof input === 'string';
    file.value = doc;
  } catch (error) {
    ElMessage.error(error instanceof Error ? error.message : '无法打开文件');
  } finally {
    busy.value = false;
    if (picker.value) picker.value.value = '';
  }
}

</script>

<template>
  <main v-if="!file" class="home" @dragover.prevent @drop.prevent="open($event.dataTransfer?.files[0])">
    <section>
      <b class="brand">Office Web</b>
      <h1>打开文件，或新建文档</h1>
      <p>先预览，再编辑。文件在浏览器中处理，下载副本即可保留修改。</p>
      <div class="choices">
        <button v-for="item in DRAFT_KIND_OPTIONS" :key="item.kind" :class="item.kind" :disabled="busy" @click="open(item.kind)">
          <component :is="icons[item.kind]" :size="36" :stroke-width="1.6" />
          <strong>新建{{ item.label }}</strong>
          <small>{{ item.extension.toUpperCase() }}</small>
        </button>
      </div>
      <input ref="picker" hidden type="file" accept=".docx,.xlsx,.pptx" @change="open(picker?.files?.[0])">
      <button class="open" :disabled="busy" @click="picker?.click()"><FolderOpen :size="20"/>打开文件预览</button>
      <p>也可将文件拖到此处 · 最大 20 MB</p>
    </section>
  </main>
  <div v-else class="stage">
    <OfficeEditor v-if="editing" :file="file" closable @close="file=undefined"/>
    <OfficePreview v-else :file="file" editable closable @edit="editing=true" @close="file=undefined"/>
  </div>
</template>
<style scoped>
.stage{height:100dvh}
.home{font:14px system-ui,sans-serif;color:#1c3046;height:100dvh}
.home{display:grid;place-items:center;background:linear-gradient(150deg,#edf4ff,#fafbfc 57%,#edf8f5);overflow:auto}
.home section{padding:32px;width:min(760px,86vw)}
.brand{color:#2856bd;font-size:19px}
h1{font-size:clamp(25px,4vw,38px);margin:26px 0 0}
p{color:#5b6a7c}
.choices{display:grid;grid-template-columns:repeat(auto-fit,minmax(185px,1fr));gap:16px;margin:32px 0 24px}
.docx{--accent:#245cca}.xlsx{--accent:#087952}.pptx{--accent:#bb461c}
.choices button,.open{display:flex;align-items:center;gap:9px;font:inherit;cursor:pointer;border:0;background:white;color:inherit;padding:9px 13px;border-radius:7px}
.choices button{align-items:flex-start;flex-direction:column;padding:26px;border:1px solid #dae2ed;border-radius:14px;color:var(--accent)}
.choices strong{margin-top:20px;font-size:17px;color:#1c3046}
.choices button:hover{border-color:var(--accent);box-shadow:0 6px 24px #243d6412}
button.open{background:var(--accent,#245cca);color:white}
button.open{padding:13px 22px}
</style>
