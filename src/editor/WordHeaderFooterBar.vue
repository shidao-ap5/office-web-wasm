<template>
  <div class="hf-context-bar" role="region" aria-label="页眉和页脚工具栏" @mousedown.prevent>
    <span class="hf-badge">
      正在编辑{{ state.editing === 'header' ? '页眉' : '页脚' }}{{ variantText }}
    </span>
    <span v-if="state.inherited" class="hf-inherited">与上一节相同</span>
    <i />

    <button
      type="button"
      class="hf-btn"
      @click="exec({ type: 'editHeaderFooter', position: state.editing === 'header' ? 'footer' : 'header' })"
    >
      {{ state.editing === 'header' ? '转到页脚' : '转到页眉' }}
    </button>

    <button type="button" class="hf-btn" @click="exec({ type: 'insertPageField', field: 'PAGE' })">
      插入页码
    </button>
    <button type="button" class="hf-btn" @click="insertPageXOfY">
      第X页/共Y页
    </button>
    <button type="button" class="hf-btn" @click="insertDate">插入日期</button>

    <el-dropdown v-if="state.editing === 'header'" trigger="click" popper-class="word-pop" @command="emit('headerLine', $event)">
      <button type="button" class="hf-btn">页眉横线 ▾</button>
      <template #dropdown>
        <el-dropdown-menu>
          <el-dropdown-item command="细实线">细实线</el-dropdown-item>
          <el-dropdown-item command="粗实线">粗实线</el-dropdown-item>
          <el-dropdown-item command="双线">双线</el-dropdown-item>
          <el-dropdown-item command="虚线">虚线</el-dropdown-item>
          <el-dropdown-item command="无横线" divided>无横线</el-dropdown-item>
        </el-dropdown-menu>
      </template>
    </el-dropdown>

    <i />

    <label class="hf-check">
      <input
        type="checkbox"
        :checked="Boolean(state.titlePage)"
        @change="toggleOption('titlePage', ($event.target as HTMLInputElement).checked)"
      />
      <span>首页不同</span>
    </label>
    <label class="hf-check">
      <input
        type="checkbox"
        :checked="Boolean(state.evenAndOddHeaders)"
        @change="toggleOption('evenAndOddHeaders', ($event.target as HTMLInputElement).checked)"
      />
      <span>奇偶页不同</span>
    </label>

    <button
      v-if="state.sectionIndex > 0"
      type="button"
      class="hf-btn"
      @click="exec({ type: state.inherited ? 'unlinkHeaderFooterFromPrevious' : 'linkHeaderFooterToPrevious', position: state.editing ?? undefined })"
    >
      {{ state.inherited ? '取消同前节' : '同前一节' }}
    </button>

    <button type="button" class="hf-btn" @click="emit('openSettings')">距离与详情</button>
    <button
      type="button"
      class="hf-btn danger"
      @click="exec({ type: 'removeHeaderFooter', position: state.editing ?? undefined })"
    >
      删除{{ state.editing === 'header' ? '页眉' : '页脚' }}
    </button>

    <div class="spacer" />
    <button type="button" class="hf-close" @click="exec({ type: 'exitHeaderFooter' })">
      关闭页眉和页脚
    </button>
  </div>
</template>

<script setup lang="ts">
import { ElDropdown, ElDropdownItem, ElDropdownMenu } from 'element-plus';
import { computed } from 'vue';
import type { Editor, EditorCommand } from '@docx-editor.dev/core';
import { ElMessage } from 'element-plus';

const props = defineProps<{
  engine: Editor;
  state: NonNullable<ReturnType<Editor['getHeaderFooterState']>>;
}>();

const emit = defineEmits<{
  refresh: [];
  openSettings: [];
  headerLine: [styleLabel: string];
}>();

const variantText = computed(() => {
  if (props.state.variant === 'first') return '（首页）';
  if (props.state.variant === 'even') return '（偶数页）';
  return '';
});

function exec(cmd: EditorCommand) {
  const res = props.engine.exec(cmd);
  if (!res.ok) ElMessage.warning('当前节无法执行此页眉页脚操作');
  emit('refresh');
}

function insertDate() {
  exec({ type: 'insertText', text: new Date().toLocaleDateString('zh-CN', { dateStyle: 'long' }) });
}

function insertPageXOfY() {
  const cmds: EditorCommand[] = [
    { type: 'insertText', text: '第 ' },
    { type: 'insertPageField', field: 'PAGE' },
    { type: 'insertText', text: ' 页 共 ' },
    { type: 'insertPageField', field: 'NUMPAGES' },
    { type: 'insertText', text: ' 页' }
  ];
  for (const cmd of cmds) {
    if (!props.engine.exec(cmd).ok) {
      ElMessage.warning('当前节无法插入页码域');
      break;
    }
  }
  emit('refresh');
}

function toggleOption(key: 'titlePage' | 'evenAndOddHeaders', val: boolean) {
  exec({
    type: 'setHeaderFooterOptions',
    sectionIndex: props.state.sectionIndex,
    [key]: val
  });
}
</script>

<style scoped>
.hf-context-bar {
  display: flex;
  align-items: center;
  flex-wrap: wrap;
  gap: 6px;
  padding: 5px 12px;
  background: #edf4ff;
  border-bottom: 1px solid #c7dbff;
  font-size: 12.5px;
  color: #1e293b;
}

.hf-badge {
  font-weight: 600;
  color: #154ec1;
}

.hf-inherited {
  font-size: 11.5px;
  padding: 1px 7px;
  border-radius: 999px;
  background: #dbeafe;
  color: #1d4ed8;
}

.hf-context-bar > i {
  width: 1px;
  height: 14px;
  background: #bfd4fa;
}

.hf-btn {
  height: 24px;
  padding: 0 8px;
  border: 1px solid transparent;
  border-radius: 4px;
  background: #fff;
  color: #1e293b;
  font-size: 12px;
  cursor: pointer;
}

.hf-btn:hover {
  border-color: #93c5fd;
  background: #f8fbff;
  color: #154ec1;
}

.hf-btn.danger:hover {
  border-color: #fca5a5;
  color: #b91c1c;
  background: #fef2f2;
}

.hf-check {
  display: inline-flex;
  align-items: center;
  gap: 4px;
  font-size: 12px;
  cursor: pointer;
}

.spacer {
  flex: 1;
}

.hf-close {
  height: 25px;
  padding: 0 11px;
  border: 0;
  border-radius: 5px;
  background: #2064e3;
  color: #fff;
  font-size: 12px;
  font-weight: 500;
  cursor: pointer;
}

.hf-close:hover {
  background: #1752c4;
}
</style>
