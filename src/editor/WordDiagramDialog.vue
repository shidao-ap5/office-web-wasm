<template>
  <el-dialog
    :model-value="true"
    append-to-body
    :z-index="3350"
    class="word-entry"
    :title="kind === '思维导图' ? '思维导图编辑器' : '流程图编辑器'"
    width="min(680px, 95vw)"
    @opened="redraw"
    @close="emit('close')"
  >
    <div class="diagram-shell">
      <div class="controls-row">
        <label>
          <span>配色风格</span>
          <select v-model="theme">
            <option value="blue">商务蓝</option>
            <option value="orange">活力橙</option>
            <option value="green">清新绿</option>
            <option value="purple">典雅紫</option>
          </select>
        </label>
        <label v-if="kind === '流程图'">
          <span>流向布局</span>
          <select v-model="direction">
            <option value="horizontal">横向折返流程</option>
            <option value="vertical">纵向步骤流程</option>
          </select>
        </label>
        <el-button size="small" :disabled="nodes.length >= 8" @click="addNode">+ 添加节点</el-button>
      </div>

      <div class="nodes-list">
        <div v-for="(_, idx) in nodes" :key="idx" class="node-row">
          <span class="node-idx">{{ idx === 0 && kind === '思维导图' ? '中心主题' : `节点 ${idx + 1}` }}</span>
          <el-input v-model="nodes[idx]" size="small" maxlength="32" placeholder="输入节点文字" />
          <el-button size="small" text :disabled="nodes.length <= 2" @click="removeNode(idx)">删除</el-button>
        </div>
      </div>

      <div class="preview-wrap">
        <canvas ref="previewCanvas" class="preview-canvas" />
      </div>
    </div>

    <template #footer>
      <el-button @click="emit('close')">取消</el-button>
      <el-button type="primary" :disabled="validCount < 2" @click="submit">插入到正文</el-button>
    </template>
  </el-dialog>
</template>

<script setup lang="ts">
import { ElButton, ElDialog, ElInput } from 'element-plus';
import { computed, nextTick, onMounted, ref, watch } from 'vue';
import { drawDiagramOnCanvas, type CustomDiagramOptions } from './wordInsert';

const props = defineProps<{
  kind: '流程图' | '思维导图';
}>();

const emit = defineEmits<{
  close: [];
  insert: [options: CustomDiagramOptions];
}>();

const nodes = ref<string[]>(
  props.kind === '思维导图' ? ['核心目标', '方案设计', '试点执行', '复盘验收'] : ['启动立项', '执行实施', '验收归档']
);
const theme = ref<CustomDiagramOptions['theme']>('blue');
const direction = ref<CustomDiagramOptions['direction']>('horizontal');
const previewCanvas = ref<HTMLCanvasElement>();

const validCount = computed(() => nodes.value.filter(n => n.trim()).length);

function addNode() {
  if (nodes.value.length < 8) nodes.value.push(`节点 ${nodes.value.length + 1}`);
}

function removeNode(idx: number) {
  if (nodes.value.length > 2) nodes.value.splice(idx, 1);
}

function redraw() {
  if (!previewCanvas.value || validCount.value < 2) return;
  try {
    drawDiagramOnCanvas(previewCanvas.value, {
      kind: props.kind,
      nodes: nodes.value,
      theme: theme.value,
      direction: direction.value
    });
  } catch {
    // Wait until at least 2 non-empty nodes
  }
}

watch([previewCanvas, () => props.kind, nodes, theme, direction], () => void nextTick(redraw), {
  deep: true,
  immediate: true
});
onMounted(() => void nextTick(redraw));

function submit() {
  emit('insert', {
    kind: props.kind,
    nodes: nodes.value.map(n => n.trim()).filter(Boolean),
    theme: theme.value,
    direction: direction.value
  });
}
</script>

<style scoped>
.diagram-shell {
  display: grid;
  gap: 12px;
}

.controls-row {
  display: flex;
  align-items: center;
  gap: 12px;
  flex-wrap: wrap;
}

.controls-row label {
  display: flex;
  align-items: center;
  gap: 6px;
  font-size: 12.5px;
  color: #374151;
}

.controls-row select {
  height: 28px;
  border: 1px solid #d1d5db;
  border-radius: 5px;
  padding: 0 8px;
  background: #fff;
}

.nodes-list {
  display: grid;
  gap: 6px;
  max-height: 190px;
  overflow: auto;
}

.node-row {
  display: flex;
  align-items: center;
  gap: 8px;
}

.node-idx {
  width: 62px;
  flex: none;
  font-size: 12px;
  color: #64748b;
}

.preview-wrap {
  display: grid;
  place-items: center;
  min-height: 140px;
  padding: 10px;
  border: 1px dashed #cbd5e1;
  border-radius: 8px;
  background: #f8fafc;
}

.preview-canvas {
  max-width: 100%;
  max-height: 200px;
  height: auto;
}
</style>
