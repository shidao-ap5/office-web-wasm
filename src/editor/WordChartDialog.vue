<template>
  <el-dialog
    :model-value="true"
    append-to-body
    :z-index="3350"
    class="word-entry word-chart-dialog"
    title="插入统计图表"
    width="min(740px, 95vw)"
    @opened="redraw"
    @close="emit('close')"
  >
    <div class="chart-shell">
      <div class="chart-controls">
        <div class="row-top">
          <label>
            <span>图表类型</span>
            <select v-model="form.chartType">
              <option value="柱形图">柱形图</option>
              <option value="条形图">条形图</option>
              <option value="折线图">折线图</option>
              <option value="饼图">饼图</option>
            </select>
          </label>
          <label>
            <span>配色主题</span>
            <select v-model="form.theme">
              <option value="blue">商务蓝</option>
              <option value="green">清新绿</option>
              <option value="orange">活力橙</option>
              <option value="purple">典雅紫</option>
            </select>
          </label>
          <label class="title-field">
            <span>图表标题</span>
            <el-input v-model="form.title" size="small" maxlength="40" placeholder="例如：月度项目交付统计" />
          </label>
        </div>

        <div class="series-header">
          <span>数据项（至少 2 项，最多 8 项）</span>
          <el-button size="small" :disabled="form.items.length >= 8" @click="addItem">+ 添加数据项</el-button>
        </div>

        <div class="items-grid">
          <div v-for="(item, idx) in form.items" :key="idx" class="item-row">
            <span class="item-idx">#{{ idx + 1 }}</span>
            <el-input v-model="item.label" size="small" maxlength="16" placeholder="类别名称" />
            <el-input-number v-model="item.value" size="small" :min="0" :max="999999" :precision="1" controls-position="right" />
            <el-button size="small" text :disabled="form.items.length <= 2" @click="removeItem(idx)">删除</el-button>
          </div>
        </div>
      </div>

      <div class="preview-wrap">
        <canvas ref="previewCanvas" class="preview-canvas" />
      </div>
    </div>

    <template #footer>
      <el-button @click="emit('close')">取消</el-button>
      <el-button type="primary" :disabled="validItems.length < 2" @click="submit">插入到正文</el-button>
    </template>
  </el-dialog>
</template>

<script setup lang="ts">
import { ElButton, ElDialog, ElInput, ElInputNumber } from 'element-plus';
import { computed, nextTick, onMounted, reactive, ref, watch } from 'vue';
import { drawChartOnCanvas, type ChartKind, type CustomChartOptions } from './wordInsert';

const props = defineProps<{
  initialType?: ChartKind;
}>();

const emit = defineEmits<{
  close: [];
  insert: [options: CustomChartOptions];
}>();

const form = reactive<CustomChartOptions>({
  chartType: props.initialType || '柱形图',
  title: '阶段推进完成情况统计',
  theme: 'blue',
  items: [
    { label: '方案制定', value: 92 },
    { label: '需求调研', value: 86 },
    { label: '实施执行', value: 78 },
    { label: '结项归档', value: 95 }
  ]
});

const previewCanvas = ref<HTMLCanvasElement>();

const validItems = computed(() =>
  form.items.filter(item => item.label.trim() && Number.isFinite(Number(item.value)))
);

function addItem() {
  if (form.items.length < 8) {
    form.items.push({ label: `项目 ${form.items.length + 1}`, value: 60 });
  }
}

function removeItem(idx: number) {
  if (form.items.length > 2) form.items.splice(idx, 1);
}

function redraw() {
  if (!previewCanvas.value || validItems.value.length < 2) return;
  try {
    drawChartOnCanvas(previewCanvas.value, {
      chartType: form.chartType,
      title: form.title,
      theme: form.theme,
      items: validItems.value.map(item => ({ label: item.label.trim(), value: Number(item.value) || 0 }))
    });
  } catch {
    // Wait until at least 2 valid items
  }
}

watch([previewCanvas, () => props.initialType, form], () => void nextTick(redraw), { deep: true, immediate: true });
onMounted(() => void nextTick(redraw));

function submit() {
  emit('insert', {
    chartType: form.chartType,
    title: form.title.trim() || '数据统计图表',
    theme: form.theme,
    items: validItems.value.map(item => ({ label: item.label.trim(), value: Number(item.value) || 0 }))
  });
}
</script>

<style scoped>
.chart-shell {
  display: grid;
  gap: 12px;
}

.row-top {
  display: flex;
  align-items: center;
  gap: 10px;
  flex-wrap: wrap;
}

.row-top label {
  display: flex;
  align-items: center;
  gap: 6px;
  font-size: 12.5px;
  color: #374151;
}

.title-field {
  flex: 1;
  min-width: 200px;
}

.row-top select {
  height: 28px;
  border: 1px solid #d1d5db;
  border-radius: 5px;
  padding: 0 8px;
  background: #fff;
}

.series-header {
  display: flex;
  align-items: center;
  justify-content: space-between;
  margin-top: 10px;
  margin-bottom: 6px;
  font-size: 12.5px;
  font-weight: 600;
  color: #374151;
}

.items-grid {
  display: grid;
  gap: 6px;
  max-height: 170px;
  overflow: auto;
}

.item-row {
  display: grid;
  grid-template-columns: 32px 1fr 120px auto;
  align-items: center;
  gap: 8px;
}

.item-idx {
  font-size: 12px;
  color: #64748b;
  text-align: center;
}

.preview-wrap {
  display: grid;
  place-items: center;
  min-height: 210px;
  padding: 10px;
  border: 1px dashed #cbd5e1;
  border-radius: 8px;
  background: #f8fafc;
}

.preview-canvas {
  max-width: 100%;
  max-height: 240px;
  height: auto;
}
</style>
