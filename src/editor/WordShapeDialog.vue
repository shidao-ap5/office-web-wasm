<template>
  <el-dialog
    :model-value="true"
    append-to-body
    :z-index="3350"
    class="word-entry word-shape-dialog"
    title="插入图形与标注"
    width="min(700px, 95vw)"
    @opened="redraw"
    @close="emit('close')"
  >
    <div class="shape-shell">
      <div class="shape-gallery">
        <div class="label">选择形状</div>
        <div class="shape-grid">
          <button
            v-for="item in SHAPE_ITEMS"
            :key="item.kind"
            type="button"
            class="shape-btn"
            :class="{ active: form.kind === item.kind }"
            @click="selectKind(item.kind)"
          >
            <svg viewBox="0 0 32 24" aria-hidden="true">
              <path :d="item.icon" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linejoin="round" />
            </svg>
            <span>{{ item.kind }}</span>
          </button>
        </div>

        <div class="preview-panel">
          <div class="label">实时预览</div>
          <div class="preview-canvas-wrap">
            <canvas ref="previewCanvas" class="preview-canvas" />
          </div>
        </div>
      </div>

      <div class="shape-form">
        <label>
          <span>形状内文字</span>
          <el-input v-model="form.text" maxlength="60" placeholder="输入要在图形中显示的文字（可留空）" />
        </label>

        <div class="two-col">
          <label>
            <span>宽度（px）</span>
            <input v-model.number="form.width" type="number" min="80" max="600" />
          </label>
          <label>
            <span>高度（px）</span>
            <input v-model.number="form.height" type="number" min="48" max="400" />
          </label>
        </div>

        <div class="two-col">
          <label>
            <span>字号（px）</span>
            <input v-model.number="form.fontSize" type="number" min="11" max="36" />
          </label>
          <label>
            <span>边框线宽（px）</span>
            <input v-model.number="form.strokeWidth" type="number" min="0" max="8" step="0.5" />
          </label>
        </div>

        <div class="color-row">
          <label>
            <span>填充色</span>
            <input v-model="form.fillColor" type="color" :disabled="form.transparentFill" />
          </label>
          <label class="inline-check">
            <input v-model="form.transparentFill" type="checkbox" />
            <span>无填充</span>
          </label>
        </div>

        <div class="color-row">
          <label>
            <span>边框色</span>
            <input v-model="form.strokeColor" type="color" />
          </label>
          <label class="inline-check">
            <input v-model="form.dashed" type="checkbox" />
            <span>虚线边框</span>
          </label>
        </div>

        <div class="color-row">
          <label>
            <span>文字颜色</span>
            <input v-model="form.textColor" type="color" />
          </label>
        </div>
      </div>
    </div>

    <template #footer>
      <el-button @click="emit('close')">取消</el-button>
      <el-button type="primary" @click="submit">插入到正文</el-button>
    </template>
  </el-dialog>
</template>

<script setup lang="ts">
import { ElButton, ElDialog, ElInput } from 'element-plus';
import { nextTick, onMounted, reactive, ref, watch } from 'vue';
import { drawShapeOnCanvas, type CustomShapeOptions, type ShapeKind } from './wordInsert';

const props = defineProps<{
  initialKind?: ShapeKind;
}>();

const emit = defineEmits<{
  close: [];
  insert: [options: CustomShapeOptions];
}>();

const SHAPE_ITEMS: { kind: ShapeKind; icon: string }[] = [
  { kind: '矩形', icon: 'M4 5 H28 V19 H4 Z' },
  { kind: '圆角矩形', icon: 'M7 5 H25 Q28 5 28 8 V16 Q28 19 25 19 H7 Q4 19 4 16 V8 Q4 5 7 5 Z' },
  { kind: '椭圆', icon: 'M16 5 A12 7 0 1 0 16 19 A12 7 0 1 0 16 5 Z' },
  { kind: '菱形', icon: 'M16 4 L29 12 L16 20 L3 12 Z' },
  { kind: '三角形', icon: 'M16 4 L28 20 H4 Z' },
  { kind: '平行四边形', icon: 'M9 5 H28 L23 19 H4 Z' },
  { kind: '梯形', icon: 'M9 5 H23 L28 19 H4 Z' },
  { kind: '六边形', icon: 'M9 5 H23 L29 12 L23 19 H9 L3 12 Z' },
  { kind: '右箭头', icon: 'M4 9 H18 V5 L28 12 L18 19 V15 H4 Z' },
  { kind: '双向箭头', icon: 'M3 12 L10 5 V9 H22 V5 L29 12 L22 19 V15 H10 V19 Z' },
  { kind: '五角星', icon: 'M16 3 L19.5 9.5 L27 10.5 L21.5 15 L23 22 L16 18.5 L9 22 L10.5 15 L5 10.5 L12.5 9.5 Z' },
  { kind: '对话气泡', icon: 'M5 4 H27 V16 H14 L9 21 L10 16 H5 Z' }
];

const form = reactive<CustomShapeOptions>({
  kind: props.initialKind || '圆角矩形',
  text: props.initialKind || '重点标注',
  width: 220,
  height: 112,
  fillColor: '#E6EFFF',
  transparentFill: false,
  strokeColor: '#2862BD',
  strokeWidth: 2,
  dashed: false,
  textColor: '#174682',
  fontSize: 15
});

const previewCanvas = ref<HTMLCanvasElement>();

function selectKind(kind: ShapeKind) {
  if (SHAPE_ITEMS.some(item => item.kind === form.text) || form.text === '重点标注') {
    form.text = kind;
  }
  form.kind = kind;
}

function redraw() {
  if (!previewCanvas.value) return;
  drawShapeOnCanvas(previewCanvas.value, { ...form });
}

watch([previewCanvas, form], () => void nextTick(redraw), { deep: true, immediate: true });
onMounted(() => void nextTick(redraw));

function submit() {
  emit('insert', { ...form });
}
</script>

<style scoped>
.shape-shell {
  display: grid;
  grid-template-columns: 1.25fr 1fr;
  gap: 16px;
}

.label {
  font-size: 12.5px;
  font-weight: 600;
  color: #374151;
  margin-bottom: 8px;
}

.shape-grid {
  display: grid;
  grid-template-columns: repeat(4, 1fr);
  gap: 6px;
}

.shape-btn {
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 4px;
  padding: 7px 4px;
  border: 1px solid #e2e8f0;
  border-radius: 6px;
  background: #fff;
  color: #334155;
  font-size: 11.5px;
  cursor: pointer;
}

.shape-btn svg {
  width: 28px;
  height: 20px;
}

.shape-btn.active,
.shape-btn:hover {
  border-color: #2064e3;
  background: #eff5ff;
  color: #154ec1;
}

.preview-panel {
  margin-top: 12px;
}

.preview-canvas-wrap {
  min-height: 132px;
  display: grid;
  place-items: center;
  border: 1px dashed #cbd5e1;
  border-radius: 8px;
  background: #f8fafc;
  padding: 10px;
}

.preview-canvas {
  max-width: 100%;
  max-height: 120px;
  height: auto;
}

.shape-form {
  display: grid;
  gap: 11px;
  align-content: start;
}

.shape-form > label,
.two-col label {
  display: grid;
  gap: 4px;
  font-size: 12.5px;
  color: #374151;
}

.two-col {
  display: grid;
  grid-template-columns: 1fr 1fr;
  gap: 10px;
}

.two-col input,
.shape-form input[type='number'] {
  height: 30px;
  border: 1px solid #d1d5db;
  border-radius: 5px;
  padding: 0 8px;
}

.color-row {
  display: flex;
  align-items: center;
  gap: 14px;
}

.color-row label {
  display: flex;
  align-items: center;
  gap: 8px;
  font-size: 12.5px;
  color: #374151;
}

.color-row input[type='color'] {
  width: 34px;
  height: 26px;
  border: 1px solid #d1d5db;
  border-radius: 4px;
  padding: 1px;
}

.inline-check {
  cursor: pointer;
}

@media (max-width: 680px) {
  .shape-shell {
    grid-template-columns: 1fr;
  }
}
</style>
