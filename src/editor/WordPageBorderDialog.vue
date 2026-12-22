<template>
  <el-dialog
    :model-value="true"
    append-to-body
    :z-index="3350"
    class="word-entry word-border-dialog"
    title="页面边框与底纹设置"
    width="min(740px, 95vw)"
    @close="emit('close')"
  >
    <div class="border-grid">
      <div class="border-left">
        <div class="section-title">设置</div>
        <div class="preset-list">
          <button
            v-for="item in presets"
            :key="item.value"
            type="button"
            class="preset-card"
            :class="{ active: preset === item.value }"
            @click="applyPreset(item.value)"
          >
            <span class="preset-thumb" :class="item.value">
              <i />
            </span>
            <span>{{ item.label }}</span>
          </button>
        </div>

        <label class="shadow-toggle">
          <input v-model="shadow" type="checkbox" :disabled="preset === 'none'" @change="syncShadowPreset" />
          <span>添加右下阴影效果</span>
        </label>
      </div>

      <div class="border-middle">
        <div class="section-title">线型</div>
        <div class="style-list" role="listbox" aria-label="边框线型">
          <button
            v-for="item in BORDER_STYLES"
            :key="item.val"
            type="button"
            class="style-row"
            :class="{ active: styleVal === item.val }"
            @click="selectStyle(item.val)"
          >
            <span class="line-sample" :style="sampleCss(item)" />
            <span class="style-name">{{ item.label }}</span>
          </button>
        </div>

        <div class="field-pair">
          <label>
            <span>颜色</span>
            <div class="color-row">
              <input v-model="colorHex" type="color" class="color-input" aria-label="边框颜色" />
              <div class="quick-swatches">
                <button
                  v-for="sw in QUICK_COLORS"
                  :key="sw"
                  type="button"
                  class="swatch-btn"
                  :class="{ active: colorHex.toUpperCase() === sw }"
                  :style="{ background: sw }"
                  :title="sw"
                  @click="colorHex = sw"
                />
              </div>
            </div>
          </label>
          <label>
            <span>宽度</span>
            <select v-model.number="sz" aria-label="边框宽度">
              <option v-for="w in WIDTH_OPTIONS" :key="w.sz" :value="w.sz">{{ w.label }}</option>
            </select>
          </label>
        </div>
      </div>

      <div class="border-right">
        <div class="section-title">预览（点击四边可单独开关）</div>
        <div class="preview-stage">
          <button
            type="button"
            class="edge-btn top"
            :class="{ active: edges.top }"
            title="切换上边框"
            @click="toggleEdge('top')"
          >
            上
          </button>
          <div class="preview-mid">
            <button
              type="button"
              class="edge-btn left"
              :class="{ active: edges.left }"
              title="切换左边框"
              @click="toggleEdge('left')"
            >
              左
            </button>
            <div class="mini-doc" :style="previewBoxStyle">
              <div class="mini-doc-inner">
                <span />
                <span />
                <span />
                <span class="short" />
              </div>
            </div>
            <button
              type="button"
              class="edge-btn right"
              :class="{ active: edges.right }"
              title="切换右边框"
              @click="toggleEdge('right')"
            >
              右
            </button>
          </div>
          <button
            type="button"
            class="edge-btn bottom"
            :class="{ active: edges.bottom }"
            title="切换下边框"
            @click="toggleEdge('bottom')"
          >
            下
          </button>
        </div>

        <div class="options-box">
          <label>
            <span>应用于</span>
            <select v-model="applyTo" aria-label="边框应用范围">
              <option value="document">整篇文档</option>
              <option value="allPages">本节（所有页面）</option>
              <option value="firstPage">本节 - 仅首页</option>
              <option value="notFirstPage">本节 - 除首页外所有页</option>
            </select>
          </label>
          <label>
            <span>度量基准</span>
            <select v-model="offsetFrom" aria-label="边框度量基准">
              <option value="page">相对于页边</option>
              <option value="text">相对于正文</option>
            </select>
          </label>
          <div class="space-grid">
            <label>上距 <input v-model.number="spaces.top" type="number" min="0" max="31" /> 磅</label>
            <label>下距 <input v-model.number="spaces.bottom" type="number" min="0" max="31" /> 磅</label>
            <label>左距 <input v-model.number="spaces.left" type="number" min="0" max="31" /> 磅</label>
            <label>右距 <input v-model.number="spaces.right" type="number" min="0" max="31" /> 磅</label>
          </div>
        </div>
      </div>
    </div>

    <template #footer>
      <div class="border-footer">
        <el-button @click="removeAll">全部清除边框</el-button>
        <div class="spacer" />
        <el-button @click="emit('close')">取消</el-button>
        <el-button type="primary" @click="apply">确定应用</el-button>
      </div>
    </template>
  </el-dialog>
</template>

<script setup lang="ts">
import { ElButton, ElDialog } from 'element-plus';
import { computed, reactive, ref } from 'vue';
import type { CSSProperties } from 'vue';
import type { PageBorderConfig } from './wordLayout';

const props = defineProps<{
  initial: PageBorderConfig | null;
}>();

const emit = defineEmits<{
  close: [];
  apply: [config: PageBorderConfig | null, scope: 'document' | 'section'];
}>();

const BORDER_STYLES = [
  { val: 'single', label: '单实线', css: 'solid', mult: 1 },
  { val: 'double', label: '双实线', css: 'double', mult: 2.2 },
  { val: 'triple', label: '三线', css: 'double', mult: 2.6 },
  { val: 'dashed', label: '虚线', css: 'dashed', mult: 1 },
  { val: 'dashSmallGap', label: '短虚线', css: 'dashed', mult: 1 },
  { val: 'dotted', label: '点线', css: 'dotted', mult: 1.2 },
  { val: 'dotDash', label: '点划线', css: 'dashed', mult: 1 },
  { val: 'dotDotDash', label: '双点划线', css: 'dotted', mult: 1.2 },
  { val: 'thickThinSmallGap', label: '内细外粗', css: 'double', mult: 2.2 },
  { val: 'thinThickSmallGap', label: '内粗外细', css: 'double', mult: 2.2 },
  { val: 'doubleWave', label: '波浪线', css: 'ridge', mult: 1.8 }
] as const;

const WIDTH_OPTIONS = [
  { sz: 2, label: '0.25 磅' },
  { sz: 4, label: '0.5 磅' },
  { sz: 6, label: '0.75 磅' },
  { sz: 8, label: '1 磅' },
  { sz: 12, label: '1.5 磅' },
  { sz: 18, label: '2.25 磅' },
  { sz: 24, label: '3 磅' },
  { sz: 36, label: '4.5 磅' },
  { sz: 48, label: '6 磅' }
];

const QUICK_COLORS = ['#000000', '#1E5FC7', '#109968', '#C05310', '#B91C1C', '#6B7280'];

const presets = [
  { value: 'none', label: '无边框' },
  { value: 'box', label: '方框' },
  { value: 'shadow', label: '阴影' },
  { value: 'custom', label: '自定义' }
] as const;

const seedEdge =
  props.initial?.top || props.initial?.bottom || props.initial?.left || props.initial?.right;

const edges = reactive({
  top: props.initial ? Boolean(props.initial.top) : true,
  bottom: props.initial ? Boolean(props.initial.bottom) : true,
  left: props.initial ? Boolean(props.initial.left) : true,
  right: props.initial ? Boolean(props.initial.right) : true
});

const styleVal = ref<string>(seedEdge?.val || 'single');
const sz = ref<number>(seedEdge?.sz || 12);
const colorHex = ref<string>(
  seedEdge?.color && /^[0-9A-Fa-f]{6}$/.test(seedEdge.color) ? `#${seedEdge.color}` : '#1E5FC7'
);
const shadow = ref<boolean>(Boolean(props.initial?.shadow));
const offsetFrom = ref<'page' | 'text'>(props.initial?.offsetFrom || 'page');
const applyTo = ref<'document' | 'allPages' | 'firstPage' | 'notFirstPage'>(
  props.initial?.display && props.initial.display !== 'allPages' ? props.initial.display : 'document'
);
const spaces = reactive({
  top: props.initial?.top?.space ?? 24,
  bottom: props.initial?.bottom?.space ?? 24,
  left: props.initial?.left?.space ?? 24,
  right: props.initial?.right?.space ?? 24
});

const allEdgesOn = computed(() => edges.top && edges.bottom && edges.left && edges.right);
const noEdgesOn = computed(() => !edges.top && !edges.bottom && !edges.left && !edges.right);

const preset = computed<'none' | 'box' | 'shadow' | 'custom'>(() => {
  if (noEdgesOn.value) return 'none';
  if (allEdgesOn.value) return shadow.value ? 'shadow' : 'box';
  return 'custom';
});

function applyPreset(next: 'none' | 'box' | 'shadow' | 'custom') {
  if (next === 'none') {
    edges.top = edges.bottom = edges.left = edges.right = false;
    shadow.value = false;
  } else if (next === 'box') {
    edges.top = edges.bottom = edges.left = edges.right = true;
    shadow.value = false;
  } else if (next === 'shadow') {
    edges.top = edges.bottom = edges.left = edges.right = true;
    shadow.value = true;
  } else if (noEdgesOn.value) {
    edges.top = edges.bottom = true;
  }
}

function syncShadowPreset() {
  if (shadow.value && noEdgesOn.value) {
    edges.top = edges.bottom = edges.left = edges.right = true;
  }
}

function selectStyle(val: string) {
  styleVal.value = val;
  if (noEdgesOn.value) {
    edges.top = edges.bottom = edges.left = edges.right = true;
  }
}

function toggleEdge(side: keyof typeof edges) {
  edges[side] = !edges[side];
}

function sampleCss(item: (typeof BORDER_STYLES)[number]): CSSProperties {
  const px = item.css === 'double' ? 3 : 2;
  return {
    borderBottomStyle: item.css as CSSProperties['borderBottomStyle'],
    borderBottomWidth: `${px}px`,
    borderBottomColor: '#253246'
  };
}

const previewBoxStyle = computed<CSSProperties>(() => {
  const matched = BORDER_STYLES.find(s => s.val === styleVal.value) || BORDER_STYLES[0];
  const basePx = Math.max(1, Math.min(5, Math.round((sz.value / 8) * matched.mult)));
  const borderCss = `${basePx}px ${matched.css} ${colorHex.value}`;
  return {
    borderTop: edges.top ? borderCss : '1px dashed #d5dbe4',
    borderBottom: edges.bottom ? borderCss : '1px dashed #d5dbe4',
    borderLeft: edges.left ? borderCss : '1px dashed #d5dbe4',
    borderRight: edges.right ? borderCss : '1px dashed #d5dbe4',
    boxShadow: shadow.value && !noEdgesOn.value ? '4px 4px 0 rgba(30, 41, 59, 0.35)' : 'none',
    padding: offsetFrom.value === 'page' ? '14px' : '8px'
  };
});

function buildConfig(): PageBorderConfig | null {
  if (noEdgesOn.value) return null;
  const hex = colorHex.value.replace('#', '').toUpperCase();
  const makeEdge = (space: number) => ({
    val: styleVal.value,
    sz: sz.value,
    color: hex,
    space: Math.max(0, Math.min(31, Number(space) || 0))
  });
  return {
    offsetFrom: offsetFrom.value,
    display: applyTo.value === 'document' ? 'allPages' : applyTo.value,
    zOrder: 'front',
    shadow: shadow.value,
    top: edges.top ? makeEdge(spaces.top) : undefined,
    bottom: edges.bottom ? makeEdge(spaces.bottom) : undefined,
    left: edges.left ? makeEdge(spaces.left) : undefined,
    right: edges.right ? makeEdge(spaces.right) : undefined
  };
}

function removeAll() {
  emit('apply', null, applyTo.value === 'document' ? 'document' : 'section');
}

function apply() {
  const scope = applyTo.value === 'document' ? 'document' : 'section';
  emit('apply', buildConfig(), scope);
}
</script>

<style scoped>
.border-grid {
  display: grid;
  grid-template-columns: 120px 1fr 248px;
  gap: 16px;
}

.section-title {
  font-size: 12.5px;
  font-weight: 600;
  color: #374151;
  margin-bottom: 8px;
}

.preset-list {
  display: flex;
  flex-direction: column;
  gap: 8px;
}

.preset-card {
  display: flex;
  align-items: center;
  gap: 8px;
  padding: 7px 10px;
  border: 1px solid #dcdfe6;
  border-radius: 6px;
  background: #fff;
  cursor: pointer;
  font-size: 13px;
  color: #1f2937;
}

.preset-card.active,
.preset-card:hover {
  border-color: #2064e3;
  background: #eff5ff;
  color: #154ec1;
}

.preset-thumb {
  width: 22px;
  height: 26px;
  background: #fff;
  border: 1px solid #cbd5e1;
  display: grid;
  place-items: center;
  flex: none;
}

.preset-thumb.box {
  border: 2px solid #2064e3;
}

.preset-thumb.shadow {
  border: 2px solid #2064e3;
  box-shadow: 2px 2px 0 #475569;
}

.preset-thumb.custom {
  border-top: 2px solid #2064e3;
  border-bottom: 2px solid #2064e3;
}

.preset-thumb i {
  width: 12px;
  height: 14px;
  background: repeating-linear-gradient(#94a3b8 0 1px, transparent 1px 4px);
}

.shadow-toggle {
  margin-top: 12px;
  display: flex;
  align-items: center;
  gap: 6px;
  font-size: 12.5px;
  color: #4b5563;
  cursor: pointer;
}

.style-list {
  border: 1px solid #dcdfe6;
  border-radius: 6px;
  height: 196px;
  overflow: auto;
  padding: 4px;
  background: #fff;
}

.style-row {
  width: 100%;
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 10px;
  padding: 6px 8px;
  border: 0;
  border-radius: 4px;
  background: transparent;
  cursor: pointer;
  font-size: 12px;
}

.style-row:hover {
  background: #f3f6fc;
}

.style-row.active {
  background: #e6efff;
  color: #154ec1;
  font-weight: 600;
}

.line-sample {
  flex: 1;
  height: 0;
}

.style-name {
  flex: none;
  color: #64748b;
  font-size: 11.5px;
}

.field-pair {
  margin-top: 12px;
  display: grid;
  gap: 10px;
}

.field-pair label,
.options-box label {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 8px;
  font-size: 12.5px;
  color: #374151;
}

.field-pair select,
.options-box select {
  flex: 1;
  height: 30px;
  border: 1px solid #d1d5db;
  border-radius: 5px;
  padding: 0 8px;
  background: #fff;
}

.color-row {
  flex: 1;
  display: flex;
  align-items: center;
  gap: 6px;
}

.color-input {
  width: 30px;
  height: 26px;
  padding: 1px;
  border: 1px solid #d1d5db;
  border-radius: 4px;
  cursor: pointer;
}

.quick-swatches {
  display: flex;
  gap: 4px;
}

.swatch-btn {
  width: 18px;
  height: 18px;
  border-radius: 3px;
  border: 1px solid #cbd5e1;
  cursor: pointer;
}

.swatch-btn.active {
  outline: 2px solid #2064e3;
  outline-offset: 1px;
}

.preview-stage {
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 6px;
  padding: 10px;
  border-radius: 8px;
  background: #f3f5f8;
  border: 1px solid #e5e7eb;
}

.preview-mid {
  display: flex;
  align-items: center;
  gap: 8px;
}

.mini-doc {
  width: 96px;
  height: 118px;
  background: #fff;
  box-sizing: border-box;
  transition: all 0.15s ease;
}

.mini-doc-inner {
  display: flex;
  flex-direction: column;
  gap: 7px;
}

.mini-doc-inner span {
  display: block;
  height: 4px;
  border-radius: 2px;
  background: #cbd5e1;
}

.mini-doc-inner span.short {
  width: 65%;
}

.edge-btn {
  min-width: 28px;
  height: 24px;
  padding: 0 8px;
  font-size: 12px;
  border-radius: 4px;
  border: 1px solid #cbd5e1;
  background: #fff;
  color: #64748b;
  cursor: pointer;
}

.edge-btn.active {
  border-color: #2064e3;
  background: #e6efff;
  color: #154ec1;
  font-weight: 600;
}

.options-box {
  margin-top: 10px;
  display: grid;
  gap: 8px;
}

.space-grid {
  display: grid;
  grid-template-columns: repeat(2, 1fr);
  gap: 6px;
  font-size: 12px;
}

.space-grid label {
  justify-content: flex-start;
  gap: 4px;
}

.space-grid input {
  width: 44px;
  height: 26px;
  border: 1px solid #d1d5db;
  border-radius: 4px;
  padding: 0 5px;
}

.border-footer {
  display: flex;
  align-items: center;
  gap: 8px;
}

.border-footer .spacer {
  flex: 1;
}

@media (max-width: 720px) {
  .border-grid {
    grid-template-columns: 1fr;
  }
}
</style>
