<template>
  <el-dialog
    :model-value="true"
    append-to-body
    :z-index="3350"
    class="word-entry word-formula-dialog"
    title="公式编辑与插入"
    width="min(720px, 95vw)"
    @close="emit('close')"
  >
    <div class="formula-shell">
      <div class="preset-bar">
        <div class="cat-tabs">
          <button
            v-for="(label, key) in FORMULA_CATEGORY_LABELS"
            :key="key"
            type="button"
            class="cat-btn"
            :class="{ active: activeCategory === key }"
            @click="activeCategory = key"
          >
            {{ label }}
          </button>
        </div>
        <div class="preset-cards">
          <button
            v-for="item in filteredPresets"
            :key="item.id"
            type="button"
            class="preset-chip"
            :class="{ active: expression === item.linear }"
            @click="choosePreset(item)"
          >
            <strong>{{ item.name }}</strong>
            <code>{{ item.preview }}</code>
          </button>
        </div>
      </div>

      <div class="keypad-row">
        <div class="keypad-group">
          <span>结构</span>
          <button
            v-for="tpl in STRUCTURES"
            :key="tpl.label"
            type="button"
            :title="tpl.title"
            @click="insertSnippet(tpl.code)"
          >
            {{ tpl.label }}
          </button>
        </div>
        <div class="keypad-group">
          <span>符号</span>
          <button v-for="sym in MATH_SYMBOLS" :key="sym" type="button" @click="insertSnippet(sym)">
            {{ sym }}
          </button>
        </div>
      </div>

      <div class="editor-area">
        <label class="expr-label">
          <span>公式表达式（支持分数 <code>(a)/(b)</code>、根号 <code>√(x)</code>、上下标 <code>x^2 / x_i</code>、求和积分 <code>∑_{i=1}^{n}</code>、矩阵 <code>[a,b;c,d]</code>）</span>
          <textarea
            ref="exprBox"
            v-model="expression"
            rows="3"
            placeholder="例如：x = (-b ± √(b^2 - 4ac)) / (2a)"
          />
        </label>

        <div class="preview-box">
          <span class="preview-tag">公式预览</span>
          <div class="preview-math">{{ prettyPreview }}</div>
        </div>

        <label class="mode-toggle">
          <input v-model="asOmml" type="checkbox" />
          <span>插入为 Word 原生专业公式对象（在正文中单击可继续编辑；不勾选则以普通可编辑线性文字插入）</span>
        </label>
      </div>
    </div>

    <template #footer>
      <el-button @click="emit('close')">取消</el-button>
      <el-button type="primary" :disabled="!expression.trim()" @click="submit">插入公式</el-button>
    </template>
  </el-dialog>
</template>

<script setup lang="ts">
import { ElButton, ElDialog } from 'element-plus';
import { computed, nextTick, ref } from 'vue';
import {
  FORMULA_CATEGORY_LABELS,
  FORMULA_PRESETS,
  buildOmmlFromLinear,
  type FormulaPreset
} from './wordFormula';

const emit = defineEmits<{
  close: [];
  insert: [payload: { linear: string; oMathXml?: string }];
}>();

const activeCategory = ref<FormulaPreset['category']>('algebra');
const expression = ref('x = (-b ± √(b^2 - 4ac)) / (2a)');
const asOmml = ref(true);
const exprBox = ref<HTMLTextAreaElement>();

const filteredPresets = computed(() =>
  FORMULA_PRESETS.filter(item => item.category === activeCategory.value)
);

const STRUCTURES = [
  { label: 'a/b', title: '分式', code: '(a)/(b)' },
  { label: '√x', title: '平方根', code: '√(x)' },
  { label: 'xⁿ', title: '上标', code: 'x^{2}' },
  { label: 'xₙ', title: '下标', code: 'x_{i}' },
  { label: '∑', title: '求和', code: '∑_{i=1}^{n} x_i' },
  { label: '∫', title: '定积分', code: '∫_{a}^{b} f(x) dx' },
  { label: '[矩阵]', title: '2×2 矩阵', code: '[a, b; c, d]' }
];

const MATH_SYMBOLS = Array.from('±×÷≠≈≤≥∞πθλμσΔΣΩαβγ∂∇∈∉∪∩→⇒⇔°');

const prettyPreview = computed(() => {
  const s = expression.value.trim();
  if (!s) return '请输入公式表达式';
  const matched = FORMULA_PRESETS.find(item => item.linear === s);
  if (matched) return matched.preview;
  return s
    .replace(/\^2\b/g, '²')
    .replace(/\^3\b/g, '³')
    .replace(/\^n\b/g, 'ⁿ')
    .replace(/\^\{([^}]+)\}/g, '^($1)')
    .replace(/_\{([^}]+)\}/g, '_($1)');
});

function choosePreset(item: FormulaPreset) {
  expression.value = item.linear;
}

function insertSnippet(snippet: string) {
  const el = exprBox.value;
  if (!el) {
    expression.value += snippet;
    return;
  }
  const start = el.selectionStart ?? expression.value.length;
  const end = el.selectionEnd ?? expression.value.length;
  expression.value = expression.value.slice(0, start) + snippet + expression.value.slice(end);
  void nextTick(() => {
    el.focus();
    const pos = start + snippet.length;
    el.setSelectionRange(pos, pos);
  });
}

function submit() {
  const linear = expression.value.trim();
  if (!linear) return;
  emit('insert', {
    linear,
    oMathXml: asOmml.value ? buildOmmlFromLinear(linear) : undefined
  });
}
</script>

<style scoped>
.formula-shell {
  display: grid;
  gap: 14px;
}

.cat-tabs {
  display: flex;
  gap: 6px;
  flex-wrap: wrap;
  margin-bottom: 8px;
}

.cat-btn {
  padding: 5px 12px;
  border-radius: 6px;
  border: 1px solid #e2e8f0;
  background: #f8fafc;
  color: #475569;
  font-size: 12.5px;
  cursor: pointer;
}

.cat-btn.active {
  background: #eff6ff;
  border-color: #2064e3;
  color: #154ec1;
  font-weight: 600;
}

.preset-cards {
  display: grid;
  grid-template-columns: repeat(auto-fill, minmax(195px, 1fr));
  gap: 8px;
}

.preset-chip {
  text-align: left;
  padding: 8px 10px;
  border: 1px solid #e2e8f0;
  border-radius: 7px;
  background: #fff;
  cursor: pointer;
  display: grid;
  gap: 4px;
}

.preset-chip:hover,
.preset-chip.active {
  border-color: #2064e3;
  background: #f3f7ff;
}

.preset-chip strong {
  font-size: 12.5px;
  color: #1e293b;
}

.preset-chip code {
  font-family: 'Cambria Math', ui-serif, serif;
  font-size: 13px;
  color: #2563eb;
  white-space: nowrap;
  overflow: hidden;
  text-overflow: ellipsis;
}

.keypad-row {
  display: grid;
  gap: 8px;
  padding: 10px;
  border-radius: 7px;
  background: #f8fafc;
  border: 1px solid #e2e8f0;
}

.keypad-group {
  display: flex;
  align-items: center;
  gap: 4px;
  flex-wrap: wrap;
}

.keypad-group span {
  font-size: 12px;
  font-weight: 600;
  color: #64748b;
  margin-right: 4px;
}

.keypad-group button {
  min-width: 28px;
  height: 26px;
  padding: 0 7px;
  border: 1px solid #cbd5e1;
  border-radius: 4px;
  background: #fff;
  font-size: 13px;
  cursor: pointer;
}

.keypad-group button:hover {
  border-color: #2064e3;
  color: #154ec1;
  background: #eff6ff;
}

.editor-area {
  display: grid;
  gap: 10px;
}

.expr-label {
  display: grid;
  gap: 6px;
  font-size: 12px;
  color: #475569;
}

.expr-label textarea {
  width: 100%;
  box-sizing: border-box;
  border: 1px solid #cbd5e1;
  border-radius: 6px;
  padding: 8px 10px;
  font: 14px/1.5 ui-monospace, Menlo, monospace;
}

.preview-box {
  padding: 12px 14px;
  border-radius: 7px;
  border: 1px dashed #cbd5e1;
  background: #fcfdff;
  display: grid;
  gap: 4px;
}

.preview-tag {
  font-size: 11px;
  color: #64748b;
}

.preview-math {
  font-family: 'Cambria Math', 'Times New Roman', serif;
  font-size: 19px;
  color: #0f172a;
  overflow-wrap: anywhere;
}

.mode-toggle {
  display: flex;
  align-items: center;
  gap: 6px;
  font-size: 12.5px;
  color: #334155;
  cursor: pointer;
}
</style>
