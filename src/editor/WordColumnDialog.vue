<template>
  <el-dialog
    :model-value="true"
    append-to-body
    :z-index="3350"
    class="word-entry"
    title="分栏设置"
    width="min(460px, 94vw)"
    @close="emit('close')"
  >
    <div class="col-dialog">
      <div class="presets">
        <button
          v-for="n in [1, 2, 3, 4]"
          :key="n"
          type="button"
          class="col-card"
          :class="{ active: count === n }"
          @click="count = n"
        >
          <span class="col-thumb">
            <i v-for="i in n" :key="i" />
          </span>
          <span>{{ ['一栏', '两栏', '三栏', '四栏'][n - 1] }}</span>
        </button>
      </div>

      <div class="fields">
        <label>
          <span>栏数</span>
          <input v-model.number="count" type="number" min="1" max="4" />
        </label>
        <label>
          <span>栏间距（厘米）</span>
          <input v-model.number="spaceCm" type="number" min="0" max="6" step="0.1" :disabled="count <= 1" />
        </label>
        <label class="sep-check">
          <input v-model="separator" type="checkbox" :disabled="count <= 1" />
          <span>在栏间显示分隔线</span>
        </label>
      </div>
    </div>

    <template #footer>
      <el-button @click="emit('close')">取消</el-button>
      <el-button type="primary" @click="apply">应用分栏</el-button>
    </template>
  </el-dialog>
</template>

<script setup lang="ts">
import { ElButton, ElDialog } from 'element-plus';
import { ref } from 'vue';
import type { ColumnConfig } from './wordLayout';

const props = defineProps<{
  initial: ColumnConfig;
}>();

const emit = defineEmits<{
  close: [];
  apply: [config: ColumnConfig];
}>();

const count = ref(Math.max(1, Math.min(4, props.initial.count || 1)));
const spaceCm = ref(Number(((props.initial.spaceTwips ?? 720) * 2.54 / 1440).toFixed(2)));
const separator = ref(Boolean(props.initial.separator));

function apply() {
  const safeCount = Math.max(1, Math.min(4, Math.round(Number(count.value) || 1)));
  const twips = Math.max(0, Math.round((Number(spaceCm.value) || 0) * 1440 / 2.54));
  emit('apply', {
    count: safeCount,
    spaceTwips: twips,
    separator: safeCount > 1 ? separator.value : false
  });
}
</script>

<style scoped>
.col-dialog {
  display: grid;
  gap: 16px;
}

.presets {
  display: grid;
  grid-template-columns: repeat(4, 1fr);
  gap: 10px;
}

.col-card {
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 6px;
  padding: 10px 6px;
  border: 1px solid #dcdfe6;
  border-radius: 7px;
  background: #fff;
  cursor: pointer;
  font-size: 12.5px;
}

.col-card.active,
.col-card:hover {
  border-color: #2064e3;
  background: #eff5ff;
  color: #154ec1;
}

.col-thumb {
  width: 34px;
  height: 44px;
  padding: 4px;
  border: 1px solid #cbd5e1;
  background: #fff;
  display: flex;
  gap: 3px;
}

.col-thumb i {
  flex: 1;
  background: repeating-linear-gradient(#7895b8 0 1px, transparent 1px 4px);
}

.fields {
  display: grid;
  gap: 10px;
}

.fields label {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 10px;
  font-size: 13px;
}

.fields input[type='number'] {
  width: 120px;
  height: 30px;
  border: 1px solid #d1d5db;
  border-radius: 5px;
  padding: 0 8px;
}

.fields label.sep-check {
  justify-content: flex-start;
  cursor: pointer;
}
</style>
