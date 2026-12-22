<script setup lang="ts">
import { ChevronLeft, ChevronRight, ZoomIn, ZoomOut } from 'lucide-vue-next';

const props = withDefaults(defineProps<{
  page: number;
  pages: number;
  zoom: number;
  min?: number;
  max?: number;
  step?: number;
  slides?: boolean;
}>(), { min: 25, max: 300, step: 10 });
const emit = defineEmits<{ page: [value: number]; zoom: [value: number]; fit: [] }>();

function zoomTo(value: number) {
  emit('zoom', Math.max(props.min, Math.min(props.max, value)));
}
function commit(event: Event, cancel = false) {
  const field = event.target as HTMLInputElement;
  const raw = field.value.trim();
  const next = !cancel && /^[1-9]\d*$/.test(raw) ? Math.min(props.pages, Number(raw)) : props.page;
  field.value = String(props.page);
  if (next !== props.page) emit('page', next);
}
</script>

<template>
  <div role="group" aria-label="预览工具" class="controls">
    <template v-if="pages > 0">
      <button type="button" :disabled="page <= 1" aria-label="上一页" @click="emit('page', page-1)"><ChevronLeft/></button>
      <label v-if="page > 0">
        <input inputmode="numeric" :value="page" :aria-label="slides ? '跳到幻灯片' : '跳到页码'"
          @focus="($event.target as HTMLInputElement).select()" @keydown.enter.prevent="($event.target as HTMLInputElement).blur()"
          @keydown.esc.stop.prevent="commit($event, true); ($event.target as HTMLInputElement).blur()" @blur="commit($event)"/>
        <span aria-live="polite"> / {{ pages }}</span>
      </label>
      <span v-else>共 {{ pages }} 页</span>
      <button type="button" :disabled="page < 1 || page >= pages" aria-label="下一页" @click="emit('page', page+1)"><ChevronRight/></button>
      <i aria-hidden="true"/>
    </template>
    <button type="button" :disabled="zoom<=min" aria-label="缩小" @click="zoomTo(zoom-step)"><ZoomOut/></button>
    <button type="button" title="恢复 100%" @click="zoomTo(100)">{{ zoom }}%</button>
    <button type="button" :disabled="zoom>=max" aria-label="放大" @click="zoomTo(zoom+step)"><ZoomIn/></button>
    <button type="button" @click="emit('fit')">适应宽度</button>
  </div>
</template>

<style scoped>
.controls{display:flex;align-items:center;justify-content:safe center;min-height:42px;flex:none;overflow-x:auto;white-space:nowrap;background:white;color:#4b5563;border-bottom:1px solid #e2e5eb;font:12px system-ui,sans-serif;font-variant-numeric:tabular-nums;scrollbar-width:thin}
button,input{font:inherit;color:inherit;background:white;border:0;border-radius:5px}
button{display:inline-grid;place-items:center;height:30px;padding:0 7px;cursor:pointer}
button:enabled:hover{background:#edf2f9}
button:disabled{opacity:.4;cursor:default}
input{width:38px;height:23px;text-align:center;padding:0;border:1px solid #dce0e6}
button:focus-visible,input:focus{outline:2px solid var(--ow-accent,#255bc6);outline-offset:-2px}
svg{width:15px;height:15px}
i{height:16px;width:1px;background:#dde1e8;margin:0 8px}
</style>
