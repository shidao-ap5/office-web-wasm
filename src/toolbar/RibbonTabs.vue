<script setup lang="ts">
import { Rows2 } from 'lucide-vue-next';

defineProps<{
  tabs: readonly { id: string; label: string; disabled?: boolean }[];
  active: string;
  label: string;
  expanded?: boolean;
  kind: 'docx' | 'xlsx' | 'pptx';
}>();
const emit = defineEmits<{ select: [id: string]; density: [] }>();
</script>

<template>
  <nav :aria-label="label" :class="kind">
    <button v-for="item in tabs" :key="item.id" type="button" :disabled="item.disabled"
      :aria-pressed="active === item.id" :data-deck-tab="kind === 'pptx' ? item.id : undefined"
      @mousedown.prevent @click="emit('select', item.id)">{{ item.label }}</button>
    <button v-if="kind==='pptx' && active!=='efficiency'" type="button" class="density" :aria-pressed="expanded"
      :title="expanded ? '单行工具栏' : '多行工具栏'" @mousedown.prevent @click="emit('density')"><Rows2 :size="16"/></button>
    <slot />
  </nav>
</template>

<style scoped>
nav{display:flex;align-items:center;overflow:auto;justify-content:safe center;background:white;flex:none;scrollbar-width:thin;--color:#245cca}
.xlsx{--color:#008354}.pptx{--color:#c3510a}
button{position:relative;display:inline-grid;place-items:center;white-space:nowrap;padding:0 10px;height:34px;border:0;background:none;border-radius:5px;color:#242933;font:500 13px system-ui,sans-serif;cursor:pointer}
button:hover{background:#f2f4f6}
button:disabled{opacity:.45;cursor:default}
button[aria-pressed=true]{color:var(--ow-accent,var(--color));font-weight:600}
button[aria-pressed=true]::after{content:'';position:absolute;inset:auto 10px 2px;height:2px;background:currentColor;border-radius:2px}
.docx{justify-content:flex-start;padding:4px 10px;border-bottom:1px solid #e2e7ef;gap:8px}
.docx button[aria-pressed=true]{background:#edf3ff}
.docx button::after{display:none}
.density{min-width:30px;padding:0;color:#68717e}
</style>
