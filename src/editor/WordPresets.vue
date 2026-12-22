<template>
  <div class="gallery" :class="kind">
    <strong>{{ heading[kind] }}</strong>
    <div class="cards">
      <button v-for="(item, i) in items" :key="item" type="button" role="menuitem"
        :aria-pressed="current ? current === item : undefined" @click="emit('select', item)">
        <span v-if="kind === 'margin'" class="sheet" :style="{padding: padding(item)}"><span /></span>
        <span v-else-if="kind === 'number'" class="sheet numbered" :style="{alignItems: i < 3 ? 'start' : 'end', justifyItems: align[i % 3]}">1</span>
        <span v-else class="sheet stamp"><span :class="{ tilted: watermarkPreset(item).layout === 'diagonal' }">{{ item }}</span></span>
        {{ item }}
        <small v-if="kind === 'margin'">{{ dimensions(item) }}</small>
      </button>
    </div>
    <button v-for="action in actions" :key="action" type="button" role="menuitem" class="action" @click="emit('select', action)">
      <Trash2 v-if="action.startsWith('移除')" /><Settings2 v-else />{{ action }}
    </button>
  </div>
</template>
<script setup lang="ts">
import { Settings2, Trash2 } from 'lucide-vue-next';
import { watermarkPreset } from './wordPresets';

const props = defineProps<{
  kind: 'margin' | 'number' | 'watermark';
  items: string[];
  actions: string[];
  current?: string;
  margins?: Record<string, number[]>;
}>();
const emit = defineEmits<{ select: [string] }>();
const heading = { margin: '预设页边距', number: '页码位置', watermark: '预设水印' };
const align = ['start', 'center', 'end'];
function padding(item: string) {
  const [top, bottom, left, right] = props.margins![item];
  return [top, right, bottom, left].map(v => v / 220 + 'px').join(' ');
}
function dimensions(item: string) {
  const [t, b, l, r] = props.margins![item].map(v => (Math.round(v * 254 / 1440) / 100).toFixed(2));
  return t === b && l === r ? '上下 ' + t + ' cm\n左右 ' + l + ' cm' : '上 ' + t + ' 下 ' + b + '\n左 ' + l + ' 右 ' + r;
}
</script>
<style scoped>
.gallery {width:min(285px, calc(100vw - 42px));font:14px/1.5 system-ui;color:#242629}
.gallery.margin {width:min(540px, calc(100vw - 42px))}
strong {display:block;padding:5px 6px 10px}
.cards {display:grid;grid-template-columns:repeat(3,1fr);gap:6px;margin-bottom:10px}
.margin .cards {grid-template-columns:repeat(auto-fit,minmax(100px,1fr))}
.gallery button {display:flex;align-items:center;background:transparent;border:none;cursor:pointer;color:inherit;font:inherit;border-radius:7px;gap:7px}
.cards button {flex-direction:column;padding:10px 0}
.gallery button:hover {background:#f2f4f7}
.gallery button[aria-pressed=true] {background:#edf4ff;color:#175ad4}
.sheet {display:grid;width:48px;height:64px;background:white;box-sizing:border-box;border:1px solid #d6dae1;border-radius:4px}
.sheet span {background:#e1e5eb;border-radius:1px}
.numbered {padding:3px 5px;font:11px/1.2 system-ui;background:repeating-linear-gradient(#ced3db 0 2px,transparent 2px 6px) center/32px 32px no-repeat white}
.stamp {place-items:center;width:60px;height:78px}
.stamp span {background:none;color:#9097a2;white-space:nowrap}
.tilted {transform:rotate(-45deg)}
small {white-space:pre;font-size:11px;color:#606974;line-height:1.8}
.gallery .action {width:100%;padding:8px}
.action svg {width:16px;height:16px}
.cards + .action {border-top:1px solid #eceef1;border-radius:0}
</style>
