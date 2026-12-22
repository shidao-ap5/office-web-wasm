<template>
  <div v-if="overflow" class="ribbon-scroll" :style="{ top: offset + 'px' }" @mousedown.prevent>
    <button title="向左滚动工具栏" :disabled="left" @click="move(-1)">
      <img :src="workbookIcon('prev')" width="16" height="16" alt="" />
    </button>
    <button title="向右滚动工具栏" :disabled="right" @click="move(1)">
      <img :src="workbookIcon('next')" width="16" height="16" alt="" />
    </button>
  </div>
</template>
<script setup lang="ts">
import { ref, watch } from 'vue';
import { workbookIcon } from './workbookIcon';
const props = defineProps<{ panel?: HTMLElement; host?: HTMLElement; tab: string }>();
const overflow = ref(false),
  left = ref(true),
  right = ref(false),
  offset = ref(7);
function move(direction: number) {
  const el = props.panel;
  if (el) el.scrollBy({ left: direction * Math.max(100, el.clientWidth - 110), behavior: 'smooth' });
}
watch(
  () => [props.panel, props.host, props.tab],
  (_, __, cleanup) => {
    const el = props.panel,
      host = props.host;
    overflow.value = false;
    if (!el || !host) return;
    let frame = 0;
    function measure() {
      if (!el || !host) return;
      const box = el.getBoundingClientRect();
      offset.value = box.top - host.getBoundingClientRect().top + (box.height - 30) / 2;
      const max = el.scrollWidth - el.clientWidth;
      overflow.value = box.width > 0 && max > 1;
      left.value = el.scrollLeft < 1;
      right.value = el.scrollLeft >= max - 1;
    }
    const queue = () => {
      cancelAnimationFrame(frame);
      frame = requestAnimationFrame(measure);
    };
    const resize = new ResizeObserver(queue);
    resize.observe(el);
    for (const child of el.children) resize.observe(child);
    const mutation = new MutationObserver(queue);
    mutation.observe(el, {
      childList: true,
      subtree: true,
      attributes: true,
      attributeFilter: ['hidden', 'class', 'data-collapsed', 'data-xve-hidden']
    });
    el.addEventListener('scroll', queue);
    el.scrollLeft = 0;
    queue();
    cleanup(() => {
      resize.disconnect();
      mutation.disconnect();
      el.removeEventListener('scroll', queue);
      cancelAnimationFrame(frame);
    });
  },
  { immediate: true, flush: 'post' }
);
</script>
<style scoped>
.ribbon-scroll {
  position: absolute;
  left: 10px;
  right: 43px;
  display: flex;
  justify-content: space-between;
  pointer-events: none;
  z-index: 25;
}
.ribbon-scroll button {
  pointer-events: auto;
  display: grid;
  place-items: center;
  width: 26px;
  height: 30px;
  padding: 0;
  border: none;
  border-radius: 5px;
  background: white;
  color: #50545a;
  cursor: pointer;
  box-shadow: none;
}
.ribbon-scroll button:hover:enabled {
  background: #eee;
}
.ribbon-scroll button:disabled {
  color: #d4d6da;
  cursor: default;
}
.ribbon-scroll button:disabled img {
  opacity: 0.3;
}
</style>
