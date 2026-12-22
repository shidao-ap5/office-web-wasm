<template>
  <el-dialog :model-value="true" :title="title" class="word-entry" append-to-body width="min(540px,94vw)" @close="emit('close')">
    <canvas ref="pad" width="960" height="420" @pointerdown="start" @pointermove="move" @pointerup="end" @pointercancel="end"/>
    <template #footer>
      <input v-model="color" type="color" aria-label="笔迹颜色"/>
      <input v-model.number="width" type="range" min="2" max="14" aria-label="笔迹宽度"/>
      <el-button @click="reset">清空</el-button>
      <el-button type="primary" :disabled="!drawn" @click="insert">插入图片</el-button>
    </template>
  </el-dialog>
</template>
<script setup lang="ts">
import { ElButton, ElDialog } from 'element-plus';
import {ref} from 'vue';
const props=defineProps<{title:string}>();
const emit=defineEmits<{close:[];insert:[File]}>();
const pad=ref<HTMLCanvasElement>();
const color=ref('#182232'),width=ref(4),drawn=ref(false);
let pointer:number|undefined;
function point(e:PointerEvent){
 const c=pad.value!,rect=c.getBoundingClientRect();
 return [(e.clientX-rect.left)*c.width/rect.width,(e.clientY-rect.top)*c.height/rect.height] as const;
}
function start(e:PointerEvent){
 const canvas=pad.value!,c=canvas.getContext('2d')!;
 pointer=e.pointerId;canvas.setPointerCapture(pointer);
 c.lineWidth=width.value;c.lineCap='round';c.lineJoin='round';c.strokeStyle=color.value;
 c.beginPath();c.moveTo(...point(e));
}
function move(e:PointerEvent){
 if(e.pointerId!==pointer)return;
 const c=pad.value!.getContext('2d')!;
 c.lineTo(...point(e));c.stroke();drawn.value=true;
}
function end(){pointer=undefined}
function reset(){pad.value?.getContext('2d')?.clearRect(0,0,960,420);drawn.value=false}
function insert(){
 pad.value?.toBlob(blob=>{if(blob)emit('insert',new File([blob],props.title+'.png',{type:'image/png'}))});
}
</script>
<style scoped>
canvas{display:block;width:100%;height:auto;border:1px dashed #b6c0cd;cursor:crosshair;touch-action:none}
input{vertical-align:middle;margin-right:14px}
</style>
