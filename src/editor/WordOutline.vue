<template>
  <aside class="outline" aria-label="文档大纲">
    <header><strong>大纲</strong><button title="关闭大纲" @click="emit('close')"><X/></button></header>
    <label><Search/><input v-model.trim="query" placeholder="搜索标题" type="search" @keydown.enter="goFirst"/></label>
    <div class="options">
      <select v-model.number="depth" aria-label="显示层级">
        <option :value="9">全部级别</option>
        <option v-for="i in 8" :key="i" :value="i">显示到 {{i}} 级</option>
      </select>
      <button @click="toggleAll">{{folded.size?'全部展开':'全部折叠'}}</button>
    </div>
    <nav>
      <div v-for="node in visible" :key="node.blockId" :class="{active:node.blockId===current}"
        :style="{paddingLeft:Math.max(0,node.level-base)*13+'px'}">
        <button v-if="node.children && !query" :aria-expanded="!folded.has(node.blockId)" @click="toggle(node.blockId)">
          <ChevronRight v-if="folded.has(node.blockId)"/><ChevronDown v-else/>
        </button>
        <span v-else/>
        <button class="title" :title="node.text" @click="go(node.blockId)">{{node.text || '空标题'}}</button>
      </div>
      <p v-if="!visible.length">{{query?'没有匹配的标题':'选中正文中的段落，在「开始」里设置标题样式，就能在这里跳转。'}}</p>
    </nav>
  </aside>
</template>
<script setup lang="ts">
import {computed,ref,watch} from 'vue';
import type {Editor} from '@docx-editor.dev/core';
import {ChevronDown,ChevronRight,Search,X} from 'lucide-vue-next';
const props=defineProps<{engine:Editor;revision:number;paragraph:number}>();
const emit=defineEmits<{close:[]}>();
const depth=ref(9);
const folded=ref(new Set<string>());
const query=ref('');
const nodes=computed(()=>{
  // Outline and paragraph order change together on every document revision.
  if(props.revision<0)return [];
  const list=props.engine.getOutline();
  const order=new Map(props.engine.getParagraphs().map((p,i)=>[p.blockId,i+1]));
  return list.map((h,i)=>({...h,children:(list[i+1]?.level??-1)>h.level,order:order.get(h.blockId)??Infinity}));
});
const base=computed(()=>nodes.value.some(n=>n.level===0)?0:1);
const current=computed(()=>nodes.value.findLast(h=>h.order<=props.paragraph)?.blockId);
const visible=computed(()=>{
  let hiddenLevel=Infinity;
  return nodes.value.filter(n=>{
    if(query.value)return n.text.toLowerCase().includes(query.value.toLowerCase());
    if(n.level>hiddenLevel || n.level-base.value>=depth.value)return false;
    hiddenLevel=folded.value.has(n.blockId)?n.level:Infinity;
    return true;
  });
});
function toggle(id:string){if(!folded.value.delete(id))folded.value.add(id)}
function toggleAll(){
  folded.value=folded.value.size?new Set():new Set(nodes.value.filter(n=>n.children).map(n=>n.blockId));
}
function go(blockId:string){
  const point={blockId,offset:0};
  props.engine.exec({type:'setSelection',range:{anchor:point,head:point}});
  props.engine.scrollToBlock(blockId,{block:'start'});
}
function goFirst(){if(visible.value[0])go(visible.value[0].blockId)}
watch(query,()=>folded.value.clear());
</script>
<style scoped>
.outline{display:flex;flex-direction:column;background:#fff;border-right:1px solid #ddd;width:246px;flex:none;padding:12px;box-sizing:border-box}
header,.options,label,nav div,button{display:flex;align-items:center}
header,.options{justify-content:space-between}
header{font-size:15px;padding:0 2px}
button,select,input{font:inherit;background:none;border:0;color:inherit;min-width:0}
button,select{cursor:pointer}
button{padding:3px;justify-content:center;border-radius:4px}
button:hover,nav div:hover{background:#f3f5f8}
label{padding:6px 9px;border-radius:5px;background:#f3f4f6;gap:6px;margin:14px 0}
label input{flex:1;outline:0}
label:focus-within{box-shadow:0 0 0 1px #2363de}
.options{font-size:12px;color:#646464;margin-bottom:9px}
nav{overflow:auto;flex:1}
nav div{border-radius:5px;height:32px}
nav .title{overflow:hidden;text-overflow:ellipsis;white-space:nowrap;display:block;flex:1;text-align:left}
nav .active,nav .active .title{background:#e9f1ff;color:#165ed8}
svg{width:15px;height:15px}
span{width:21px}
p{color:#888;line-height:1.8;padding:8px}
</style>
