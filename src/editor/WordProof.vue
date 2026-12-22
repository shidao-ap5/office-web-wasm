<template>
  <aside>
    <header><strong>校对 · {{issues.length}}</strong><button @click="emit('close')">关闭</button></header>
    <p>本地检查常见错别字、英文拼写、重复标点和多余空格</p>
    <article v-for="issue in issues" :key="issue.blockId+'-'+issue.start">
      <button @click="engine.selectMatch(issue)">{{issue.context}}</button>
      <div>{{issue.reason}} <button @click="replace(issue)">改为「{{issue.fix}}」</button></div>
    </article>
    <p v-if="!issues.length">未发现上述问题</p>
  </aside>
</template>
<script setup lang="ts">
import type {Editor} from '@docx-editor.dev/core';
import {computed,onBeforeUnmount,watch} from 'vue';
import {ElMessage} from 'element-plus';
const props=defineProps<{engine:Editor;revision:number;block?:string}>();
const emit=defineEmits<{close:[]}>();
const corrections:Record<string,string>={登陆账号:'登录账号',帐号:'账号',截止目前:'截至目前',再接再励:'再接再厉',一如继往:'一如既往',迫不急待:'迫不及待',即然:'既然',做为:'作为',definately:'definitely',recieve:'receive',teh:'the',adress:'address',seperate:'separate',occured:'occurred',enviroment:'environment'};
type Issue={blockId:string;start:number;length:number;expectedText:string;context:string;reason:string;fix:string};
const issues=computed(()=>{
 const results:Issue[]=[];
 if(props.revision<0)return results;
 for(const p of props.engine.getParagraphs()){
   if((props.block&&props.block!==p.blockId)||p.text!==p.acceptedText)continue;
   for(const match of p.text.matchAll(/([，。；：、])\1+|(?<=\S) {2,}(?=\S)|[a-zA-Z]+|登陆账号|帐号|截止目前|再接再励|一如继往|迫不急待|即然|做为/g)){
     const word=match[0],start=match.index!;
     const fix=match[1]||(word.startsWith(' ')?' ':Object.hasOwn(corrections,word)?corrections[word]:null);
     if(!fix)continue;
     results.push({blockId:p.blockId,start,length:word.length,expectedText:word,fix,context:p.text.slice(Math.max(0,start-8),start+word.length+8),reason:match[1]?'重复标点':word.startsWith(' ')?'多余空格':'疑似拼写错误'});
   }
 }
 return results;
});
watch(issues,v=>props.engine.setHighlights('qy-proof',v,{color:'#ffd97975'}),{immediate:true});
onBeforeUnmount(()=>props.engine.clearHighlights('qy-proof'));
function replace(issue:Issue){
 if(!props.engine.exec({type:'replaceMatch',match:issue,text:issue.fix}).ok)ElMessage.warning('无法替换，请确认原文和文档权限');
}
</script>
<style scoped>
aside{flex:none;border-left:1px solid #ddd;background:#fff;padding:15px;width:280px;box-sizing:border-box;overflow:auto}
header,article div{display:flex;justify-content:space-between;align-items:center}
button{border:0;background:none;color:#1461dc;cursor:pointer;padding:5px 0;text-align:left}
article{padding:8px 0;border-top:1px solid #eee}
p{color:#73767e}
</style>
