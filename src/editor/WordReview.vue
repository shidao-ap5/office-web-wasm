<template>
  <aside class="comments" aria-label="评论和修订">
    <header><strong>{{revisions?'修订':'评论'}} · {{filtered.length}}</strong>
      <select v-if="!revisions" v-model="filter" aria-label="筛选评论">
        <option>全部</option><option>未解决</option><option>已解决</option>
      </select>
      <button v-if="!revisions&&canEdit" title="新建评论" @mousedown.prevent @click="compose()"><MessageSquarePlus/></button>
      <select v-if="revisions" v-model="revisionFilter" aria-label="筛选修订"><option>显示全部修订</option><option>仅查看插入</option><option>仅查看删除</option></select>
      <button v-if="revisions&&canEdit" title="提出文字修改" @mousedown.prevent @click="suggest">提出修改</button>
      <button title="关闭侧栏" @click="emit('close')"><X/></button>
    </header>
    <div v-if="!revisions" class="comment-people">
      <span>评论人</span>
      <select v-model="participant" aria-label="按评论人筛选">
        <option value="">所有人</option>
        <option value="self">仅与我相关</option>
        <optgroup v-if="participants.length" label="指定人相关">
          <option v-for="authorName in participants" :key="authorName" :value="'by:' + authorName">{{ authorName }}</option>
        </optgroup>
      </select>
      <button type="button" :disabled="!participant && filter === '全部'" @click="resetFilters">重置</button>
    </div>
    <div ref="list" class="threads" :aria-busy="busy">
      <small>{{tracking?'已开启修订跟踪，请选中文字并点击「提出修改」记录增删改修订，可在下方接受或拒绝。':revisions?'选中文字后可提出修改，也可以在「审阅」中开启修订跟踪。':'评论随文档保存为新版本，项目成员载入新版后可见。'}}</small>
      <form v-if="draft" @submit.prevent="submit">
        <strong>{{draft.kind==='new'?'新建评论':draft.kind==='edit'?'编辑评论':'回复 '+draft.author}}</strong>
        <blockquote v-if="draft.context">{{draft.context}}</blockquote>
        <div class="emoji"><button v-for="icon in ['👍','❤️','👏','😊','✅','❓']" :key="icon" type="button" @click="body+=icon">{{icon}}</button></div>
        <textarea ref="box" v-model="body" rows="3" placeholder="输入内容，Ctrl / ⌘ + Enter 提交" @keydown.ctrl.enter.prevent="submit" @keydown.meta.enter.prevent="submit" @keydown.esc.stop="cancel"/>
        <div class="actions"><button type="button" @click="cancel">取消</button><button class="primary" :disabled="busy||!body.trim()">确定</button></div>
      </form>
      <article v-for="item in filtered" :key="item.key" :data-key="item.key" :class="{selected:item.key===active}">
        <div class="person"><b :style="{background:memberColor(item.author)}">{{item.author.slice(0,1)||'匿'}}</b>
          <strong>{{item.author||'匿名'}}</strong>
          <button v-if="item.activatable" title="定位原文" @click="locate(item.key)"><LocateFixed/>{{item.paragraph < 0 ? '原文' : '第 ' + (item.paragraph + 1) + ' 段'}}</button>
        </div>
        <time v-if="item.date">{{dateText(item.date)}}</time>
        <div v-if="item.kind==='comment' && item.resolved" class="done"><Check/>已解决</div>
        <blockquote v-if="item.quote" @click="locate(item.key)">{{item.quote.slice(0,100)}}</blockquote>
        <del v-if="item.kind==='revision' && item.replacedText">{{ item.replacedText }}</del>
        <p @click="item.activatable && locate(item.key)">{{item.text || (item.kind==='revision'?'格式或结构修订':'')}}</p>
        <div v-for="r in replies(item)" :key="r.key" class="reply">
          <strong>{{r.author}}</strong><time v-if="r.date">{{dateText(r.date)}}</time><p>{{r.text}}</p>
          <div v-if="r.author===author&&canEdit" class="actions">
            <button v-if="!r.rich" @click="write('edit',r)">编辑</button><button @click="remove(r)">删除</button>
          </div>
        </div>
        <div v-if="canEdit" class="actions">
          <template v-if="item.kind==='comment'">
            <button v-if="item.author===author&&!item.rich" @click="write('edit',item)">编辑</button>
            <button v-if="item.author===author" @click="remove(item)">删除</button>
            <button @click="commit({type:item.resolved?'reopen':'resolve',key:item.key})">{{item.resolved?'重新打开':'解决'}}</button>
          </template>
          <template v-else-if="!item.readOnly">
            <button @click="commit({type:'accept',key:item.key})">接受</button>
            <button @click="commit({type:'reject',key:item.key})">拒绝</button>
          </template>
          <button v-if="item.kind==='comment'&&!item.resolved" @click="write('reply',item)">回复</button>
        </div>
      </article>
      <div v-if="!draft && !filtered.length" class="empty">
        <MessageSquareText/><p>{{revisions?'暂无待处理的修订':'暂无符合条件的评论'}}</p>
        <button v-if="!revisions&&canEdit" @mousedown.prevent @click="compose()">选中正文后添加评论</button>
      </div>
    </div>
  </aside>
</template>
<script setup lang="ts">
import {computed,ref,shallowRef,nextTick,watch,onBeforeUnmount} from 'vue';
import type {Editor} from '@docx-editor.dev/core';
import {Check,LocateFixed,MessageSquarePlus,MessageSquareText,X} from 'lucide-vue-next';
import {ElMessage,ElMessageBox} from 'element-plus';
import {memberColor} from './wordMembers';
import {writeThread,threadRanges,type WordThread as Item,type ThreadAction} from './wordComments';
type Selection=ReturnType<Editor['getSelectionRange']>;
const props=defineProps<{engine:Editor;author:string;canEdit:boolean;tracking:boolean;revision:number;items:Item[];revisions:boolean}>();
const emit=defineEmits<{close:[];changed:[ArrayBuffer];draft:[boolean]}>();
const filter=ref('全部');
const revisionFilter=ref('显示全部修订');
function filterChanges(action:string){revisionFilter.value=action}
const list=ref<HTMLElement>();
const box=ref<HTMLTextAreaElement>();
const body=ref('');
const draft=shallowRef<{kind:'new'|'reply'|'edit';key:string;context:string;author:string;range?:Selection;revision:number}>();
const active=ref('');
const busy=ref(false);
const items=computed(()=>props.items);
const participant = ref('');
const participants = computed(() =>
  Array.from(new Set(items.value.filter(item => item.kind === 'comment').map(item => item.author).filter(Boolean)))
);
function resetFilters() {
  participant.value = '';
  filter.value = '全部';
}
watch(participants, names => {
  if (participant.value.startsWith('by:') && !names.includes(participant.value.slice(3))) participant.value = '';
});
watch([body,busy],()=>emit('draft',busy.value||!!body.value.trim()),{flush:'sync'});
const filtered=computed(()=>items.value.filter(i=>{
 if(props.revisions)return i.kind==='revision'&&(!!i.pair||revisionFilter.value==='显示全部修订'||(revisionFilter.value==='仅查看删除')===!!i.replacedText);
 if(i.kind!=='comment'||i.parentId)return false;
 const name = participant.value === 'self' ? props.author : participant.value.slice(3);
 if (participant.value && i.author !== name && !replies(i).some(reply => reply.author === name)) return false;
 return filter.value==='全部'||i.resolved===(filter.value==='已解决');
}));
function replies(item:Item){
 if(item.kind!=='comment')return [];
 return items.value.filter(i=>i.kind==='comment'&&i.parentId===item.id);
}
function dateText(s:string){return Number.isNaN(Date.parse(s))?'':new Date(s).toLocaleString('zh-CN',{dateStyle:'short',timeStyle:'short'})}
function focusBox(){nextTick(()=>{if(list.value)list.value.scrollTop=0;box.value?.focus()})}
async function suggest(){
 if(!props.canEdit)return ElMessage.info('请切换到可编辑状态并确认文档未受保护');
 const range=props.engine.getSelectionRange();
 if(!range||range.anchor.blockId!==range.head.blockId)return ElMessage.info('请在同一段内选择要修改的文字或放置光标');
 const revision=props.engine.getDocumentHandle().revision;
 const {anchor,head}=range;
 const text=props.engine.getParagraphText(head.blockId)?.text.slice(Math.min(anchor.offset,head.offset),Math.max(anchor.offset,head.offset))??'';
 const result=await ElMessageBox.prompt('输入替换文字。清空后确认可建议删除选中内容。','提出修改',{customClass:'word-prompt',inputValue:text,confirmButtonText:'写入修订',cancelButtonText:'取消'}).catch(()=>null);
 if(!result)return;
 if(revision!==props.engine.getDocumentHandle().revision)return ElMessage.info('正文已变化，请重新选择');
 await commit({type:'suggest',range,text:result.value??''});
}
function compose(emoji=false){
 if(!props.canEdit)return ElMessage.info('请切换到编辑模式并确认文档未受保护');
 if(draft.value)return focusBox();
 const range=props.engine.getSelectionRange();
 if(!range)return ElMessage.info('请先选中正文或放置光标');
 const {head,anchor}=range;
 const text=props.engine.getParagraphText(head.blockId)?.text??'';
 const context=head.blockId===anchor.blockId?text.slice(Math.min(head.offset,anchor.offset),Math.max(head.offset,anchor.offset)):'已选中多个段落';
 if(emoji)body.value='👍';
 draft.value={kind:'new',context:context.slice(0,120),range,key:'',author:props.author,revision:props.engine.getDocumentHandle().revision};
 focusBox();
}
function write(kind:'reply'|'edit',item:Item){
 if(draft.value&&body.value.trim())return focusBox();
 draft.value={kind,context:item.text.slice(0,100),author:item.author,key:item.key,revision:props.engine.getDocumentHandle().revision};
 body.value=kind==='edit'?item.text:'';
 focusBox();
}
function cancel(){draft.value=undefined;body.value=''}
watch(()=>props.revisions,()=>{if(!body.value.trim())cancel();active.value='';props.engine.clearHighlights('qy-comment')});
async function commit(action:ThreadAction,fromForm=false){
 if(!props.canEdit)return ElMessage.info('请切回编辑模式并确认文档未受保护');
 if(busy.value)return;
 if(!fromForm&&body.value.trim())return ElMessage.info('请先提交或取消评论草稿');
 busy.value=true;
 try{
  const result=await writeThread(props.engine,props.author,action);
  emit('changed',result);
  cancel();resetFilters();
 }catch(err){
  ElMessage.warning((err as Error).message);
 }finally{busy.value=false}
}
function submit(){
 const d=draft.value,text=body.value.trim();
 if(!d||!text||busy.value)return;
 if(d.kind==='new'){
   if(!d.range||d.revision!==props.engine.getDocumentHandle().revision)return ElMessage.warning('正文已变动，请复制评论内容后重新选择原文');
   void commit({type:'new',range:d.range,text},true);
 }else void commit({type:d.kind,key:d.key,text},true);
}
async function remove(item:Item){
 if(await ElMessageBox.confirm('确认删除这条评论及其回复？','删除评论',{customClass:'word-prompt',type:'warning'}).catch(()=>false)){
   await commit({type:'delete',key:item.key});
 }
}
function locate(key:string){
 const item=items.value.find(i=>i.key===key);
 if(!item)return;
 const rows=props.engine.getParagraphs();
 const source=item.fragments[0]?.source;
 const p=rows[item.paragraph]?.acceptedText===source?rows[item.paragraph]:undefined;
 if(!p)return ElMessage.info('原文位置已经变化，请重新打开评论');
 active.value=key;
 props.engine.scrollToBlock(p.blockId,{block:'center'});
 const ranges=threadRanges(rows,item);
 props.engine.clearHighlights('qy-comment');
 if(ranges.length)props.engine.setHighlights('qy-comment',ranges,{color:'#ffc40080'});
 else if(p.text.length)props.engine.setHighlights('qy-comment',[{blockId:p.blockId,start:0,length:p.text.length}],{color:'#ffde665a'});
}
function activate(key:string){
 resetFilters();
 active.value=key;
 nextTick(scrollActive);
}
watch(items,()=>{
 if(!items.value.some(i=>i.key===active.value)){
  active.value='';
  props.engine.clearHighlights('qy-comment');
 }
});
function scrollActive(){
 const el=Array.from(list.value?.querySelectorAll<HTMLElement>('article')??[]).find(a=>a.dataset.key===active.value);
 el?.scrollIntoView({block:'nearest'});
}
watch(active,()=>{if(!draft.value)nextTick(scrollActive)});
function step(n:number){
 const available=filtered.value.filter(i=>i.activatable);
 if(!available.length)return ElMessage.info('没有可定位的记录');
 const current=available.findIndex(i=>i.key===active.value);
 locate(available[(current<0?(n>0?0:available.length-1):(current+n+available.length)%available.length)].key);
}
function resolveCurrent(accept:boolean){
 const item=filtered.value.find(i=>i.key===active.value);
 if(item?.kind!=='revision')return ElMessage.info('请先选择一条修订');
 void commit({type:accept?'accept':'reject',key:item.key});
}
onBeforeUnmount(()=>props.engine.clearHighlights('qy-comment'));
defineExpose({compose,activate,step,resolveCurrent,suggest,filterChanges});
</script>
<style scoped>
.comment-people {
  display: flex;
  align-items: center;
  gap: 8px;
  padding: 6px 12px;
  border-bottom: 1px solid #e4e6ea;
  font-size: 12px;
  color: #505966;
}
.comment-people select {
  min-width: 0;
  flex: 1;
  padding: 3px 6px;
  border-radius: 5px;
  border: 1px solid #d9dde4;
  color: inherit;
  background: #fff;
}
.comment-people button:disabled { opacity: .45; }
.emoji{display:flex;margin:8px 0}.threads small{display:block;color:#777;margin-bottom:10px}.threads[aria-busy=true]{pointer-events:none;opacity:.7}
.comments{display:flex;flex-direction:column;flex:none;width:300px;background:#f6f7f9;border-left:1px solid #ddd}
header,.actions,.person,button,.done{display:flex;align-items:center;gap:6px}
header{background:white;border-bottom:1px solid #eee;padding:12px}
header strong,.person strong{flex:1;min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
button,select{border:none;font:inherit;color:inherit;background:none;padding:4px;cursor:pointer;border-radius:4px}
button:hover{background:#edf2fa;color:#1760d7}
button:disabled{opacity:.45}
svg{width:16px;height:16px}
.threads{min-height:0;overflow:auto;padding:10px}
article,form{background:white;border:1px solid #e4e6eb;margin:0 0 10px;border-radius:8px;padding:12px;overflow-wrap:anywhere}
form,.selected{border-color:#679aff;box-shadow:0 2px 7px #256aff14}
.person b{width:24px;height:24px;border-radius:50%;display:grid;place-items:center;color:white}
.person button,time{font-size:12px;color:#888}
time{margin-left:6px}
.done{color:#208348;margin-top:8px}
p,del{white-space:pre-wrap;line-height:1.6;margin:8px 0;cursor:pointer}
.reply,blockquote{padding:6px 9px;border-left:2px solid #d4dcec;margin:8px 0;background:#f8f9fb}
.actions{justify-content:flex-end;color:#1b61cd}
.primary{background:#2065df;color:white;padding:5px 12px}
textarea{box-sizing:border-box;width:100%;margin:8px 0;border:1px solid #dee3ec;border-radius:4px;padding:7px;outline-color:#2866cc;font:inherit;resize:vertical}
.empty{text-align:center;padding:60px 12px;color:#888}
.empty svg{width:32px;height:32px}
.empty button{margin:auto;color:#1760d7}
</style>
