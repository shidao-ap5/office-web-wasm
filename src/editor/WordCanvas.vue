<template>
  <div
    ref="host"
    class="word-canvas"
    :class="{ soothing, 'is-fullscreen': fullscreenActive, 'is-pseudo-fullscreen': pseudoFullscreen }"
    @keydown.esc.stop
  >
    <div class="ribbon" :class="{collapsed,overflow}">
      <button v-show="overflow&&!collapsed" :disabled="atStart" title="向左滚动" @click="move(-1)"><Play class="arrow back"/></button>
      <div v-show="!collapsed" ref="tools" class="ribbon-scroll" @scroll="edges" @wheel="wheel"/>
      <button v-show="overflow&&!collapsed" :disabled="atEnd" title="向右滚动" @click="move(1)"><Play class="arrow"/></button>
      <button class="fold" :title="collapsed?'展开工具栏':'收起工具栏'" @click="collapsed=!collapsed">
        <ChevronDown v-if="collapsed"/><ChevronUp v-else/>
      </button>
    </div>
    <WordHeaderFooterBar
      v-if="engine && hfState?.editing"
      :engine="engine"
      :state="hfState"
      @refresh="update"
      @open-settings="ribbon?.openHeaderSettings()"
      @header-line="ribbon?.headerLine($event)"
    />
    <div class="stage" @click="openMarkedComment" @wheel="stageWheel">
      <WordOutline v-if="engine && outline" :engine="engine" :revision="revision" :paragraph="paragraph" @close="outline=false"/>
      <button v-if="outline || side" class="side-scrim" aria-label="关闭侧栏" @click.stop="dismissSide" />
      <div class="paper-column">
        <div v-if="showName" class="page-caption" :title="name">{{ name }}</div>
        <div class="paper" :class="{ 'has-page-bg': !!pageBg && !soothing }" :style="paperBgStyle">
        <DocxEditor ref="editor" :document="source" :fonts="fonts" :local-fonts="localFamilies.length ? 'read' : 'detect'"  locale="zh-CN" :i18n="zhCN" :author="author"
          :navigation="navigation" :menu="false" :rulers="rulers" :font-notice="false" color-mode="light" :zoom="zoom/100"
          :revision-markup="markup" @revision-markup-change="markup=$event"
          @ready="ready" @change="onChange" @save="emit('save')">
          <Teleport v-if="tools && engine" :to="tools">
            <WordRibbon ref="ribbon" :tab="tab" :name="name" :rulers="rulers" :soothing="soothing" :engine="engine"
               :members="Array.from(new Set(peers?.map(p=>p.name)??[]))" :outline="outline" :side="side" :single="single" :show-name="showName" :multi="multi" :colors-on="colorsOn"
              :state="state" :mode="mode" :revision="revision" :page-bg="pageBg" :can-download="canDownload" @refresh="update" @view="viewAction"
              @review="showReview" @proof="proof" @navigate="navigate" @pdf="exportPages(true)" @image="exportPages(false)" @measure="measure" @page-bg="pageBg=$event"/>
          </Teleport>
        </DocxEditor>
        <div v-if="anchor && !multi && !side && mode!=='viewing'" class="quick-note" :style="anchor" @mousedown.prevent>
          <button v-if="mode==='suggesting'" title="提出修改（记录修订）" @click="showReview('提出修改')"><Pencil/></button>
          <button title="添加评论" @click="showReview('新建评论')"><MessageSquarePlus/></button>
          <button title="表情评论" @click="showReview('表情评论')"><Smile/></button>
        </div>
        <div v-if="multi" class="spread" @keydown.esc.stop="closeSpread()">
          <button v-for="preview in previews" :key="preview.n" @click="closeSpread(preview.n)">
            <img :src="preview.src" :alt="'第 '+preview.n+' 页'"/>{{preview.n}}
          </button>
          <div>
            <button :disabled="spreadPage<=1" @click="spread(spreadPage-2)">上一组</button>
            <button @click="closeSpread()">返回编辑</button>
            <button :disabled="spreadPage+1>=total" @click="spread(spreadPage+2)">下一组</button>
          </div>
        </div>
      </div>
      </div>
      <WordReview v-if="engine && (side==='comments'||side==='revisions')" ref="review" :engine="engine" :author="author"
        :revision="revision" :can-edit="mode!=='viewing'&&!state?.documentProtection?.enforced" :tracking="mode==='suggesting'" :revisions="side==='revisions'" :items="threads" @close="hideSide" @changed="reviewChanged" @draft="pending=$event"/>
      <WordProof v-if="engine && side==='proof'" :engine="engine" :revision="revision" :block="proofBlock" @close="hideSide"/>
    </div>
    <div v-if="progress" role="status" class="progress">{{ progress }}</div>
    <footer class="word-statusbar">
      <div class="status-left">
        <button class="status-icon" title="大纲导航" :aria-pressed="outline" @click="navigate('headings')"><ListTree/></button>
        <span class="status-sep" />
        <div class="page-controls" aria-label="页面导航">
          <button class="status-icon" title="上一页" :disabled="page <= 1" @click="jump(page-1)"><ChevronLeft /></button>
          <button class="page-number" title="跳转到指定页" :aria-label="`第 ${page} 页，共 ${total} 页`" @click="choosePage">{{ page }} / {{ total }}</button>
          <button class="status-icon" title="下一页" :disabled="page >= total" @click="jump(page+1)"><ChevronRight /></button>
        </div>
        <span class="status-sep details" />
        <span class="status-readout details">第 {{ paragraph }} 段 · 第 {{ column }} 列</span>
        <span class="status-sep details" />
        <div class="status-popover-host">
          <button
            class="status-text word-count-trigger"
            title="查看字数统计"
            aria-haspopup="dialog"
            :aria-expanded="countOpen"
            @click.stop="toggleCount"
          >
            字数：{{ formattedCount }}
          </button>
          <div v-if="countOpen" class="status-popover count-panel" role="dialog" aria-label="字数统计" @click.stop>
            <header>
              <strong>字数统计</strong>
              <button class="popover-close" title="关闭字数统计" @click="countOpen = false"><X /></button>
            </header>
            <dl>
              <div><dt>字数</dt><dd>{{ formatWordCount(stats.words) }}</dd></div>
              <div><dt>字符数（不计空格）</dt><dd>{{ formatWordCount(stats.characters) }}</dd></div>
              <div><dt>字符数（计空格）</dt><dd>{{ formatWordCount(stats.charactersWithSpaces) }}</dd></div>
              <div><dt>中文字符</dt><dd>{{ formatWordCount(stats.cjkCharacters) }}</dd></div>
              <div><dt>英文单词</dt><dd>{{ formatWordCount(stats.latinWords) }}</dd></div>
              <div><dt>段落数</dt><dd>{{ formatWordCount(stats.paragraphs) }}</dd></div>
              <div><dt>页数</dt><dd>{{ formatWordCount(total) }}</dd></div>
            </dl>
          </div>
        </div>
        <span class="status-sep details" />
        <button class="status-text details" title="查看评论" @mousedown.prevent @click="showReview('全部评论')"><MessageSquareText/><span>评论 {{ commentCount }}</span></button>
        <button class="status-text details" title="检查全文" @click="proof('检查全文')"><FileSearch/><span>校对</span></button>
      </div>
      <div class="spacer" />
      <div class="status-right">
        <button class="status-icon" title="护眼模式" :aria-pressed="soothing" @click="soothing = !soothing"><Eye /></button>
        <span class="status-sep" />
        <button class="status-icon" title="缩小" :disabled="scale <= WORD_ZOOM_MIN" @click="changeZoom(scale-WORD_ZOOM_STEP)"><Minus /></button>
        <button class="zoom-value" title="恢复实际大小" @click="changeZoom(100)">{{ scale }}%</button>
        <button class="status-icon" title="放大" :disabled="scale >= WORD_ZOOM_MAX" @click="changeZoom(scale+WORD_ZOOM_STEP)"><Plus /></button>
        <button class="status-icon" title="适合页宽" :aria-pressed="zoomMode?.type === 'fit'" @click="fit"><Scan /></button>
        <button class="status-icon" :title="fullscreenActive || pseudoFullscreen ? '退出全屏' : '全屏'" @click="fullscreen">
          <Minimize v-if="fullscreenActive || pseudoFullscreen" /><Maximize v-else />
        </button>
      </div>
    </footer>
  </div>
</template>
<script setup lang="ts">
import { computed, nextTick, onBeforeUnmount, onMounted, ref, shallowRef, watch } from 'vue';
import { DocxEditor, type DocxEditorRef, type NavigationTabValue } from '@docx-editor.dev/vue';
import type { Editor } from '@docx-editor.dev/core';
import '@docx-editor.dev/vue/styles.css';
import zhCN from '@docx-editor.dev/i18n/zh-CN';
import { ChevronDown, ChevronLeft, ChevronRight, ChevronUp, Eye, FileSearch, ListTree, Maximize, MessageSquarePlus, MessageSquareText, Minimize, Minus, Pencil, Play, Plus, Scan, Smile, X } from 'lucide-vue-next';
import { ElMessage, ElMessageBox } from 'element-plus';
import { saveBlob } from '../toolbar/save';
import {readThreads,threadRanges,type WordThread} from './wordComments';
import WordOutline from './WordOutline.vue';
import WordReview from './WordReview.vue';
import WordProof from './WordProof.vue';
import {memberColor} from './wordMembers';
type Peer = { name: string; position: string; self: boolean };
import WordRibbon from './WordRibbon.vue';
import WordHeaderFooterBar from './WordHeaderFooterBar.vue';
import { readPageVisualConfig } from './wordLayout';
import {
  WORD_ZOOM_MAX,
  WORD_ZOOM_MIN,
  WORD_ZOOM_STEP,
  clampWordZoom,
  countWordStats,
  emptyWordStats,
  formatWordCount,
  type WordDocumentStats
} from './wordStatus';

const props = withDefaults(
  defineProps<{ name:string; source:ArrayBuffer; zoom:number; author:string; tab:string; peers?:Peer[]; canDownload?: boolean }>(),
  { canDownload: false }
);
const emit = defineEmits<{ready: []; change: []; save: []; zoom:[number]; tab:[string]; position:[string]; mode:[string]; pending:[boolean]}>();
import { localFamilies, chineseFamilies } from './officeFonts';
const fonts = { supportedFamilies: chineseFamilies };
const editor = shallowRef<DocxEditorRef>();
const engine = shallowRef<Editor>();
const host = ref<HTMLElement>();
const tools = ref<HTMLElement>();
const ribbon = shallowRef<InstanceType<typeof WordRibbon>>();
const collapsed = ref(false);
const progress = ref('');
const outline=ref(false);
const countOpen=ref(false);
const fullscreenActive=ref(false);
const pseudoFullscreen=ref(false);
const pageBg = ref('');
const hfState = shallowRef<ReturnType<Editor['getHeaderFooterState']>>(null);
const paperBgStyle = computed(() => {
  if (soothing.value || !pageBg.value) return undefined;
  const hex = '#' + pageBg.value.replace(/^#/, '');
  return { '--doc-page-bg': hex, '--doc-page-bg-rendered': hex, '--qy-page-bg': hex };
});
const state=shallowRef<ReturnType<Editor['snapshot']>>();
const markup=shallowRef<ReturnType<Editor['snapshot']>['revisionMarkup']>();
const review=shallowRef<InstanceType<typeof WordReview>>();
const revision=ref(0);
const pending=ref(false);
const mode=ref('editing');
const localTracking=ref(false);
const side=ref('');
const threads=shallowRef<WordThread[]>([]);
function paintThreads(){
 const e=engine.value;
 if(!e)return;
 const rows=e.getParagraphs();
 const marks=threads.value.filter(t=>t.kind==='comment'&&!t.parentId&&!t.resolved)
  .flatMap(item=>threadRanges(rows,item));
 if(marks.length)e.setHighlights('qy-thread',marks,{color:'#ffd43e42'});
 else e.clearHighlights('qy-thread');
}
async function openMarkedComment(event:MouseEvent){
 const e=engine.value;
 if(!e||pending.value||!(event.target instanceof Element)||!event.target.closest('.docx-page'))return;
 const hit=e.getHighlightsAt(event.clientX,event.clientY).find(h=>h.name==='qy-thread');
 if(!hit||!('key' in hit.range))return;
 const key=String(hit.range.key);
 if(side.value!=='comments')await showReview('全部评论');
 review.value?.activate(key);
}
function readReview(bytes:ArrayBuffer){
 try{
   threads.value=readThreads(bytes);
   paintThreads();
   commentCount.value=threads.value.filter(i=>i.kind==='comment'&&!i.parentId&&!i.resolved).length;
 }catch(error){ElMessage.warning((error as Error).message)}
}
let reading=0;
async function syncReview(){
 const e=engine.value;
 if(!e)return;
 const id=++reading;
 try{
  const bytes=await e.save();
  if(reading===id&&engine.value===e)readReview(bytes);
 }catch{ElMessage.warning('无法读取文档中的评论')}
}
const proofBlock=ref<string>();
const commentCount=ref(0);
const colorsOn=ref(true);
const single=ref(false);
const showName = ref(false);
const multi=ref(false);
const spreadPage=ref(1);
const previews=shallowRef<{n:number;src:string}[]>([]);
const atStart=ref(true),atEnd=ref(false);
watch(pending,value=>emit('pending',value),{flush:'sync'});
watch(collapsed,()=>nextTick(measure));
watch(mode,value=>emit('mode',value));
watch(()=>props.peers,updatePeers);
function canLeave(){
 if(!pending.value)return true;
 ElMessage.info('请先提交或取消正在填写的评论');
 return false;
}
function hideSide(){if(canLeave())side.value=''}
function dismissSide(){
 if(outline.value){outline.value=false;return}
 hideSide();
}
function toggleCount(){
 countOpen.value=!countOpen.value;
}
function closePopovers(){
 if(countOpen.value)countOpen.value=false;
}
function outsidePopover(event:PointerEvent){
 if(!(event.target instanceof Element)||!event.target.closest('.status-popover-host'))closePopovers();
}
function proof(scope:string){
 if(!canLeave())return;
 proofBlock.value=scope==='检查当前段落'?engine.value?.getSelectionRange()?.head.blockId:undefined;
 if(scope==='检查当前段落'&&!proofBlock.value)return ElMessage.info('请先将光标放在正文段落中');
 side.value='proof';
}
async function showReview(action:string){
 if(!canLeave())return;
 if(action==='关闭侧栏'){hideSide();return}
 if(action==='开始跟踪修订'||action==='停止跟踪修订'){
   changeMode(action==='开始跟踪修订'?'suggesting':'editing');
   return;
 }
 if(multi.value)closeSpread();
 const step=action.startsWith('上')||action.startsWith('下');
 const resolving=action==='接受当前修订'||action==='拒绝当前修订';
 const filtering=['显示全部修订','仅查看插入','仅查看删除'].includes(action);
 const revisions=filtering||action==='提出修改'||resolving||action==='查看修订'||(step&&!action.endsWith('评论')&&side.value!=='comments');
 if(side.value!=='comments'&&side.value!=='revisions')await syncReview();
 side.value=revisions?'revisions':'comments';
 await nextTick();
 if(action==='新建评论'||action==='表情评论')review.value?.compose(action==='表情评论');
 if(filtering)review.value?.filterChanges(action);
 if(action==='提出修改')void review.value?.suggest();
 if(resolving)review.value?.resolveCurrent(action==='接受当前修订');
 if(step)review.value?.step(action.startsWith('上')?-1:1);
}
let lastNotified=-1;
function markChanged(rev:number){
 if(rev<=lastNotified)return;
 lastNotified=rev;
 emit('change');
}
function reviewChanged(bytes:ArrayBuffer){
 clearTimeout(reviewTimer);
 reading++;
 readReview(bytes);
 recount=true;
 update();
 markChanged(revision.value);
}
function changeMode(value:'editing'|'suggesting'|'viewing'){
 if(!canLeave())return;
 if(value==='suggesting'){
  if(!engine.value?.setEditingMode('editing').ok)return ElMessage.warning('当前文档无法切换模式');
  localTracking.value=true;
  update();
  void showReview('查看修订');
  return;
 }
 localTracking.value=false;
 if(!engine.value?.setEditingMode(value).ok)return ElMessage.warning('当前文档无法切换模式');
 update();
}
function peerIndex(position:string){
 const match=position.match(/第(\d+)段/);
 return match?Number(match[1])-1:-1;
}
function follow(position:string){
 const e=engine.value;
 const block=e?.getParagraphs()[peerIndex(position)];
 if(block&&e){
  if(multi.value)closeSpread();
  const offset=Math.min(block.text.length,Math.max(0,Number(position.match(/第(\d+)列/)?.[1]||1)-1));
  const point={blockId:block.blockId,offset};
  e.exec({type:'setSelection',range:{anchor:point,head:point}});
  e.scrollToBlock(block.blockId,{block:'center'});
 }
 else ElMessage.info('该成员尚未定位到正文段落');
}
let peerSets:string[]=[];
function updatePeers(){
 const e=engine.value;
 if(!e)return;
 for(const key of peerSets)e.clearHighlights(key);
 peerSets=[];
 if(!colorsOn.value)return;
 const all=e.getParagraphs();
 props.peers?.forEach((peer,i)=>{
  const p=all[peerIndex(peer.position)];
  if(peer.self||!p?.text.length)return;
  const key='qy-member-'+i;
  peerSets.push(key);
  const col=peer.position.match(/第(\d+)列/);
  const end=peer.position.match(/至第(\d+)列/);
  const start=col?Math.max(0,Math.min(p.text.length-1,Number(col[1])-1)):0;
  const length=end?Math.max(1,Math.min(Number(end[1]),p.text.length)-start):col?1:p.text.length;
  e.setHighlights(key,[{blockId:p.blockId,start,length,description:peer.name+' · '+peer.position}],{color:memberColor(peer.name)+(length===1?'65':'35')});
 });
}
function viewAction(action:string){
 if (action === '显示文件名' || action === '隐藏文件名') showName.value = action === '显示文件名';
 if(action==='print'&&props.canDownload)void exportPages(true,true);
 if(action==='soothing')soothing.value=!soothing.value;
 if(action==='rulers')rulers.value=!rulers.value;
 if(action==='colors'){
   colorsOn.value=!colorsOn.value;
   const settings=engine.value?.snapshot().revisionMarkup;
   if(settings){
    const color=colorsOn.value?'byAuthor' as const:'auto' as const;
    markup.value={...settings,insertions:{...settings.insertions,color},deletions:{...settings.deletions,color},formatting:{...settings.formatting,color}};
   }
   updatePeers();
 }
 if(action==='multi'){
   if(multi.value)closeSpread();
   else {
    const cur=Math.max(1,page.value);
    void spread(cur-(cur-1)%2);
   }
 }
 if(action==='适合页宽'){closeSpread();single.value=false;fit()}
 if(action==='跳转到页面'){closeSpread();void choosePage()}
 if(action==='连页'||action==='单页'){
   closeSpread();single.value=action==='单页';
   const view=host.value?.querySelector<HTMLElement>('[data-testid="docx-editor-scroll"]');
   const setup=engine.value?.getPageSetup();
   if(single.value&&view&&setup)changeZoom(Math.floor(Math.min((view.clientHeight-24)*15/setup.pageHeightTwips,(view.clientWidth-40)*15/setup.pageWidthTwips)*100));
   else changeZoom(100);
   nextTick(()=>jump(page.value));
 }
}
function clearPreviews(){
 for(const preview of previews.value)URL.revokeObjectURL(preview.src);
 previews.value=[];
}
function closeSpread(n?:number){
 multi.value=false;
 clearPreviews();
 if(n)jump(n);
}
async function spread(start:number){
 const root=host.value,e=engine.value;
 if(!root||!e||progress.value)return;
 progress.value='正在生成多页预览…';
 const firstPage=Math.max(1,start);
 const saved=Math.max(1,page.value);
 const group:{n:number;src:string}[]=[];
 try{
  const {renderWordPages}=await import('./wordExport');
  for(let n=firstPage;n<=Math.min(Math.max(1,total.value),firstPage+1);n++){
   const blob=await renderWordPages(root,e,false,()=>{},n);
   if(!root.isConnected)throw new Error('文档已关闭');
   group.push({n,src:URL.createObjectURL(blob)});
  }
  clearPreviews();
  previews.value=group;
  spreadPage.value=firstPage;multi.value=true;
 }catch(err){
  for(const v of group)URL.revokeObjectURL(v.src);
  ElMessage.warning((err as Error).message);
 }finally{progress.value='';jump(saved)}
}
function edges(){
 const el=tools.value;
 if(el){atStart.value=el.scrollLeft<1;atEnd.value=el.scrollLeft+el.clientWidth>=el.scrollWidth-1}
}
function wheel(event:WheelEvent){
 if(overflow.value&&tools.value&&Math.abs(event.deltaY)>Math.abs(event.deltaX)){
   event.preventDefault();tools.value.scrollLeft+=event.deltaY;
 }
}
function shortcut(event:KeyboardEvent){
 if(event.key==='Escape'&&(countOpen.value||pseudoFullscreen.value)){
  event.preventDefault();event.stopPropagation();
  if(countOpen.value){countOpen.value=false;return}
  if(pseudoFullscreen.value)pseudoFullscreen.value=false;
  return;
 }
 if((event.ctrlKey||event.metaKey)&&event.altKey&&event.code==='KeyM'){
  event.preventDefault();event.stopPropagation();void showReview('新建评论');
 }
}
let lastZoomWheel=0;
function stageWheel(event:WheelEvent){
 if(!(event.ctrlKey||event.metaKey)||event.altKey)return;
 event.preventDefault();
 const now=performance.now();
 if(now-lastZoomWheel<40)return;
 lastZoomWheel=now;
 changeZoom(scale.value+(event.deltaY<0?WORD_ZOOM_STEP:-WORD_ZOOM_STEP));
}
const navOpen = ref(false);
const navTab = ref<NavigationTabValue>('headings');
function navigate(tab:NavigationTabValue) {
  if(tab==='headings'){
    navOpen.value=false;outline.value=!outline.value;return;
  }
  outline.value=false;
  navOpen.value = !navOpen.value || navTab.value!==tab;
  navTab.value = tab;
}
const navigation = computed(()=>({
  toggle:false,open:navOpen.value,tab:navTab.value,
  onOpenChange:(v:boolean)=>{if(v)outline.value=false;navOpen.value=v},
  onTabChange:(v:NavigationTabValue)=>{navTab.value=v}
}));
const rulers = ref(false);
const soothing = ref(false);
try{soothing.value=localStorage.getItem('qy.word.eyeComfort')==='on'}catch{/* private mode */}
watch(soothing,on=>{
 try{localStorage.setItem('qy.word.eyeComfort',on?'on':'off')}catch{/* session only */}
});
const overflow = ref(false);
const scale = ref(props.zoom);
const zoomMode = shallowRef<ReturnType<Editor['getZoomMode']>>({type:'fixed'});
const page = ref(1);
const total = ref(1);
const paragraph = ref(1);
const column = ref(1);
const stats = shallowRef<WordDocumentStats>(emptyWordStats());
const count = computed(()=>stats.value.words);
const formattedCount = computed(()=>formatWordCount(count.value));
let paragraphs = new Map<string,number>();
let lastPosition='';
let recount = true;
let observer: ResizeObserver | undefined;
let timer: ReturnType<typeof setInterval>;
function measure() {
  const el = tools.value;
  if (!el || collapsed.value) return;
  const row=el.firstElementChild;
  const available=(el.parentElement?.clientWidth??0)-44;
  overflow.value=!!row && (row.scrollWidth>available+1 || (!overflow.value && row.scrollWidth>el.clientWidth+1));
  nextTick(edges);
}
function move(direction:number) {
  tools.value?.scrollBy({left:direction * tools.value.clientWidth * .7, behavior:'smooth'});
}
watch(()=>props.tab, async()=>{
  if(multi.value)closeSpread();
  collapsed.value = false;
  await nextTick();
  if(tools.value) tools.value.scrollLeft = 0;
  measure();
});
const anchor=shallowRef<{top:string;left:string}>();
function positionComment(e:Editor){
 const caret=e.getCaretRect();
 const paper=host.value?.querySelector('.paper');
 if(!paper||!caret){anchor.value=undefined;return}
 const bounds=paper.getBoundingClientRect();
 const sheet=Array.from(paper.querySelectorAll('.docx-page')).map(el=>el.getBoundingClientRect()).find(r=>r.top<=caret.top&&r.bottom>=caret.top);
 if(!sheet||caret.top<bounds.top||caret.bottom>bounds.bottom){anchor.value=undefined;return}
 anchor.value={top:Math.max(4,Math.min(bounds.height-76,caret.top-bounds.top-6))+'px',left:Math.min(bounds.width-50,sheet.right-bounds.left-19)+'px'};
}
function update() {
  const e = engine.value;
  if (!e || e.snapshot().isLoading) return;
  state.value=e.snapshot();
  hfState.value = e.getHeaderFooterState();
  positionComment(e);
  const engineMode = e.getEditingMode();
  mode.value = engineMode === 'viewing' ? 'viewing' : localTracking.value ? 'suggesting' : engineMode;

  revision.value=e.getDocumentHandle().revision;
  total.value = Math.max(1, e.getTotalPages() || 1);
  const vp = e.getCurrentPage('viewport');
  page.value = vp > 0 ? vp : 1;
  scale.value = Math.round(e.getZoom()*100);
  zoomMode.value = e.getZoomMode();
  if (recount) {
    const all = e.getParagraphs();
    paragraphs = new Map(all.map((p,i)=>[p.blockId,i+1]));
    stats.value = countWordStats(all);

    updatePeers();
    recount = false;
  }
  const range = e.getSelectionRange();
  const head = range?.head;
  paragraph.value = head ? paragraphs.get(head.blockId) || 1 : 1;
  column.value = (head?.offset ?? 0)+1;
  const sameBlock=range && range.anchor.blockId===range.head.blockId && range.anchor.offset!==range.head.offset;
  const columns=range && sameBlock
    ? '第'+(Math.min(range.anchor.offset,range.head.offset)+1)+'列至第'+Math.max(range.anchor.offset,range.head.offset)+'列'
    : '第'+column.value+'列';
  const position='第'+page.value+'页 · 第'+paragraph.value+'段 · '+columns;
  if(position!==lastPosition){lastPosition=position;emit('position',position)}
}
function ready(e:Editor) {
  engine.value = e;
  lastNotified=e.getDocumentHandle().revision;
  pageBg.value = readPageVisualConfig(props.source).background;
  hfState.value = e.getHeaderFooterState();
  readReview(props.source);
  recount = true;
  update();
  nextTick(measure);
  emit('ready');
}
let reviewTimer:ReturnType<typeof setTimeout>;
function onChange(event:{source?:string;revision:number}) {
  reading++;
  clearTimeout(reviewTimer);
  if(side.value||threads.value.length)reviewTimer=setTimeout(syncReview,850);
  recount = true;
  if(engine.value) markChanged(event.revision??engine.value.getDocumentHandle().revision);
  if(event.source === 'history' || event.source === 'load') {
    void engine.value?.save().then(buf => {
      if (buf) pageBg.value = readPageVisualConfig(buf).background;
    }).catch(() => {});
  }
  nextTick(update);
}
onMounted(()=>{
  host.value?.addEventListener('keydown',shortcut,true);
  document.addEventListener('fullscreenchange',syncFullscreen);
  document.addEventListener('pointerdown',outsidePopover,true);
  observer = new ResizeObserver(measure);
  if(host.value) observer.observe(host.value);
  timer = setInterval(update,400);
});
onBeforeUnmount(()=>{clearInterval(timer);clearTimeout(reviewTimer);reading++;observer?.disconnect();clearPreviews();document.removeEventListener('fullscreenchange',syncFullscreen);document.removeEventListener('pointerdown',outsidePopover,true);host.value?.removeEventListener('keydown',shortcut,true)});
function jump(n:number) { engine.value?.scrollToPage(n); }
async function choosePage() {
  const result = await ElMessageBox.prompt('输入页码（1–'+total.value+'）','跳转到页面',{
    customClass:'word-jump',inputValue:String(page.value),inputValidator:v=>/^\d+$/.test(v) && +v>=1 && +v<=total.value || '请输入有效页码'
  }).catch(()=>null);
  if(result) jump(Number(result.value));
}
function changeZoom(n:number) {
  const value = clampWordZoom(n);
  const result = engine.value?.setZoom(value/100);
  if(result&&!result.ok)return;
  scale.value=value;
  zoomMode.value={type:'fixed'};
  emit('zoom', value);
}
function fit(){
 const result=engine.value?.setZoomMode({type:'fit',fit:'pageWidth',minZoom:WORD_ZOOM_MIN/100,maxZoom:2});
 if(result&&!result.ok)return;
 zoomMode.value={type:'fit',fit:'pageWidth',minZoom:WORD_ZOOM_MIN/100,maxZoom:2};
 nextTick(update);
}
function fullscreenTarget(){
 return host.value?.closest<HTMLElement>('.qy-studio-editor')??host.value;
}
function syncFullscreen(){
 const target=fullscreenTarget();
 fullscreenActive.value=!!target&&document.fullscreenElement===target;
 if(fullscreenActive.value)pseudoFullscreen.value=false;
}
async function fullscreen() {
  if(pseudoFullscreen.value){pseudoFullscreen.value=false;return}
  try {
    if(document.fullscreenElement){
      await document.exitFullscreen();
      syncFullscreen();
      return;
    }
    const target=fullscreenTarget();
    if(!target)return;
    await target.requestFullscreen();
    syncFullscreen();
  } catch {
    pseudoFullscreen.value=true;
    ElMessage.info('浏览器未开放原生全屏，已切换为窗口全屏');
  }
}
async function exportPages(pdf:boolean,print=false) {
  if (!props.canDownload) {
    ElMessage.warning('当前文件禁止导出或打印');
    return;
  }
  const e=engine.value;
  const root=host.value;
  if(!root||!e||progress.value)return;
  progress.value='准备导出…';
  try {
    const { renderWordPages } = await import('./wordExport');
    const result=await renderWordPages(root,e,pdf,value=>{progress.value=value});
    if(print){
      const frame=document.createElement('iframe');
      const url=URL.createObjectURL(result);
      frame.style.cssText='position:fixed;bottom:0;left:0;width:1px;height:1px;border:0';
      frame.onload=()=>{try{frame.contentWindow?.print()}catch{saveBlob(result,props.name.replace(/\.docx$/i,'')+'.pdf')}};
      frame.src=url;
      document.body.append(frame);
      setTimeout(()=>{frame.remove();URL.revokeObjectURL(url)},120000);
      return;
    }
    saveBlob(result, props.name.replace(/\.docx$/i,'')+(pdf?'.pdf':'-第'+page.value+'页.png'));
  } catch (err) {
    ElMessage.warning(err instanceof Error?err.message:'文档导出失败');
  } finally {progress.value=''}
}
async function exportFile(name:string) {
  const buffer = await editor.value?.save();
  if (!buffer) throw new Error('文档尚未就绪或无法保存');
  return new File([buffer], name, {type:'application/vnd.openxmlformats-officedocument.wordprocessingml.document'});
}
defineExpose({exportFile,follow,changeMode,showReview});
</script>
<style scoped>
.quick-note {
  position: absolute;
  z-index: 9;
  display: flex;
  flex-direction: column;
  gap: 2px;
  padding: 3px;
  border: 1px solid #e1e5ea;
  border-radius: 8px;
  background: #fff;
  box-shadow: 0 4px 16px rgba(31, 41, 55, 0.14), 0 1px 2px rgba(31, 41, 55, 0.08);
}
.quick-note button { width: 28px; height: 28px; padding: 0; color: #6b7280; }
.quick-note button:hover { background: #eaf1ff; color: #1c5fd7; }

.progress {
  position: absolute;
  inset: 0;
  z-index: 30;
  display: grid;
  place-items: center;
  background: rgba(244, 245, 247, 0.86);
  color: #3d4653;
  font-size: 14px;
  font-weight: 500;
  backdrop-filter: blur(2px);
}

.word-canvas {
  position: relative;
  display: flex;
  flex-direction: column;
  height: 100%;
  min-height: 0;
  overflow: hidden;
  background: #eef0f2;
  color: #202124;
  font: 13px/1.45 -apple-system, BlinkMacSystemFont, "PingFang SC", "Microsoft YaHei", sans-serif;
  --office-font: -apple-system, BlinkMacSystemFont, "PingFang SC", "Microsoft YaHei", sans-serif;
}
.word-canvas:fullscreen { width: 100vw; height: 100vh; background: #eef0f2; }
.word-canvas.is-pseudo-fullscreen {
  position: fixed;
  inset: 0;
  z-index: 3000;
  width: 100vw;
  height: 100dvh;
  box-shadow: 0 0 0 100vmax rgba(15, 23, 42, 0.45);
}

.stage {
  position: relative;
  display: flex;
  flex: 1;
  min-height: 0;
  overflow: hidden;
  background: #eef0f2;
}
.page-caption {
  flex: none;
  height: 30px;
  padding: 0 16px;
  overflow: hidden;
  color: #606978;
  font-size: 12.5px;
  line-height: 30px;
  text-align: center;
  text-overflow: ellipsis;
  white-space: nowrap;
}
.paper-column {
  display: flex;
  flex: 1;
  flex-direction: column;
  min-width: 0;
  min-height: 0;
  overflow: hidden;
  background: #eef0f2;
}
.paper {
  flex: 1;
  min-width: 0;
  min-height: 0;
  overflow: hidden;
  background: #eef0f2;
}
.paper :deep(.docx-editor) {
  --doc-bg: #eef0f2;
  --doc-surface: #fff;
  --doc-text: #202124;
  --doc-text-muted: #6e7683;
  --doc-border: #e1e5ea;
  --doc-border-light: #edf0f3;
  --doc-primary: #1c62dc;
  --doc-selection: rgba(28, 98, 220, 0.22);
  --doc-focus-ring: rgba(28, 98, 220, 0.34);
  --doc-scrollbar-size: 10px;
  --doc-scrollbar-thumb: #c3cad4;
  --doc-scrollbar-thumb-hover: #9da8b7;
}
.paper :deep(.docx-editor > div:first-child:has(.docx-toolbar)) { display: none !important; }
.paper :deep(.docx-outline-nav),
.paper :deep(.docx-outline-toggle) { display: none !important; }
.paper :deep(.docx-editor-one-surface__viewport) {
  padding: 18px 46px 40px !important;
  background: #eef0f2;
  scrollbar-gutter: stable both-edges;
  scrollbar-color: #c3cad4 transparent;
  scrollbar-width: thin;
}
.paper :deep(.docx-editor-one-surface__viewport)::-webkit-scrollbar { width: 10px; height: 10px; }
.paper :deep(.docx-editor-one-surface__viewport)::-webkit-scrollbar-track { background: transparent; }
.paper :deep(.docx-editor-one-surface__viewport)::-webkit-scrollbar-thumb {
  border: 3px solid transparent;
  border-radius: 999px;
  background: #c3cad4;
  background-clip: content-box;
}
.paper :deep(.docx-editor-one-surface__viewport)::-webkit-scrollbar-thumb:hover { background: #9da8b7; background-clip: content-box; }
.paper :deep(.docx-paginated-surface) { margin: 0 auto !important; }
.paper :deep(.docx-page),
.paper :deep(.docx-editor-one-surface__page) {
  border: 1px solid #dfe3e9;
  border-radius: 2px;
  outline: none !important;
  box-shadow: 0 1px 3px rgba(31, 41, 55, 0.08), 0 8px 24px rgba(31, 41, 55, 0.08) !important;
}
.paper.has-page-bg :deep(.docx-page),
.paper.has-page-bg :deep(.docx-editor-one-surface__page) {
  background-color: var(--qy-page-bg) !important;
  --doc-page-bg: var(--qy-page-bg);
  --doc-page-bg-rendered: var(--qy-page-bg);
}

/* Unified side panes for outline, review and proofing. */
.stage :deep(.outline),
.stage :deep(.comments),
.stage :deep(aside:not(.outline):not(.comments)) {
  box-sizing: border-box;
  height: 100%;
  color: #272d37;
  font: 13px/1.5 -apple-system, BlinkMacSystemFont, "PingFang SC", "Microsoft YaHei", sans-serif;
  background: #fff;
  border-color: #e1e5ea;
  box-shadow: none;
}
.stage :deep(.outline) { width: 264px; padding: 0; border-right: 1px solid #e1e5ea; }
.stage :deep(.comments) { width: 316px; border-left: 1px solid #e1e5ea; }
.stage :deep(aside:not(.outline):not(.comments)) { width: 300px; padding: 0; border-left: 1px solid #e1e5ea; }
.stage :deep(.outline > header),
.stage :deep(.comments > header),
.stage :deep(aside:not(.outline):not(.comments) > header) {
  box-sizing: border-box;
  display: flex;
  flex: none;
  align-items: center;
  gap: 6px;
  height: 44px;
  padding: 0 12px;
  background: #fff;
  border-bottom: 1px solid #e8ebef;
}
.stage :deep(.outline > header strong),
.stage :deep(.comments > header strong),
.stage :deep(aside:not(.outline):not(.comments) > header strong) {
  min-width: 0;
  overflow: hidden;
  color: #252b35;
  font-size: 13.5px;
  font-weight: 600;
  text-overflow: ellipsis;
  white-space: nowrap;
}
.stage :deep(.outline > label) {
  height: 30px;
  margin: 10px 12px 8px;
  padding: 0 8px;
  border: 1px solid transparent;
  border-radius: 5px;
  background: #f3f5f7;
}
.stage :deep(.outline > label:focus-within) {
  border-color: #8db0f4;
  background: #fff;
  box-shadow: 0 0 0 2px rgba(28, 98, 220, 0.1);
}
.stage :deep(.outline > label input) { color: #333b47; font-size: 12px; }
.stage :deep(.outline > .options) { margin: 0 12px 8px; padding: 0; color: #68717f; font-size: 12px; }
.stage :deep(.outline > .options select) {
  height: 26px;
  padding: 0 6px;
  border: 1px solid #e1e5ea;
  border-radius: 5px;
  background: #fff;
  color: #4c5665;
}
.stage :deep(.outline > .options button) { height: 26px; padding: 0 7px; color: #2f65c8; font-size: 12px; }
.stage :deep(.outline > nav) { padding: 0 6px 10px; }
.stage :deep(.outline nav div) { height: 30px; border-radius: 5px; color: #343c48; }
.stage :deep(.outline nav div:hover) { background: #f2f4f7; }
.stage :deep(.outline nav .active),
.stage :deep(.outline nav .active .title) { background: #eaf1ff; color: #1c5fd7; }
.stage :deep(.outline nav p) { padding: 16px 10px; color: #8a92a0; font-size: 12px; line-height: 1.7; }
.stage :deep(.comments > header select) {
  height: 26px;
  padding: 0 6px;
  border: 1px solid #e1e5ea;
  border-radius: 5px;
  background: #fff;
  color: #4d5664;
  font-size: 12px;
}
.stage :deep(.comments > header button) { width: 28px; height: 28px; padding: 0; color: #667080; }
.stage :deep(.comments > header button[title="提出文字修改"]) { width: auto; padding: 0 8px; color: #1c5fd7; }
.stage :deep(.comment-people) { padding: 8px 12px; background: #fafbfc; border-bottom-color: #edf0f3; color: #68707d; }
.stage :deep(.comment-people select) { height: 26px; border-color: #dfe3e8; border-radius: 5px; }
.stage :deep(.comments .threads) { padding: 10px; background: #f7f8fa; }
.stage :deep(.comments .threads small) { color: #7b8492; font-size: 12px; line-height: 1.55; }
.stage :deep(.comments article),
.stage :deep(.comments form) {
  padding: 11px;
  border: 1px solid #e3e7ec;
  border-radius: 7px;
  box-shadow: 0 1px 2px rgba(15, 23, 42, 0.03);
}
.stage :deep(.comments article.selected),
.stage :deep(.comments form) {
  border-color: #7aa6f6;
  box-shadow: 0 0 0 2px rgba(28, 98, 220, 0.08);
}
.stage :deep(aside:not(.outline):not(.comments) > p) {
  margin: 0;
  padding: 10px 12px;
  color: #6d7683;
  font-size: 12px;
  line-height: 1.55;
}
.stage :deep(aside:not(.outline):not(.comments) article) { margin: 0 12px; padding: 10px 0; border-top-color: #edf0f3; }
.stage :deep(aside:not(.outline):not(.comments) p) { color: #596270; font-size: 12px; }
.stage :deep(aside:not(.outline):not(.comments) button) {
  min-height: 26px;
  padding: 3px 6px;
  border-radius: 5px;
  color: #1c5fd7;
}
.stage :deep(aside:not(.outline):not(.comments) button:hover) { background: #eff4ff; }

.spread {
  position: absolute;
  inset: 0;
  z-index: 10;
  display: flex;
  align-items: center;
  justify-content: center;
  gap: 14px;
  padding: 16px 14px 52px;
  background: #e9ebee;
}
.spread > button { flex: 1; min-width: 0; height: 100%; display: flex; flex-direction: column; gap: 6px; }
.spread img { width: 100%; height: calc(100% - 26px); object-fit: contain; filter: drop-shadow(0 2px 5px rgba(15, 23, 42, 0.13)); }
.spread > div {
  position: absolute;
  bottom: 12px;
  display: flex;
  gap: 6px;
  padding: 4px;
  border: 1px solid #e1e5ea;
  border-radius: 8px;
  background: #fff;
  box-shadow: 0 4px 16px rgba(15, 23, 42, 0.12);
}
.spread > div button { height: 28px; padding: 0 11px; }

.soothing,
.soothing .stage,
.soothing .paper-column,
.soothing .paper { background: #dfe9e2; }
.soothing .paper :deep(.docx-editor-one-surface__viewport),
.soothing .spread { background: #dfe9e2 !important; }
.soothing .paper :deep(.docx-page),
.soothing .paper :deep(.docx-editor-one-surface__page) {
  background-color: #edf6ef !important;
  --doc-page-bg: #edf6ef;
  --doc-page-bg-rendered: #edf6ef;
}

.ribbon button .arrow { width: 8px; height: 8px; fill: currentColor; color: #707070; }
.arrow.back { transform: rotate(180deg); }
.ribbon {
  position: relative;
  z-index: 12;
  display: flex;
  flex: none;
  align-items: center;
  height: 44px;
  margin: 0 7px;
  padding: 0 6px;
  box-sizing: border-box;
  border: 1px solid #dfe3e8;
  border-radius: 9px;
  background: #fff;
  box-shadow: 0 1px 2px rgba(15, 23, 42, 0.05);
}
.ribbon-scroll { flex: 1; min-width: 0; height: 42px; overflow-x: auto; scrollbar-width: none; }
.ribbon.collapsed { position: absolute; right: 4px; height: 23px; }
.ribbon.collapsed .fold { border: 0; }

button {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  min-width: 28px;
  height: 28px;
  padding: 0 6px;
  border: 0;
  border-radius: 5px;
  background: none;
  color: inherit;
  cursor: pointer;
  font: inherit;
  transition: background-color 0.12s ease, color 0.12s ease;
}
button:hover:not(:disabled),
button[aria-pressed="true"] { background: #e8f0ff; color: #1c5fd7; }
button:disabled { opacity: 0.34; cursor: default; }
button svg { width: 16px; height: 16px; stroke-width: 1.7; }
.fold { width: 28px; height: 20px; border-left: 1px solid #dfe3e8; border-radius: 0; }
.ribbon:not(.overflow) .fold { border: 0; }
.ribbon button svg { width: 14px; height: 14px; }

.word-statusbar {
  position: relative;
  z-index: 24;
  display: flex;
  flex: none;
  align-items: center;
  gap: 6px;
  height: 32px;
  padding: 0 10px;
  overflow: visible;
  border-top: 1px solid #e1e5ea;
  background: #f8f9fb;
  color: #606978;
  font-size: 12px;
  white-space: nowrap;
  box-shadow: 0 -1px 2px rgba(15, 23, 42, 0.02);
}
.status-left,
.status-right { display: flex; align-items: center; gap: 2px; min-width: 0; }
.status-left { flex: 0 1 auto; }
.status-right { flex: none; }
.spacer { flex: 1; min-width: 6px; }
.word-statusbar button {
  height: 26px;
  min-width: 26px;
  padding: 0 5px;
  border-radius: 5px;
  color: #606978;
  font-size: 12px;
  line-height: 1;
}
.word-statusbar button:hover:not(:disabled) { background: #e9edf2; color: #252b35; }
.word-statusbar button[aria-pressed="true"] { background: #e7f0ff; color: #1b62dd; }
.status-icon { width: 26px; padding: 0 !important; }
.status-icon svg { width: 15px; height: 15px; stroke-width: 1.75; }
.page-controls { display: flex; align-items: center; padding: 0 1px; border-radius: 5px; background: #f0f2f5; }
.page-controls .status-icon { width: 22px; min-width: 22px; height: 24px; }
.page-number {
  min-width: 50px !important;
  height: 24px !important;
  padding: 0 7px !important;
  color: #3d4653 !important;
  font-variant-numeric: tabular-nums;
  font-weight: 500;
}
.status-sep { flex: none; width: 1px; height: 14px; margin: 0 4px; background: #dfe3e8; }
.status-readout { padding: 0 4px; color: #737b88; font-variant-numeric: tabular-nums; }
.status-text { gap: 5px; padding: 0 7px !important; }
.status-text svg { width: 14px; height: 14px; stroke-width: 1.7; }
.word-count-trigger { color: #4d5664 !important; font-variant-numeric: tabular-nums; }
.zoom-value {
  min-width: 48px !important;
  height: 26px !important;
  padding: 0 6px !important;
  color: #3f4854 !important;
  font-size: 12px;
  font-variant-numeric: tabular-nums;
  text-align: center;
}

.status-popover-host { position: relative; display: flex; align-items: center; }
.status-popover {
  position: absolute;
  bottom: calc(100% + 9px);
  left: 0;
  z-index: 45;
  box-sizing: border-box;
  border: 1px solid #e0e4e9;
  border-radius: 9px;
  background: #fff;
  color: #252b35;
  font: 12px/1.45 -apple-system, BlinkMacSystemFont, "PingFang SC", "Microsoft YaHei", sans-serif;
  box-shadow: 0 8px 26px rgba(15, 23, 42, 0.16), 0 2px 6px rgba(15, 23, 42, 0.08);
}
.status-popover::after {
  content: "";
  position: absolute;
  bottom: -5px;
  left: 22px;
  width: 8px;
  height: 8px;
  border-right: 1px solid #e0e4e9;
  border-bottom: 1px solid #e0e4e9;
  background: #fff;
  transform: rotate(45deg);
}
.count-panel { width: 248px; overflow: hidden; }
.count-panel header {
  display: flex;
  align-items: center;
  justify-content: space-between;
  height: 38px;
  padding: 0 8px 0 12px;
  border-bottom: 1px solid #edf0f3;
}
.count-panel header strong { color: #252b35; font-size: 13px; font-weight: 600; }
.count-panel .popover-close { width: 26px; height: 26px; padding: 0; color: #7a8390; }
.count-panel .popover-close svg { width: 14px; height: 14px; }
.count-panel dl { display: grid; gap: 0; margin: 0; padding: 6px 12px 10px; }
.count-panel dl div { display: flex; align-items: center; justify-content: space-between; min-height: 29px; gap: 12px; }
.count-panel dt { color: #667080; }
.count-panel dd { margin: 0; color: #252b35; font-variant-numeric: tabular-nums; font-weight: 500; }

.word-canvas .side-scrim { display: none !important; }

@media (max-width: 960px) {
  .stage :deep(.outline),
  .stage :deep(.comments),
  .stage :deep(aside:not(.outline):not(.comments)) {
    position: absolute;
    top: 0;
    bottom: 0;
    z-index: 16;
    width: min(320px, calc(100% - 36px));
    height: 100%;
    box-shadow: -8px 0 28px rgba(15, 23, 42, 0.16);
  }
  .stage :deep(.outline) { right: auto; left: 0; box-shadow: 8px 0 28px rgba(15, 23, 42, 0.16); }
  .stage :deep(.comments),
  .stage :deep(aside:not(.outline):not(.comments)) { right: 0; left: auto; }
  .word-canvas .side-scrim {
    position: absolute;
    inset: 0;
    z-index: 15;
    display: block !important;
    min-width: 0;
    height: auto;
    margin: 0;
    padding: 0;
    border: 0;
    border-radius: 0;
    background: rgba(17, 24, 39, 0.18);
    cursor: default;
  }
  .word-canvas .side-scrim:hover { background: rgba(17, 24, 39, 0.22); }
}

@media (max-width: 880px) {
  .word-statusbar { gap: 3px; padding: 0 6px; }
  .word-statusbar .details { display: none !important; }
  .status-sep { margin: 0 2px; }
}

@media (max-width: 620px) {
  .word-statusbar { gap: 1px; padding: 0 4px; font-size: 11.5px; }
  .word-statusbar .status-sep { display: none; }
  .status-icon { width: 24px; min-width: 24px; }
  .page-controls .status-icon { width: 20px; min-width: 20px; }
  .page-number { min-width: 42px !important; padding: 0 5px !important; }
  .zoom-value { min-width: 42px !important; padding: 0 3px !important; }
  .status-popover-host { position: static; }
  .count-panel { left: 8px; width: min(248px, calc(100vw - 16px)); }
  .paper :deep(.docx-editor-one-surface__viewport) { padding: 12px 10px 28px !important; }
}

@media (max-width: 420px) {
  .word-statusbar .status-icon[title="护眼模式"],
  .word-statusbar .status-icon[title="适合页宽"] { display: none; }
}

@media (max-width: 340px) {
  .word-statusbar .status-icon[title="大纲导航"] { display: none; }
}
</style>

<style>
.el-overlay:has(.word-jump) { z-index: 3100 !important; }
.el-message-box.word-jump { border-radius: 10px; }
.qy-studio-editor.is-word:fullscreen { display: flex; flex-direction: column; width: 100vw; height: 100vh; background: #eef0f2; }
.qy-studio-editor.is-word:fullscreen .office-pane { flex: 1; min-height: 0; }
</style>
