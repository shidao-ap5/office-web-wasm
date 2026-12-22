<template>
  <div ref="control" class="word-control" :class="{opened:open,split:split&&hasMenu}">
    <button type="button" class="word-tool" :class="variant" :disabled="disabled" :aria-pressed="pressed"
      :aria-expanded="hasMenu&&!split?open:undefined" :title="title||label"
      @click="hasMenu&&!split?toggle():emit('click')" @keydown.down.prevent="showByKey">
      <img v-if="icon" class="office-glyph" :src="icon" draggable="false" alt="" /><slot v-else/><span v-if="label">{{label}}</span><img :src="ribbonIcon('下拉')" alt="" v-if="hasMenu&&!split" class="drop"/>
    </button>
    <button v-if="hasMenu&&split" type="button" class="more" :title="(title||label)+'选项'" :disabled="disabled"
      :aria-expanded="open" @click="toggle" @keydown.down.prevent="showByKey"><img :src="ribbonIcon('下拉')" alt="" class="drop"/></button>
    <Teleport v-if="open" :to="portal">
      <div ref="menu" class="word-options" :class="popup" :style="position" role="menu" @mousedown="menuMouse" @scroll="onMenuScroll"
        @keydown.esc.stop.prevent="dismiss(true)" @keydown="menuKeys">
        <slot name="panel" :close="dismiss">
        <WordGrid v-if="grid" @pick="choose"/>
        <button v-for="(item,index) in items" :key="index" type="button" role="menuitem" :class="{divided:dividers?.includes(index)}"
          :disabled="unavailable?.includes(item)" :title="unavailable?.includes(item)?'当前未接入此服务':undefined" @mouseenter="hover(item,$event)" @keydown.right.prevent="expand(item,$event,true)"
          :aria-expanded="branches?.[item]?.length?branch===item:undefined"
          @click="branches?.[item]?.length?expand(item,$event,true):choose(item)">
          <Check v-if="current===item" class="tick"/><span v-else-if="current" class="space"/>
          <slot name="item" :item="item">{{item}}</slot>
          <ChevronRight v-if="branches?.[item]?.length" class="arrow"/>
          <span v-if="editable?.includes(item)" class="edit" title="修改样式" @click.stop="edit(item)"><Pencil/></span>
        </button>
        </slot>
      </div>
      <div v-if="branch" ref="sub" class="word-options flyout" :style="subPosition" role="menu" @mousedown.prevent
        @keydown.left.prevent="clearBranch(true)" @keydown.up.prevent="step(-1,sub)" @keydown.down.prevent="step(1,sub)">
        <WordGrid v-if="branch==='表格'" @pick="selectBranch"/>
        <button v-for="item in branches?.[branch]" :key="item" type="button" role="menuitem" @click="selectBranch(item)"><img v-if="ribbonIcon(item)" class="office-glyph" :src="ribbonIcon(item)" alt="" />{{item}}</button>
      </div>
    </Teleport>
  </div>
</template>
<script setup lang="ts">
import {computed,useSlots,nextTick,onBeforeUnmount,ref,shallowRef} from 'vue';
import { ribbonIcon } from './officeRibbonIcon';
import WordGrid from './WordGrid.vue';
import {Check,ChevronRight,Pencil} from 'lucide-vue-next';
const props=defineProps<{grid?:boolean;editable?:string[];branches?:Record<string,string[]>;label?:string;title?:string;items?:readonly string[];unavailable?:string[];current?:string;disabled?:boolean;pressed?:boolean;variant?:string;split?:boolean;popup?:string;dividers?:number[]}>();
const emit=defineEmits<{opening:[];branch:[group:string,value:string];edit:[value:string];choose:[value:string];click:[]}>();
const slots=useSlots();
const icon=computed(()=>props.variant?.includes('picker')||props.popup==='swatch-grid'?undefined:ribbonIcon(props.title)||ribbonIcon(props.label));
const hasMenu=computed(()=>!!props.items?.length||!!slots.panel);
function menuMouse(e:MouseEvent){
 if(e.target instanceof Element&&e.target.closest('button'))e.preventDefault();
}
function menuKeys(e:KeyboardEvent){
 if(!(e.target instanceof HTMLButtonElement))return;
 if(['ArrowDown','ArrowUp'].includes(e.key)){e.preventDefault();step(e.key==='ArrowDown'?1:-1)}
}
const open=ref(false);
const portal=shallowRef<Element>(document.body);
const control=ref<HTMLElement>(),menu=ref<HTMLElement>();
const position=ref({top:'0px',left:'0px',maxHeight:'60vh'});
const sub=ref<HTMLElement>();
const branch=ref('');
const subPosition=ref({left:'0px',top:'0px',maxHeight:'90vh'});
let parentButton:HTMLElement|undefined;
let delay:ReturnType<typeof setTimeout>;
function clearBranch(focus:boolean|Event=false){
 clearTimeout(delay);
 branch.value='';
 if(focus===true)parentButton?.focus({preventScroll:true});
 parentButton=undefined;
}
function onMenuScroll(){
 // Scrolling into view may occur just after pointerenter. Keep its pending hover.
 if(!branch.value)return;
 if(parentButton?.matches(':hover'))placeBranch(parentButton);
 else branch.value='';
}
function hover(item:string,event:MouseEvent){
 clearTimeout(delay);
 const button=event.currentTarget as HTMLElement;
 delay=setTimeout(()=>openBranch(item,button,false),120);
}
function expand(item:string,event:Event,focus:boolean){
 openBranch(item,event.currentTarget as HTMLElement,focus);
}
function openBranch(item:string,button:HTMLElement,focus:boolean){
 clearBranch();
 if(!open.value||!props.branches?.[item]?.length)return;
 parentButton=button;
 branch.value=item;
 nextTick(()=>{
  if(!menu.value||!sub.value||branch.value!==item)return;
  placeBranch(button);
  if(focus)sub.value.querySelector<HTMLButtonElement>('button:enabled')?.focus({preventScroll:true});
 });
}
function placeBranch(button:HTMLElement){
 if(!menu.value||!sub.value)return;
 const r=menu.value.getBoundingClientRect();
 const width=sub.value.offsetWidth;
 const x=r.right+width>innerWidth-6?r.left-width+3:r.right-3;
 const y=Math.min(button.getBoundingClientRect().top-10,innerHeight-sub.value.offsetHeight-8);
 subPosition.value={left:Math.max(4,x)+'px',top:Math.max(4,y)+'px',maxHeight:(innerHeight-12)+'px'};
}
function edit(item:string){dismiss();emit('edit',item)}
function selectBranch(value:string){
 const key=branch.value;
 dismiss();
 emit('branch',key,value);
}
function place(){
 clearBranch();
 const root=control.value,el=menu.value;
 if(!root||!el)return;
 const rect=root.getBoundingClientRect();
 const left=Math.max(6,Math.min(innerWidth-el.offsetWidth-8,rect.left));
 const top=rect.bottom+4;
 position.value={left:left+'px',top:top+'px',maxHeight:Math.max(90,innerHeight-top-6)+'px'};
}
function outside(e:Event){
 if(e.target instanceof Node && !control.value?.contains(e.target)&&!menu.value?.contains(e.target)&&!sub.value?.contains(e.target))dismiss();
}
function escape(e:KeyboardEvent){
 if(e.key==='Escape'){e.preventDefault();e.stopPropagation();if(branch.value)clearBranch(true);else dismiss(true)}
}
function dismiss(focus=false){
 clearBranch();
 open.value=false;
 document.removeEventListener('pointerdown',outside,true);
 document.removeEventListener('keydown',escape,true);
 document.removeEventListener('focusin',outside,true);
 window.removeEventListener('resize',place);
 control.value?.closest('.ribbon-scroll')?.removeEventListener('scroll',place);
 if(focus)control.value?.querySelector('button')?.focus();
}
function toggle(){
 if(open.value)return dismiss();
 if(!hasMenu.value||props.disabled)return;
 portal.value=document.fullscreenElement||document.body;
 emit('opening');
 open.value=true;
 document.addEventListener('pointerdown',outside,true);
 document.addEventListener('keydown',escape,true);
 document.addEventListener('focusin',outside,true);
 window.addEventListener('resize',place);
 control.value?.closest('.ribbon-scroll')?.addEventListener('scroll',place);
 nextTick(place);
}
function choose(item:string){dismiss();emit('choose',item)}
function showByKey(){if(!open.value)toggle();nextTick(()=>step(1))}
function step(delta:number,root=menu.value){
 const buttons=Array.from(root?.querySelectorAll('button:enabled')||[]) as HTMLButtonElement[];
 const i=buttons.findIndex(b=>b===document.activeElement);
 buttons[(i+delta+buttons.length)%buttons.length]?.focus();
}
onBeforeUnmount(()=>dismiss());
</script>
<style scoped>
.office-glyph{display:block;width:16px;height:16px;flex:none;pointer-events:none}
.word-control button:focus-visible,.word-options button:focus-visible{outline:2px solid #246bfa;outline-offset:-2px}
.word-control button[aria-pressed=true]{background:#e3edff;color:#185adb}

.word-control,.word-tool,.more,.word-options button{display:inline-flex;align-items:center;flex:none;box-sizing:border-box}
.word-control{height:28px;min-width:28px;border-radius:6px;color:#242424}
.word-control:hover,.word-control.opened,.word-control:has([aria-pressed=true]){background:#e8e8e8}
.word-tool,.more,.word-options button{
  justify-content:center;gap:4px;color:#1b1b1b;background:transparent;border:0;border-radius:4px;height:28px;padding:0 7px;
  cursor:pointer;white-space:nowrap;font:400 13px/1.2 -apple-system,BlinkMacSystemFont,"PingFang SC","Microsoft YaHei",sans-serif;
}
.word-control :deep(svg),.word-options :deep(svg){width:16px;height:16px;color:#333;stroke-width:1.6;flex:none}
.word-control .office-glyph{display:block;width:16px;height:16px;flex:none}
.word-control .drop {width:12px;height:12px;margin-left:3px;color:#737373;stroke-width:2}
.opened .drop{transform:rotate(180deg)}
.more{padding:0;width:16px}
.more .drop{margin:0}
.split .word-tool{padding-right:4px}
.split:hover,.split.opened{outline:1px solid #dedede;background:#fff}
.split .more:hover,.split.opened .more,.split .word-tool:hover{background:#e6e6e6}
.word-tool:disabled,.word-options button:disabled{opacity:.35;cursor:default}
.word-tool.icon {padding:0;width:28px}
.word-tool.picker {justify-content:space-between;width:130px}
.word-tool.style-picker {width:96px}
.word-tool.picker span {text-overflow:ellipsis;overflow:hidden}
.word-tool.size {width:68px}
.word-tool.compact {min-width:28px;padding:0 4px;gap:3px}
.word-tool.compact .drop {margin-left:0}
.word-options{position:fixed;z-index:3250;background:#fff;border:1px solid #dedede;border-radius:8px;
  box-shadow:0 10px 32px #00000014,0 1px 5px #0001;padding:6px;min-width:156px;max-width:calc(100vw - 12px);
  display:flex;flex-direction:column;overflow:auto;overscroll-behavior:contain;scrollbar-width:thin;box-sizing:border-box}
.word-options button{justify-content:flex-start;padding:0 10px;height:32px;font-size:13px;gap:9px;border-radius:5px}
.word-options button:hover:not(:disabled),.word-options button:focus-visible {background:#f1f1f1}
.word-options .tick{color:#2463e5}
.space{width:16px}
.word-options .divided{margin-top:8px;position:relative}
.divided:before{content:'';position:absolute;top:-4px;left:8px;right:8px;height:1px;background:#eee}
.word-options.paper-options {min-width:184px;padding:6px}
.word-options.paper-options button {height:50px}
.word-options.page-colors {display:grid;grid-template-columns:repeat(2,1fr);padding:6px}
.word-options.styles{width:200px}
.word-options.styles button{height:44px}
.word-options.blank{min-width:108px;padding-inline:9px}
.word-options.tidy{min-width:222px}
.word-options.quick{min-width:165px}
.word-options .arrow,.word-options .edit{margin-left:auto;color:#777;width:13px}
.word-options .edit{visibility:hidden;padding:5px;width:24px;display:grid;place-items:center}
.word-options button:hover .edit,.word-options button:focus-visible .edit{visibility:visible}
.word-options button[aria-expanded=true],.word-options .edit:hover{background:#e8e8e8}
.word-options.flyout{z-index:3251}
.word-options.blank button{gap:8px;padding-inline:11px}
.word-options.styles button:last-child{border-top:1px solid #eee;border-radius:0;height:40px}
.word-options.styles button:last-child .space{display:none}
</style>
<style>
.el-popper.word-pop {z-index:3200!important;border-radius:8px;box-shadow:0 3px 16px #0002}
.el-overlay:has(.word-prompt),.el-overlay:has(.word-entry) {z-index:3350!important}
</style>
