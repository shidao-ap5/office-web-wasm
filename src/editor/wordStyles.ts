import type { Editor } from '@docx-editor.dev/core';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { rememberSelection } from './wordSelection';

const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const styleFile = 'word/styles.xml';
const mainFile = 'word/document.xml';
export interface WordStyleSettings {
  id: string;
  label: string;
  family: string;
  size: number;
  bold: boolean;
  italic: boolean;
  color: string;
}
const child = (el:Element, name:string) => Array.from(el.children).find(c=>c.namespaceURI===ns && c.localName===name);
const children = (el:Element, name:string) => Array.from(el.getElementsByTagNameNS(ns,name));
const set = (el:Element,name:string,val:string) => el.setAttributeNS(ns,'w:'+name,val);
function ensure(el:Element,name:string){
  const found=child(el,name);
  if(found)return found;
  const node=el.ownerDocument.createElementNS(ns,'w:'+name);
  el.append(node);
  return node;
}

async function changePart(editor:Editor,path:string,mutate:(root:Element)=>void){
  if(editor.getEditingMode()!=='editing'||editor.snapshot().documentProtection?.enforced)
    throw new Error('请在未受保护的编辑模式中修改样式');
  const expected=editor.getDocumentHandle();
  let total=0;
  const parts=unzipSync(new Uint8Array(await editor.save()),{filter(entry){
    total+=entry.originalSize;
    if(total>64*1024*1024||entry.name.includes('..')||entry.name.startsWith('/'))throw new Error('此文件无法安全编辑样式');
    return true;
  }});
  if(!parts[path])throw new Error('文档缺少标准样式或正文部件');
  const source=strFromU8(parts[path]);
  if(/<!DOCTYPE/i.test(source))throw new Error('不支持当前文档格式');
  const doc=new DOMParser().parseFromString(source,'application/xml');
  if(doc.querySelector('parsererror')||doc.documentElement.namespaceURI!==ns)throw new Error('文档格式不受支持');
  mutate(doc.documentElement);
  parts[path]=strToU8(new XMLSerializer().serializeToString(doc));
  const restore=rememberSelection(editor);
  if(!editor.exec({type:'replaceDocument',docx:zipSync(parts,{level:3}),expected}).ok)
    throw new Error('文档已变化或无法应用样式，请重新选择');
  restore();
}

export function updateWordStyle(editor:Editor,style:WordStyleSettings){
  return changePart(editor,styleFile,root=>{
    const all=children(root,'style');
    let node=all.find(s=>s.getAttributeNS(ns,'styleId')===style.id);
    if(!node){
      const heading=style.label.match(/^标题 ([1-4])$/);
      if(!heading&&style.label!=='正文')throw new Error('未找到该样式');
      node=ensureNewStyle(root,style.id);
      set(ensure(node,'name'),'val',heading?'heading '+heading[1]:'Normal');
      const normal=all.find(s=>s.getAttributeNS(ns,'type')==='paragraph'&&s.getAttributeNS(ns,'default')==='1');
      if(heading&&normal)set(ensure(node,'basedOn'),'val',normal.getAttributeNS(ns,'styleId')!);
      ensure(node,'qFormat');
      if(heading)set(ensure(ensure(node,'pPr'),'outlineLvl'),'val',String(Number(heading[1])-1));
    }
    if(node.getAttributeNS(ns,'type')!=='paragraph')throw new Error('该名称已被其他类型的样式使用');
    const props=ensure(node,'rPr');
    const fonts=ensure(props,'rFonts');
    for(const name of ['asciiTheme','hAnsiTheme','eastAsiaTheme'])fonts.removeAttributeNS(ns,name);
    for(const name of ['ascii','hAnsi','eastAsia'])set(fonts,name,style.family);
    set(ensure(props,'b'),'val',style.bold?'1':'0');
    set(ensure(props,'i'),'val',style.italic?'1':'0');
    const color=ensure(props,'color');
    for(const name of ['themeColor','themeTint','themeShade'])color.removeAttributeNS(ns,name);
    set(color,'val',style.color.replace('#','').toUpperCase());
    set(ensure(props,'sz'),'val',String(Math.round(style.size*2)));
  });
}

function ensureNewStyle(root:Element,id:string){
  const node=root.ownerDocument.createElementNS(ns,'w:style');
  set(node,'type','paragraph');
  set(node,'styleId',id);
  root.append(node);
  return node;
}

// Remove direct font attributes only from selected text. Paragraph styles,
// lists, spacing, comment anchors and unselected run fragments remain intact.
export async function resetCharacterStyle(editor:Editor){
  const range=editor.getSelectionRange();
  if(!range||editor.snapshot().selectionCollapsed)throw new Error('请先选中要恢复默认字体的文字');
  const rows=editor.getParagraphs();
  const a=rows.findIndex(r=>r.blockId===range.anchor.blockId);
  const b=rows.findIndex(r=>r.blockId===range.head.blockId);
  if(a<0||b<0)throw new Error('请选择普通正文文字');
  const reversed=a>b||(a===b&&range.anchor.offset>range.head.offset);
  const from=Math.min(a,b),to=Math.max(a,b);
  const start=reversed?range.head.offset:range.anchor.offset;
  const end=reversed?range.anchor.offset:range.head.offset;
  await changePart(editor,mainFile,root=>{
    const paragraphs=children(root,'p').filter(p=>{
      for(let n=p.parentElement;n;n=n.parentElement)if(n.localName==='txbxContent')return false;
      return true;
    });
    let changed=false;
    for(let i=from;i<=to;i++){
      const p=paragraphs[i];
      if(!p||!['body','tc'].includes(p.parentElement?.localName||'')||
         children(p,'t').map(t=>t.textContent).join('')!==rows[i].text||
         Array.from(p.children).some(c=>!['pPr','r','commentRangeStart','commentRangeEnd','bookmarkStart','bookmarkEnd'].includes(c.localName)))
        throw new Error('请避开链接、修订、域和内容控件');
      for(let parent=p.parentElement;parent;parent=parent.parentElement)if(parent.localName==='sdt')throw new Error('不支持修改控件内的文字');
      const left=i===from?start:0,right=i===to?end:rows[i].text.length;
      let pos=0;
      for(const run of Array.from(p.children).filter(c=>c.localName==='r')){
        const text=children(run,'t').map(t=>t.textContent).join('');
        const lo=Math.max(0,left-pos),hi=Math.min(text.length,right-pos);
        pos+=text.length;
        if(hi<=lo||!child(run,'rPr'))continue;
        if(Array.from(run.children).some(n=>!['t','rPr'].includes(n.localName))||children(run,'rPrChange').length)
          throw new Error('请避开复杂格式和已有修订');
        const segment=(value:string,reset=false)=>{
          const copy=run.cloneNode(false) as Element;
          const props=child(run,'rPr')!.cloneNode(true) as Element;
          if(reset){
            for(const name of ['rStyle','rFonts','b','bCs','i','iCs','strike','dstrike','color','sz','szCs','highlight','u','vertAlign','spacing','caps','smallCaps']){
              child(props,name)?.remove();
            }
          }
          if(props.childElementCount)copy.append(props);
          const t=ensure(copy,'t');
          t.setAttributeNS('http://www.w3.org/XML/1998/namespace','xml:space','preserve');
          t.textContent=value;
          return copy;
        };
        if(lo)run.before(segment(text.slice(0,lo)));
        run.before(segment(text.slice(lo,hi),true));
        if(hi<text.length)run.before(segment(text.slice(hi)));
        run.remove();
        changed=true;
      }
    }
    if(!changed)throw new Error('选中文字已使用默认段落字体');
  });
}
