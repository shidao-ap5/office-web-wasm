import {rememberSelection} from './wordSelection';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
import type {Editor} from '@docx-editor.dev/core';

const W='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const W14='http://schemas.microsoft.com/office/word/2010/wordml';
const W15='http://schemas.microsoft.com/office/word/2012/wordml';
const relPath='word/_rels/document.xml.rels';
const main='word/document.xml';
const types='[Content_Types].xml';
const list=(root:Element|Document,name:string,ns=W)=>Array.from(root.getElementsByTagNameNS(ns,name));
const wordId=(e:Element)=>e.getAttributeNS(W,'id')||'';
const newId=()=>((crypto.getRandomValues(new Uint32Array(1))[0]&0x7fffffff)||1).toString(16).padStart(8,'0').toUpperCase();
const textOf=(p:Element)=>list(p,'t').map(t=>t.textContent).join('');
const paragraphId=(c:Element)=>list(c,'p').at(-1)?.getAttributeNS(W14,'paraId')||'';
type Fragment={paragraph:number;start:number;length:number;source:string};
export type WordThread={
 fragments:Fragment[];pair?:string;rich?:boolean;
 id:string;key:string;kind:'comment'|'revision';author:string;date?:string;text:string;resolved:boolean;
 parentId?:string;readOnly:boolean;activatable:boolean;pageIndex:null;paragraph:number;quote:string;replacedText?:string;
};
type Range=NonNullable<ReturnType<Editor['getSelectionRange']>>;
export type ThreadAction=
 |{type:'new'|'suggest';range:Range;text:string}
 |{type:'edit'|'reply';key:string;text:string}
 |{type:'resolve'|'reopen'|'delete'|'accept'|'reject';key:string};

function readXml(data:Uint8Array){
 const xml=strFromU8(data);
 if(/<!DOCTYPE/i.test(xml))throw new Error('批注不支持含文档类型声明的 XML');
 const doc=new DOMParser().parseFromString(xml,'application/xml');
 if(doc.querySelector('parsererror'))throw new Error('无法解析文档批注');
 return doc;
}

function readPackage(buffer:ArrayBuffer,writing=false){
 let total=0;
 const parts=unzipSync(new Uint8Array(buffer),{filter(entry){
  total+=entry.originalSize;
  if(total>64*1024*1024||entry.name.startsWith('/')||entry.name.includes('..'))throw new Error('文档过大或包含异常路径');
  return writing||[main,relPath,types,'word/comments.xml','word/commentsExtended.xml'].includes(entry.name);
 }});
 if(!parts[main])throw new Error('不支持当前文档的批注格式');
 const doc=readXml(parts[main]);
 const paragraphs=list(doc,'p').filter(p=>{
  for(let parent=p.parentElement;parent;parent=parent.parentElement)if(parent.localName==='txbxContent')return false;
  return true;
 });
 const comments=parts['word/comments.xml']?readXml(parts['word/comments.xml']):document.implementation.createDocument(W,'w:comments');
 const extended=parts['word/commentsExtended.xml']?readXml(parts['word/commentsExtended.xml']):document.implementation.createDocument(W15,'w15:commentsEx');
 const entries=list(comments,'comment');
 const byPid=new Map(entries.map(c=>[paragraphId(c),wordId(c)]));
 const metadata=new Map(list(extended,'commentEx',W15).map(e=>[e.getAttributeNS(W15,'paraId'),e]));
 const anchors=new Map<string,Element>();
 for(const tag of ['commentReference','commentRangeStart']){
  for(const a of list(doc,tag))anchors.set(wordId(a),a);
 }
 const ends=new Map(list(doc,'commentRangeEnd').map(n=>[wordId(n),n]));
 const positions=new Map(paragraphs.map((p,i)=>[p,i]));
 const items:WordThread[]=[];
 function point(node?:Element){
   let p=node;
   while(p&&p.localName!=='p')p=p.parentElement??undefined;
   if(!p||!node||!positions.has(p))return;
   let offset=0;
   for(const t of list(p,'t')){
     if(node.contains(t)||!(t.compareDocumentPosition(node)&Node.DOCUMENT_POSITION_FOLLOWING))break;
     offset+=t.textContent?.length??0;
   }
   return {index:positions.get(p)!,offset};
 }
 function anchorOf(node?:Element,end?:Element){
   const start=point(node);
   const finish=point(end)??start;
   const fragments:Fragment[]=[];
   if(start&&finish){
    for(let i=start.index;i<=finish.index;i++){
     const source=textOf(paragraphs[i]);
     const left=i===start.index?start.offset:0;
     const right=i!==finish.index?source.length:end?finish.offset:left+(node?.localName==='ins'?textOf(node).length:0);
     if(right>=left)fragments.push({paragraph:i,start:left,length:right-left,source});
    }
   }
   const quote=fragments.map(f=>f.source.slice(f.start,f.start+f.length)).join('\n').trim();
   return {paragraph:start?.index??-1,fragments,quote:quote||fragments[0]?.source||'',activatable:!!start,pageIndex:null};
 }
 for(const c of entries){
  const id=wordId(c),meta=metadata.get(paragraphId(c)),parent=meta?.getAttributeNS(W15,'paraIdParent');
  const parentId=parent?byPid.get(parent):undefined;
  items.push({id,key:'c:'+id,kind:'comment',author:c.getAttributeNS(W,'author')||'',date:c.getAttributeNS(W,'date')||undefined,
    text:list(c,'p').map(p=>Array.from(p.getElementsByTagNameNS(W,'*')).map(n=>n.localName==='br'?'\n':n.localName==='t'?n.textContent:'').join('')).join('\n'),resolved:['1','true','on'].includes(meta?.getAttributeNS(W15,'done')||''),
    parentId,readOnly:false,rich:Array.from(c.getElementsByTagName('*')).some(n=>n.namespaceURI!==W||!['p','r','t','br'].includes(n.localName)),
    ...anchorOf(anchors.get(parentId||id),ends.get(parentId||id))});
 }
 const revisions=new Map<string,Element>();
 for(const node of Array.from(doc.getElementsByTagNameNS(W,'*')).filter(e=>e.localName==='ins'||e.localName==='del')){
  const id=wordId(node),key=node.localName+':'+id;
  const deletion=node.localName==='del';
  const text=list(node,deletion?'delText':'t').map(t=>t.textContent).join('');
  const readOnly=!!node.closest('sdt')||node.parentElement?.localName!=='p'||!text||Array.from(node.children).some(c=>c.localName!=='r'||Array.from(c.children).some(t=>!['rPr',deletion?'delText':'t'].includes(t.localName)))||revisions.has(key);
  if(revisions.has(key)){const existing=items.find(i=>i.key===key);if(existing)existing.readOnly=true;continue}
  revisions.set(key,node);
  items.push({id,key,kind:'revision',author:node.getAttributeNS(W,'author')||'',date:node.getAttributeNS(W,'date')||undefined,
   text:deletion?'删除内容':text,replacedText:deletion?text:undefined,readOnly,resolved:false,...anchorOf(node)});
 }
 // A single replacement is a consecutive deletion and insertion with the same author and timestamp.
 const byKey=new Map(items.map(item=>[item.key,item]));
 const merged=new Set<string>();
 for(const item of items){
   if(!item.key.startsWith('del:')||item.readOnly||!item.date)continue;
   const next=revisions.get(item.key)?.nextElementSibling;
   if(next?.localName!=='ins'||next.namespaceURI!==W)continue;
   const partner=byKey.get('ins:'+wordId(next));
   if(!partner||partner.readOnly||partner.author!==item.author||partner.date!==item.date)continue;
   item.pair=partner.key;
   item.text=partner.text;
   item.fragments=partner.fragments;
   item.quote=partner.quote;
   merged.add(partner.key);
 }
 return {items:items.filter(i=>!merged.has(i.key)),parts,doc,paragraphs,comments,extended,entries,metadata,revisions};
}
export function readThreads(buffer:ArrayBuffer){return readPackage(buffer).items}

function ensurePart(parts:Record<string,Uint8Array>,name:string,type:string,mime:string){
 const rel=parts[relPath]?readXml(parts[relPath]):document.implementation.createDocument('http://schemas.openxmlformats.org/package/2006/relationships','Relationships');
 const content=readXml(parts[types]);
 const root=rel.documentElement;
 const existing=Array.from(root.children).find(el=>el.getAttribute('Type')===type);
 if(existing&&!([name,'/word/'+name].includes(existing.getAttribute('Target')||'')))throw new Error('此文档使用非标准批注路径，已保留原文件');
 if(!existing){
  const entry=rel.createElementNS(root.namespaceURI,'Relationship');
  entry.setAttribute('Id','rIdQY'+newId());entry.setAttribute('Type',type);entry.setAttribute('Target',name);
  root.append(entry);parts[relPath]=serialize(rel);
 }
 if(!Array.from(content.documentElement.children).some(el=>el.getAttribute('PartName')==='/word/'+name)){
  const entry=content.createElementNS(content.documentElement.namespaceURI,'Override');
  entry.setAttribute('PartName','/word/'+name);entry.setAttribute('ContentType',mime);
  content.documentElement.append(entry);parts[types]=serialize(content);
 }
}
function serialize(doc:Document){return strToU8(new XMLSerializer().serializeToString(doc))}
function paraFor(editor:Editor,paragraphs:Element[],blockId:string){
 const rows=editor.getParagraphs();
 const index=rows.findIndex(p=>p.blockId===blockId);
 const row=rows[index];
 const p=paragraphs[index];
 if(!p||!row||row.text!==textOf(p)||p.parentElement?.localName==='sdtContent')
   throw new Error('无法安全定位该选区，请选择普通正文段落');
 for(let parent=p.parentElement;parent;parent=parent.parentElement)
  if(parent.localName==='sdt'||parent.localName==='txbxContent')throw new Error('此处不支持批注');
 return {p,index};
}
// Place a marker between runs, splitting only plain text runs and retaining run properties.
function mark(p:Element,offset:number,marker:Element){
 let pos=0;
 for(const run of Array.from(p.children)){
  if(run.localName==='pPr')continue;
  const text=textOf(run);
  if(offset===pos){run.before(marker);return}
  if(pos+text.length>offset){
   if(run.localName!=='r'||Array.from(run.children).some(n=>!['t','rPr'].includes(n.localName)))
    throw new Error('请避开域、图片和链接选择文字');
   const split=offset-pos;
   const makeRun=(value:string)=>{
    const copy=run.cloneNode(false) as Element;
    for(const n of Array.from(run.children))if(n.localName==='rPr')copy.append(n.cloneNode(true));
    const t=run.ownerDocument.createElementNS(W,'w:t');
    t.setAttributeNS('http://www.w3.org/XML/1998/namespace','xml:space','preserve');
    t.textContent=value;copy.append(t);return copy;
   };
   run.replaceWith(makeRun(text.slice(0,split)),marker,makeRun(text.slice(split)));return;
  }
  pos+=text.length;
 }
 if(offset!==pos)throw new Error('选区已经改变，请重新选择');
 p.append(marker);
}
export async function writeThread(editor:Editor,author:string,action:ThreadAction){
 const expected=editor.getDocumentHandle();
 if(editor.getEditingMode()==='viewing'||editor.snapshot().documentProtection?.enforced)
   throw new Error('当前文档限制编辑');
 const pkg=readPackage(await editor.save(),true);
 const {entries,metadata,comments,extended,parts,doc,paragraphs,items,revisions}=pkg;
 if(doc.documentElement.namespaceURI!==W)throw new Error('仅支持常规 DOCX 文档');
 const item='key' in action?items.find(i=>i.key===action.key):undefined;
 if('key' in action&&!item)throw new Error('该批注已变化，请重新打开评论');
 const current=entries.find(c=>wordId(c)===item?.id);
 function meta(c:Element){
  const p=list(c,'p').at(-1);
  if(!p)throw new Error('无法读取批注段落');
  let pid=paragraphId(c);
  if(!pid){pid=newId();p.setAttributeNS(W14,'w14:paraId',pid)}
  let ex=metadata.get(pid);
  if(!ex){
    ex=extended.createElementNS(W15,'w15:commentEx');ex.setAttributeNS(W15,'w15:paraId',pid);
    extended.documentElement.append(ex);metadata.set(pid,ex);
  }
  return ex;
 }
 function body(c:Element,text:string){
   const pid=paragraphId(c)||newId();
   const p=comments.createElementNS(W,'w:p');p.setAttributeNS(W14,'w14:paraId',pid);
   const r=comments.createElementNS(W,'w:r');
   text.split('\n').forEach((line,i)=>{
    if(i)r.append(comments.createElementNS(W,'w:br'));
    const t=comments.createElementNS(W,'w:t');t.textContent=line;
    t.setAttributeNS('http://www.w3.org/XML/1998/namespace','xml:space','preserve');r.append(t);
   });
   p.append(r);c.replaceChildren(p);
 }
 if(action.type==='suggest'){
   const {anchor,head}=action.range;
   if(anchor.blockId!==head.blockId||/[\r\n]/.test(action.text))throw new Error('一次只能修订同一段中的文字');
   const {p}=paraFor(editor,paragraphs,anchor.blockId);
   const from=Math.min(anchor.offset,head.offset),to=Math.max(anchor.offset,head.offset);
   if(textOf(p).slice(from,to)===action.text)throw new Error('建议文字与原文相同');
   const fromMarker=doc.createElementNS(W,'w:commentRangeStart'),toMarker=doc.createElementNS(W,'w:commentRangeEnd');
   mark(p,to,toMarker);mark(p,from,fromMarker);
   const selected:Element[]=[];
   for(let n=fromMarker.nextElementSibling;n&&n!==toMarker;n=n.nextElementSibling){
    if(n.localName!=='r'||Array.from(n.children).some(c=>!['rPr','t'].includes(c.localName)))throw new Error('请避开批注、链接和已有修订选择普通文字');
    selected.push(n);
   }
   const style=(selected[0]||fromMarker.previousElementSibling||toMarker.nextElementSibling)?.getElementsByTagNameNS(W,'rPr')[0]?.cloneNode(true);
   const stamp=new Date().toISOString();
   function change(kind:string){
    const wrapper=doc.createElementNS(W,'w:'+kind);
    wrapper.setAttributeNS(W,'w:id',String(parseInt(newId(),16)));
    wrapper.setAttributeNS(W,'w:author',author);
    wrapper.setAttributeNS(W,'w:date',stamp);
    toMarker.before(wrapper);
    return wrapper;
   }
   if(selected.length){
     const del=change('del');
     for(const run of selected){
       for(const old of list(run,'t')){
         const t=doc.createElementNS(W,'w:delText');t.textContent=old.textContent;
         t.setAttributeNS('http://www.w3.org/XML/1998/namespace','xml:space','preserve');old.replaceWith(t);
       }
       del.append(run);
     }
   }
   if(action.text){
    const ins=change('ins'),run=doc.createElementNS(W,'w:r'),t=doc.createElementNS(W,'w:t');
    if(style)run.append(style);
    t.textContent=action.text;t.setAttributeNS('http://www.w3.org/XML/1998/namespace','xml:space','preserve');
    run.append(t);ins.append(run);
   }
   fromMarker.remove();toMarker.remove();
 }else if(action.type==='accept'||action.type==='reject'){
   for(const key of item?.pair?[action.key,item.pair]:[action.key]){
   const node=revisions.get(key);
   if(!node||item?.readOnly)throw new Error('仅支持普通文字插入和删除修订');
   for(let parent=node.parentElement;parent;parent=parent.parentElement)if(parent.localName==='sdt')throw new Error('无法处理控件内的修订');
   if((action.type==='accept')===(node.localName==='ins')){
    for(const old of list(node,'delText')){
     const t=doc.createElementNS(W,'w:t');t.textContent=old.textContent;
     t.setAttributeNS('http://www.w3.org/XML/1998/namespace','xml:space','preserve');old.replaceWith(t);
    }
    node.replaceWith(...Array.from(node.childNodes));
   }else node.remove();
   }
 }else{
   if(action.type==='new'||action.type==='reply'){
    const used=new Set(entries.map(wordId));
    let idx=0;while(used.has(String(idx)))idx++;
    const id=String(idx),c=comments.createElementNS(W,'w:comment');
    c.setAttributeNS(W,'w:id',id);c.setAttributeNS(W,'w:author',author);c.setAttributeNS(W,'w:date',new Date().toISOString());
    body(c,action.text);comments.documentElement.append(c);
    const ex=meta(c);
    const make=(name:string)=>{
     const n=doc.createElementNS(W,'w:'+name);n.setAttributeNS(W,'w:id',id);return n;
    };
    const reference=doc.createElementNS(W,'w:r');reference.append(make('commentReference'));
    if(action.type==='new'){
     const a=action.range.anchor,b=action.range.head;
     const first=paraFor(editor,paragraphs,a.blockId),last=paraFor(editor,paragraphs,b.blockId);
     const reverse=first.index>last.index||(first.index===last.index&&a.offset>b.offset);
     const finish=make('commentRangeEnd');
     mark(reverse?first.p:last.p,reverse?a.offset:b.offset,finish);
     mark(reverse?last.p:first.p,reverse?b.offset:a.offset,make('commentRangeStart'));
     finish.after(reference);
    }else{
     if(!current)throw new Error('原批注已移除');
     meta(current);ex.setAttributeNS(W15,'w15:paraIdParent',paragraphId(current));
     const parent=list(doc,'commentReference').find(n=>wordId(n)===wordId(current));
     if(!parent?.parentElement)throw new Error('无法定位原批注');
     parent.parentElement.after(reference);
    }
   }else if(current&&item){
    if((action.type==='delete'||action.type==='edit')&&item.author!==author)throw new Error('只能修改自己的评论');
    if(action.type==='edit'){
      if(item.rich)throw new Error('含格式或附件的批注请用回复补充，以保留原始内容');
      body(current,action.text);
    }
    else if(action.type==='delete'){
      const remove=new Set([item.id]);
      for(let i=0;i<entries.length;i++){
       const size=remove.size;
       for(const entry of items)if(entry.parentId&&remove.has(entry.parentId))remove.add(entry.id);
       if(size===remove.size)break;
      }
      if(items.some(c=>c.kind==='comment'&&remove.has(c.id)&&c.author!==author))
        throw new Error('讨论中已有其他成员的回复，可标为已解决以保留记录');
      for(const entry of entries)if(remove.has(wordId(entry))){metadata.get(paragraphId(entry))?.remove();entry.remove()}
      for(const tag of ['commentReference','commentRangeStart','commentRangeEnd'])
       for(const marker of list(doc,tag))if(remove.has(wordId(marker)))marker.remove();
    }else meta(current).setAttributeNS(W15,'w15:done',action.type==='resolve'?'1':'0');
   }
   ensurePart(parts,'comments.xml','http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments','application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml');
   ensurePart(parts,'commentsExtended.xml','http://schemas.microsoft.com/office/2011/relationships/commentsExtended','application/vnd.ms-word.commentsExtended+xml');
   parts['word/comments.xml']=serialize(comments);parts['word/commentsExtended.xml']=serialize(extended);
 }
 parts[main]=serialize(doc);
 const bytes=zipSync(parts,{level:3});
 const restore=rememberSelection(editor);
 if(!editor.exec({type:'replaceDocument',docx:bytes,expected}).ok)throw new Error('文档已变化或受保护，本次修改未写入');
 restore();
 return bytes.slice().buffer;
}

// The XML quote omits tracked deletions. Project accepted offsets back onto
// the rendered text so a deletion never shifts a later comment.
export function threadRanges(rows:ReturnType<Editor['getParagraphs']>,item:WordThread){
 const ranges:{blockId:string;start:number;length:number;key:string;description:string}[]=[];
 for(const fragment of item.fragments){
  const row=rows[fragment.paragraph];
  if(!row||row.acceptedText!==fragment.source)continue;
  for(const span of row.acceptedSpans){
   const from=Math.max(fragment.start,span.acceptedStart);
   const to=Math.min(fragment.start+fragment.length,span.acceptedStart+span.length);
   if(to<=from)continue;
   ranges.push({blockId:row.blockId,start:span.start+from-span.acceptedStart,length:to-from,
    key:item.key,description:item.author+'：'+item.text.slice(0,80)});
  }
 }
 return ranges;
}
