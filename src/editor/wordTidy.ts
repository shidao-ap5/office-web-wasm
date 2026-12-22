import type {Editor,EditorCommand} from '@docx-editor.dev/core';
import {ElMessage} from 'element-plus';

export const tidyOptions=['段落重排','智能格式整理','转为空段分割风格','删除空段','删除段首空格','删除空格','删除换行符','换行符转为回车','段落首行缩进2字符','段落首行缩进转为空格','增加空段'];

export function tidyParagraphs(editor:Editor,action:string){
 const range=editor.getSelectionRange();
 if(!range)return ElMessage.info('请先选中段落或将光标放在正文中');
 const all=editor.getParagraphs();
 const start=all.findIndex(p=>p.blockId===range.anchor.blockId);
 const end=all.findIndex(p=>p.blockId===range.head.blockId);
 if(start<0||end<0)return ElMessage.info('此功能仅支持文档正文');
 const from=Math.min(start,end),to=Math.max(start,end);
 const historyGroup=editor.beginHistoryGroup();
 const edit=(command:EditorCommand)=>{
  const result=editor.exec(command,{historyGroup});
  if(!result.ok)throw new Error('当前段落不允许此操作，已停止整理。可撤销已经应用的修改。');
 };
 const select=(blockId:string,offset:number,headOffset=offset,headId=blockId)=>{
   if(!editor.exec({type:'setSelection',range:{anchor:{blockId,offset},head:{blockId:headId,offset:headOffset}}}).ok)
    throw new Error('无法选择段落，已停止整理');
 };
 const lines=all.slice(from,to+1);
 try{
  if(lines.length>1000)return ElMessage.info('请分次选择，每次最多整理 1000 段');
  if(action==='段落首行缩进2字符'){
    edit({type:'setIndent',firstLine:Math.round((editor.snapshot().formatting?.fontSizePt??10.5)*40)});return;
  }
  if(action==='段落重排'){
    edit({type:'setAlignment',align:'justify'});
    edit({type:'setLineSpacing',rule:'multiple',value:1.5});
    edit({type:'setParagraphSpacing',beforePt:0,afterPt:0});
    return;
  }
  for(let i=to;i>=from;i--){
    const p=all[i],id=p.blockId;
    if(p.acceptedText!==p.text||p.text.includes('\uFFFC'))continue;
    if(action==='增加空段'||action==='转为空段分割风格'){
      if(action==='转为空段分割风格'&&(!p.text.trim()||!all[i+1]?.text.trim()))continue;
      select(id,p.text.length);
      edit({type:'replaceText',text:'\n'});
    }else if(action==='删除空段'){
      if(!p.text.trim()&&all[i+1]){
        const next=editor.getParagraphs()[i+1];
        if(next){select(id,0,0,next.blockId);edit({type:'replaceText',text:''})}
      }
    }else if(action==='段落首行缩进转为空格'){
      select(id,0);
      const format=editor.snapshot().formatting;
      const indent=format?.indent?.firstLine??0;
      if(indent<=0)continue;
      edit({type:'setIndent',firstLine:0});
      edit({type:'insertText',text:'　'.repeat(Math.max(1,Math.min(40,Math.round(indent/(20*(format?.fontSizePt||10.5))))))});
    }else{
      const regex=action==='删除段首空格'?/^[ \u3000]+/g:action==='删除空格'?/[ \u3000]+/g:action==='智能格式整理'?/^[ \u3000]+|[ \u3000]+$| {2,}/g:/\n/g;
      for(const match of Array.from(p.text.matchAll(regex)).toReversed()){
        const offset=match.index!;
        select(id,offset,offset+match[0].length);
        const inside=offset>0&&offset+match[0].length<p.text.length;
        edit({type:'replaceText',text:action==='换行符转为回车'?'\n':action==='智能格式整理'&&inside?' ':''});
      }
    }
  }
 }catch(err){ElMessage.warning((err as Error).message)}finally{historyGroup.end()}
}
