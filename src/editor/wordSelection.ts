import type { Editor } from '@docx-editor.dev/core';

// Replacing the package can regenerate block ids. Restore a selection only if the
// same paragraphs still have the same model text in the replacement.
export function rememberSelection(editor:Editor) {
  const selection=editor.getSelectionRange();
  if(!selection)return ()=>{};
  const rows=editor.getParagraphs();
  const point=(p:typeof selection.head)=>{
    const index=rows.findIndex(row=>row.blockId===p.blockId);
    return {index,text:rows[index]?.text,offset:p.offset};
  };
  const start=point(selection.anchor);
  const end=point(selection.head);
  return ()=>{
    const current=editor.getParagraphs();
    const a=current[start.index],b=current[end.index];
    if(!a||!b||a.text!==start.text||b.text!==end.text)return;
    editor.exec({type:'setSelection',range:{
      anchor:{blockId:a.blockId,offset:start.offset},head:{blockId:b.blockId,offset:end.offset}
    }});
  };
}
