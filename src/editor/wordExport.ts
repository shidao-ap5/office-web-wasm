import type { Editor } from '@docx-editor.dev/core';

const paint = () => new Promise<void>(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve())));

/** Capture one rendered sheet at a time, including pages outside the virtual viewport. */
export async function renderWordPages(root: HTMLElement, editor: Editor, pdf: boolean, progress: (text:string)=>void, requestedPage?:number) {
  const view = root.querySelector<HTMLElement>('[data-testid="docx-editor-scroll"]');
  if(!view) throw new Error('文档尚未就绪');
  const top = view.scrollTop;
  const left = view.scrollLeft;
  const vp = editor.getCurrentPage('viewport');
  const current = Math.max(1, requestedPage ?? (vp > 0 ? vp : 1));
  const end = pdf ? editor.getTotalPages() : current;
  const {default: capture} = await import('html2canvas-pro');
  const Pdf = pdf ? (await import('jspdf')).jsPDF : null;
  let output: import('jspdf').jsPDF | undefined;
  try {
    for(let i=pdf?1:current;i<=end;i++){
      progress('正在导出第 '+i+' / '+end+' 页');
      if(!root.isConnected || !editor.scrollToPage(i)) throw new Error('无法定位第 '+i+' 页');
      await paint();
      const pages = Array.from(view.querySelectorAll<HTMLElement>('.docx-page'));
      const sheet = pages.length === editor.getTotalPages() ? pages[i-1] : pages.find(p=>{
        const rect=p.getBoundingClientRect();
        const bounds=view.getBoundingClientRect();
        return rect.top <= bounds.top + bounds.height / 2 && rect.bottom >= bounds.top + bounds.height / 2;
      });
      if(!sheet || !sheet.childElementCount || (pages.length!==editor.getTotalPages() && editor.getCurrentPage('viewport')!==i))
        throw new Error('第 '+i+' 页未完整加载，请在 100% 缩放下重试');
      const zoom=editor.getZoom();
      const rect=sheet.getBoundingClientRect();
      const renderedBg = getComputedStyle(sheet).backgroundColor;
      const bgColor = renderedBg && renderedBg !== 'rgba(0, 0, 0, 0)' && renderedBg !== 'transparent' ? renderedBg : '#ffffff';
      const canvas=await capture(sheet,{scale:(requestedPage?1:2)/zoom,
        onclone:doc=>{doc.querySelectorAll('.word-canvas.soothing').forEach(node=>node.classList.remove('soothing'))},
        backgroundColor:bgColor,logging:false,allowTaint:false});
      if(!Pdf) return await new Promise<Blob>((resolve,reject)=>canvas.toBlob(b=>b?resolve(b):reject(new Error('图片生成失败'))));
      const size:[number,number]=[rect.width*.75/zoom,rect.height*.75/zoom];
      const orientation=size[0]>size[1]?'landscape':'portrait';
      if(!output) output=new Pdf({orientation,unit:'pt',format:size,compress:true});
      else output.addPage(size,orientation);
      output.addImage(canvas.toDataURL('image/jpeg',.96),'JPEG',0,0,size[0],size[1]);
      canvas.width=canvas.height=0;
    }
    if(!output)throw new Error('未找到可导出的页面');
    return output.output('blob');
  } finally {
    view.scrollTo(left,top);
  }
}
