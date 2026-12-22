// 预览器按列表读取主题线型，且会遍历默认文字样式。新建和导出使用同一套定义。
const lineStyle = (width: number) =>
  `<a:ln w="${width}"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>`;

export const PPTX_LINE_STYLES = `<a:lnStyleLst>${[9525, 25400, 38100].map(lineStyle).join('')}</a:lnStyleLst>`;
export const PPTX_DEFAULT_TEXT_STYLE =
  '<p:defaultTextStyle><a:defPPr><a:defRPr lang="zh-CN"/></a:defPPr></p:defaultTextStyle>';

// 仅在内存中补齐旧版模板生成的样式，下载、保存仍使用原文件。
export async function pptxPreviewBuffer(source: Blob, entries: Record<string, Uint8Array>): Promise<ArrayBuffer> {
  const app = entries['docProps/app.xml'];
  const theme = entries['ppt/theme/theme1.xml'];
  const presentation = entries['ppt/presentation.xml'];
  const decoder = new TextDecoder();
  if (!app || !theme || !presentation || !decoder.decode(app).includes('<Application>Office Web</Application>')) {
    return source.arrayBuffer();
  }

  const legacyLines = `<a:lnStyleLst>${lineStyle(9525)}</a:lnStyleLst>`;
  const themeXml = decoder.decode(theme);
  if (!themeXml.includes(legacyLines)) return source.arrayBuffer();

  const presentationXml = decoder.decode(presentation);
  const { strToU8, zipSync } = await import('fflate');
  const updated: Record<string, Uint8Array> = {
    ...entries,
    'ppt/theme/theme1.xml': strToU8(themeXml.replace(legacyLines, PPTX_LINE_STYLES))
  };
  if (!presentationXml.includes('<p:defaultTextStyle')) {
    updated['ppt/presentation.xml'] = strToU8(
      presentationXml.replace('</p:presentation>', `${PPTX_DEFAULT_TEXT_STYLE}</p:presentation>`)
    );
  }
  const bytes = zipSync(updated, { level: 0 });
  return bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
}
