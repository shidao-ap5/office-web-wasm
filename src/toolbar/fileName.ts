/** Only rename the exported copy. Keep the original Office file format. */
export function exportName(value: string, original: string): string {
  const ext = original.match(/\.(docx|xlsx|pptx)$/i)?.[0];
  if (!ext) throw new Error('无法识别文件类型');
  const base = value.trim().replace(/\.(docx|xlsx|pptx)$/i, '').trim();
  if (!base || /[. ]$/.test(base) || /[\\/:*?"<>|\u0000-\u001f]/.test(base)) {
    throw new Error('请输入有效的文件名，不能包含路径或特殊字符');
  }
  if (/^(con|prn|aux|nul|com[1-9]|lpt[1-9])(\.|$)/i.test(base)) throw new Error('请避开系统保留名称');
  if (new TextEncoder().encode(base + ext).length > 255) throw new Error('文件名过长，请缩短后再试');
  return base + ext;
}
