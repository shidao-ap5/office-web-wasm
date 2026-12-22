/**
 * Complete missing and hardcoded-English strings in `pptx-vue-viewer` and `ooxml-ui/pptx`,
 * plus a safe DOM/attribute localizer that skips slide artwork and user-editable text.
 */

export const PPTX_EXTRA_ZH_CN: Record<string, string> = {
  'pptx.masterView.collapse': '收起母版视图',
  'pptx.insert.cameo': '演示者相机',
  'pptx.inspector.smartArt': '智能图形 (SmartArt)',
  'pptx.elementType.smartArt': '智能图形',
  'pptx.compare.elementType.smartArt': '智能图形',
  'pptx.ribbon.smartArt': '智能图形'
};

export const PPTX_EXACT_EN_TO_ZH: Record<string, string> = {
  // Dialogs & navigation
  'Header & footer': '页眉和页脚',
  'Summary Zoom': '摘要缩放',
  'Export cancelled': '已取消导出',
  'Export stage not ready': '导出画布尚未就绪',
  'Finish the current text input before saving.': '请先完成当前文字编辑后再保存。',
  Slide: '幻灯片',
  Status: '状态栏',
  W: '宽',
  H: '高',
  Module: '模块',
  Presenter: '演讲者',

  // Action buttons
  'Back / Previous': '上一张',
  'Forward / Next': '下一张',
  'Home / First': '第一张',
  'End / Last': '最后一张',
  Return: '返回上一张',
  Home: '首页',
  Help: '帮助',
  Information: '信息',
  Document: '文档',
  Sound: '声音',
  Movie: '视频',
  Custom: '自定义',

  // Language options & ribbon menus
  English: '英语',
  French: '法语',
  Spanish: '西班牙语',
  German: '德语',
  'Chinese (Simplified)': '简体中文',
  Japanese: '日语',
  Korean: '韩语',
  Slides: '幻灯片',
  Insert: '插入',
  Format: '格式',
  Comments: '批注',
  Notes: '备注',
  Arrange: '排列',
  'Subtitle Settings': '字幕设置',
  'Connected services': '已连接服务',
  'Link your storage to open and save files from every app.': '绑定云存储以便打开和保存文稿。',

  // Bullets & lists
  'Filled Round Bullets': '实心圆点',
  'Hollow Round Bullets': '空心圆点',
  'Filled Square Bullets': '实心方块',
  'Hollow Square Bullets': '空心方块',
  'Star Bullets': '星形符号',
  'Arrow Bullets': '箭头符号',
  'Checkmark Bullets': '勾选符号',

  // Table borders, layout & tips
  'Bottom Border': '下框线',
  'Top Border': '上框线',
  'Left Border': '左框线',
  'Right Border': '右框线',
  'No Border': '无框线',
  'All Borders': '所有框线',
  'Outside Borders': '外侧框线',
  'Inside Borders': '内部框线',
  'Inside Horizontal Border': '内部水平框线',
  'Inside Vertical Border': '内部垂直框线',
  'Diagonal Down Border': '右斜下框线',
  'Diagonal Up Border': '右斜上框线',
  Normal: '常规',
  None: '无',
  Narrow: '窄边距',
  Wide: '宽边距',
  'View Gridlines': '查看网格线',
  'Delete Rows': '删除行',
  'Delete Columns': '删除列',
  'Insert Above': '在上方插入',
  'Insert Below': '在下方插入',
  'Insert Left': '在左侧插入',
  'Insert Right': '在右侧插入',
  'Merge Cells': '合并单元格',
  'Split Cells': '拆分单元格',
  'Distribute Rows': '平均分布各行',
  'Distribute Columns': '平均分布各列',
  'Align Left': '左对齐',
  Center: '水平居中',
  'Align Right': '右对齐',
  'Align Top': '顶端对齐',
  'Center Vertically': '垂直居中',
  'Align Bottom': '底端对齐',
  'Table Size': '表格尺寸',
  'Best Match for Document': '匹配文档配色',
  Horizontal: '水平分布',
  Stacked: '堆叠样式',
  'Select cells in the table to use this command': '请先选中表格单元格再执行此命令',
  'Not available yet in this viewer': '当前查看器暂不支持此项操作',
  'Set this in the Inspector while the table is selected': '选中表格后请在右侧属性面板中调整',
  'Click or drag cells in the table to select them': '单击或拖拽表格单元格即可选中',

  // SmartArt, charts & layout presets
  Text: '文本',
  Title: '标题',
  Subtitle: '副标题',
  Content: '正文内容',
  'Speaker Notes': '演讲者备注',
  Darken: '深色变换',
  Desaturate: '低饱和度',
  Lighten: '浅色变换',
  'Complementary Color': '互补色',
  'Complementary Color 2': '互补色 2',
  'Contrasting Color': '对比色',
  Frequency: '频数',
  Funnel: '漏斗图',
  Sales: '销售额',
  Sunburst: '旭日图',
  'Series 1': '系列 1',
  'Chart Title': '图表标题',
  SmartArt: '智能图形',
  Cameo: '演示者相机',
  Layouts: '版式'
};

const ELEMENT_TYPE_ZH: Record<string, string> = {
  shape: '形状',
  picture: '图片',
  image: '图片',
  table: '表格',
  chart: '图表',
  group: '组合图形',
  smartArt: '智能图形',
  connector: '连接线',
  text: '文本框',
  textbox: '文本框',
  video: '视频',
  audio: '音频',
  ink: '墨迹',
  equation: '公式',
  ole: '嵌入对象',
  media: '媒体'
};

export function translatePptxUiText(raw: string): string {
  const trimmed = raw.trim();
  if (!trimmed) return raw;
  const exact = PPTX_EXACT_EN_TO_ZH[trimmed];
  if (exact) return raw.replace(trimmed, exact);

  const phMatch = /^(\d+)\s+placeholders?$/i.exec(trimmed);
  if (phMatch) return raw.replace(trimmed, `${phMatch[1]} 个占位符`);

  const elMatch = /^(\d+)\s+elements?$/i.exec(trimmed);
  if (elMatch) return raw.replace(trimmed, `${elMatch[1]} 个元素`);

  const chMatch = /^(\d+)\s+changes?$/i.exec(trimmed);
  if (chMatch) return raw.replace(trimmed, `${chMatch[1]} 处更改`);

  const bareType = ELEMENT_TYPE_ZH[trimmed];
  if (bareType) return raw.replace(trimmed, bareType);

  const prefixedType = /^(\d+)\s*(shape|picture|image|table|chart|group|smartArt|connector|text|textbox|video|audio|ink|equation|ole|media)$/i.exec(
    trimmed
  );
  if (prefixedType) {
    const key = Object.keys(ELEMENT_TYPE_ZH).find(k => k.toLowerCase() === prefixedType[2].toLowerCase());
    if (key) return raw.replace(trimmed, `${prefixedType[1]} · ${ELEMENT_TYPE_ZH[key]}`);
  }

  return raw;
}

function shouldSkipElement(el: Element | null): boolean {
  if (!el) return true;
  const tag = el.tagName;
  if (tag === 'SCRIPT' || tag === 'STYLE' || tag === 'SVG' || tag === 'TEXTAREA' || tag === 'INPUT') {
    return true;
  }
  if (el.closest('[data-pptx-viewport], svg, [contenteditable="true"], [contenteditable=""]')) {
    return true;
  }
  return false;
}

export function localizePptxDom(root: ParentNode) {
  const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT);
  let node: Node | null = walker.currentNode;
  while (node) {
    if (node.nodeType === Node.TEXT_NODE) {
      const parent = node.parentElement;
      if (parent && !shouldSkipElement(parent)) {
        const current = node.nodeValue || '';
        const next = translatePptxUiText(current);
        if (next !== current) node.nodeValue = next;
      }
    } else if (node.nodeType === Node.ELEMENT_NODE) {
      const el = node as Element;
      if (!shouldSkipElement(el)) {
        for (const attr of ['aria-label', 'title', 'placeholder'] as const) {
          const val = el.getAttribute(attr);
          if (!val) continue;
          const next = translatePptxUiText(val);
          if (next !== val) el.setAttribute(attr, next);
        }
      }
    }
    node = walker.nextNode();
  }
}

export function attachPptxZhLocalizer(host: HTMLElement): () => void {
  let scheduled = false;
  const sweep = () => {
    scheduled = false;
    if (!host.isConnected) return;
    localizePptxDom(host);
    // Also sweep teleported pptx-vue-viewer popups/dialogs/menus attached to body
    for (const portal of Array.from(document.body.children)) {
      if (
        portal instanceof HTMLElement &&
        !portal.classList.contains('qy-studio-editor') &&
        !portal.classList.contains('el-overlay') &&
        (portal.className.includes('pptx') ||
          portal.querySelector('[class*="pptx-vue"], [data-pptx-ui]') ||
          portal.matches('[role="dialog"], [role="menu"]'))
      ) {
        localizePptxDom(portal);
      }
    }
  };
  const queueSweep = () => {
    if (scheduled) return;
    scheduled = true;
    requestAnimationFrame(sweep);
  };

  const hostObserver = new MutationObserver(queueSweep);
  hostObserver.observe(host, {
    childList: true,
    subtree: true,
    characterData: true,
    attributes: true,
    attributeFilter: ['aria-label', 'title', 'placeholder']
  });

  const bodyObserver = new MutationObserver(queueSweep);
  bodyObserver.observe(document.body, { childList: true });

  queueSweep();
  return () => {
    hostObserver.disconnect();
    bodyObserver.disconnect();
  };
}
