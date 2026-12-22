/**
 * Safe Shadow DOM & dialog localizer for `<xlsx-editor>` (`ooxml-ui/xlsx`).
 * Fills untranslated accessibility/toolbar strings and corrects known `zh-CN`
 * mistranslations without touching worksheet cell values or formula inputs.
 */

const XLSX_EXACT_EN_TO_ZH: Record<string, string> = {
  'Formula Bar': '编辑栏',
  'Name Box': '名称框',
  'Defined names': '定义的名称',
  'Insert Function': '插入函数',
  Cancel: '取消',
  Enter: '确定',
  'Expand Formula Bar': '展开编辑栏',
  'Collapse Formula Bar': '收起编辑栏',
  'Select All': '全选工作表',
  'Scroll to the previous sheet': '向左滚动工作表',
  'Scroll to the next sheet': '向右滚动工作表',
  'New sheet': '新建工作表',
  Sheets: '工作表',
  Status: '状态栏',
  Zoom: '显示比例',
  Close: '关闭',
  'Drop Shadow': '阴影',
  'No Shadow': '无阴影',
  'Insert Shapes': '插入形状',
  'Shape Styles': '形状样式',
  'Shape Fill': '形状填充',
  'Shape Outline': '形状轮廓',
  'WordArt Styles': '艺术字样式',
  'Text Fill': '文本填充',
  'Text Outline': '文本轮廓',
  'Inner Shadow': '内部阴影',
  Glow: '发光',
  'No Glow': '无发光',
  'Soft Edges': '柔化边缘',
  'No Soft Edges': '无柔化边缘',
  'No Reflection': '无映像',
  'Picture Format': '图片格式',
  Adjust: '调整',
  'Original Color': '原图颜色',
  'Picture Styles': '图片样式',
  'Shape Format': '形状格式'
};

function isEditableCellOrInput(el: Element | null): boolean {
  if (!el) return true;
  const tag = el.tagName;
  if (tag === 'SCRIPT' || tag === 'STYLE') return true;
  if (tag === 'CANVAS') return true;
  if (el.closest('[data-formula-input], [data-cell-editor], [contenteditable="true"], [contenteditable=""]')) {
    return true;
  }
  return false;
}

function fixKnownMistranslation(textNode: Text, trimmed: string) {
  const parent = textNode.parentElement;
  if (!parent) return;
  if (trimmed === '外边框' && parent.closest('[role="tabpanel"], group, .group-label, button')) {
    // Inside Data tab's outline group, "Outline" was mistranslated as "外边框".
    const groupText = parent.closest('[role="tabpanel"]')?.getAttribute('aria-label') || '';
    if (groupText === '数据' || parent.classList.contains('group-label')) {
      textNode.nodeValue = textNode.nodeValue!.replace('外边框', '分级显示');
    }
  }
  if ((trimmed === '前' || trimmed === '后') && parent.tagName === 'OPTION') {
    const select = parent.closest('select');
    const aria = select?.getAttribute('aria-label') || select?.closest('label')?.textContent || '';
    if (aria.includes('垂直') || aria.includes('对齐')) {
      textNode.nodeValue = trimmed === '前' ? '顶端' : '底端';
    }
  }
}

export function localizeXlsxRoot(root: ParentNode) {
  const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT);
  let node: Node | null = walker.currentNode;
  while (node) {
    if (node.nodeType === Node.TEXT_NODE) {
      const parent = node.parentElement;
      if (parent && !isEditableCellOrInput(parent) && parent.tagName !== 'INPUT' && parent.tagName !== 'TEXTAREA') {
        const current = node.nodeValue || '';
        const trimmed = current.trim();
        if (trimmed) {
          const mapped = XLSX_EXACT_EN_TO_ZH[trimmed];
          if (mapped) node.nodeValue = current.replace(trimmed, mapped);
          else fixKnownMistranslation(node as Text, trimmed);
        }
      }
    } else if (node.nodeType === Node.ELEMENT_NODE) {
      const el = node as Element;
      if (!isEditableCellOrInput(el)) {
        for (const attr of ['aria-label', 'title', 'placeholder'] as const) {
          const val = el.getAttribute(attr);
          if (!val) continue;
          const trimmed = val.trim();
          const mapped = XLSX_EXACT_EN_TO_ZH[trimmed];
          if (mapped) el.setAttribute(attr, mapped);
          else if (trimmed === '外边框' && el.closest('[role="tabpanel"][aria-label="数据"]')) {
            el.setAttribute(attr, '分级显示');
          }
        }
      }
    }
    node = walker.nextNode();
  }
}

export function attachXlsxZhLocalizer(editor: HTMLElement): () => void {
  let scheduled = false;
  const runSweep = () => {
    scheduled = false;
    if (!editor.isConnected) return;
    if (editor.shadowRoot) localizeXlsxRoot(editor.shadowRoot);
    localizeXlsxRoot(editor);
  };
  const queueSweep = () => {
    if (scheduled) return;
    scheduled = true;
    requestAnimationFrame(runSweep);
  };

  const observers: MutationObserver[] = [];
  const observeTarget = (target: Node) => {
    const obs = new MutationObserver(queueSweep);
    obs.observe(target, {
      childList: true,
      subtree: true,
      characterData: true,
      attributes: true,
      attributeFilter: ['aria-label', 'title', 'placeholder']
    });
    observers.push(obs);
  };

  if (editor.shadowRoot) observeTarget(editor.shadowRoot);
  observeTarget(editor);
  queueSweep();

  return () => {
    for (const obs of observers) obs.disconnect();
  };
}
