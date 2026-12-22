import { CircleHelp, type LucideIcon } from 'lucide-vue-next';
import { h, render } from 'vue';
import { ribbonIcon } from './officeRibbonIcon';
import { mountWorkbookIcon } from './workbookIcon';

const icons: Record<string, LucideIcon> = {
  $help: CircleHelp
};

const iconAliases: Record<string, string> = {
  方向: '纸张方向',
  大小: '纸张大小',
  分页符: '分页',
  打印预览: '打印文档',
  删除背景: '背景'
};

const fieldCaptions: Record<string, string> = {
  'page.fit-width': '宽度',
  'page.fit-height': '高度',
  'page.scale': '缩放'
};

function mountSourceIcon(button: HTMLElement, key: string, label: string) {
  const undoWorkbook = mountWorkbookIcon(button, key);
  if (undoWorkbook) return undoWorkbook;

  const source = ribbonIcon(iconAliases[label] ?? label);
  if (source) {
    const image = document.createElement('img');
    image.src = source;
    image.className = 'sheet-icon';
    image.alt = '';
    image.draggable = false;
    image.width = image.height = 16;
    button.prepend(image);
    return () => image.remove();
  }

  const icon = icons[key];
  if (!icon) return undefined;
  const container = document.createElement('span');
  container.style.display = 'contents';
  render(h(icon, { size: 16, strokeWidth: 1.7 }), container);
  button.prepend(container);
  return () => {
    render(null, container);
    container.remove();
  };
}

function shortTitle(value?: string | null) {
  if (!value) return '';
  return value
    .split('\n')[0]
    .split(/[：:]/)[0]
    .replace(/\s+/g, ' ')
    .replace(/\s*[(（](?:Ctrl|Shift|Alt|F\d)[^)）]*[)）]\s*$/i, '')
    .replace(/[⌄▾▼›]\s*$/u, '')
    .trim();
}

// Curated order keeps familiar commands together. Any remaining native controls
// are appended below, so every feature implemented by the editor stays visible.
// A label after "=" overrides the compact caption. "|" separates command groups.
const layouts: Record<string, string> = {
  home:
    'home.format-painter 清除 | home.paste home.cut home.copy | home.font-name home.font-size home.grow-font home.shrink-font | home.bold home.italic home.underline home.strikethrough home.font-color home.borders home.fill-color home.font-settings | home.align-left home.align-center home.align-right home.align-top home.align-middle home.align-bottom home.merge-center=合并 home.wrap-text=换行 home.indent-decrease home.indent-increase home.alignment-settings | home.number-format home.accounting home.comma home.percent home.decimal-decrease home.decimal-increase home.number-settings | home.cell-styles=样式 条件格式 home.format-as-table | cells.insert-split=插入 cells.delete-split=删除 格式 | home.autosum | 筛选 排序和筛选 | 冻结窗格 查找和选择 page.preview',
  insert:
    'insert.pivot-table=数据透视表 insert.table=表格 cells.insert-split=插入 格式 data.validation=数据验证 | 图片=图片 insert.shapes=形状 insert.text-box=文本框 insert.chart=图表 insert.link=链接 insert.symbol=符号 insert.object=对象 insert.comment=批注 insert.equation=公式',
  draw:
    'draw.select=选择 draw.lasso=套索选择 draw.eraser=橡皮擦 添加笔=添加笔 draw.touch=触摸绘图 | draw.ruler=标尺 | draw.ink-to-shape=转换为形状 draw.ink-to-math=转为公式 | draw.replay=墨迹重播',
  'page-layout':
    'page.themes=主题 page.theme-colors=颜色 page.theme-fonts=字体 page.theme-effects=主题效果 | 页边距 方向 大小 打印区域 分页符 page.preview=打印预览 page.print-titles=打印标题 page.background=背景 page.background-delete=删除背景 page.setup=页面设置 | page.fit-width page.fit-height page.scale | page.gridlines-view=网格线 page.gridlines-print=打印网格线 page.headings-view=行列标题 page.headings-print=打印行列标题 | arrange.forward=上移一层 arrange.backward=下移一层 arrange.selection-pane=选择窗格 对齐 组合 旋转',
  data:
    '获取数据 insert.pivot-table=数据透视表 | data.filter=筛选 排序和筛选 data.sort-asc 升序排序 data.sort-desc 降序排序 data.sort-custom=自定义排序 条件格式 data.validation=数据验证 data.remove-duplicates=删除重复项 data.flash-fill=快速填充 data.queries-connections=查询和连接 data.edit-links=编辑链接 data.refresh-all=全部刷新 | data.text-to-columns=分列 模拟分析 data.forecast-sheet=预测工作表 data.consolidate=合并计算 data.advanced-filter=高级筛选 | data.filter-clear=清除筛选 data.filter-reapply=重新应用 | data.group=组合 data.ungroup=取消组合 data.subtotal=小计',
  formulas:
    'formulas.insert-function=插入函数 home.autosum=自动求和 formulas.recent=常用函数 | 财务 逻辑 文本 日期与时间 查找与引用 数学与三角函数 其他函数 | formulas.name-manager=名称管理 formulas.define-name=定义名称 formulas.use-in-formula=用于公式 formulas.create-from-selection=根据所选内容创建 formulas.calculate-now=重新计算 计算选项 | formulas.trace-precedents=追踪引用表格 formulas.trace-dependents=追踪从属表格 formulas.remove-arrows=移去箭头 formulas.show-formulas=显示公式 formulas.error-checking=错误检查 formulas.evaluate-formula=公式求值 formulas.watch-window=监视窗口 | formulas.calculate-sheet=计算工作表',
  review:
    'review.new-comment=新建批注 review.show-comments=显示批注 review.previous-comment=上一条 review.next-comment=下一条 review.delete-comment=删除批注 批注=批注选项 | review.protect-sheet=保护工作表 review.protect-workbook=保护工作簿 | review.spelling=拼写检查 review.statistics=工作簿统计 review.accessibility=辅助功能 review.thesaurus=同义词库 review.translate=翻译',
  view:
    '$eye=护眼模式 $cross=高亮行列 冻结窗格=冻结窗格 $full=全屏显示 view.zoom=显示比例 view.zoom-100=实际大小 view.zoom-selection=缩放选区 | page.gridlines-view=网格线 page.headings-view=行列标题 view.formula-bar=编辑栏 view.split=拆分 | view.normal=普通视图 view.page-break-preview=分页预览 view.page-layout=页面布局 view.sheet-view=工作表视图 view.custom-views=自定义视图',
  help:
    'help.shortcuts=快捷键 | help.feature-status=功能支持 help.help=帮助 help.training=培训 help.feedback=反馈 | $help=操作说明'
};

interface ToolEntry {
  node: HTMLElement;
  unit: HTMLElement;
  command: string;
  title: string;
  group: string;
}

function collectTools(panel: HTMLElement): ToolEntry[] {
  const entries: ToolEntry[] = [];
  const commands = new Set<string>();
  for (const node of panel.querySelectorAll<HTMLElement>('button,select,input')) {
    if (
      node.matches('.ribbon-caret,.ribbon-scroll-more,.ribbon-overflow-button') ||
      node.closest(
        '.sheet-history,.sheet-rail,.ribbon-popover,.xve-dialog,office-ui-dialog'
      )
    ) {
      continue;
    }
    const group = node.closest<HTMLElement>('.ribbon-group');
    if (!group) continue;
    const command = node.dataset.command || '';
    if (command && commands.has(command)) continue;
    const title =
      shortTitle(
        node.getAttribute('aria-label') ||
          node.getAttribute('title') ||
          node.dataset.labelKey ||
          node.textContent
      ) ||
      shortTitle(node.getAttribute('title')) ||
      command;
    if (!title && !command) continue;
    if (command) commands.add(command);
    const unit =
      node.closest<HTMLElement>('.ribbon-split,.ribbon-combo,office-ui-gallery') ?? node;
    entries.push({
      node,
      unit,
      command,
      title,
      group: group.dataset.label || group.getAttribute('aria-label') || ''
    });
  }
  return entries;
}

function nativeControlSignature(panel: HTMLElement) {
  return Array.from(
    panel.querySelectorAll<HTMLElement>(
      ':scope > .ribbon-group button, :scope > .ribbon-group select, :scope > .ribbon-group input'
    ),
    node =>
      [
        node.tagName,
        node.dataset.command || '',
        node.getAttribute('aria-label') || '',
        node.getAttribute('title') || '',
        node.dataset.labelKey || ''
      ].join('\u0001')
  ).join('\u0002');
}

export function installWorkbookRibbon(root: ShadowRoot) {
  let active: HTMLElement | undefined;
  let groupSignature = '';
  let restore: Array<() => void> = [];
  const surface = root.host as HTMLElement;
  const workspace = surface.closest('.office-shell') ? document.documentElement : surface;

  function reset() {
    for (const undo of restore.toReversed()) {
      try {
        undo();
      } catch {
        // The editor may already have replaced the original node during a reload.
      }
    }
    restore = [];
    groupSignature = '';
  }

  function update(panel?: HTMLElement) {
    if (active === panel) {
      if (
        !panel ||
        !panel.querySelector(':scope > .sheet-rail') ||
        nativeControlSignature(panel) === groupSignature
      ) {
        return;
      }
    }
    reset();
    active = panel;
    if (!panel) return;

    const id = panel.dataset.tab ?? '';
    const entries = collectTools(panel);
    const usedEntries = new Set<ToolEntry>();
    const consumedCustom = new Set<string>();
    const rail = document.createElement('div');
    rail.className = 'sheet-rail';
    const language = id === 'draw' || id === 'page-layout';

    const addSeparator = () => {
      if (rail.lastElementChild instanceof HTMLElement && rail.lastElementChild.matches('i')) return;
      if (rail.childElementCount) rail.append(document.createElement('i'));
    };

    const findEntry = (key: string) => {
      for (const entry of entries) {
        if (usedEntries.has(entry)) continue;
        if (
          entry.command === key ||
          entry.title === key ||
          entry.group === key ||
          entry.node.textContent?.trim() === key
        ) {
          return entry;
        }
      }
      return undefined;
    };

    const addEntry = (entry: ToolEntry, caption = '', forceLabel = false) => {
      if (usedEntries.has(entry)) return;
      usedEntries.add(entry);
      if (rail.contains(entry.unit)) return;

      const marker = document.createComment('toolbar');
      entry.unit.before(marker);
      const item = document.createElement('div');
      item.className = 'sheet-tool';
      item.dataset.tool = entry.command || entry.title;

      const fieldCaption = fieldCaptions[entry.command];
      if (fieldCaption) {
        const label = document.createElement('span');
        label.className = 'field-caption';
        label.textContent = fieldCaption;
        item.append(label);
      }

      const isButton = entry.node.matches('button');
      const wasHidden = entry.node.hasAttribute('hidden');
      const wasResponsiveHidden = entry.node.hasAttribute('data-xve-hidden');
      if (wasHidden) entry.node.removeAttribute('hidden');
      if (wasResponsiveHidden) entry.node.removeAttribute('data-xve-hidden');
      if (wasHidden || wasResponsiveHidden) {
        restore.push(() => {
          if (wasHidden) entry.node.setAttribute('hidden', '');
          if (wasResponsiveHidden) entry.node.setAttribute('data-xve-hidden', '');
        });
      }
      const mountedIcon = isButton
        ? mountSourceIcon(entry.node, entry.command || entry.title, entry.title)
        : undefined;
      if (mountedIcon) restore.push(mountedIcon);

      const labelText =
        caption ||
        entry.title ||
        entry.node.textContent?.replace(/\s+/g, ' ').trim() ||
        '';
      const hasIcon =
        Boolean(mountedIcon) ||
        Boolean(
          entry.node.querySelector(
            ':scope > img.sheet-icon, :scope > svg:not([data-icon="caret"]), :scope > .glyph svg'
          )
        );
      const shouldShowLabel =
        isButton &&
        Boolean(labelText) &&
        (Boolean(caption) || forceLabel || language || !hasIcon);
      if (shouldShowLabel) {
        const label = document.createElement('span');
        label.className = 'tool-name';
        label.textContent = labelText;
        entry.node.append(label);
        restore.push(() => label.remove());
      }

      const caret = entry.unit.querySelector<HTMLElement>('button.ribbon-caret');
      if (caret) {
        const undoCaret = mountWorkbookIcon(caret, 'caret');
        if (undoCaret) restore.push(undoCaret);
      }

      item.append(entry.unit);
      if (entry.command === 'page.scale') {
        const unit = document.createElement('span');
        unit.className = 'field-unit';
        unit.textContent = '%';
        item.append(unit);
      }
      rail.append(item);
      restore.push(() => marker.replaceWith(entry.unit));
    };

    for (const token of (layouts[id] || '').split(' ')) {
      if (!token) continue;
      const [rawKey, caption = ''] = token.split('=');
      if (rawKey === '|') {
        addSeparator();
        continue;
      }
      if (rawKey.startsWith('$')) {
        const button = document.createElement('button');
        button.type = 'button';
        button.textContent = caption || rawKey.slice(1);
        const iconCleanup = mountSourceIcon(button, rawKey, caption || rawKey.slice(1));
        if (iconCleanup) restore.push(iconCleanup);
        consumedCustom.add(caption || button.textContent);
        if (rawKey === '$help') {
          button.setAttribute('aria-haspopup', 'dialog');
          const dialog = document.createElement('dialog');
          dialog.className = 'sheet-help';
          dialog.setAttribute('aria-label', '表格使用帮助');
          dialog.innerHTML = `<h2>表格使用帮助</h2>
            <h3>复制格式</h3><p>先选中源单元格，单击格式刷后点选或拖选目标。双击格式刷可连续使用，再次单击或按 Esc 退出。</p>
            <h3>全部工具</h3><p>所有页签和页面布局工具都已直接显示；工具栏较宽时可横向滚动。右键单击单元格、行号、列标或工作表标签，可查看对应操作。</p>
            <h3>调整视图</h3><p>使用底部的缩放控件调整显示比例。在「视图」中可冻结窗格、显示网格线或高亮行列。</p>
            <form method="dialog"><button type="submit">知道了</button></form>`;
          root.append(dialog);
          button.onclick = () => dialog.showModal();
          restore.push(() => dialog.remove());
        } else {
          const mode = rawKey === '$eye' ? 'eye-comfort' : rawKey === '$cross' ? 'focus-cross' : '';
          const sync = () =>
            button.setAttribute(
              'aria-pressed',
              String(mode ? surface.classList.contains(mode) : document.fullscreenElement === workspace)
            );
          button.onclick = async () => {
            if (mode) surface.classList.toggle(mode);
            else if (document.fullscreenElement === workspace) await document.exitFullscreen();
            else await workspace.requestFullscreen();
            sync();
          };
          document.addEventListener('fullscreenchange', sync);
          restore.push(() => document.removeEventListener('fullscreenchange', sync));
          sync();
        }
        const item = document.createElement('div');
        item.className = 'sheet-tool';
        item.dataset.tool = rawKey;
        item.append(button);
        rail.append(item);
        continue;
      }

      const entry = findEntry(rawKey);
      if (entry) addEntry(entry, caption, language && Boolean(caption));
    }

    let previousGroup = '';
    for (const entry of entries) {
      if (usedEntries.has(entry)) continue;
      if (consumedCustom.has(entry.title)) {
        usedEntries.add(entry);
        continue;
      }
      if (entry.group && entry.group !== previousGroup) {
        addSeparator();
        previousGroup = entry.group;
      }
      addEntry(entry, '', language);
    }

    if (rail.firstElementChild instanceof HTMLElement && rail.firstElementChild.matches('i')) {
      rail.firstElementChild.remove();
    }
    if (rail.lastElementChild instanceof HTMLElement && rail.lastElementChild.matches('i')) {
      rail.lastElementChild.remove();
    }

    panel.prepend(rail);
    panel.classList.add('has-rail');
    restore.push(() => {
      rail.remove();
      panel.classList.remove('has-rail');
    });
    groupSignature = nativeControlSignature(panel);
  }

  return {
    update,
    dispose: reset
  };
}
