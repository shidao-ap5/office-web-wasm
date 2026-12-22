import icons from './officeRibbonIcons.json';
import { workbookIcon } from './workbookIcon';

// SVG styles are scoped to their image to avoid conflicts with document drawings.
const sources = new Map<string, string>(
  Object.entries(icons).map(([name, svg]) => [name, 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svg)])
);
const aliases: Record<string, string> = {
  连页: '单页',
  拼写检查: '校对',
  查找替换: '查找和替换',
  开始跟踪修订: '修订',
  停止跟踪修订: '修订'
};
export function ribbonIcon(name = '') {
  if (name.startsWith('格式刷')) return sources.get('格式刷');
  if (name === '增大字号' || name === '减小字号')
    return workbookIcon(name === '增大字号' ? 'home.grow-font' : 'home.shrink-font');
  return sources.get(aliases[name] ?? name);
}
const commands: Record<string, string> = {
  formatPainter: '格式刷',
  newSlide: '新建幻灯片',
  layout: '版式',
  section: '节',
  bold: '加粗',
  italic: '斜体',
  underline: '下划线',
  strikethrough: '删除线',
  increaseFontSize: '增大字号',
  decreaseFontSize: '减小字号',
  clearFormatting: '清除格式',
  fontColor: '字体颜色',
  highlightColor: '突出显示',
  bullets: '项目符号',
  numbering: '编号',
  decreaseIndent: '减少缩进',
  increaseIndent: '增加缩进',
  alignLeft: '左对齐',
  alignRight: '右对齐',
  alignCenter: '居中',
  justify: '两端对齐',
  lineSpacing: '行距',
  columns: '分栏',
  shapes: '形状',
  arrange: '排列',
  shapeFill: '填充',
  shapeOutline: '轮廓',
  find: '查找和替换',
  table: '表格',
  pictures: '图片',
  chart: '图表',
  link: '链接',
  comment: '评论',
  textBox: '文本框',
  headerFooter: '页眉页脚',
  dateTime: '日期',
  slideNumber: '页码',
  equation: '公式',
  symbol: '符号',
  media: '视频',
  newComment: '评论',
  showComments: '评论',
  previous: '上一条',
  next: '下一条',
  spelling: '校对',
  normal: '普通视图',
  slideSorter: '幻灯片浏览',
  outline: '大纲',
  slideMaster: '母版视图',
  ruler: '标尺',
  fromBeginning: '播放',
  fromCurrent: '从当前页',
  record: '录制',
  rehearseTimings: '排练计时'
};
// Keep native controls and keyboard bindings. Replace only the leading glyph.
export function installDeckIcons(panel?: HTMLElement | null) {
  if (!panel) return;
  const targets = panel.querySelectorAll<HTMLElement>('[data-ribbon-control],.deck-quick button');
  for (const el of targets) {
    const key = el.dataset.ribbonControl?.split('.').pop();
    const button = el.matches('button') ? el : (el.querySelector('button') ?? el.shadowRoot?.querySelector('button'));
    const svg = button?.querySelector<SVGElement>(':scope > svg:first-child, .glyph > svg:first-child');
    if (!svg || !button) continue;
    const src = ribbonIcon(key ? commands[key] : el.dataset.deckIcon === 'present' ? '从当前页' : button.title);
    if (!src || (svg.dataset.ribbonSrc === (key ?? '') && svg.style.backgroundImage)) continue;
    svg.dataset.ribbonSrc = key ?? '';
    for (const node of svg.children) {
      if (node instanceof SVGElement) node.style.visibility = 'hidden';
    }
    svg.style.background = 'center / contain no-repeat url("' + src + '")';
    svg.style.setProperty('width', '16px', 'important');
    svg.style.setProperty('height', '16px', 'important');
  }
}
