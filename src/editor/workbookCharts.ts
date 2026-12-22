import {
  currentRegion,
  forEachCellInRange,
  normalizeRange,
  parseRange,
  type CellRange,
  type Workbook
} from 'ooxml-core/xlsx';

export interface WorkbookChartHost {
  readonly workbook?: Workbook | null;
  readonly activeSheet?: number;
  getSelection?(): string;
}

type ChartPreviewValue = { type?: string; grouping?: string; title?: string };
type ChartPreviewSize = { width: number; height: number };
type ChartPreviewDrawer = (value: ChartPreviewValue, size: ChartPreviewSize, tile?: boolean) => string;
type ChartPickerRuntime = Element & {
  drawPreview?: ChartPreviewDrawer;
  changeOnly?: boolean;
};
type PlotBox = { x: number; y: number; w: number; h: number; right: number; bottom: number };
type Point = [number, number];

const EXAMPLE_LABEL = '示例';
const EXAMPLE_DESCRIPTION = '示例图表：当前选区没有可绘制的数值';
const BLUE = '#4472C4';
const ORANGE = '#ED7D31';
const GREY = '#A5A5A5';
const GOLD = '#FFC000';
const TEAL = '#4C9F9D';
const PALETTE = [BLUE, ORANGE, GREY, GOLD];

const exampleCache = new Map<string, string>();
const enhancedPickers = new WeakSet<Element>();

function plotBox(width: number, height: number, tile: boolean): PlotBox {
  const x = width * (tile ? 0.1 : 0.08);
  const y = height * (tile ? 0.34 : 0.18);
  const right = width * 0.94;
  const bottom = height * (tile ? 0.9 : 0.77);
  return { x, y, w: right - x, h: bottom - y, right, bottom };
}

function visualScale(width: number, height: number, tile: boolean) {
  return tile ? Math.min(width / 96, height / 60) : 1;
}

function strokeWidth(width: number, height: number, tile: boolean) {
  const base = tile ? 1.25 : Math.max(1.2, Math.min(width, height) * 0.008);
  return base * visualScale(width, height, tile);
}

function line(x1: number, y1: number, x2: number, y2: number, stroke: string, sw: number) {
  return `<line x1="${x1}" y1="${y1}" x2="${x2}" y2="${y2}" stroke="${stroke}" stroke-width="${sw}"/>`;
}

function axisSvg(box: PlotBox, sw: number): string {
  const grid = [0.25, 0.5, 0.75]
    .map(t => line(box.x, box.bottom - box.h * t, box.right, box.bottom - box.h * t, '#DDE4EC', sw * 0.75))
    .join('');
  return (
    grid +
    line(box.x, box.y, box.x, box.bottom, '#B7C2CF', sw) +
    line(box.x, box.bottom, box.right, box.bottom, '#B7C2CF', sw)
  );
}

function columnMarks(box: PlotBox, ratios: number[], gapRatio: number, colors: string[], sw: number): string {
  const gap = box.w * gapRatio;
  const width = (box.w - gap * (ratios.length - 1)) / ratios.length;
  return ratios
    .map((ratio, index) => {
      const height = box.h * ratio;
      return `<rect x="${box.x + index * (width + gap)}" y="${box.bottom - height}" width="${width}" height="${height}" rx="${Math.min(2, sw)}" fill="${colors[index % colors.length]}"/>`;
    })
    .join('');
}

function linePoints(box: PlotBox, values: Point[]): Point[] {
  return values.map(([x, y]) => [box.x + box.w * x, box.bottom - box.h * y]);
}

function pointsAttr(points: Point[]): string {
  return points.map(([x, y]) => `${x},${y}`).join(' ');
}

function polarPoint(cx: number, cy: number, radius: number, angle: number): Point {
  return [cx + Math.cos(angle) * radius, cy + Math.sin(angle) * radius];
}

function ringSlice(cx: number, cy: number, outer: number, inner: number, start: number, end: number): string {
  const [ox1, oy1] = polarPoint(cx, cy, outer, start);
  const [ox2, oy2] = polarPoint(cx, cy, outer, end);
  const large = end - start > Math.PI ? 1 : 0;
  if (inner <= 0.01) {
    return `M ${cx} ${cy} L ${ox1} ${oy1} A ${outer} ${outer} 0 ${large} 1 ${ox2} ${oy2} Z`;
  }
  const [ix2, iy2] = polarPoint(cx, cy, inner, end);
  const [ix1, iy1] = polarPoint(cx, cy, inner, start);
  return `M ${ox1} ${oy1} A ${outer} ${outer} 0 ${large} 1 ${ox2} ${oy2} L ${ix2} ${iy2} A ${inner} ${inner} 0 ${large} 0 ${ix1} ${iy1} Z`;
}

function ringChart(
  box: PlotBox,
  innerRatio: number,
  segments: number,
  colors: string[],
  sw: number,
  angleOffset = 0,
  outerRatio = 1
): string {
  const cx = box.x + box.w / 2;
  const cy = box.y + box.h / 2;
  const outer = Math.min(box.w, box.h) * 0.48 * outerRatio;
  const inner = outer * innerRatio;
  return Array.from({ length: segments }, (_, index) => {
    const start = -Math.PI / 2 + angleOffset + (index * Math.PI * 2) / segments;
    const end = -Math.PI / 2 + angleOffset + ((index + 1) * Math.PI * 2) / segments;
    return `<path d="${ringSlice(cx, cy, outer, inner, start, end)}" fill="${colors[index % colors.length]}" stroke="#FFFFFF" stroke-width="${Math.max(0.8, sw * 0.65)}" stroke-linejoin="round"/>`;
  }).join('');
}

function boxWhiskerMarks(box: PlotBox, sw: number): string {
  const stats = [
    [0.15, 0.92, 0.34, 0.68, 0.52],
    [0.24, 0.78, 0.4, 0.73, 0.56],
    [0.08, 0.98, 0.29, 0.54, 0.42]
  ];
  const half = Math.min(box.w * 0.09, 28);
  const cap = Math.min(box.w * 0.065, 20);
  return stats
    .map(([min, max, q1, q3, median], index) => {
      const cx = box.x + box.w * (0.2 + index * 0.3);
      const top = box.bottom - box.h * max;
      const bottom = box.bottom - box.h * min;
      const q3Y = box.bottom - box.h * q3;
      const q1Y = box.bottom - box.h * q1;
      const medianY = box.bottom - box.h * median;
      return (
        line(cx, top, cx, bottom, BLUE, sw) +
        line(cx - cap, top, cx + cap, top, BLUE, sw) +
        line(cx - cap, bottom, cx + cap, bottom, BLUE, sw) +
        `<rect x="${cx - half}" y="${q3Y}" width="${half * 2}" height="${Math.max(2, q1Y - q3Y)}" rx="${Math.min(2, sw)}" fill="#DCE7F6" stroke="${BLUE}" stroke-width="${sw}"/>` +
        line(cx - half, medianY, cx + half, medianY, ORANGE, sw * 1.15)
      );
    })
    .join('');
}

function exampleBadge(width: number, height: number, tile: boolean): string {
  const scale = visualScale(width, height, tile);
  const badgeWidth = (tile ? 30 : 48) * scale;
  const badgeHeight = (tile ? 16 : 22) * scale;
  const gap = (tile ? 5 : 10) * scale;
  const x = Math.max(4, width - badgeWidth - gap);
  const y = (tile ? 4 : 10) * scale;
  const fontSize = (tile ? 10 : 12) * scale;
  const textX = x + badgeWidth / 2;
  const textY = y + badgeHeight / 2 + fontSize * 0.36;
  return `<g data-qy-chart-example-mark="true" pointer-events="none"><rect x="${x}" y="${y}" width="${badgeWidth}" height="${badgeHeight}" rx="${badgeHeight / 2}" fill="#EAF7F2" stroke="#009A66" stroke-opacity="0.45"/><text x="${textX}" y="${textY}" text-anchor="middle" fill="#00734C" font-family="-apple-system, BlinkMacSystemFont, 'Segoe UI', 'PingFang SC', 'Microsoft YaHei', sans-serif" font-size="${fontSize}" font-weight="600">${EXAMPLE_LABEL}</text></g>`;
}

function decorateExampleSvg(svg: string, width: number, height: number, tile: boolean): string {
  if (!/^<svg\b/i.test(svg)) return '';
  const cleaned = svg
    .replace(/<title\b[^>]*>[\s\S]*?<\/title>/gi, '')
    .replace(/<desc\b[^>]*>[\s\S]*?<\/desc>/gi, '')
    .replace(/^<svg\b([^>]*)>/i, (_match, attributes: string) => {
      const stripped = attributes.replace(/\s(?:aria-label|data-qy-chart-example)="[^"]*"/gi, '');
      return `<svg${stripped} data-qy-chart-example="true" aria-label="${EXAMPLE_DESCRIPTION}">`;
    });
  const openEnd = cleaned.indexOf('>') + 1;
  const close = cleaned.lastIndexOf('</svg>');
  if (openEnd <= 0 || close < openEnd) return '';
  const title = `<title>${EXAMPLE_DESCRIPTION}</title>`;
  return `${cleaned.slice(0, openEnd)}${title}${cleaned.slice(openEnd, close)}${exampleBadge(width, height, tile)}${cleaned.slice(close)}`;
}

function renderExampleChart(type: string, width: number, height: number, tile: boolean): string {
  const box = plotBox(width, height, tile);
  const scale = visualScale(width, height, tile);
  const sw = strokeWidth(width, height, tile);
  const dotRadius = (tile ? 1.9 : Math.min(width, height) * 0.018) * scale;
  let marks = '';
  switch (type) {
    case 'column':
      marks = axisSvg(box, sw) + columnMarks(box, [0.48, 0.78, 0.62, 0.94], 0.12, PALETTE, sw);
      break;
    case 'bar': {
      const gap = box.h * 0.12;
      const barHeight = (box.h - gap * 3) / 4;
      marks =
        axisSvg(box, sw) +
        [0.7, 0.92, 0.54, 0.82]
          .map((ratio, index) => {
            const y = box.y + index * (barHeight + gap);
            return `<rect x="${box.x}" y="${y}" width="${box.w * ratio}" height="${barHeight}" rx="${Math.min(2, sw)}" fill="${PALETTE[index % PALETTE.length]}"/>`;
          })
          .join('');
      break;
    }
    case 'line': {
      const points = linePoints(box, [
        [0.04, 0.34],
        [0.28, 0.68],
        [0.52, 0.44],
        [0.76, 0.84],
        [0.96, 0.7]
      ]);
      marks =
        axisSvg(box, sw) +
        `<polyline points="${pointsAttr(points)}" fill="none" stroke="${BLUE}" stroke-width="${sw * 1.25}" stroke-linecap="round" stroke-linejoin="round"/>` +
        points
          .map(
            point =>
              `<circle cx="${point[0]}" cy="${point[1]}" r="${dotRadius}" fill="#FFFFFF" stroke="${BLUE}" stroke-width="${sw}"/>`
          )
          .join('');
      break;
    }
    case 'area': {
      const points = linePoints(box, [
        [0.02, 0.2],
        [0.24, 0.56],
        [0.48, 0.4],
        [0.72, 0.84],
        [0.98, 0.66]
      ]);
      const area = `${box.x + box.w * 0.02},${box.bottom} ${pointsAttr(points)} ${box.x + box.w * 0.98},${box.bottom}`;
      marks =
        axisSvg(box, sw) +
        `<polygon points="${area}" fill="${BLUE}" fill-opacity="0.24"/>` +
        `<polyline points="${pointsAttr(points)}" fill="none" stroke="${BLUE}" stroke-width="${sw * 1.2}" stroke-linecap="round" stroke-linejoin="round"/>`;
      break;
    }
    case 'scatter': {
      const dots: Array<[number, number, string]> = [
        [0.12, 0.3, BLUE],
        [0.28, 0.7, ORANGE],
        [0.45, 0.43, BLUE],
        [0.62, 0.82, GOLD],
        [0.78, 0.58, BLUE],
        [0.91, 0.88, ORANGE]
      ];
      marks =
        axisSvg(box, sw) +
        dots
          .map(
            ([x, y, fill]) =>
              `<circle cx="${box.x + box.w * x}" cy="${box.bottom - box.h * y}" r="${dotRadius}" fill="${fill}"/>`
          )
          .join('');
      break;
    }
    case 'pie':
      marks = ringChart(box, 0, 4, PALETTE, sw);
      break;
    case 'doughnut':
      marks = ringChart(box, 0.46, 4, PALETTE, sw);
      break;
    case 'radar': {
      const cx = box.x + box.w / 2;
      const cy = box.y + box.h * 0.53;
      const radius = Math.min(box.w * 0.46, box.h * 0.48);
      const angles = Array.from({ length: 6 }, (_, index) => -Math.PI / 2 + (index * Math.PI) / 3);
      const polygon = (ratios: number[]) =>
        pointsAttr(ratios.map((ratio, index) => polarPoint(cx, cy, radius * ratio, angles[index])));
      const rings = [0.42, 0.72, 1]
        .map(
          ratio =>
            `<polygon points="${polygon([ratio, ratio, ratio, ratio, ratio, ratio])}" fill="none" stroke="#DDE4EC" stroke-width="${sw * 0.75}"/>`
        )
        .join('');
      const spokes = angles
        .map(angle => {
          const [x, y] = polarPoint(cx, cy, radius, angle);
          return line(cx, cy, x, y, '#DDE4EC', sw * 0.75);
        })
        .join('');
      marks =
        spokes +
        rings +
        `<polygon points="${polygon([0.68, 0.86, 0.54, 0.92, 0.7, 0.78])}" fill="${BLUE}" fill-opacity="0.24" stroke="${BLUE}" stroke-width="${sw}"/>`;
      break;
    }
    case 'cx:waterfall': {
      const steps: Array<[number, number, string]> = [
        [0, 0.32, BLUE],
        [0.32, 0.58, BLUE],
        [0.58, 0.4, ORANGE],
        [0, 0.7, GREY]
      ];
      const gap = box.w * 0.14;
      const barWidth = (box.w - gap * 3) / 4;
      marks =
        axisSvg(box, sw) +
        steps
          .map(([from, to, fill], index) => {
            const top = box.bottom - box.h * Math.max(from, to);
            const barHeight = box.h * Math.abs(to - from);
            return `<rect x="${box.x + index * (barWidth + gap)}" y="${top}" width="${barWidth}" height="${barHeight}" rx="${Math.min(2, sw)}" fill="${fill}"/>`;
          })
          .join('');
      break;
    }
    case 'cx:clusteredColumn':
      marks = axisSvg(box, sw) + columnMarks(box, [0.22, 0.46, 0.7, 0.94, 0.8, 0.58, 0.34], 0.008, [BLUE], sw);
      break;
    case 'cx:pareto': {
      const points = linePoints(box, [
        [0.12, 0.93],
        [0.37, 0.8],
        [0.62, 0.62],
        [0.87, 0.46]
      ]);
      marks =
        axisSvg(box, sw) +
        columnMarks(box, [0.92, 0.74, 0.55, 0.36], 0.05, [BLUE], sw) +
        `<polyline points="${pointsAttr(points)}" fill="none" stroke="${ORANGE}" stroke-width="${sw * 1.25}" stroke-linecap="round" stroke-linejoin="round"/>` +
        points.map(point => `<circle cx="${point[0]}" cy="${point[1]}" r="${dotRadius}" fill="${ORANGE}"/>`).join('');
      break;
    }
    case 'cx:boxWhisker':
      marks = axisSvg(box, sw) + boxWhiskerMarks(box, sw);
      break;
    case 'cx:treemap': {
      const gap = Math.max(1.5, sw);
      const left = box.w * 0.54;
      const right = box.w - left - gap;
      const top = box.h * 0.58;
      const bottom = box.h - top - gap;
      marks = [
        `<rect x="${box.x}" y="${box.y}" width="${left}" height="${box.h}" rx="2" fill="${BLUE}"/>`,
        `<rect x="${box.x + left + gap}" y="${box.y}" width="${right}" height="${top}" rx="2" fill="${ORANGE}"/>`,
        `<rect x="${box.x + left + gap}" y="${box.y + top + gap}" width="${right}" height="${bottom}" rx="2" fill="${GOLD}"/>`,
        `<rect x="${box.x + left * 0.12}" y="${box.y + box.h * 0.63}" width="${left * 0.76}" height="${box.h * 0.27}" rx="2" fill="${TEAL}"/>`
      ].join('');
      break;
    }
    case 'cx:sunburst':
      marks =
        ringChart(box, 0.68, 4, PALETTE, sw) +
        ringChart(box, 0.3, 3, [ORANGE, BLUE, TEAL], sw, -0.25, 0.62) +
        `<circle cx="${box.x + box.w / 2}" cy="${box.y + box.h / 2}" r="${Math.min(box.w, box.h) * 0.14}" fill="#FFFFFF"/>`;
      break;
    case 'cx:funnel': {
      const widths = [0.94, 0.76, 0.58, 0.4, 0.22];
      const band = box.h / 4;
      const gap = Math.max(1, sw * 0.8);
      const cx = box.x + box.w / 2;
      marks = widths
        .slice(0, 4)
        .map((_, index) => {
          const y0 = box.y + index * band + gap * 0.5;
          const y1 = box.y + (index + 1) * band - gap * 0.5;
          const topHalf = (box.w * widths[index]) / 2;
          const bottomHalf = (box.w * widths[index + 1]) / 2;
          return `<polygon points="${cx - topHalf},${y0} ${cx + topHalf},${y0} ${cx + bottomHalf},${y1} ${cx - bottomHalf},${y1}" fill="${PALETTE[index]}"/>`;
        })
        .join('');
      break;
    }
    case 'cx:regionMap': {
      const sx = box.w / 100;
      const sy = box.h / 60;
      marks = `<g transform="translate(${box.x} ${box.y}) scale(${sx} ${sy})"><path d="M10 22 18 10 36 8 43 17 38 28 24 31 14 39 8 32Z" fill="#86B6E6"/><path d="M43 12 56 7 70 13 67 25 53 29 45 22Z" fill="${BLUE}"/><path d="M72 8 88 11 94 22 88 28 77 24 69 18Z" fill="#A5C9E8"/><path d="M41 31 57 30 64 41 56 52 43 50 36 41Z" fill="${ORANGE}" fill-opacity="0.88"/><path d="M68 32 84 30 91 39 84 50 70 49 63 41Z" fill="${GREY}"/></g>`;
      break;
    }
    default:
      marks = axisSvg(box, sw) + columnMarks(box, [0.5, 0.82, 0.64, 0.94], 0.14, PALETTE, sw);
  }
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" viewBox="0 0 ${width} ${height}" role="img"><rect width="${width}" height="${height}" fill="#FFFFFF"/>${marks}</svg>`;
}

export function buildExampleChartSvg(type: string, width: number, height: number, tile = false): string {
  const safeWidth = Math.max(1, Math.round(width));
  const safeHeight = Math.max(1, Math.round(height));
  const chartType = typeof type === 'string' ? type : '';
  const key = `${chartType}|${safeWidth}|${safeHeight}|${tile ? 1 : 0}`;
  const cached = exampleCache.get(key);
  if (cached) return cached;

  let svg = '';
  try {
    svg = renderExampleChart(chartType, safeWidth, safeHeight, tile);
  } catch {
    svg = '';
  }
  const decorated = decorateExampleSvg(svg, safeWidth, safeHeight, tile);
  exampleCache.set(key, decorated);
  return decorated;
}

function firstSelectionRange(selection: string): CellRange | undefined {
  const first = selection.trim().split(',')[0]?.trim();
  if (!first) return undefined;
  const bang = first.lastIndexOf('!');
  const parsed = parseRange(bang >= 0 ? first.slice(bang + 1) : first);
  return parsed ? normalizeRange(parsed) : undefined;
}

export function chartRangeForSelection(
  workbook: Workbook | null | undefined,
  sheetIndex: number,
  selection: string
): CellRange | undefined {
  const sheet = workbook?.sheets[sheetIndex];
  let range = firstSelectionRange(selection);
  if (!sheet || !range) return undefined;
  if (range.start.row === range.end.row && range.start.col === range.end.col) {
    try {
      range = normalizeRange(currentRegion(sheet, range.start));
    } catch {
      return undefined;
    }
  }
  return range;
}

export function hasChartableData(
  workbook: Workbook | null | undefined,
  sheetIndex: number,
  selection: string
): boolean {
  const sheet = workbook?.sheets[sheetIndex];
  const range = chartRangeForSelection(workbook, sheetIndex, selection);
  if (!sheet || !range) return false;
  let numeric = false;
  forEachCellInRange(sheet, range, cell => {
    if (typeof cell.value === 'number' && Number.isFinite(cell.value)) numeric = true;
  });
  return numeric;
}

function hasUsableChartPreview(svg: string): boolean {
  return /<desc(?:\s|>)/i.test(svg) || /data-chart-series=/i.test(svg);
}

export function enhanceWorkbookChartPicker(picker: Element, host?: WorkbookChartHost | null): boolean {
  if (enhancedPickers.has(picker)) return false;
  const runtime = picker as ChartPickerRuntime;
  const original = runtime.drawPreview;
  if (typeof original !== 'function') return false;

  let cachedWorkbook: Workbook | null | undefined;
  let cachedSheet: number | undefined;
  let cachedSelection: string | undefined;
  let cachedState: 'data' | 'empty' | 'unknown' = 'unknown';

  const selectionState = (): 'data' | 'empty' | 'unknown' => {
    const workbook = host?.workbook ?? null;
    const sheet = host?.activeSheet ?? workbook?.activeSheet;
    let selection = '';
    try {
      selection = host?.getSelection?.() ?? '';
    } catch {
      return 'unknown';
    }
    if (workbook === cachedWorkbook && sheet === cachedSheet && selection === cachedSelection) {
      return cachedState;
    }
    cachedWorkbook = workbook;
    cachedSheet = sheet;
    cachedSelection = selection;
    if (!workbook || typeof sheet !== 'number' || !Number.isInteger(sheet) || !selection) {
      cachedState = 'unknown';
    } else if (!chartRangeForSelection(workbook, sheet, selection)) {
      cachedState = 'unknown';
    } else {
      cachedState = hasChartableData(workbook, sheet, selection) ? 'data' : 'empty';
    }
    return cachedState;
  };

  const isChangeOnly = () => runtime.changeOnly === true || picker.getAttribute('change-only') !== null;

  const wrapped: ChartPreviewDrawer = (value, size, tile) => {
    const state = isChangeOnly() ? 'unknown' : selectionState();
    let svg = '';
    let rendered = 'real';
    if (state !== 'empty') {
      try {
        svg = original.call(picker, value, size, tile) ?? '';
      } catch {
        svg = '';
      }
      if (!hasUsableChartPreview(svg)) rendered = 'example';
    } else {
      rendered = 'example';
    }
    if (rendered === 'example') {
      svg = buildExampleChartSvg(value?.type ?? '', size?.width ?? 360, size?.height ?? 220, tile === true);
    }
    picker.setAttribute('data-qy-chart-preview', rendered);
    return svg;
  };

  runtime.drawPreview = wrapped;
  enhancedPickers.add(picker);
  return true;
}
