import type { Editor } from '@docx-editor.dev/core';

export type ShapeKind =
  | '矩形'
  | '圆角矩形'
  | '椭圆'
  | '菱形'
  | '三角形'
  | '平行四边形'
  | '梯形'
  | '六边形'
  | '右箭头'
  | '双向箭头'
  | '五角星'
  | '对话气泡';

export interface CustomShapeOptions {
  kind: ShapeKind;
  text: string;
  width: number;
  height: number;
  fillColor: string;
  transparentFill: boolean;
  strokeColor: string;
  strokeWidth: number;
  dashed: boolean;
  textColor: string;
  fontSize: number;
}

export interface CustomDiagramOptions {
  kind: '流程图' | '思维导图';
  nodes: string[];
  theme: 'blue' | 'orange' | 'green' | 'purple';
  direction: 'horizontal' | 'vertical';
}

const DIAGRAM_THEMES: Record<
  CustomDiagramOptions['theme'],
  { fill: string; stroke: string; text: string; rootFill: string }
> = {
  blue: { fill: '#edf4ff', stroke: '#2862bd', text: '#174682', rootFill: '#dbeafe' },
  orange: { fill: '#fff4ec', stroke: '#d9631c', text: '#8c3407', rootFill: '#fde4d0' },
  green: { fill: '#ecfaf3', stroke: '#128a5c', text: '#0b5c3d', rootFill: '#d1f3e3' },
  purple: { fill: '#f4f0ff', stroke: '#6c47cc', text: '#422394', rootFill: '#e5dcff' }
};

type SavedSelection = ReturnType<Editor['getSelectionRange']>;

/**
 * Restore a live selection in the editable body and invoke core's async `executeImageCommand`
 * (since `insertImage` refuses synchronous `exec`).
 */
async function insertImageBytes(
  editor: Editor,
  payload: {
    data: Uint8Array;
    mime: 'image/png' | 'image/jpeg' | 'image/webp' | 'image/gif';
    widthPoints: number;
    heightPoints: number;
    title?: string;
    description?: string;
    expectedPackageRevision?: number;
  },
  savedRange?: SavedSelection,
  errorMessage = '请在可编辑的正文中插入图形'
) {
  if (!editor.getSelectionRange()) {
    const fallbackRange = savedRange ?? (() => {
      const last = editor.getParagraphs().at(-1);
      if (!last) return null;
      const point = { blockId: last.blockId, offset: last.text.length };
      return { anchor: point, head: point };
    })();
    if (fallbackRange) editor.exec({ type: 'setSelection', range: fallbackRange });
  }
  const result = await editor.executeImageCommand({
    type: 'insertImage',
    ...payload
  });
  if (!result.ok) throw new Error(errorMessage);
}

export async function insertPicture(editor: Editor, file: File, savedRange?: SavedSelection) {
  if (!['image/png', 'image/jpeg', 'image/webp', 'image/gif'].includes(file.type) || file.size > 12 * 1024 * 1024) {
    throw new Error('请选择 12 MB 以内的 PNG、JPEG、WebP 或 GIF 图片');
  }
  const expectedPackageRevision = editor.getDocumentHandle().revision;
  const url = URL.createObjectURL(file);
  try {
    const image = new Image();
    image.src = url;
    await image.decode();
    const setup = editor.getPageSetup();
    const maxWidth = setup ? (setup.pageWidthTwips - setup.marginsTwips.left - setup.marginsTwips.right) / 20 : 410;
    const factor = Math.min(0.75, maxWidth / image.naturalWidth, 600 / image.naturalHeight);
    const data = new Uint8Array(await file.arrayBuffer());
    await insertImageBytes(
      editor,
      {
        data,
        mime: file.type as 'image/png' | 'image/jpeg' | 'image/webp' | 'image/gif',
        widthPoints: image.naturalWidth * factor,
        heightPoints: image.naturalHeight * factor,
        expectedPackageRevision,
        title: file.name
      },
      savedRange,
      '图片插入失败，请重新选择插入位置'
    );
  } finally {
    URL.revokeObjectURL(url);
  }
}

export function drawShapeOnCanvas(canvas: HTMLCanvasElement, opts: CustomShapeOptions) {
  const w = Math.max(80, Math.min(600, opts.width));
  const h = Math.max(48, Math.min(400, opts.height));
  canvas.width = w * 2;
  canvas.height = h * 2;
  const c = canvas.getContext('2d')!;
  c.clearRect(0, 0, canvas.width, canvas.height);
  c.scale(2, 2);
  const pad = Math.max(3, opts.strokeWidth + 1);
  const iw = w - pad * 2;
  const ih = h - pad * 2;
  c.lineWidth = Math.max(0.5, opts.strokeWidth);
  c.strokeStyle = opts.strokeColor;
  c.fillStyle = opts.fillColor;
  if (opts.dashed) c.setLineDash([6, 4]);
  else c.setLineDash([]);

  c.beginPath();
  switch (opts.kind) {
    case '矩形':
      c.rect(pad, pad, iw, ih);
      break;
    case '圆角矩形':
      c.roundRect(pad, pad, iw, ih, Math.min(18, iw * 0.16, ih * 0.25));
      break;
    case '椭圆':
      c.ellipse(w / 2, h / 2, iw / 2, ih / 2, 0, 0, Math.PI * 2);
      break;
    case '菱形':
      c.moveTo(w / 2, pad);
      c.lineTo(w - pad, h / 2);
      c.lineTo(w / 2, h - pad);
      c.lineTo(pad, h / 2);
      c.closePath();
      break;
    case '三角形':
      c.moveTo(w / 2, pad);
      c.lineTo(w - pad, h - pad);
      c.lineTo(pad, h - pad);
      c.closePath();
      break;
    case '平行四边形': {
      const skew = Math.min(28, iw * 0.2);
      c.moveTo(pad + skew, pad);
      c.lineTo(w - pad, pad);
      c.lineTo(w - pad - skew, h - pad);
      c.lineTo(pad, h - pad);
      c.closePath();
      break;
    }
    case '梯形': {
      const inset = Math.min(30, iw * 0.18);
      c.moveTo(pad + inset, pad);
      c.lineTo(w - pad - inset, pad);
      c.lineTo(w - pad, h - pad);
      c.lineTo(pad, h - pad);
      c.closePath();
      break;
    }
    case '六边形': {
      const dx = Math.min(28, iw * 0.22);
      c.moveTo(pad + dx, pad);
      c.lineTo(w - pad - dx, pad);
      c.lineTo(w - pad, h / 2);
      c.lineTo(w - pad - dx, h - pad);
      c.lineTo(pad + dx, h - pad);
      c.lineTo(pad, h / 2);
      c.closePath();
      break;
    }
    case '右箭头': {
      const head = Math.min(44, iw * 0.34);
      const barTop = pad + ih * 0.25;
      const barBot = h - pad - ih * 0.25;
      c.moveTo(pad, barTop);
      c.lineTo(w - pad - head, barTop);
      c.lineTo(w - pad - head, pad);
      c.lineTo(w - pad, h / 2);
      c.lineTo(w - pad - head, h - pad);
      c.lineTo(w - pad - head, barBot);
      c.lineTo(pad, barBot);
      c.closePath();
      break;
    }
    case '双向箭头': {
      const head = Math.min(36, iw * 0.26);
      const barTop = pad + ih * 0.26;
      const barBot = h - pad - ih * 0.26;
      c.moveTo(pad, h / 2);
      c.lineTo(pad + head, pad);
      c.lineTo(pad + head, barTop);
      c.lineTo(w - pad - head, barTop);
      c.lineTo(w - pad - head, pad);
      c.lineTo(w - pad, h / 2);
      c.lineTo(w - pad - head, h - pad);
      c.lineTo(w - pad - head, barBot);
      c.lineTo(pad + head, barBot);
      c.lineTo(pad + head, h - pad);
      c.closePath();
      break;
    }
    case '五角星': {
      const cx = w / 2;
      const cy = h / 2;
      const outer = Math.min(iw, ih) / 2;
      const inner = outer * 0.44;
      for (let idx = 0; idx < 10; idx++) {
        const angle = -Math.PI / 2 + (idx * Math.PI) / 5;
        const r = idx % 2 === 0 ? outer : inner;
        const px = cx + Math.cos(angle) * r;
        const py = cy + Math.sin(angle) * r;
        if (idx === 0) c.moveTo(px, py);
        else c.lineTo(px, py);
      }
      c.closePath();
      break;
    }
    case '对话气泡': {
      const tail = Math.min(18, ih * 0.24);
      const bodyH = ih - tail;
      const r = Math.min(14, bodyH * 0.28);
      c.moveTo(pad + r, pad);
      c.lineTo(w - pad - r, pad);
      c.quadraticCurveTo(w - pad, pad, w - pad, pad + r);
      c.lineTo(w - pad, pad + bodyH - r);
      c.quadraticCurveTo(w - pad, pad + bodyH, w - pad - r, pad + bodyH);
      c.lineTo(pad + 46, pad + bodyH);
      c.lineTo(pad + 22, h - pad);
      c.lineTo(pad + 26, pad + bodyH);
      c.lineTo(pad + r, pad + bodyH);
      c.quadraticCurveTo(pad, pad + bodyH, pad, pad + bodyH - r);
      c.lineTo(pad, pad + r);
      c.quadraticCurveTo(pad, pad, pad + r, pad);
      c.closePath();
      break;
    }
  }

  if (!opts.transparentFill) c.fill();
  if (opts.strokeWidth > 0) c.stroke();

  if (opts.text.trim()) {
    c.setLineDash([]);
    c.fillStyle = opts.textColor;
    c.textAlign = 'center';
    c.textBaseline = 'middle';
    c.font = `500 ${Math.max(11, opts.fontSize)}px "PingFang SC", "Microsoft YaHei", sans-serif`;
    const centerY = opts.kind === '对话气泡' ? pad + (ih - Math.min(18, ih * 0.24)) / 2 : h / 2;
    c.fillText(opts.text.trim(), w / 2, centerY, Math.max(40, iw - 24));
  }
}

export async function insertCustomShape(editor: Editor, opts: CustomShapeOptions, savedRange?: SavedSelection) {
  const canvas = document.createElement('canvas');
  drawShapeOnCanvas(canvas, opts);
  const blob = await new Promise<Blob>((resolve, reject) =>
    canvas.toBlob(v => (v ? resolve(v) : reject(new Error('图形绘制失败'))))
  );
  await insertImageBytes(
    editor,
    {
      data: new Uint8Array(await blob.arrayBuffer()),
      mime: 'image/png',
      widthPoints: opts.width * 0.72,
      heightPoints: opts.height * 0.72,
      title: opts.kind,
      description: opts.text
    },
    savedRange
  );
}

export function drawDiagramOnCanvas(canvas: HTMLCanvasElement, opts: CustomDiagramOptions) {
  const labels = opts.nodes.map(n => n.trim()).filter(Boolean);
  if (labels.length < 2 || labels.length > 8) {
    throw new Error('请填写 2 至 8 个节点');
  }
  const palette = DIAGRAM_THEMES[opts.theme] || DIAGRAM_THEMES.blue;
  const mind = opts.kind === '思维导图';
  const vertical = !mind && opts.direction === 'vertical';

  const w = mind ? 540 : vertical ? 240 : Math.min(560, Math.max(360, labels.length * 165));
  const h = mind
    ? Math.max(140, (labels.length - 1) * 64 + 16)
    : vertical
      ? labels.length * 76 + 16
      : Math.ceil(labels.length / 3) * 94 + 12;

  canvas.width = w * 2;
  canvas.height = h * 2;
  const c = canvas.getContext('2d')!;
  c.clearRect(0, 0, canvas.width, canvas.height);
  c.scale(2, 2);
  c.lineWidth = 2;
  c.strokeStyle = palette.stroke;
  c.textAlign = 'center';
  c.textBaseline = 'middle';
  c.font = '500 14px "PingFang SC", "Microsoft YaHei", sans-serif';

  const node = (x: number, y: number, label: string, primary = false) => {
    c.fillStyle = primary ? palette.rootFill : palette.fill;
    c.beginPath();
    c.roundRect(x - 68, y - 22, 136, 44, 8);
    c.fill();
    c.stroke();
    c.fillStyle = palette.text;
    c.fillText(label, x, y, 122);
  };

  if (mind) {
    const rootPt = { x: 104, y: h / 2 };
    const childrenPts = labels.slice(1).map((_, idx) => ({
      x: 416,
      y: ((idx + 0.5) * (h - 16)) / Math.max(1, labels.length - 1) + 8
    }));
    for (const pt of childrenPts) {
      c.beginPath();
      c.moveTo(rootPt.x + 68, rootPt.y);
      c.lineTo(256, rootPt.y);
      c.lineTo(256, pt.y);
      c.lineTo(pt.x - 70, pt.y);
      c.stroke();
    }
    node(rootPt.x, rootPt.y, labels[0], true);
    childrenPts.forEach((pt, idx) => node(pt.x, pt.y, labels[idx + 1], false));
  } else if (vertical) {
    const pts = labels.map((_, idx) => ({ x: w / 2, y: 42 + idx * 74 }));
    pts.forEach((pt, idx) => {
      if (!idx) return;
      const prev = pts[idx - 1];
      const endY = pt.y - 24;
      c.beginPath();
      c.moveTo(prev.x, prev.y + 22);
      c.lineTo(pt.x, endY);
      c.lineTo(pt.x - 5, endY - 7);
      c.moveTo(pt.x, endY);
      c.lineTo(pt.x + 5, endY - 7);
      c.stroke();
    });
    pts.forEach((pt, idx) => node(pt.x, pt.y, labels[idx], idx === 0));
  } else {
    const cols = Math.min(3, labels.length);
    const stepX = w / cols;
    const pts = labels.map((_, idx) => {
      const row = Math.floor(idx / 3);
      const colRaw = idx % 3;
      const col = row % 2 === 1 ? cols - 1 - colRaw : colRaw;
      return { x: stepX / 2 + col * stepX, y: 48 + row * 90 };
    });
    pts.forEach((pt, idx) => {
      if (!idx) return;
      const prev = pts[idx - 1];
      const dx = Math.sign(pt.x - prev.x);
      const dy = dx ? 0 : 1;
      const endX = pt.x - dx * 70;
      const endY = pt.y - dy * 24;
      c.beginPath();
      c.moveTo(prev.x + dx * 68, prev.y + dy * 22);
      c.lineTo(endX, endY);
      c.lineTo(endX - dx * 6 - 5 * dy, endY - 6 * dy - 5 * dx);
      c.moveTo(endX, endY);
      c.lineTo(endX - dx * 6 + 5 * dy, endY - 6 * dy + 5 * dx);
      c.stroke();
    });
    pts.forEach((pt, idx) => node(pt.x, pt.y, labels[idx], idx === 0));
  }
  return { width: w, height: h };
}

export async function insertCustomDiagram(editor: Editor, opts: CustomDiagramOptions, savedRange?: SavedSelection) {
  const canvas = document.createElement('canvas');
  const { width, height } = drawDiagramOnCanvas(canvas, opts);
  const blob = await new Promise<Blob>((resolve, reject) =>
    canvas.toBlob(v => (v ? resolve(v) : reject(new Error('绘图失败'))))
  );
  await insertImageBytes(
    editor,
    {
      data: new Uint8Array(await blob.arrayBuffer()),
      mime: 'image/png',
      widthPoints: width * 0.72,
      heightPoints: height * 0.72,
      title: opts.kind,
      description: opts.nodes.join('，')
    },
    savedRange
  );
}

export type ChartKind = '柱形图' | '条形图' | '饼图' | '折线图';

export interface ChartDataItem {
  label: string;
  value: number;
}

export interface CustomChartOptions {
  chartType: ChartKind;
  title: string;
  theme: 'blue' | 'green' | 'orange' | 'purple';
  items: ChartDataItem[];
}

const CHART_SERIES_COLORS: Record<CustomChartOptions['theme'], string[]> = {
  blue: ['#2563EB', '#3B82F6', '#60A5FA', '#1D4ED8', '#0EA5E9', '#38BDF8', '#6366F1', '#818CF8'],
  green: ['#059669', '#10B981', '#34D399', '#047857', '#14B8A6', '#2DD4BF', '#22C55E', '#84CC16'],
  orange: ['#EA580C', '#F97316', '#FB923C', '#D97706', '#F59E0B', '#E11D48', '#FB7185', '#FBBF24'],
  purple: ['#7C3AED', '#8B5CF6', '#A78BFA', '#6D28D9', '#EC4899', '#F472B6', '#6366F1', '#C084FC']
};

/** Render a crisp vector-quality statistical chart onto a 2x canvas for preview & Word insertion. */
export function drawChartOnCanvas(canvas: HTMLCanvasElement, opts: CustomChartOptions) {
  const items = opts.items.filter(item => item.label.trim());
  if (items.length < 2) throw new Error('请至少提供 2 项有效数据');
  const palette = CHART_SERIES_COLORS[opts.theme] || CHART_SERIES_COLORS.blue;
  const primary = palette[0];
  const w = 520;
  const h = 300;
  canvas.width = w * 2;
  canvas.height = h * 2;
  const c = canvas.getContext('2d')!;
  c.clearRect(0, 0, canvas.width, canvas.height);
  c.scale(2, 2);

  c.fillStyle = '#ffffff';
  c.fillRect(0, 0, w, h);
  c.strokeStyle = '#e2e8f0';
  c.lineWidth = 1;
  c.strokeRect(0.5, 0.5, w - 1, h - 1);

  if (opts.title.trim()) {
    c.fillStyle = '#1e293b';
    c.font = '600 14px "PingFang SC", "Microsoft YaHei", sans-serif';
    c.textAlign = 'center';
    c.textBaseline = 'top';
    c.fillText(opts.title.trim(), w / 2, 14, w - 40);
  }

  const maxVal = Math.max(1, ...items.map(i => Math.max(0, Number(i.value) || 0)));
  const niceMax = Math.ceil(maxVal / 10) * 10 || maxVal;
  const topY = opts.title.trim() ? 46 : 24;

  if (opts.chartType === '饼图') {
    const total = Math.max(0.0001, items.reduce((sum, i) => sum + Math.max(0, Number(i.value) || 0), 0));
    const cx = 168;
    const cy = (topY + h - 18) / 2;
    const r = Math.min(92, (h - topY - 36) / 2);
    let angle = -Math.PI / 2;
    items.forEach((item, idx) => {
      const val = Math.max(0, Number(item.value) || 0);
      const slice = (val / total) * Math.PI * 2;
      c.beginPath();
      c.moveTo(cx, cy);
      c.arc(cx, cy, r, angle, angle + slice);
      c.closePath();
      c.fillStyle = palette[idx % palette.length];
      c.fill();
      c.strokeStyle = '#ffffff';
      c.lineWidth = 1.5;
      c.stroke();
      angle += slice;
    });

    c.textAlign = 'left';
    c.textBaseline = 'middle';
    c.font = '400 12px "PingFang SC", "Microsoft YaHei", sans-serif';
    const legX = 304;
    const startY = Math.max(topY + 12, cy - (items.length * 24) / 2);
    items.forEach((item, idx) => {
      const y = startY + idx * 24;
      const pct = ((Math.max(0, Number(item.value) || 0) / total) * 100).toFixed(1);
      c.fillStyle = palette[idx % palette.length];
      c.fillRect(legX, y - 5, 10, 10);
      c.fillStyle = '#334155';
      c.fillText(`${item.label}：${item.value} (${pct}%)`, legX + 16, y, w - legX - 24);
    });
    return { width: w, height: h };
  }

  if (opts.chartType === '条形图') {
    const padL = 96;
    const padR = 46;
    const padB = 26;
    const plotW = w - padL - padR;
    const plotH = h - topY - padB;
    const step = plotH / items.length;
    const barH = Math.min(24, step * 0.58);
    c.strokeStyle = '#e2e8f0';
    for (let tick = 0; tick <= 4; tick++) {
      const x = padL + (plotW * tick) / 4;
      c.beginPath();
      c.moveTo(x, topY);
      c.lineTo(x, topY + plotH);
      c.stroke();
    }
    items.forEach((item, idx) => {
      const val = Math.max(0, Number(item.value) || 0);
      const bw = (val / niceMax) * plotW;
      const y = topY + idx * step + (step - barH) / 2;
      c.fillStyle = palette[idx % palette.length];
      c.beginPath();
      c.roundRect(padL, y, Math.max(2, bw), barH, 3);
      c.fill();
      c.fillStyle = '#475569';
      c.font = '400 11.5px "PingFang SC", "Microsoft YaHei", sans-serif';
      c.textAlign = 'right';
      c.textBaseline = 'middle';
      c.fillText(item.label, padL - 8, y + barH / 2, padL - 14);
      c.textAlign = 'left';
      c.fillText(String(item.value), padL + bw + 6, y + barH / 2, padR - 8);
    });
    return { width: w, height: h };
  }

  // Column or Line chart
  const padL = 54;
  const padR = 24;
  const padB = 40;
  const plotW = w - padL - padR;
  const plotH = h - topY - padB;
  for (let tick = 0; tick <= 4; tick++) {
    const y = topY + plotH - (plotH * tick) / 4;
    c.strokeStyle = tick === 0 ? '#94a3b8' : '#e2e8f0';
    c.beginPath();
    c.moveTo(padL, y);
    c.lineTo(padL + plotW, y);
    c.stroke();
    c.fillStyle = '#64748b';
    c.font = '400 10.5px sans-serif';
    c.textAlign = 'right';
    c.textBaseline = 'middle';
    c.fillText(String(Math.round((niceMax * tick) / 4)), padL - 8, y);
  }

  const stepX = plotW / items.length;
  const pts = items.map((item, idx) => {
    const val = Math.max(0, Number(item.value) || 0);
    return {
      x: padL + stepX / 2 + idx * stepX,
      y: topY + plotH - (val / niceMax) * plotH,
      label: item.label,
      value: item.value
    };
  });

  if (opts.chartType === '折线图') {
    c.strokeStyle = primary;
    c.lineWidth = 2.5;
    c.beginPath();
    pts.forEach((pt, idx) => (idx === 0 ? c.moveTo(pt.x, pt.y) : c.lineTo(pt.x, pt.y)));
    c.stroke();
  }

  pts.forEach((pt, idx) => {
    if (opts.chartType === '柱形图') {
      const bw = Math.min(42, stepX * 0.54);
      c.fillStyle = palette[idx % palette.length];
      c.beginPath();
      c.roundRect(pt.x - bw / 2, pt.y, bw, Math.max(2, topY + plotH - pt.y), [4, 4, 0, 0]);
      c.fill();
    } else {
      c.fillStyle = '#ffffff';
      c.strokeStyle = primary;
      c.lineWidth = 2.5;
      c.beginPath();
      c.arc(pt.x, pt.y, 4.5, 0, Math.PI * 2);
      c.fill();
      c.stroke();
    }
    c.fillStyle = '#334155';
    c.font = '500 11px "PingFang SC", "Microsoft YaHei", sans-serif';
    c.textAlign = 'center';
    c.textBaseline = 'bottom';
    c.fillText(String(pt.value), pt.x, pt.y - 5, stepX - 4);

    c.fillStyle = '#475569';
    c.font = '400 11.5px "PingFang SC", "Microsoft YaHei", sans-serif';
    c.textBaseline = 'top';
    c.fillText(pt.label, pt.x, topY + plotH + 10, stepX - 4);
  });

  return { width: w, height: h };
}

export async function insertCustomChart(editor: Editor, opts: CustomChartOptions, savedRange?: SavedSelection) {
  const canvas = document.createElement('canvas');
  const { width, height } = drawChartOnCanvas(canvas, opts);
  const blob = await new Promise<Blob>((resolve, reject) =>
    canvas.toBlob(v => (v ? resolve(v) : reject(new Error('图表绘制失败'))))
  );
  await insertImageBytes(
    editor,
    {
      data: new Uint8Array(await blob.arrayBuffer()),
      mime: 'image/png',
      widthPoints: width * 0.72,
      heightPoints: height * 0.72,
      title: opts.title || opts.chartType,
      description: opts.items.map(i => `${i.label}:${i.value}`).join('，')
    },
    savedRange,
    '请在可编辑的正文中插入图表'
  );
}

// Legacy helper kept for backward compatibility
export async function insertDiagram(editor: Editor, kind: string, text: string) {
  const labels = text
    .split(/[,，\n]/)
    .map(t => t.trim())
    .filter(Boolean);
  if (kind === '流程图' || kind === '思维导图') {
    await insertCustomDiagram(editor, { kind, nodes: labels, theme: 'blue', direction: 'horizontal' });
  } else {
    await insertCustomShape(editor, {
      kind: (kind as ShapeKind) || '圆角矩形',
      text,
      width: 215,
      height: 116,
      fillColor: '#e6efff',
      transparentFill: false,
      strokeColor: '#2862bd',
      strokeWidth: 2,
      dashed: false,
      textColor: '#174682',
      fontSize: 15
    });
  }
}
