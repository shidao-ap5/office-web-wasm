import { createEditSession, createWorkbook } from 'ooxml-core/xlsx';
import { describe, expect, it, vi } from 'vitest';
import {
  buildExampleChartSvg,
  enhanceWorkbookChartPicker,
  hasChartableData,
  type WorkbookChartHost
} from '../workbookCharts';

function workbookWith(rows: (string | number)[][]) {
  const workbook = createWorkbook();
  createEditSession(workbook).setRangeValues(0, { row: 0, col: 0 }, rows);
  return workbook;
}

function createPicker(drawPreview: (value: unknown, size: unknown, tile?: boolean) => string) {
  const attributes = new Map<string, string>();
  return {
    drawPreview,
    changeOnly: false,
    getAttribute: (name: string) => attributes.get(name) ?? null,
    setAttribute: (name: string, value: string) => {
      attributes.set(name, value);
    }
  };
}

describe('workbook chart previews', () => {
  it('uses the dependency preview when the selection contains numeric data', () => {
    const workbook = workbookWith([
      ['项目', '计划', '实际'],
      ['甲', 12, 15],
      ['乙', 18, 16]
    ]);
    const host: WorkbookChartHost = { workbook, activeSheet: 0, getSelection: () => 'A1:C3' };
    const original = vi.fn(
      () => '<svg xmlns="http://www.w3.org/2000/svg"><desc>真实图表数据</desc><g data-chart-series="0"/></svg>'
    );
    const picker = createPicker(original);

    expect(enhanceWorkbookChartPicker(picker as unknown as Element, host)).toBe(true);
    const svg = picker.drawPreview({ type: 'column' }, { width: 360, height: 220 }, false);

    expect(original).toHaveBeenCalledTimes(1);
    expect(svg).toContain('真实图表数据');
    expect(svg).not.toContain('data-qy-chart-example');
    expect(picker.getAttribute('data-qy-chart-preview')).toBe('real');
  });

  it('shows an explicitly marked example graphic when the selection has no numeric data', () => {
    const workbook = workbookWith([
      ['项目', '状态'],
      ['甲', '草稿']
    ]);
    const host: WorkbookChartHost = { workbook, activeSheet: 0, getSelection: () => 'A1:B2' };
    const original = vi.fn(() => '<svg xmlns="http://www.w3.org/2000/svg"><rect/></svg>');
    const picker = createPicker(original);

    enhanceWorkbookChartPicker(picker as unknown as Element, host);
    const svg = picker.drawPreview({ type: 'column' }, { width: 360, height: 220 }, true);

    expect(original).not.toHaveBeenCalled();
    expect(svg).toContain('data-qy-chart-example="true"');
    expect(svg).toContain('<title>示例图表：当前选区没有可绘制的数值</title>');
    expect(svg).toContain('>示例</text>');
    expect(svg).not.toContain('<desc');
    expect(picker.getAttribute('data-qy-chart-preview')).toBe('example');
  });

  it('keeps real previews for Change Chart Type even when the sheet selection is blank', () => {
    const workbook = workbookWith([['项目', '数值']]);
    const host: WorkbookChartHost = { workbook, activeSheet: 0, getSelection: () => 'F20' };
    const original = vi.fn(
      () => '<svg xmlns="http://www.w3.org/2000/svg"><desc>已有图表数据</desc><g data-chart-series="0"/></svg>'
    );
    const picker = createPicker(original);
    picker.changeOnly = true;

    enhanceWorkbookChartPicker(picker as unknown as Element, host);
    const svg = picker.drawPreview({ type: 'line' }, { width: 360, height: 220 }, false);

    expect(original).toHaveBeenCalledTimes(1);
    expect(svg).toContain('已有图表数据');
    expect(picker.getAttribute('data-qy-chart-preview')).toBe('real');
  });

  it('falls back to a marked example when the dependency preview is blank or throws', () => {
    const workbook = workbookWith([
      ['项目', '数值'],
      ['甲', 12]
    ]);
    const host: WorkbookChartHost = { workbook, activeSheet: 0, getSelection: () => 'A1:B2' };
    const blankSvg = () => '<svg xmlns="http://www.w3.org/2000/svg"><rect width="96" height="60"/></svg>';
    const first = createPicker(blankSvg);
    const second = createPicker(() => {
      throw new Error('chart engine failed');
    });

    enhanceWorkbookChartPicker(first as unknown as Element, host);
    enhanceWorkbookChartPicker(second as unknown as Element, host);

    expect(first.drawPreview({ type: 'pie' }, { width: 360, height: 220 }, true)).toContain(
      'data-qy-chart-example="true"'
    );
    expect(second.drawPreview({ type: 'cx:treemap' }, { width: 360, height: 220 }, false)).toContain(
      'data-qy-chart-example="true"'
    );
    expect(first.getAttribute('data-qy-chart-preview')).toBe('example');
    expect(second.getAttribute('data-qy-chart-preview')).toBe('example');
  });

  it('inspects only the first selected range and expands a single-cell selection like the editor', () => {
    const workbook = workbookWith([
      ['项目', '计划', '实际'],
      ['甲', 12, 15],
      ['乙', 18, 16]
    ]);

    expect(hasChartableData(workbook, 0, 'A1:C3')).toBe(true);
    expect(hasChartableData(workbook, 0, 'B2')).toBe(true);
    expect(hasChartableData(workbook, 0, 'C:C')).toBe(true);
    expect(hasChartableData(workbook, 0, 'A1:C1')).toBe(false);
    expect(hasChartableData(workbook, 0, 'F20')).toBe(false);
    expect(hasChartableData(workbook, 0, 'F20:F21,A1:C3')).toBe(false);
    expect(hasChartableData(workbook, 0, 'A1:C3,F20:F21')).toBe(true);
  });

  it('renders distinct, marked example graphics for every insertable chart type', () => {
    const types = [
      'column',
      'line',
      'pie',
      'bar',
      'area',
      'scatter',
      'doughnut',
      'radar',
      'cx:waterfall',
      'cx:clusteredColumn',
      'cx:pareto',
      'cx:boxWhisker',
      'cx:treemap',
      'cx:sunburst',
      'cx:funnel',
      'cx:regionMap'
    ];
    const graphics = types.map(type => buildExampleChartSvg(type, 360, 220, true));

    for (const svg of graphics) {
      expect(svg).toMatch(/^<svg\b/);
      expect(svg).toContain('data-qy-chart-example="true"');
      expect(svg).toContain('aria-label="示例图表：当前选区没有可绘制的数值"');
      expect(svg).toContain('>示例</text>');
      expect(svg).not.toContain('<desc');
      expect(svg).not.toContain('系列 1:');
    }
    expect(new Set(graphics).size).toBeGreaterThanOrEqual(14);
  });
});
