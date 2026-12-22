import { describe, expect, it } from 'vitest';
import { strToU8, zipSync } from 'fflate';
import { buildOmmlFromLinear, FORMULA_PRESETS } from '../wordFormula';
import { readPageVisualConfig } from '../wordLayout';
import { PPTX_EXTRA_ZH_CN, translatePptxUiText } from '../pptxZhPatch';

describe('Word formula OOXML & layout helpers', () => {
  it('builds valid OOXML math markup for linear expressions and presets', () => {
    for (const preset of FORMULA_PRESETS) {
      expect(preset.oMathXml).toContain('<m:oMath');
      expect(preset.oMathXml).toContain('</m:oMath>');
    }
    const custom = buildOmmlFromLinear('(a + b) / (c - d)');
    expect(custom).toContain('<m:f>');
    expect(custom).toContain('<m:num>');
    expect(custom).toContain('<m:den>');

    const matrix = buildOmmlFromLinear('[1, 2; 3, 4]');
    expect(matrix).toContain('<m:m>');
    expect(matrix).toContain('<m:mr>');
  });

  it('reads background, pgBorders, and columns from DOCX bytes', () => {
    const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:background w:color="E4F2DF"/>
        <w:body>
          <w:p><w:r><w:t>Hello</w:t></w:r></w:p>
          <w:sectPr>
            <w:pgBorders w:offsetFrom="page" w:display="firstPage">
              <w:top w:val="double" w:sz="12" w:space="24" w:color="1E5FC7" w:shadow="1"/>
              <w:bottom w:val="double" w:sz="12" w:space="24" w:color="1E5FC7" w:shadow="1"/>
            </w:pgBorders>
            <w:cols w:num="2" w:space="567" w:equalWidth="1" w:sep="1"/>
          </w:sectPr>
        </w:body>
      </w:document>`;
    const bytes = zipSync({ 'word/document.xml': strToU8(xml) });
    const ab = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
    const cfg = readPageVisualConfig(ab);
    expect(cfg.background).toBe('E4F2DF');
    expect(cfg.borders).not.toBeNull();
    expect(cfg.borders?.display).toBe('firstPage');
    expect(cfg.borders?.shadow).toBe(true);
    expect(cfg.borders?.top?.val).toBe('double');
    expect(cfg.borders?.top?.color).toBe('1E5FC7');
    expect(cfg.columns).toEqual({ count: 2, spaceTwips: 567, separator: true });
  });
});

describe('PPTX Chinese localization helpers', () => {
  it('fills missing i18n keys and translates hardcoded English labels', () => {
    expect(PPTX_EXTRA_ZH_CN['pptx.masterView.collapse']).toBe('收起母版视图');
    expect(translatePptxUiText('Header & footer')).toBe('页眉和页脚');
    expect(translatePptxUiText('All Borders')).toBe('所有框线');
    expect(translatePptxUiText('Filled Round Bullets')).toBe('实心圆点');
    expect(translatePptxUiText('6 placeholders')).toBe('6 个占位符');
    expect(translatePptxUiText('89 elements')).toBe('89 个元素');
    expect(translatePptxUiText('89shape')).toBe('89 · 形状');
    expect(translatePptxUiText('49picture')).toBe('49 · 图片');
    // Unrelated user slide copy stays untouched
    expect(translatePptxUiText('Q3 财务汇报 Slide Deck')).toBe('Q3 财务汇报 Slide Deck');
  });
});
