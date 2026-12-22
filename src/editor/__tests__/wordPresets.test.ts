import { expect, it } from 'vitest';
import { wordDates, watermarkNames, watermarkPreset } from '../wordPresets';

it('按本地日历生成数字与中文日期', () => {
  expect(wordDates(new Date(2026, 11, 16)).slice(0, 7)).toEqual([
    '2026年12月16日', '2026-12-16', '2026/12/16', '2026年12月16日星期三',
    '26.12.16', '二〇二六年十二月十六日', '二〇二六年十二月十六日星期三'
  ]);
  expect(wordDates(new Date(2024, 1, 29))[5]).toBe('二〇二四年二月二十九日');
  expect(wordDates(new Date(2026, 9, 10))[5]).toBe('二〇二六年十月十日');
});

it('水印模板区分横向与倾斜排版', () => {
  expect(watermarkNames.filter(n => watermarkPreset(n).layout === 'horizontal')).toEqual(['原件', '样本', '紧急']);
  expect(watermarkPreset('严禁复制').fontSizePt).toBeLessThan(watermarkPreset('保密').fontSizePt);
});
