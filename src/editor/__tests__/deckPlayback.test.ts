import { expect, it } from 'vitest';
import type { PptxSlide } from 'ooxml-core/pptx';
import { preparePlayback } from '../deckPlayback';

it('放映时补齐新建的单击淡入，退出后恢复编辑数据', () => {
  const slide = { animations: [{ elementId: 'title', entrance: 'fadeIn', durationMs: 500 }] } as PptxSlide;
  const restore = preparePlayback([slide]);
  expect(slide.nativeAnimations).toMatchObject([{ targetId: 'title', presetClass: 'entr', presetId: 10, trigger: 'onClick', durationMs: 500 }]);
  restore();
  expect(slide).not.toHaveProperty('nativeAnimations');
});

it('不重复播放已导入的动画', () => {
  const slide = {
    nativeAnimations: [{ targetId: 'title', presetClass: 'entr', presetId: 10 }],
    animations: [{ elementId: 'title', entrance: 'fadeIn' }]
  } as PptxSlide;
  const original = slide.nativeAnimations;
  preparePlayback([slide])();
  expect(slide.nativeAnimations).toBe(original);
});

it('保留同一对象新加的强调、退出和重复效果，按顺序播放', () => {
  const slide = {
    nativeAnimations: [{ targetId: 'title', presetClass: 'entr', presetId: 10 }],
    animations: [
      { elementId: 'title', exit: 'fadeOut', order: 3 },
      { elementId: 'title', entrance: 'fadeIn', order: 0 },
      { elementId: 'title', emphasis: 'spin', order: 1, delayMs: 200 },
      { elementId: 'title', emphasis: 'spin', order: 2 }
    ]
  } as PptxSlide;
  const before = structuredClone(slide);
  const restore = preparePlayback([slide]);
  expect(slide.nativeAnimations?.map(item => item.presetClass)).toEqual(['entr', 'emph', 'emph', 'exit']);
  expect(slide.nativeAnimations?.[1]?.delayMs).toBe(200);
  restore();
  expect(slide).toEqual(before);
});

it('一个条目里的进入和退出分别播放', () => {
  const slide = { animations: [{ elementId: 'title', entrance: 'fadeIn', exit: 'fadeOut' }] } as PptxSlide;
  const restore = preparePlayback([slide]);
  expect(slide.nativeAnimations?.map(item => item.presetClass)).toEqual(['entr', 'exit']);
  restore();
});
