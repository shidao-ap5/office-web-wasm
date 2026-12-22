import { resolveOoxmlPresetMapping, type PptxNativeAnimation, type PptxSlide } from 'ooxml-core/pptx';

// Imported effects can have both a native timeline entry and an editor preset.
// Match each entry only once so repeated effects on one shape still play.
export function preparePlayback(slides: readonly PptxSlide[]) {
  const undo: (() => void)[] = [];
  for (const slide of slides) {
    const original = slide.nativeAnimations;
    const remaining = [...(original ?? [])];
    const extra: PptxNativeAnimation[] = [];
    const effects = (slide.animations ?? []).toSorted((a, b) => (a.order ?? 0) - (b.order ?? 0));
    for (const effect of effects) {
      for (const name of [effect.entrance, effect.emphasis, effect.exit]) {
        const mapping = name && resolveOoxmlPresetMapping(name);
        if (!mapping || mapping.presetClass === 'path') continue;
        const index = remaining.findIndex(item =>
          item.targetId === effect.elementId && item.presetClass === mapping.presetClass && item.presetId === mapping.presetId
        );
        if (index >= 0) {
          remaining.splice(index, 1);
          continue;
        }
        extra.push({
          targetId: effect.elementId,
          trigger: effect.trigger ?? 'onClick',
          triggerShapeId: effect.triggerShapeId,
          triggerBookmark: effect.triggerBookmark,
          presetClass: mapping.presetClass,
          presetId: mapping.presetId,
          presetSubtype: mapping.defaultSubtype,
          durationMs: effect.durationMs ?? 500,
          delayMs: effect.delayMs ?? 0
        });
      }
    }
    if (!extra.length) continue;
    slide.nativeAnimations = [...(original ?? []), ...extra];
    undo.push(() => {
      if (original) slide.nativeAnimations = original;
      else delete slide.nativeAnimations;
    });
  }
  return () => undo.splice(0).forEach(restore => restore());
}
