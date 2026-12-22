import type { PptxElement, ShapeStyle, TextStyle } from 'ooxml-core/pptx';
import type { PowerPointViewerExpose } from 'pptx-vue-viewer';
import { textRunsStylePatch } from 'ooxml-core/pptx/editor/render/text-runs-style-patch';
import { applyFormatToElement, copyFormatFromElement, hasCopyableFormat, type ElementUpdate } from 'ooxml-ui/pptx';

export type DeckPainterMode = 'idle' | 'once' | 'locked';

export interface DeckPainterOptions {
  editor: HTMLElement;
  shell: HTMLElement;
  viewer: () => PowerPointViewerExpose | undefined;
  onModeChange?: (mode: DeckPainterMode) => void;
  onWarning?: (message: string) => void;
}

export interface DeckPainterHandle {
  cancel(): void;
  onSelectionChange(ids: readonly string[]): void;
  sync(): void;
  dispose(): void;
}

const PAINTER_SELECTOR = '[data-testid="format-painter-toggle"], [data-ribbon-control="home.clipboard.formatPainter"]';

export function installDeckPainter(options: DeckPainterOptions): DeckPainterHandle {
  const events = new AbortController();
  let mode: DeckPainterMode = 'idle';
  let copied:
    | {
        id: string;
        slideIndex: number;
        format: ReturnType<typeof copyFormatFromElement>;
      }
    | undefined;
  let justArmed = false;
  let suppressClickUntil = 0;
  let applying = false;
  let lastApplied = '';
  let notified: DeckPainterMode = 'idle';
  let disposed = false;

  const buttons = () => Array.from(options.editor.querySelectorAll<HTMLButtonElement>(PAINTER_SELECTOR));

  const notify = () => {
    if (notified === mode) return;
    notified = mode;
    options.onModeChange?.(mode);
  };

  const sync = () => {
    if (disposed) return;
    if (mode !== 'idle' && !copied) mode = 'idle';
    const label =
      mode === 'locked'
        ? '格式刷连续模式：按 Esc 或再次点击退出'
        : mode === 'once'
          ? '格式刷：请选择目标，再次点击可取消'
          : '格式刷（单击使用一次，双击连续使用）';
    for (const button of buttons()) {
      const nextMode = mode === 'idle' ? '' : mode;
      if ((button.dataset.qyPainterMode || '') !== nextMode) {
        button.dataset.qyPainterMode = nextMode;
      }
      const active = mode === 'idle' ? 'false' : 'true';
      if (button.dataset.active !== active) button.dataset.active = active;
      if (button.getAttribute('aria-pressed') !== active) button.setAttribute('aria-pressed', active);
      if (button.title !== label) button.title = label;
      const aria = mode === 'idle' ? '格式刷' : label;
      if (button.getAttribute('aria-label') !== aria) button.setAttribute('aria-label', aria);
    }
    if (mode === 'idle') delete options.shell.dataset.painter;
    else options.shell.dataset.painter = mode;
    notify();
  };

  const cancel = () => {
    copied = undefined;
    mode = 'idle';
    justArmed = false;
    applying = false;
    lastApplied = '';
    sync();
  };

  const arm = (locked: boolean) => {
    const viewer = options.viewer();
    if (!viewer) return;
    const ids = viewer.getSelectedElementIds();
    if (ids.length !== 1) {
      options.onWarning?.('请先选中一个可复制格式的对象');
      return;
    }
    const element = viewer.getElementById(ids[0]);
    if (!element || !hasCopyableFormat(element)) {
      options.onWarning?.('当前选中的对象没有可复制的文字或形状格式');
      return;
    }
    copied = {
      id: ids[0],
      slideIndex: viewer.getActiveSlideIndex(),
      format: copyFormatFromElement(element)
    };
    mode = locked ? 'locked' : 'once';
    justArmed = !locked;
    suppressClickUntil = 0;
    lastApplied = '';
    sync();
  };

  const applyToSelection = (ids: readonly string[]) => {
    if (!copied || mode === 'idle' || applying) return;
    const viewer = options.viewer();
    const slide = viewer?.getActiveSlide();
    if (!viewer || !slide) return cancel();
    const slideIndex = viewer.getActiveSlideIndex();
    const targets = ids.filter(id => !(slideIndex === copied?.slideIndex && id === copied.id));
    if (!targets.length) return;
    const signature = `${slide.id}|${targets.join(',')}`;
    if (signature === lastApplied) return;
    const updates: ElementUpdate[] = [];
    for (const id of targets) {
      const element = viewer.getElementById(id);
      if (!element || !hasCopyableFormat(element)) continue;
      const updated = applyFormatToElement(element, copied.format);
      const patch: Partial<PptxElement> & { shapeStyle?: ShapeStyle; textStyle?: TextStyle } = {};
      if (copied.format.shapeStyle && 'shapeStyle' in updated && updated.shapeStyle) {
        patch.shapeStyle = updated.shapeStyle;
      }
      if (copied.format.textStyle && 'textStyle' in updated && updated.textStyle) {
        // Explicit run formatting takes precedence over the text box style.
        const style = Object.fromEntries(Object.entries(copied.format.textStyle).filter(([, v]) => v !== undefined));
        Object.assign(patch, textRunsStylePatch(element, style));
      }
      if (Object.keys(patch).length) updates.push({ slideId: slide.id, elementId: id, patch });
    }
    if (!updates.length) return;
    lastApplied = signature;
    applying = true;
    Promise.resolve(viewer.updateElements(updates, { label: '格式刷' }))
      .catch(() => options.onWarning?.('格式刷无法应用到所选对象'))
      .finally(() => {
        applying = false;
        if (mode === 'once') cancel();
        else sync();
      });
  };

  options.editor.addEventListener(
    'click',
    event => {
      if (!(event instanceof MouseEvent) || !(event.target instanceof Element)) return;
      const button = event.target.closest<HTMLButtonElement>(PAINTER_SELECTOR);
      if (!button || !options.editor.contains(button)) return;
      event.preventDefault();
      event.stopImmediatePropagation();
      const now = performance.now();
      if (now < suppressClickUntil) return;
      if (mode !== 'idle') {
        if (event.detail === 2 && mode === 'once' && justArmed && copied) {
          mode = 'locked';
          justArmed = false;
          sync();
          return;
        }
        cancel();
        if (event.detail === 2) suppressClickUntil = now + 450;
        return;
      }
      if (button.disabled || button.getAttribute('aria-disabled') === 'true') return;
      arm(event.detail === 2);
    },
    { capture: true, signal: events.signal }
  );

  options.editor.ownerDocument.addEventListener(
    'keydown',
    event => {
      if (event.key !== 'Escape' || mode === 'idle') return;
      event.preventDefault();
      event.stopPropagation();
      cancel();
    },
    { capture: true, signal: events.signal }
  );

  // The viewer refuses edits during pointer capture. Commit once the gesture finishes.
  let dragging = false;
  options.editor.addEventListener(
    'pointerdown',
    () => {
      dragging = true;
    },
    { capture: true, signal: events.signal }
  );
  options.editor.ownerDocument.addEventListener(
    'pointerup',
    () => {
      if (!dragging) return;
      dragging = false;
      if (mode !== 'idle')
        requestAnimationFrame(() => {
          if (!disposed && !dragging) applyToSelection(options.viewer()?.getSelectedElementIds() ?? []);
        });
    },
    { capture: true, signal: events.signal }
  );
  options.editor.ownerDocument.addEventListener(
    'pointercancel',
    () => {
      dragging = false;
    },
    { signal: events.signal }
  );
  let frame = 0;
  const observer = new MutationObserver(() => {
    if (disposed || frame) return;
    frame = requestAnimationFrame(() => {
      frame = 0;
      sync();
    });
  });
  observer.observe(options.editor, {
    childList: true,
    subtree: true,
    attributes: true,
    attributeFilter: ['data-active', 'disabled', 'aria-disabled']
  });

  sync();
  return {
    cancel,
    onSelectionChange: ids => {
      if (mode === 'idle' || applying) return;
      if (dragging || !ids.length) return;
      applyToSelection(ids);
    },
    sync,
    dispose() {
      if (disposed) return;
      disposed = true;
      observer.disconnect();
      cancelAnimationFrame(frame);
      events.abort();
      copied = undefined;
      mode = 'idle';
      for (const button of buttons()) {
        delete button.dataset.qyPainterMode;
        delete button.dataset.active;
        button.setAttribute('aria-pressed', 'false');
        button.title = '格式刷';
        button.setAttribute('aria-label', '格式刷');
      }
      delete options.shell.dataset.painter;
    }
  };
}
