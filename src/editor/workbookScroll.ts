const STYLE_ID = 'qy-workbook-scroll-style';
const BAR_SIZE = 16;
const MIN_THUMB_SIZE = 28;

type ScrollAxis = 'x' | 'y';

interface BarParts {
  bar: HTMLDivElement;
  track: HTMLDivElement;
  thumb: HTMLSpanElement;
  prev: HTMLButtonElement;
  next: HTMLButtonElement;
  state: BarState;
}

interface BarState {
  maxScroll: number;
  trackSize: number;
  thumbSize: number;
  signature: string;
  drag?: {
    pointerId: number;
    start: number;
    startScroll: number;
    trackSpan: number;
    maxScroll: number;
  };
}

interface ScrollUI {
  grid: HTMLElement;
  scroller: HTMLElement;
  horizontal: BarParts;
  vertical: BarParts;
  resizeObserver: ResizeObserver;
}

const activeInstallers = new WeakMap<ShadowRoot, () => void>();

// Kdocs keeps both scrollbars visible, with 16px arrow wells, a 6px track and
// flat #dbdbdb thumbs. The grid engine otherwise relies on native scrollbars,
// which macOS hides until the pointer starts scrolling.
const SCROLL_CSS = `
.xve-frame .xg-root {
  --qy-scroll-bar-size: ${BAR_SIZE}px;
}

/* The engine sizes headers with zoom; workbookGrid's global 11px rule clipped
   multi-digit row numbers once the header scaled below their text width. */
.xve-frame .xg-root .xg-hd {
  box-sizing: border-box;
  padding: 0 1px;
  font-size: var(--qy-grid-header-size, 11px) !important;
  font-variant-numeric: tabular-nums;
  font-weight: 500;
  line-height: 1 !important;
  -webkit-font-smoothing: antialiased;
}

.xve-frame .xg-root .xg-hdr-col .xg-hd {
  padding-inline: 2px;
}

.xve-frame .xg-root .xg-hdr-row .xg-hd {
  padding-inline: 0;
  font-family: Arial, "Helvetica Neue", var(--office-font, sans-serif);
}

.xve-frame .xg-root .xg-corner::after {
  right: 2px;
  bottom: 2px;
  border-left-width: 6px;
  border-bottom-width: 6px;
}

.xve-frame .xg-root .xg-scroller {
  scrollbar-width: none;
  -ms-overflow-style: none;
}

.xve-frame .xg-root .xg-scroller::-webkit-scrollbar {
  display: none;
  width: 0;
  height: 0;
}

.qy-grid-scroll {
  position: absolute;
  z-index: 20;
  box-sizing: border-box;
  margin: 0;
  padding: 0;
  overflow: hidden;
  background: #ffffff;
  color: #757575;
  user-select: none;
  -webkit-user-select: none;
}

.qy-grid-scroll-x {
  bottom: 0;
  display: grid;
  grid-template-columns: ${BAR_SIZE}px minmax(0, 1fr) ${BAR_SIZE}px;
  align-items: center;
  height: ${BAR_SIZE}px;
}

.qy-grid-scroll-y {
  right: 0;
  display: grid;
  grid-template-rows: ${BAR_SIZE}px minmax(0, 1fr) ${BAR_SIZE}px;
  justify-items: center;
  width: ${BAR_SIZE}px;
}

.qy-grid-scroll-arrow {
  display: grid;
  place-items: center;
  width: ${BAR_SIZE}px;
  height: ${BAR_SIZE}px;
  min-width: ${BAR_SIZE}px;
  min-height: ${BAR_SIZE}px;
  margin: 0;
  padding: 0;
  border: 0;
  border-radius: 3px;
  appearance: none;
  -webkit-appearance: none;
  background: transparent;
  color: #757575;
  box-shadow: none;
  cursor: pointer;
  font: inherit;
  line-height: 0;
}

.qy-grid-scroll-arrow:hover:not(:disabled) {
  background: #f2f2f2;
  color: #4b4b4b;
}

.qy-grid-scroll-arrow:active:not(:disabled) {
  background: #e8e8e8;
}

.qy-grid-scroll-arrow:disabled {
  color: #c9c9c9;
  cursor: default;
}

.qy-grid-scroll-arrow:focus-visible,
.qy-grid-scroll-track:focus-visible {
  outline: 1px solid rgba(13, 157, 103, 0.55);
  outline-offset: -1px;
}

.qy-grid-scroll-arrow svg {
  display: block;
  width: 12px;
  height: 12px;
  overflow: visible;
}

.qy-grid-scroll-arrow path {
  fill: currentColor;
}

.qy-grid-scroll-next svg {
  transform: rotate(180deg);
}

.qy-grid-scroll-y .qy-grid-scroll-prev svg {
  transform: rotate(90deg);
}

.qy-grid-scroll-y .qy-grid-scroll-next svg {
  transform: rotate(270deg);
}

.qy-grid-scroll-track {
  position: relative;
  box-sizing: border-box;
  border-radius: 3px;
  background: transparent;
  touch-action: none;
  cursor: pointer;
}

.qy-grid-scroll-x .qy-grid-scroll-track {
  align-self: center;
  width: 100%;
  height: 6px;
}

.qy-grid-scroll-y .qy-grid-scroll-track {
  justify-self: center;
  width: 6px;
  height: 100%;
}

.qy-grid-scroll-thumb {
  position: absolute;
  top: 0;
  left: 0;
  display: block;
  border-radius: 3px;
  background: #dbdbdb;
  cursor: pointer;
  touch-action: none;
  will-change: transform;
}

.qy-grid-scroll-x .qy-grid-scroll-thumb {
  height: 6px;
}

.qy-grid-scroll-y .qy-grid-scroll-thumb {
  width: 6px;
}

.qy-grid-scroll-thumb:hover {
  background: #c4c4c4;
}

.qy-grid-scroll.is-dragging .qy-grid-scroll-thumb,
.qy-grid-scroll-thumb:active {
  background: #a8a8a8;
}

@media (pointer: coarse) {
  .qy-grid-scroll {
    --qy-coarse-bar: ${BAR_SIZE}px;
  }

  .qy-grid-scroll-track {
    min-height: 10px;
  }

  .qy-grid-scroll-x .qy-grid-scroll-track,
  .qy-grid-scroll-x .qy-grid-scroll-thumb {
    height: 8px;
  }

  .qy-grid-scroll-y .qy-grid-scroll-track {
    min-height: 0;
    min-width: 10px;
  }
}
`;

const ARROW_PATH =
  'M9.97612 4.60262C10.4224 4.32371 11 4.64617 11 5.17425L11 10.8261C11 11.346 10.4377 11.6694 9.99104 11.4068C8.29358 10.4089 7.03806 9.67075 5.33181 8.66766C4.89652 8.41176 4.88772 7.78244 5.31598 7.51481L9.97612 4.60262Z';

function appendStyle(root: ShadowRoot) {
  let style = root.querySelector<HTMLStyleElement>(`#${STYLE_ID}`);
  if (!style) {
    style = document.createElement('style');
    style.id = STYLE_ID;
    root.append(style);
  }
  if (style.textContent !== SCROLL_CSS) style.textContent = SCROLL_CSS;
  return style;
}

function createArrowButton(doc: Document, direction: 'prev' | 'next', axis: ScrollAxis) {
  const button = doc.createElement('button');
  button.type = 'button';
  button.className = `qy-grid-scroll-arrow qy-grid-scroll-${direction}`;
  const horizontal = axis === 'x';
  const back = direction === 'prev';
  const label = horizontal
    ? back
      ? '向左滚动'
      : '向右滚动'
    : back
      ? '向上滚动'
      : '向下滚动';
  button.setAttribute('aria-label', label);
  button.title = label;

  const svg = doc.createElementNS('http://www.w3.org/2000/svg', 'svg');
  svg.setAttribute('viewBox', '0 0 16 16');
  svg.setAttribute('aria-hidden', 'true');
  const path = doc.createElementNS('http://www.w3.org/2000/svg', 'path');
  path.setAttribute('d', ARROW_PATH);
  svg.append(path);
  button.append(svg);
  return button;
}

function createBar(doc: Document, axis: ScrollAxis): BarParts {
  const bar = doc.createElement('div');
  bar.className = `qy-grid-scroll qy-grid-scroll-${axis}`;
  bar.dataset.qyScroll = axis;
  const prev = createArrowButton(doc, 'prev', axis);
  const next = createArrowButton(doc, 'next', axis);
  const track = doc.createElement('div');
  track.className = 'qy-grid-scroll-track';
  track.tabIndex = 0;
  track.setAttribute('role', 'scrollbar');
  track.setAttribute('aria-orientation', axis === 'x' ? 'horizontal' : 'vertical');
  track.setAttribute('aria-valuemin', '0');
  track.setAttribute('aria-valuemax', '100');
  track.setAttribute('aria-valuenow', '0');

  const thumb = doc.createElement('span');
  thumb.className = 'qy-grid-scroll-thumb';
  thumb.setAttribute('aria-hidden', 'true');
  track.append(thumb);
  bar.append(prev, track, next);

  return {
    bar,
    track,
    thumb,
    prev,
    next,
    state: { maxScroll: 0, trackSize: 0, thumbSize: 0, signature: '' }
  };
}

function scrollOf(scroller: HTMLElement, axis: ScrollAxis) {
  return axis === 'x' ? scroller.scrollLeft : scroller.scrollTop;
}

function scrollMax(scroller: HTMLElement, axis: ScrollAxis) {
  return Math.max(
    0,
    axis === 'x'
      ? scroller.scrollWidth - scroller.clientWidth
      : scroller.scrollHeight - scroller.clientHeight
  );
}

function scrollViewport(scroller: HTMLElement, axis: ScrollAxis) {
  return axis === 'x' ? scroller.clientWidth : scroller.clientHeight;
}

function scrollExtent(scroller: HTMLElement, axis: ScrollAxis) {
  return axis === 'x' ? scroller.scrollWidth : scroller.scrollHeight;
}

function setAxisScroll(scroller: HTMLElement, axis: ScrollAxis, value: number, max = scrollMax(scroller, axis)) {
  const next = Math.max(0, Math.min(max, value));
  if (axis === 'x') scroller.scrollLeft = next;
  else scroller.scrollTop = next;
}

function bindBarEvents(ui: ScrollUI, parts: BarParts, axis: ScrollAxis) {
  const { bar, track, thumb, prev, next, state } = parts;
  const step = () => {
    const viewport = scrollViewport(ui.scroller, axis);
    return Math.max(axis === 'x' ? 48 : 40, Math.round(viewport * 0.12));
  };

  prev.addEventListener('click', () => {
    setAxisScroll(ui.scroller, axis, scrollOf(ui.scroller, axis) - step());
  });
  next.addEventListener('click', () => {
    setAxisScroll(ui.scroller, axis, scrollOf(ui.scroller, axis) + step());
  });

  track.addEventListener('pointerdown', event => {
    if (event.button !== 0 || event.target === thumb) return;
    const rect = track.getBoundingClientRect();
    const point = axis === 'x' ? event.clientX - rect.left : event.clientY - rect.top;
    const trackSpan = axis === 'x' ? rect.width : rect.height;
    const travel = Math.max(1, trackSpan - state.thumbSize);
    const thumbStart = Math.max(0, Math.min(travel, point - state.thumbSize / 2));
    setAxisScroll(ui.scroller, axis, (thumbStart / travel) * state.maxScroll, state.maxScroll);
    event.preventDefault();
  });

  thumb.addEventListener('pointerdown', event => {
    if (event.button !== 0) return;
    const trackRect = track.getBoundingClientRect();
    const trackSpan = axis === 'x' ? trackRect.width : trackRect.height;
    state.drag = {
      pointerId: event.pointerId,
      start: axis === 'x' ? event.clientX : event.clientY,
      startScroll: scrollOf(ui.scroller, axis),
      trackSpan: Math.max(1, trackSpan - state.thumbSize),
      maxScroll: state.maxScroll
    };
    thumb.setPointerCapture(event.pointerId);
    bar.classList.add('is-dragging');
    event.preventDefault();
    event.stopPropagation();
  });

  thumb.addEventListener('pointermove', event => {
    const drag = state.drag;
    if (!drag || drag.pointerId !== event.pointerId) return;
    const current = axis === 'x' ? event.clientX : event.clientY;
    const offset = ((current - drag.start) / drag.trackSpan) * drag.maxScroll;
    setAxisScroll(ui.scroller, axis, drag.startScroll + offset, drag.maxScroll);
    event.preventDefault();
  });

  const endDrag = (event: PointerEvent) => {
    if (!state.drag || state.drag.pointerId !== event.pointerId) return;
    state.drag = undefined;
    bar.classList.remove('is-dragging');
    if (thumb.hasPointerCapture(event.pointerId)) thumb.releasePointerCapture(event.pointerId);
  };
  thumb.addEventListener('pointerup', endDrag);
  thumb.addEventListener('pointercancel', endDrag);
  thumb.addEventListener('lostpointercapture', endDrag);

  track.addEventListener('keydown', event => {
    const max = scrollMax(ui.scroller, axis);
    const viewport = scrollViewport(ui.scroller, axis);
    const current = scrollOf(ui.scroller, axis);
    let next: number | undefined;
    if (axis === 'x') {
      if (event.key === 'ArrowLeft') next = current - 40;
      else if (event.key === 'ArrowRight') next = current + 40;
      else if (event.key === 'Home') next = 0;
      else if (event.key === 'End') next = max;
      else if (event.key === 'PageUp') next = current - viewport * 0.9;
      else if (event.key === 'PageDown') next = current + viewport * 0.9;
    } else {
      if (event.key === 'ArrowUp') next = current - 40;
      else if (event.key === 'ArrowDown') next = current + 40;
      else if (event.key === 'Home') next = 0;
      else if (event.key === 'End') next = max;
      else if (event.key === 'PageUp') next = current - viewport * 0.9;
      else if (event.key === 'PageDown') next = current + viewport * 0.9;
    }
    if (next === undefined) return;
    event.preventDefault();
    setAxisScroll(ui.scroller, axis, next, max);
  });

  bar.addEventListener(
    'wheel',
    event => {
      const delta =
        axis === 'x'
          ? event.shiftKey
            ? event.deltaY
            : event.deltaX || event.deltaY
          : event.deltaY || event.deltaX;
      if (!delta) return;
      event.preventDefault();
      setAxisScroll(ui.scroller, axis, scrollOf(ui.scroller, axis) + delta);
    },
    { passive: false }
  );
}

function setStyleValue(element: HTMLElement, name: string, value: string, current: { [key: string]: string }) {
  if (current[name] === value) return;
  element.style.setProperty(name, value);
  current[name] = value;
}

function syncBar(ui: ScrollUI, parts: BarParts, axis: ScrollAxis, styleCache: { [key: string]: string }) {
  const { track, thumb, prev, next, state } = parts;
  const max = scrollMax(ui.scroller, axis);
  const current = Math.min(max, Math.max(0, scrollOf(ui.scroller, axis)));
  const trackRect = track.getBoundingClientRect();
  const trackSize = axis === 'x' ? trackRect.width : trackRect.height;
  if (trackSize <= 0) return;

  const viewport = scrollViewport(ui.scroller, axis);
  const extent = scrollExtent(ui.scroller, axis);
  const ratio = extent > 0 ? Math.min(1, viewport / extent) : 1;
  let thumbSize = max > 0 ? Math.max(MIN_THUMB_SIZE, trackSize * ratio) : trackSize;
  thumbSize = Math.min(trackSize, thumbSize);
  if (max > 0 && trackSize > 16) thumbSize = Math.min(thumbSize, trackSize - 12);

  const travel = Math.max(0, trackSize - thumbSize);
  const progress = max > 0 ? current / max : 0;
  const position = progress * travel;
  const signature = `${trackSize.toFixed(2)}:${thumbSize.toFixed(2)}:${position.toFixed(2)}:${max.toFixed(2)}`;

  state.maxScroll = max;
  state.trackSize = trackSize;
  state.thumbSize = thumbSize;
  if (state.signature !== signature) {
    state.signature = signature;
    if (axis === 'x') {
      setStyleValue(thumb, 'width', `${thumbSize.toFixed(2)}px`, styleCache);
      setStyleValue(thumb, 'transform', `translate3d(${position.toFixed(2)}px,0,0)`, styleCache);
    } else {
      setStyleValue(thumb, 'height', `${thumbSize.toFixed(2)}px`, styleCache);
      setStyleValue(thumb, 'transform', `translate3d(0,${position.toFixed(2)}px,0)`, styleCache);
    }
  }

  const value = Math.round(progress * 100);
  if (track.getAttribute('aria-valuenow') !== String(value)) {
    track.setAttribute('aria-valuenow', String(value));
  }
  const atStart = max <= 0.5 || current <= 0.5;
  const atEnd = max <= 0.5 || current >= max - 0.5;
  if (prev.disabled !== atStart) prev.disabled = atStart;
  if (next.disabled !== atEnd) next.disabled = atEnd;
}

function visiblePaneEdge(root: HTMLElement, rootRect: DOMRect, selector: string, edge: 'left' | 'top') {
  const values: number[] = [];
  for (const node of root.querySelectorAll<HTMLElement>(selector)) {
    const rect = node.getBoundingClientRect();
    if (rect.width <= 0 || rect.height <= 0) continue;
    values.push((edge === 'left' ? rect.left : rect.top) - (edge === 'left' ? rootRect.left : rootRect.top));
  }
  return values.length ? Math.max(...values) : 0;
}

function positionBars(ui: ScrollUI) {
  const rootRect = ui.grid.getBoundingClientRect();
  if (rootRect.width <= 0 || rootRect.height <= 0) return;

  // With frozen panes the engine renders two header boxes; the scrolling pane
  // is the later one, so the bars start at its edge just like Kdocs.
  const left = visiblePaneEdge(ui.grid, rootRect, '.xg-hbox-col', 'left');
  const top = visiblePaneEdge(ui.grid, rootRect, '.xg-hbox-row', 'top');
  const maxLeft = Math.max(0, rootRect.width - BAR_SIZE - 32);
  const maxTop = Math.max(0, rootRect.height - BAR_SIZE - 24);
  const clampedLeft = Math.max(0, Math.min(maxLeft, left));
  const clampedTop = Math.max(0, Math.min(maxTop, top));

  ui.horizontal.bar.style.left = `${clampedLeft}px`;
  ui.horizontal.bar.style.right = `${BAR_SIZE}px`;
  ui.horizontal.bar.style.bottom = '0px';
  ui.vertical.bar.style.top = `${clampedTop}px`;
  ui.vertical.bar.style.right = '0px';
  ui.vertical.bar.style.bottom = `${BAR_SIZE}px`;
}

function syncHeaderFont(grid: HTMLElement) {
  let source = '';
  let firstVisible: HTMLElement | undefined;
  for (const header of grid.querySelectorAll<HTMLElement>('.xg-hd')) {
    const rect = header.getBoundingClientRect();
    if (rect.width > 0 && rect.height > 0 && header.style.fontSize) {
      source = header.style.fontSize;
      firstVisible = header;
      break;
    }
  }
  const current = grid.style.getPropertyValue('--qy-grid-header-size');
  if (!source) {
    if (current) grid.style.removeProperty('--qy-grid-header-size');
    return;
  }

  const factor = Number(/\*\s*([\d.]+)/.exec(source)?.[1] ?? 1);
  const base = Number.parseFloat(getComputedStyle(grid).getPropertyValue('--office-font-size-xs')) || 11;
  const engineSize = Math.max(6, base * factor);
  const currentSize = Number.parseFloat(getComputedStyle(firstVisible!).fontSize) || engineSize;
  let fit = 1;
  const doc = grid.ownerDocument;
  const range = doc.createRange();

  for (const header of grid.querySelectorAll<HTMLElement>('.xg-hd')) {
    const rect = header.getBoundingClientRect();
    if (rect.width <= 0 || rect.height <= 0) continue;
    // Keep the zoomed header text inside its box; three- and four-digit row
    // numbers otherwise lose their first or last glyph at 40% and below.
    fit = Math.min(fit, (rect.height - 1) / engineSize);
    if (!header.closest('.xg-hdr-row') || !header.textContent) continue;
    range.selectNodeContents(header);
    const textWidth = range.getBoundingClientRect().width * (engineSize / currentSize);
    if (textWidth > 0) fit = Math.min(fit, (rect.width - 1) / textWidth);
  }
  range.detach?.();

  const fitted = `${Math.max(1, engineSize * Math.min(1, fit * 0.985)).toFixed(3)}px`;
  if (current !== fitted) grid.style.setProperty('--qy-grid-header-size', fitted);
}

export function installWorkbookScroll(root: ShadowRoot): () => void {
  activeInstallers.get(root)?.();

  const style = appendStyle(root);
  const win = root.host?.ownerDocument?.defaultView;
  let ui: ScrollUI | undefined;
  let scheduled = false;
  let disposed = false;
  const horizontalStyles: { [key: string]: string } = {};
  const verticalStyles: { [key: string]: string } = {};

  const detach = () => {
    if (!ui) return;
    ui.resizeObserver.disconnect();
    ui.horizontal.bar.remove();
    ui.vertical.bar.remove();
    ui.grid.style.removeProperty('--qy-grid-header-size');
    ui = undefined;
  };

  const attach = (grid: HTMLElement, scroller: HTMLElement) => {
    if (ui?.grid === grid && ui.scroller === scroller) return;
    detach();
    const doc = grid.ownerDocument;
    const horizontal = createBar(doc, 'x');
    const vertical = createBar(doc, 'y');
    grid.append(horizontal.bar, vertical.bar);
    const resizeObserver = new ResizeObserver(() => schedule());
    resizeObserver.observe(grid);
    resizeObserver.observe(scroller);
    ui = { grid, scroller, horizontal, vertical, resizeObserver };
    bindBarEvents(ui, horizontal, 'x');
    bindBarEvents(ui, vertical, 'y');
  };

  function sync() {
    scheduled = false;
    if (disposed) return;
    if (!style.isConnected) root.append(style);
    const grid = root.querySelector<HTMLElement>('.xg-root');
    const scroller = grid?.querySelector<HTMLElement>('.xg-scroller');
    if (!grid || !scroller) {
      detach();
      return;
    }
    attach(grid, scroller);
    if (!ui) return;
    syncHeaderFont(grid);
    positionBars(ui);
    syncBar(ui, ui.horizontal, 'x', horizontalStyles);
    syncBar(ui, ui.vertical, 'y', verticalStyles);
  }

  function schedule() {
    if (scheduled || disposed) return;
    scheduled = true;
    requestAnimationFrame(sync);
  }

  const observer = new MutationObserver(records => {
    if (
      records.every(record => {
        const target = record.target;
        return target instanceof Element && !!target.closest('.qy-grid-scroll');
      })
    ) {
      return;
    }
    schedule();
  });
  observer.observe(root, {
    childList: true,
    subtree: true,
    attributes: true,
    attributeFilter: ['class', 'hidden', 'style', 'aria-selected']
  });

  const onScroll = () => schedule();
  const onResize = () => schedule();
  root.addEventListener('scroll', onScroll, true);
  win?.addEventListener('resize', onResize, { passive: true });

  const cleanup = () => {
    if (disposed) return;
    disposed = true;
    observer.disconnect();
    root.removeEventListener('scroll', onScroll, true);
    win?.removeEventListener('resize', onResize);
    detach();
    style.remove();
    activeInstallers.delete(root);
  };

  activeInstallers.set(root, cleanup);
  sync();
  return cleanup;
}
