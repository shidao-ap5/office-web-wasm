export type OfficeReaderKind = 'docx' | 'xlsx' | 'pptx';

export interface ReadingPosition {
  page: number;
  ratio: number;
}

export function getRenderedPages(root: HTMLElement, kind: OfficeReaderKind): HTMLElement[] {
  if (kind === 'docx') return Array.from(root.querySelectorAll<HTMLElement>('.docx-wrapper > section.docx'));
  if (kind === 'pptx') {
    return Array.from(root.querySelectorAll<HTMLElement>('.pptx-preview-wrapper > .pptx-preview-slide-wrapper'));
  }
  return [];
}

export function getPptxScroller(root: HTMLElement): HTMLElement | null {
  return root.querySelector<HTMLElement>('.pptx-preview-wrapper');
}

export function getVisiblePage(viewport: HTMLElement, pages: HTMLElement[]): number | null {
  if (!pages.length) return null;
  const view = viewport.getBoundingClientRect();
  if (view.width <= 0 || view.height <= 0) return null;
  let best = -1;
  let bestVisible = 0;
  for (let index = 0; index < pages.length; index += 1) {
    const rect = pages[index].getBoundingClientRect();
    if (rect.width <= 0 || rect.height <= 0) continue;
    const visible = Math.min(rect.bottom, view.bottom) - Math.max(rect.top, view.top);
    if (visible > bestVisible + 0.5) {
      bestVisible = visible;
      best = index;
    }
  }
  return best >= 0 ? best : null;
}

export function getPageBaseWidth(pages: HTMLElement[], zoomScale: number): number {
  if (!pages.length || !Number.isFinite(zoomScale) || zoomScale <= 0) return 0;
  let width = 0;
  for (const page of pages) {
    const current = page.getBoundingClientRect().width;
    if (current > width) width = current;
  }
  return width / zoomScale;
}

export function captureReadingPosition(viewport: HTMLElement, pages: HTMLElement[]): ReadingPosition | null {
  const page = getVisiblePage(viewport, pages);
  if (page === null) return null;
  const view = viewport.getBoundingClientRect();
  const rect = pages[page].getBoundingClientRect();
  if (rect.height <= 0) return null;
  return { page, ratio: (view.top - rect.top) / rect.height };
}

export function restoreReadingPosition(
  viewport: HTMLElement,
  pages: HTMLElement[],
  position: ReadingPosition | null
): void {
  if (!position || !pages[position.page]) return;
  const view = viewport.getBoundingClientRect();
  const rect = pages[position.page].getBoundingClientRect();
  const pageTop = viewport.scrollTop + rect.top - view.top;
  viewport.scrollTo({
    top: Math.max(0, pageTop + position.ratio * rect.height),
    left: viewport.scrollLeft,
    behavior: 'auto'
  });
}

export function scrollToPage(viewport: HTMLElement, page: HTMLElement, smooth: boolean): void {
  const view = viewport.getBoundingClientRect();
  const rect = page.getBoundingClientRect();
  viewport.scrollTo({
    top: Math.max(0, viewport.scrollTop + rect.top - view.top - 12),
    left: viewport.scrollLeft,
    behavior: smooth ? 'smooth' : 'auto'
  });
}

export function prefersReducedMotion(): boolean {
  return typeof window !== 'undefined' && Boolean(window.matchMedia?.('(prefers-reduced-motion: reduce)').matches);
}
