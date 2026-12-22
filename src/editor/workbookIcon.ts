import icons from './workbookIcons.json';

// Isolate each SVG's styles and IDs from the editor and the other toolbar icons.
const urls = new Map(
  Object.entries(icons).map(([key, svg]) => [key, 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svg)])
);
export function workbookIcon(key: string) {
  return urls.get(key);
}
export function mountWorkbookIcon(button: HTMLElement, key: string) {
  const src = workbookIcon(key);
  if (!src) return;
  const image = document.createElement('img');
  image.src = src;
  image.className = 'sheet-icon';
  image.alt = '';
  image.draggable = false;
  image.width = image.height = key === 'caret' ? 12 : 16;
  button.prepend(image);
  return () => image.remove();
}
