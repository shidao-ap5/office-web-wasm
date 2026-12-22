function extendFontList(root: ShadowRoot, families: string[]) {
  const input = root.querySelector<HTMLInputElement>('input[data-command="home.font-name"][aria-expanded=true]');
  const list = root.querySelector<HTMLElement>('.ribbon-list');
  if (!input || !list || list.dataset.extended) return;
  list.dataset.extended = 'true';
  const names = new Set(Array.from(list.children, item => item.textContent?.trim()));
  const options = document.createDocumentFragment();
  for (const family of new Set(families)) {
    if (names.has(family)) continue;
    const item = document.createElement('button');
    item.type = 'button';
    item.setAttribute('role', 'option');
    item.textContent = family;
    item.style.fontFamily = JSON.stringify(family);
    item.onmousedown = event => event.preventDefault();
    item.onclick = () => {
      input.value = family;
      input.dispatchEvent(new Event('change', { bubbles: true }));
      list.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, composed: true }));
    };
    options.append(item);
  }
  list.prepend(options);
}

export function syncWorkbookSurfaces(root: ShadowRoot, families: string[]) {
  extendFontList(root, families);

  const seen = new Set<string>();
  for (const toast of Array.from(root.querySelectorAll('.xve-toast')).toReversed()) {
    const label = toast.querySelector('.xve-toast-text');
    if (!label?.textContent) continue;
    if (label.textContent === '表不能包含合并单元格。') {
      const message = '选区包含合并单元格。请从列标题行开始选择数据区域，或先取消合并。';
      const dialog = root.querySelector('office-ui-dialog');
      const field = dialog?.querySelector('input[type=text],input:not([type])');
      if (dialog && field) {
        if (!dialog.querySelector('.range-error')) {
          const error = document.createElement('div');
          error.className = 'range-error';
          error.setAttribute('role', 'alert');
          error.textContent = message;
          field.addEventListener('input', () => error.remove(), { once: true });
          field.parentElement?.after(error);
        }
        toast.remove();
        continue;
      }
      label.textContent = message;
    }
    const key = toast.getAttribute('data-kind') + label.textContent;
    if (seen.has(key)) toast.remove();
    seen.add(key);
  }
}
