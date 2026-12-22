import { normalizeRange, type CellRange, type ClipboardPayload, type EditSession } from 'ooxml-core/xlsx';
import { workbookIcon } from './workbookIcon';

const command = 'home.format-painter';
interface PainterCore {
  session?: EditSession;
  activeSheet: number;
  readOnly: boolean;
  selection: { get(): { ranges: CellRange[]; active: CellRange['start']; drawing?: number } };
  commands: { isEnabled(id: string): boolean };
  ctx: { requestRender(): void; toast(message: string, level: 'warning'): void };
}

export function installWorkbookPainter(root: ShadowRoot) {
  const host = root.host as HTMLElement & { core?: PainterCore };
  const core = host.core;
  const selector = 'button[data-command="home.format-painter"]';
  if (!core) return () => {};
  const events = new AbortController();
  const options = { capture: true, signal: events.signal };
  let source: { session: EditSession; payload: ClipboardPayload; locked: boolean } | undefined;
  let pointer: number | undefined;

  const range = () => {
    const { ranges, active } = core.selection.get();
    return normalizeRange(ranges[0] ?? { start: active, end: active });
  };
  const sync = () => {
    const button = root.querySelector<HTMLButtonElement>(selector);
    if (!button) return;
    if (button.disabled || core.readOnly) source = undefined;
    const mode = source?.locked ? 'locked' : source ? 'once' : '';
    if (mode) host.dataset.painter = mode;
    else delete host.dataset.painter;
    const hint = source?.locked ? '连续格式刷，单击或按 Esc 退出' : '格式刷，单击使用一次，双击连续使用';
    if (!button.disabled && button.title !== hint) button.title = hint;
    if (button.getAttribute('aria-pressed') !== String(!!source)) button.setAttribute('aria-pressed', String(!!source));
    button.setAttribute('aria-label', source?.locked ? '格式刷（连续使用中）' : '格式刷');
  };
  const cancel = () => {
    pointer = undefined;
    source = undefined;
    sync();
  };
  const failed = () => {
    cancel();
    core.ctx.toast('无法应用格式，请检查选区大小和工作表保护设置。', 'warning');
  };
  // Use the session directly. The built-in handler debounces distinct clicks and only paints the top-left cell.
  root.addEventListener(
    'click',
    event => {
      if (!(event instanceof MouseEvent) || !(event.target instanceof Element) || !event.target.closest(selector))
        return;
      event.stopImmediatePropagation();
      if (!core.session || core.readOnly || !core.commands.isEnabled(command)) return cancel();
      if (source) {
        if (event.detail !== 2 || source.locked) return cancel();
        source.locked = true;
      } else {
        try {
          source = { session: core.session, payload: core.session.copy(core.activeSheet, range()), locked: false };
        } catch {
          return failed();
        }
      }
      sync();
    },
    options
  );
  const apply = () => {
    if (!source) return;
    if (
      source.session !== core.session ||
      core.readOnly ||
      !core.commands.isEnabled(command) ||
      core.selection.get().drawing !== undefined
    )
      return cancel();
    try {
      core.session.paste(core.activeSheet, range(), source.payload, 'formats');
      if (!source.locked) cancel();
      core.ctx.requestRender();
    } catch {
      failed();
    }
  };
  root.addEventListener(
    'pointerdown',
    event => {
      if (!source || !(event instanceof PointerEvent) || event.button !== 0) return;
      if (event.composedPath().some(el => el instanceof Element && el.matches('.xg-q'))) pointer = event.pointerId;
    },
    options
  );
  document.addEventListener(
    'pointerup',
    event => {
      if (event.pointerId !== pointer) return;
      pointer = undefined;
      queueMicrotask(apply);
    },
    options
  );
  document.addEventListener(
    'pointercancel',
    () => {
      pointer = undefined;
    },
    options
  );
  document.addEventListener(
    'keydown',
    event => {
      if (!source) return;
      if (event.key === 'Escape') cancel();
      else if (event.target === host && event.key.startsWith('Arrow') && !event.shiftKey) queueMicrotask(apply);
    },
    options
  );
  host.addEventListener('sheet-change', cancel, options);
  host.style.setProperty('--sheet-brush', 'url("' + workbookIcon(command) + '") 2 14, crosshair');
  const observer = new MutationObserver(records => {
    if (records.some(record => record.target instanceof Element && record.target.matches(selector))) sync();
  });
  observer.observe(root, { subtree: true, attributes: true, attributeFilter: ['aria-pressed', 'title', 'disabled'] });
  sync();
  return () => {
    observer.disconnect();
    events.abort();
    cancel();

    host.style.removeProperty('--sheet-brush');
  };
}
