import { runToolbarCommand, type Editor } from '@docx-editor.dev/core';

export type WordPainterMode = 'off' | 'once' | 'locked';
export type WordPainterLevel = 'none' | 'run' | 'paragraph';

export interface WordPainterState {
  mode: WordPainterMode;
  level: WordPainterLevel;
  active: boolean;
  locked: boolean;
}

export interface WordPainterController {
  state(): WordPainterState;
  press(): boolean;
  cancel(): boolean;
  apply(): boolean;
  refresh(): void;
  subscribe(listener: (state: WordPainterState) => void): () => void;
  dispose(): void;
}

interface SurfaceFormatPainter {
  state?: () => { mode?: WordPainterMode; level?: WordPainterLevel };
  press?: () => boolean;
  disarm?: () => void;
}

interface PainterSurface {
  formatPainter?: SurfaceFormatPainter;
}

type PainterEditor = Editor & {
  surface?: PainterSurface | null;
};

const CURSOR_STYLE_ID = 'qy-word-format-painter-cursor';
const OFF_STATE: WordPainterState = Object.freeze({
  mode: 'off',
  level: 'none',
  active: false,
  locked: false
});

function normalizeState(
  raw: { mode?: string; level?: string } | null | undefined
): WordPainterState {
  const mode: WordPainterMode =
    raw?.mode === 'once' || raw?.mode === 'locked' ? raw.mode : 'off';
  const level: WordPainterLevel =
    raw?.level === 'run' || raw?.level === 'paragraph' ? raw.level : 'none';
  return {
    mode,
    level,
    active: mode !== 'off',
    locked: mode === 'locked'
  };
}

function cursorValue(locked: boolean): string {
  const accent = locked ? '#d97706' : '#2563eb';
  const badge = locked
    ? `<rect x="2.5" y="3" width="8" height="7" rx="1.5" fill="#f59e0b" stroke="#92400e" stroke-width="1"/>
       <path d="M4.4 3V2.2a2.1 2.1 0 0 1 4.2 0V3" fill="none" stroke="#92400e" stroke-width="1"/>
       <circle cx="6.5" cy="6.5" r="1" fill="#78350f"/>`
    : `<circle cx="6.5" cy="6.5" r="3" fill="#ffffff" stroke="${accent}" stroke-width="1.2"/>
       <path d="M5.7 6.5h1.6" stroke="${accent}" stroke-width="1.2" stroke-linecap="round"/>`;
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="30" height="30" viewBox="0 0 30 30">
    <path d="M19.8 3.4 26.6 10.2 14.3 22.5l-6.8-6.8z" fill="#ffffff" stroke="${accent}" stroke-width="1.8" stroke-linejoin="round"/>
    <path d="M19.2 6.8 23.2 10.8" fill="none" stroke="${accent}" stroke-width="1.2" stroke-linecap="round"/>
    <path d="m10.2 15.2-2.4 4.9 3.2-.9 2.2 1.9.9-5.6z" fill="${accent}" stroke="#ffffff" stroke-width="1" stroke-linejoin="round"/>
    ${badge}
  </svg>`;
  return `url("data:image/svg+xml,${encodeURIComponent(svg)}") 4 26, copy`;
}

function ensureCursorStyle(doc: Document) {
  if (doc.getElementById(CURSOR_STYLE_ID)) return;
  const style = doc.createElement('style');
  style.id = CURSOR_STYLE_ID;
  style.dataset.qyWordPainter = 'true';
  style.textContent = `
    .word-painter-host.word-painter-active {
      --qy-word-painter-cursor: ${cursorValue(false)};
    }
    .word-painter-host.word-painter-active.word-painter-locked {
      --qy-word-painter-cursor: ${cursorValue(true)};
    }
    .word-painter-host.word-painter-active,
    .word-painter-host.word-painter-active .paper,
    .word-painter-host.word-painter-active .paper .docx-editor,
    .word-painter-host.word-painter-active .paper .docx-editor * {
      cursor: var(--qy-word-painter-cursor) !important;
    }
  `;
  doc.head.append(style);
}

function positionKey(position: unknown): string {
  if (!position || typeof position !== 'object') return '';
  const value = position as {
    blockId?: unknown;
    paragraphId?: unknown;
    paraId?: unknown;
    offset?: unknown;
  };
  const id = value.blockId ?? value.paragraphId ?? value.paraId ?? '';
  return `${String(id)}:${Number(value.offset ?? 0)}`;
}

function selectionKey(editor: Editor): string {
  const range = editor.getSelectionRange();
  if (!range) return '';
  return `${positionKey(range.anchor)}|${positionKey(range.head)}`;
}

function selectionCollapsed(editor: Editor): boolean {
  try {
    const highlighted = editor.snapshot().selectionCollapsed;
    if (typeof highlighted === 'boolean') return highlighted;
  } catch {
    /* fall through to the range comparison */
  }
  const range = editor.getSelectionRange();
  return !range || positionKey(range.anchor) === positionKey(range.head);
}

function documentRevision(editor: Editor): number {
  try {
    return editor.getDocumentHandle().revision;
  } catch {
    return -1;
  }
}

function isSelectionGestureKey(event: KeyboardEvent): boolean {
  if (['ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown', 'Home', 'End', 'PageUp', 'PageDown'].includes(event.key)) {
    return true;
  }
  return (event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 'a';
}

export function createWordPainter(
  editor: Editor,
  getHost: () => HTMLElement | null | undefined
): WordPainterController {
  if (typeof window === 'undefined' || typeof document === 'undefined') {
    return {
      state: () => OFF_STATE,
      press: () => false,
      cancel: () => false,
      apply: () => false,
      refresh: () => {},
      subscribe: () => () => {},
      dispose: () => {}
    };
  }

  const doc = document;
  ensureCursorStyle(doc);
  const listeners = new Set<(state: WordPainterState) => void>();
  let lastState: WordPainterState = OFF_STATE;
  let boundHost: HTMLElement | null = null;
  let disposed = false;
  let applyTimer: number | undefined;
  let gestureReady = false;
  let gestureStartSelection = '';
  let gestureStartRevision = -1;
  let lastAppliedSelection = '';

  const surface = (): SurfaceFormatPainter | undefined => {
    try {
      return (editor as PainterEditor).surface?.formatPainter;
    } catch {
      return undefined;
    }
  };

  const readState = (): WordPainterState => {
    let raw: { mode?: string; level?: string } | null | undefined;
    const enginePainter = surface();
    if (enginePainter?.state) {
      try {
        raw = enginePainter.state();
      } catch {
        raw = null;
      }
    }
    if (!raw) {
      try {
        raw = editor.snapshot().formatPainter;
      } catch {
        raw = null;
      }
    }
    return normalizeState(raw);
  };

  const notify = () => {
    for (const listener of listeners) {
      try {
        listener(lastState);
      } catch {
        /* a listener must not break editor interaction */
      }
    }
  };

  const sync = () => {
    if (disposed) return;
    const next = readState();
    const host = getHost() ?? null;
    if (host !== boundHost) {
      if (boundHost) {
        boundHost.classList.remove('word-painter-host', 'word-painter-active', 'word-painter-locked');
        delete boundHost.dataset.wordPainter;
      }
      boundHost = host;
    }
    if (boundHost) {
      boundHost.classList.add('word-painter-host');
      boundHost.classList.toggle('word-painter-active', next.active);
      boundHost.classList.toggle('word-painter-locked', next.locked);
      boundHost.dataset.wordPainter = next.mode;
    }
    const changed =
      next.mode !== lastState.mode ||
      next.level !== lastState.level ||
      next.active !== lastState.active ||
      next.locked !== lastState.locked;
    lastState = next;
    if (changed) notify();
  };

  const clearApplyTimer = () => {
    if (applyTimer !== undefined) {
      window.clearTimeout(applyTimer);
      applyTimer = undefined;
    }
  };

  const resetGesture = () => {
    clearApplyTimer();
    gestureReady = false;
    gestureStartSelection = '';
    gestureStartRevision = -1;
    lastAppliedSelection = '';
  };

  const applyToSelection = (): boolean => {
    if (!readState().active) return false;
    let ok = false;
    try {
      ok = editor.exec({ type: 'pasteFormatting' }).ok;
    } catch {
      ok = false;
    }
    sync();
    window.queueMicrotask(sync);
    return ok;
  };

  const scheduleApplyCheck = (delay = 45) => {
    clearApplyTimer();
    applyTimer = window.setTimeout(() => {
      applyTimer = undefined;
      if (disposed || !gestureReady) return;
      gestureReady = false;
      const current = readState();
      if (!current.active) return;
      if (selectionCollapsed(editor)) return;
      if (current.mode === 'locked') {
        // A locked painter stays active after the engine applies it. A revision
        // increase shows that the engine already painted this gesture.
        if (gestureStartRevision >= 0 && documentRevision(editor) > gestureStartRevision) {
          return;
        }
      }
      const key = selectionKey(editor);
      if (!key || key === gestureStartSelection || key === lastAppliedSelection) return;
      lastAppliedSelection = key;
      applyToSelection();
    }, delay);
  };

  const beginGesture = () => {
    clearApplyTimer();
    gestureStartSelection = selectionKey(editor);
    gestureStartRevision = documentRevision(editor);
    lastAppliedSelection = '';
    gestureReady = true;
  };

  const insidePaper = (event: Event): boolean => {
    const host = getHost();
    const paper = host?.querySelector<HTMLElement>('.paper');
    const target = event.composedPath().find(node => node instanceof Element) as Element | undefined;
    if (!paper || !target) return false;
    if (!paper.contains(target)) return false;
    return !target.closest('.word-options, .el-overlay, .word-dialog-layer, office-ui-dialog, dialog');
  };

  const press = (): boolean => {
    if (disposed) return false;
    const before = readState();
    let ok = false;
    try {
      ok = runToolbarCommand(editor, 'format.painter').ok;
    } catch {
      ok = false;
    }
    if (ok) {
      resetGesture();
      sync();
      window.queueMicrotask(sync);
      if (before.mode === 'off') {
        // Arm state can arrive through selectionChange just after the command.
        window.requestAnimationFrame(sync);
      }
    }
    return ok;
  };

  const cancel = (): boolean => {
    if (disposed) return false;
    const wasActive = readState().active;
    const enginePainter = surface();
    if (enginePainter?.disarm) {
      try {
        enginePainter.disarm();
      } catch {
        /* no-op when the surface has already detached */
      }
    }
    resetGesture();
    sync();
    window.queueMicrotask(sync);
    return wasActive;
  };

  const onPointerDown = (event: PointerEvent) => {
    if (disposed || event.button !== 0) return;
    if (!readState().active || !insidePaper(event)) return;
    beginGesture();
  };

  const onPointerUp = () => {
    if (disposed || !gestureReady) return;
    scheduleApplyCheck();
  };

  const onKeyDown = (event: KeyboardEvent) => {
    if (disposed || event.isComposing) return;
    const active = readState().active;
    if (event.key === 'Escape' && active) {
      const target = event.target;
      const insideOverlay =
        target instanceof Element &&
        target.closest('.el-overlay, .word-options, .word-dialog-layer, office-ui-dialog, dialog');
      if (!insideOverlay) {
        event.preventDefault();
        event.stopPropagation();
        event.stopImmediatePropagation();
        cancel();
      }
      return;
    }
    if (!active || !insidePaper(event) || !isSelectionGestureKey(event)) return;
    beginGesture();
  };

  const onKeyUp = (event: KeyboardEvent) => {
    if (disposed || !gestureReady) return;
    if (isSelectionGestureKey(event) || event.key === 'Shift' || event.key === 'Control' || event.key === 'Meta') {
      scheduleApplyCheck();
    }
  };

  const onEngineSelectionChange = () => {
    if (disposed) return;
    sync();
    window.queueMicrotask(sync);
  };

  doc.addEventListener('pointerdown', onPointerDown, true);
  doc.addEventListener('pointerup', onPointerUp, true);
  doc.addEventListener('pointercancel', onPointerUp, true);
  doc.addEventListener('keydown', onKeyDown, true);
  doc.addEventListener('keyup', onKeyUp, true);
  const stopEngineEvents = editor.on('selectionChange', onEngineSelectionChange);
  const stopDocumentChange = editor.on('change', onEngineSelectionChange);

  sync();

  return {
    state: () => lastState,
    press,
    cancel,
    apply: applyToSelection,
    refresh: sync,
    subscribe(listener) {
      listeners.add(listener);
      listener(lastState);
      return () => listeners.delete(listener);
    },
    dispose() {
      if (disposed) return;
      disposed = true;
      resetGesture();
      listeners.clear();
      doc.removeEventListener('pointerdown', onPointerDown, true);
      doc.removeEventListener('pointerup', onPointerUp, true);
      doc.removeEventListener('pointercancel', onPointerUp, true);
      doc.removeEventListener('keydown', onKeyDown, true);
      doc.removeEventListener('keyup', onKeyUp, true);
      stopEngineEvents();
      stopDocumentChange();
      if (boundHost) {
        boundHost.classList.remove('word-painter-host', 'word-painter-active', 'word-painter-locked');
        delete boundHost.dataset.wordPainter;
        boundHost = null;
      }
      if (!doc.querySelector('.word-painter-host')) {
        doc.getElementById(CURSOR_STYLE_ID)?.remove();
      }
    }
  };
}
