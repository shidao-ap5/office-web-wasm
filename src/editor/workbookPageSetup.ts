const MARGIN_NAMES: Record<string, string> = {
  Top: '上边距',
  前: '上边距',
  上边距: '上边距',
  Bottom: '下边距',
  后: '下边距',
  下边距: '下边距',
  Left: '左边距',
  左: '左边距',
  左边距: '左边距',
  Right: '右边距',
  右: '右边距',
  右边距: '右边距',
  Header: '页眉（距边界）',
  页眉: '页眉（距边界）',
  '页眉（距边界）': '页眉（距边界）',
  Footer: '页脚（距边界）',
  页脚: '页脚（距边界）',
  '页脚（距边界）': '页脚（距边界）'
};

const PAGE_NAMES: Record<string, string> = {
  'Scale %': '缩放比例（%）',
  '缩放 %': '缩放比例（%）',
  '缩放比例（%）': '缩放比例（%）',
  'Pages wide': '页宽（页）',
  页宽: '页宽（页）',
  '页宽（页）': '页宽（页）',
  'Pages tall': '页高（页）',
  页高: '页高（页）',
  '页高（页）': '页高（页）',
  'Paper size': '纸张大小',
  纸张大小: '纸张大小',
  'First page number': '起始页码',
  起始页码: '起始页码',
  'Use first page number': '使用起始页码',
  使用起始页码: '使用起始页码'
};

const MARGIN_PRESETS = [
  { key: 'normal', label: '常规', values: [0.75, 0.75, 0.7, 0.7, 0.3, 0.3], hint: '上下 0.75，左右 0.7，页眉页脚 0.3' },
  { key: 'wide', label: '宽', values: [1, 1, 1, 1, 0.5, 0.5], hint: '四边 1，页眉页脚 0.5' },
  { key: 'narrow', label: '窄', values: [0.75, 0.75, 0.25, 0.25, 0.3, 0.3], hint: '上下 0.75，左右 0.25，页眉页脚 0.3' }
] as const;

let pageSetupCounter = 0;

function setText(node: HTMLElement | null, value: string) {
  if (node && node.textContent !== value) node.textContent = value;
}

export function enhancePageSetupDialogs(scope: ParentNode, root: ShadowRoot): void {
  const dialogs = scope.querySelectorAll<HTMLElement>('office-ui-dialog[data-dialog="page-setup"]');
  for (const dialog of dialogs) {
    if (dialog.dataset.qyPageEnhanced === 'true') continue;
    const body = dialog.querySelector<HTMLElement>('.xve-dialog-body');
    const okButton = dialog.querySelector<HTMLButtonElement>('.xve-dialog-footer .xve-btn-primary');
    if (!body || !okButton) continue;
    setupPageSetup(dialog, body, root);
  }
}

function setupPageSetup(dialog: HTMLElement, body: HTMLElement, root: ShadowRoot) {
  const doc = root.ownerDocument;
  const view = doc.defaultView;
  const panels = Array.from(dialog.querySelectorAll<HTMLElement>('.xve-tabpanel'));

  for (const panel of panels) {
    const labelledBy = panel.getAttribute('aria-labelledby');
    const tab = labelledBy
      ? dialog.querySelector<HTMLElement>(`[role="tab"][id="${labelledBy.replace(/["\\]/g, '\\$&')}"]`)
      : null;
    if (tab?.dataset.tab) panel.dataset.qyPanel = tab.dataset.tab;
  }

  const pagePanel =
    panels.find(panel => panel.querySelector<HTMLInputElement>('input[type="radio"][value="fit"]')) ?? null;
  const marginPanel =
    panels.find(panel => {
      const legend = panel.querySelector<HTMLElement>('legend');
      return (
        legend !== null &&
        /页边距|Margins/i.test(legend.textContent || '') &&
        panel.querySelectorAll<HTMLInputElement>('input[type="number"]').length >= 6
      );
    }) ??
    panels.find(panel => panel.querySelectorAll<HTMLInputElement>('input[type="number"]').length >= 6) ??
    null;
  const headerPanel = panels.find(panel => panel.querySelector('textarea')) ?? null;

  for (const panel of panels) {
    for (const input of panel.querySelectorAll<HTMLInputElement>('input[type="number"]')) {
      const label = input.closest('.xve-field')?.querySelector<HTMLElement>('.xve-field-label') ?? null;
      const original = (label?.textContent || input.getAttribute('aria-label') || '').trim();
      const replacement = PAGE_NAMES[original];
      if (!replacement) continue;
      setText(label, replacement);
      if (input.getAttribute('aria-label') !== replacement) input.setAttribute('aria-label', replacement);
    }
    for (const select of panel.querySelectorAll<HTMLSelectElement>('select')) {
      const label = select.closest('.xve-field')?.querySelector<HTMLElement>('.xve-field-label') ?? null;
      const original = (label?.textContent || select.getAttribute('aria-label') || '').trim();
      const replacement = PAGE_NAMES[original];
      if (!replacement) continue;
      setText(label, replacement);
      if (select.getAttribute('aria-label') !== replacement) select.setAttribute('aria-label', replacement);
    }
    for (const check of panel.querySelectorAll<HTMLElement>('.xve-check')) {
      const input = check.querySelector<HTMLInputElement>('input[type="checkbox"]');
      const caption = check.querySelector<HTMLElement>('span');
      const original = (caption?.textContent || input?.getAttribute('aria-label') || '').trim();
      const replacement = PAGE_NAMES[original];
      if (!replacement) continue;
      setText(caption, replacement);
      if (input && input.getAttribute('aria-label') !== replacement) {
        input.setAttribute('aria-label', replacement);
      }
    }
  }

  let marginGrid: HTMLElement | null = null;
  let marginInputs: HTMLInputElement[] = [];
  if (marginPanel) {
    marginPanel.classList.add('qy-page-margins');
    const legend = marginPanel.querySelector<HTMLElement>('legend');
    setText(legend, '页边距（单位：英寸）');
    marginGrid =
      Array.from(marginPanel.querySelectorAll<HTMLElement>('fieldset')).find(
        fieldset => fieldset.querySelectorAll<HTMLInputElement>('input[type="number"]').length >= 6
      ) ?? null;
    marginGrid?.classList.add('qy-margin-grid');
    marginInputs = marginGrid
      ? Array.from(marginGrid.querySelectorAll<HTMLInputElement>('input[type="number"]'))
      : [];
    for (const field of marginGrid?.querySelectorAll<HTMLElement>('.xve-field') ?? []) {
      const caption = field.querySelector<HTMLElement>('.xve-field-label');
      const input = field.querySelector<HTMLInputElement>('input');
      const original = (caption?.textContent || input?.getAttribute('aria-label') || '').trim();
      const replacement = MARGIN_NAMES[original] || original;
      if (!replacement) continue;
      setText(caption ?? null, replacement);
      if (input) {
        if (input.getAttribute('aria-label') !== replacement) input.setAttribute('aria-label', replacement);
        input.setAttribute('inputmode', 'decimal');
      }
    }
    if (marginGrid && !marginPanel.querySelector('.qy-page-hint')) {
      const hint = doc.createElement('p');
      hint.className = 'qy-page-hint';
      hint.textContent =
        '页边距以英寸保存，1 英寸约为 2.54 厘米。可直接输入小数，例如 0.75 英寸约为 1.91 厘米。';
      marginGrid.before(hint);
    }
  }

  const scaleRow = pagePanel?.querySelector<HTMLElement>('.xve-row') ?? null;
  if (scaleRow && scaleRow.querySelectorAll<HTMLInputElement>('input[type="number"]').length >= 3) {
    scaleRow.classList.add('qy-page-scale-row');
  }
  if (headerPanel) {
    headerPanel.classList.add('qy-page-header');
    for (const row of headerPanel.querySelectorAll<HTMLElement>('.xve-row')) {
      row.classList.add('qy-page-header-row');
    }
  }

  let errorEl = dialog.querySelector<HTMLElement>('.qy-page-error');
  if (!errorEl) {
    errorEl = doc.createElement('div');
    errorEl.className = 'qy-page-error';
    errorEl.id = `qy-page-error-${++pageSetupCounter}`;
    errorEl.setAttribute('role', 'alert');
    errorEl.hidden = true;
    const tabs = dialog.querySelector<HTMLElement>('.xve-tabs');
    if (tabs) tabs.after(errorEl);
    else body.prepend(errorEl);
  }
  const alertEl = errorEl;

  const pageNumbers = pagePanel
    ? Array.from(pagePanel.querySelectorAll<HTMLInputElement>('input[type="number"]'))
    : [];
  const labelOf = (input: HTMLInputElement) =>
    (
      input.closest('.xve-field')?.querySelector<HTMLElement>('.xve-field-label')?.textContent ||
      input.getAttribute('aria-label') ||
      ''
    ).trim();
  const findPageNumber = (pattern: RegExp) =>
    pageNumbers.find(
      input => pattern.test(labelOf(input)) || pattern.test(input.getAttribute('aria-label') || '')
    ) ?? null;
  const scaleInput = findPageNumber(/缩放|scale/i);
  const wideInput = findPageNumber(/页宽|pages?\s*wide/i);
  const tallInput = findPageNumber(/页高|pages?\s*tall/i);
  const firstInput = findPageNumber(/起始页码|first\s*page/i);
  const adjustRadio = pagePanel?.querySelector<HTMLInputElement>('input[type="radio"][value="adjust"]') ?? null;
  const fitRadio = pagePanel?.querySelector<HTMLInputElement>('input[type="radio"][value="fit"]') ?? null;
  const firstCheckbox =
    Array.from(pagePanel?.querySelectorAll<HTMLInputElement>('input[type="checkbox"]') ?? []).find(
      input =>
        /起始|first\s*page|use\s*first/i.test(input.getAttribute('aria-label') || '') ||
        /使用起始页码|use\s*first/i.test(input.closest('.xve-check')?.textContent || '')
    ) ??
    pagePanel?.querySelector<HTMLInputElement>('input[type="checkbox"]') ??
    null;

  if (wideInput && wideInput.placeholder !== '自动') wideInput.placeholder = '自动';
  if (tallInput && tallInput.placeholder !== '自动') tallInput.placeholder = '自动';

  let presetButtons: HTMLButtonElement[] = [];
  if (marginPanel && marginGrid && marginInputs.length === 6 && !marginPanel.querySelector('.qy-page-presets')) {
    const row = doc.createElement('div');
    row.className = 'qy-page-presets';
    row.setAttribute('role', 'group');
    row.setAttribute('aria-label', '页边距预设');
    const caption = doc.createElement('span');
    caption.className = 'qy-page-presets-label';
    caption.textContent = '快速预设';
    row.append(caption);
    for (const preset of MARGIN_PRESETS) {
      const button = doc.createElement('button');
      button.type = 'button';
      button.className = 'qy-preset-btn';
      button.dataset.preset = preset.key;
      button.textContent = preset.label;
      button.title = `${preset.label}页边距（英寸）：${preset.hint}`;
      button.setAttribute('aria-pressed', 'false');
      button.addEventListener('click', () => {
        for (const [index, input] of marginInputs.entries()) {
          input.value = String(preset.values[index]);
          input.dispatchEvent(new Event('input', { bubbles: true }));
        }
        syncPresetState();
        refresh(!alertEl.hidden);
      });
      row.append(button);
      presetButtons.push(button);
    }
    marginGrid.before(row);
  }

  function syncPresetState() {
    if (!presetButtons.length || marginInputs.length !== 6) return;
    for (const button of presetButtons) {
      const preset = MARGIN_PRESETS.find(item => item.key === button.dataset.preset);
      const matched = Boolean(
        preset &&
          marginInputs.every((input, index) => {
            const raw = input.value.trim();
            return raw !== '' && Math.abs(Number(raw) - preset.values[index]) < 0.0005;
          })
      );
      const value = String(matched);
      if (button.getAttribute('aria-pressed') !== value) button.setAttribute('aria-pressed', value);
    }
  }

  function updateModes() {
    const fitMode = Boolean(fitRadio?.checked && !adjustRadio?.checked);
    if (scaleInput) {
      scaleInput.disabled = fitMode;
      scaleInput.closest('.xve-field')?.classList.toggle('qy-inactive', fitMode);
    }
    for (const input of [wideInput, tallInput]) {
      if (!input) continue;
      input.disabled = !fitMode;
      input.closest('.xve-field')?.classList.toggle('qy-inactive', !fitMode);
    }
    if (firstCheckbox && firstInput) {
      const disabled = !firstCheckbox.checked;
      firstInput.disabled = disabled;
      firstInput.closest('.xve-field')?.classList.toggle('qy-inactive', disabled);
    }
  }

  const setInvalid = (input: HTMLInputElement, invalid: boolean) => {
    if (invalid) {
      if (input.getAttribute('aria-invalid') !== 'true') input.setAttribute('aria-invalid', 'true');
      if (input.getAttribute('aria-describedby') !== alertEl.id) {
        input.setAttribute('aria-describedby', alertEl.id);
      }
    } else {
      if (input.hasAttribute('aria-invalid')) input.removeAttribute('aria-invalid');
      if (input.getAttribute('aria-describedby') === alertEl.id) input.removeAttribute('aria-describedby');
    }
  };

  interface PageProblem {
    input: HTMLInputElement;
    panel: HTMLElement;
    message: string;
  }

  const collectProblems = (): PageProblem[] => {
    const problems: PageProblem[] = [];
    for (const input of marginInputs) {
      const label = labelOf(input) || '页边距';
      const raw = input.value.trim();
      const value = Number(raw);
      if (input.validity.badInput || raw === '') {
        problems.push({ input, panel: marginPanel!, message: `请填写${label}` });
      } else if (!Number.isFinite(value)) {
        problems.push({ input, panel: marginPanel!, message: `${label}需填写有效数字` });
      } else if (value < 0 || value > 49) {
        problems.push({ input, panel: marginPanel!, message: `${label}需在 0–49 英寸之间` });
      }
    }
    if (pagePanel) {
      const fitMode = Boolean(fitRadio?.checked && !adjustRadio?.checked);
      if (fitMode) {
        for (const [input, name] of [
          [wideInput, '页宽（页）'],
          [tallInput, '页高（页）']
        ] as const) {
          if (!input) continue;
          const raw = input.value.trim();
          if (raw === '') continue;
          const value = Number(raw);
          if (input.validity.badInput || !Number.isInteger(value) || value < 0 || value > 32767) {
            problems.push({ input, panel: pagePanel, message: `${name}需填写 0–32767 之间的整数` });
          }
        }
      } else if (scaleInput) {
        const raw = scaleInput.value.trim();
        const value = Number(raw);
        if (scaleInput.validity.badInput || raw === '' || !Number.isFinite(value) || value < 10 || value > 400) {
          problems.push({ input: scaleInput, panel: pagePanel, message: '缩放比例需填写 10–400 之间的数值' });
        }
      }
      if (firstCheckbox?.checked && firstInput) {
        const raw = firstInput.value.trim();
        const value = Number(raw);
        if (firstInput.validity.badInput || raw === '' || !Number.isInteger(value) || value < 0 || value > 32767) {
          problems.push({ input: firstInput, panel: pagePanel, message: '起始页码需填写 0–32767 之间的整数' });
        }
      }
    }
    const panelOrder = new Map(panels.map((panel, index) => [panel, index]));
    return problems.toSorted((a, b) => (panelOrder.get(a.panel) ?? 0) - (panelOrder.get(b.panel) ?? 0));
  };

  const check = (showBanner: boolean): PageProblem[] => {
    const problems = collectProblems();
    const invalidInputs = new Set(problems.map(problem => problem.input));
    for (const input of dialog.querySelectorAll<HTMLInputElement>('input[type="number"]')) {
      setInvalid(input, invalidInputs.has(input));
    }
    if (problems.length) {
      if (showBanner) {
        alertEl.textContent =
          problems.length > 1
            ? `${problems[0].message}（另有 ${problems.length - 1} 项需修正）`
            : problems[0].message;
        alertEl.hidden = false;
      }
    } else {
      alertEl.hidden = true;
      alertEl.textContent = '';
    }
    return problems;
  };

  const revealProblem = (problem: PageProblem) => {
    const tabId = problem.panel.dataset.qyPanel;
    const tab = tabId
      ? dialog.querySelector<HTMLButtonElement>(`.xve-tab[data-tab="${tabId}"]`)
      : null;
    if (tab && problem.panel.hidden) tab.click();
    const focusInput = () => {
      if (!problem.input.isConnected) return;
      problem.input.focus({ preventScroll: true });
      problem.input.scrollIntoView({ block: 'center', inline: 'nearest' });
    };
    if (view) view.requestAnimationFrame(focusInput);
    else focusInput();
  };

  const refresh = (showBanner = !alertEl.hidden) => {
    updateModes();
    syncPresetState();
    check(showBanner);
  };

  dialog.addEventListener(
    'click',
    event => {
      const target = event.target;
      if (!(target instanceof Element) || !target.closest('.xve-dialog-footer .xve-btn-primary')) return;
      const problems = check(true);
      if (!problems.length) return;
      event.preventDefault();
      event.stopPropagation();
      event.stopImmediatePropagation();
      revealProblem(problems[0]);
    },
    true
  );

  dialog.addEventListener(
    'keydown',
    event => {
      if (event.key !== 'Enter' || event.isComposing || event.defaultPrevented) return;
      const target = event.target;
      if (!(target instanceof HTMLInputElement) || ['checkbox', 'radio', 'file'].includes(target.type)) {
        return;
      }
      const problems = check(true);
      if (!problems.length) return;
      event.preventDefault();
      event.stopPropagation();
      event.stopImmediatePropagation();
      revealProblem(problems[0]);
    },
    true
  );

  dialog.addEventListener('input', () => refresh());
  dialog.addEventListener('change', () => refresh());
  dialog.addEventListener('focusout', event => {
    const target = event.target;
    if (!(target instanceof HTMLInputElement) || target.type !== 'number') return;
    refresh(!alertEl.hidden);
  });

  updateModes();
  syncPresetState();
  check(false);
  dialog.dataset.qyPageEnhanced = 'true';

  const dismissStalePopovers = () => {
    if (!root.querySelector('.ribbon-popover:popover-open, .xve-ribbon-actions:popover-open')) return;
    const init = {
      bubbles: true,
      composed: true,
      cancelable: true,
      pointerType: 'mouse',
      isPrimary: true
    };
    const event =
      typeof PointerEvent === 'function'
        ? new PointerEvent('pointerdown', init)
        : new MouseEvent('pointerdown', init);
    doc.body.dispatchEvent(event);
  };
  if (view) view.setTimeout(dismissStalePopovers, 0);
  else dismissStalePopovers();
}
