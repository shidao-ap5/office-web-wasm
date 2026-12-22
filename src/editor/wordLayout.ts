import { rememberSelection } from './wordSelection';
import type { Editor } from '@docx-editor.dev/core';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

export interface PageBorderEdge {
  val: string;
  sz: number; // eighth-points, e.g. 4 = 0.5pt, 12 = 1.5pt
  color: string; // 6-char hex uppercase or 'auto'
  space: number; // points 1..31
}

export interface PageBorderConfig {
  offsetFrom: 'page' | 'text';
  display: 'allPages' | 'firstPage' | 'notFirstPage';
  zOrder: 'front' | 'back';
  shadow: boolean;
  top?: PageBorderEdge;
  bottom?: PageBorderEdge;
  left?: PageBorderEdge;
  right?: PageBorderEdge;
}

export interface ColumnConfig {
  count: number;
  spaceTwips: number;
  separator: boolean;
}

export interface PageVisualConfig {
  background: string; // '' or 6-char uppercase hex
  borders: PageBorderConfig | null;
  columns: ColumnConfig;
}

export type LayoutChange =
  | { header: string; style: string; size: number }
  | { columns: number; spaceTwips?: number; separator?: boolean }
  | { background: string }
  | { pgBorders: PageBorderConfig | null; scope?: 'document' | 'section'; sectionIndex?: number }
  | { oMathXml: string; paragraphIndex: number; fallbackText?: string }
  | { protectParagraph: string; unlock: boolean };

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const M_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math';

const SECT_PR_AFTER_COLS = [
  'formProt',
  'vAlign',
  'noEndnote',
  'titlePg',
  'textDirection',
  'bidi',
  'rtlGutter',
  'docGrid',
  'printerSettings',
  'sectPrChange'
];

const SECT_PR_AFTER_PGBORDERS = ['lnNumType', 'pgNumType', 'cols', ...SECT_PR_AFTER_COLS];

function safeUnzipDocx(buffer: ArrayBuffer): Record<string, Uint8Array> {
  let expanded = 0;
  return unzipSync(new Uint8Array(buffer), {
    filter(entry) {
      expanded += entry.originalSize;
      if (expanded > 64 * 1024 * 1024 || /(^\/|\.\.|\\)/.test(entry.name)) {
        throw new Error('无法安全处理此文档的页面设置');
      }
      return true;
    }
  });
}

function parseXmlDoc(bytes: Uint8Array): Document {
  const xml = strFromU8(bytes);
  if (/<!DOCTYPE/i.test(xml)) throw new Error('文档格式不受支持');
  const doc = new DOMParser().parseFromString(xml, 'application/xml');
  if (doc.querySelector('parsererror')) throw new Error('无法读取页面设置');
  return doc;
}

function directChild(el: Element, ns: string, name: string): Element | undefined {
  return Array.from(el.children).find(c => c.namespaceURI === ns && c.localName === name);
}

function wAttr(el: Element | undefined, ns: string, name: string): string {
  if (!el) return '';
  return el.getAttributeNS(ns, name) || el.getAttribute(`w:${name}`) || el.getAttribute(name) || '';
}

function parseEdge(el: Element | undefined, ns: string): PageBorderEdge | undefined {
  if (!el) return undefined;
  const val = wAttr(el, ns, 'val') || 'single';
  if (val === 'none' || val === 'nil') return undefined;
  const szRaw = Number.parseInt(wAttr(el, ns, 'sz'), 10);
  const spaceRaw = Number.parseInt(wAttr(el, ns, 'space'), 10);
  const colorRaw = wAttr(el, ns, 'color');
  const shadow = wAttr(el, ns, 'shadow');
  void shadow;
  return {
    val,
    sz: Number.isFinite(szRaw) && szRaw > 0 ? szRaw : 6,
    color: /^[0-9a-fA-F]{6}$/.test(colorRaw) ? colorRaw.toUpperCase() : '000000',
    space: Number.isFinite(spaceRaw) && spaceRaw >= 0 ? spaceRaw : 24
  };
}

function parsePgBorders(sectPr: Element | undefined, ns: string): PageBorderConfig | null {
  if (!sectPr) return null;
  const node = directChild(sectPr, ns, 'pgBorders');
  if (!node) return null;
  const topEl = directChild(node, ns, 'top');
  const bottomEl = directChild(node, ns, 'bottom');
  const leftEl = directChild(node, ns, 'left');
  const rightEl = directChild(node, ns, 'right');
  const top = parseEdge(topEl, ns);
  const bottom = parseEdge(bottomEl, ns);
  const left = parseEdge(leftEl, ns);
  const right = parseEdge(rightEl, ns);
  if (!top && !bottom && !left && !right) return null;
  const offsetFrom = wAttr(node, ns, 'offsetFrom') === 'page' ? 'page' : 'text';
  const displayRaw = wAttr(node, ns, 'display');
  const display =
    displayRaw === 'firstPage' || displayRaw === 'notFirstPage' ? displayRaw : 'allPages';
  const zOrder = wAttr(node, ns, 'zOrder') === 'back' ? 'back' : 'front';
  const hasShadow = [topEl, bottomEl, leftEl, rightEl].some(
    el => el && ['1', 'true', 'on'].includes(wAttr(el, ns, 'shadow'))
  );
  return {
    offsetFrom,
    display,
    zOrder,
    shadow: hasShadow,
    top,
    bottom,
    left,
    right
  };
}

function attrMapFromOpenTag(tag: string): Record<string, string> {
  const attrs: Record<string, string> = {};
  const attrRegex = /(?:[a-zA-Z_][\w-]*:)?([a-zA-Z_][\w-]*)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
  let m: RegExpExecArray | null;
  while ((m = attrRegex.exec(tag)) !== null) {
    attrs[m[1]] = m[2] ?? m[3] ?? '';
  }
  return attrs;
}

function readEdgeFromTag(xml: string, edgeName: 'top' | 'left' | 'bottom' | 'right'): PageBorderEdge | undefined {
  const re = new RegExp(`<(?:w:)?${edgeName}\\b([^>]*)/?>`);
  const match = re.exec(xml);
  if (!match) return undefined;
  const attrs = attrMapFromOpenTag(match[1]);
  const val = attrs.val || 'single';
  if (val === 'none' || val === 'nil') return undefined;
  const szRaw = Number.parseInt(attrs.sz || '', 10);
  const spaceRaw = Number.parseInt(attrs.space || '', 10);
  const colorRaw = attrs.color || '';
  return {
    val,
    sz: Number.isFinite(szRaw) && szRaw > 0 ? szRaw : 6,
    color: /^[0-9a-fA-F]{6}$/.test(colorRaw) ? colorRaw.toUpperCase() : '000000',
    space: Number.isFinite(spaceRaw) && spaceRaw >= 0 ? spaceRaw : 24
  };
}

/** Read current document visual settings (background, page borders, columns) safely from DOCX bytes. */
export function readPageVisualConfig(buffer: ArrayBuffer): PageVisualConfig {
  const fallback: PageVisualConfig = {
    background: '',
    borders: null,
    columns: { count: 1, spaceTwips: 720, separator: false }
  };
  try {
    const parts = safeUnzipDocx(buffer);
    if (!parts['word/document.xml']) return fallback;
    const xml = strFromU8(parts['word/document.xml']);
    if (/<!DOCTYPE/i.test(xml)) return fallback;

    if (typeof DOMParser !== 'undefined') {
      const doc = parseXmlDoc(parts['word/document.xml']);
      const root = doc.documentElement;
      const ns = root.namespaceURI || W_NS;
      const bgNode = directChild(root, ns, 'background');
      const bgRaw = wAttr(bgNode, ns, 'color');
      const background = /^[0-9a-fA-F]{6}$/.test(bgRaw) ? bgRaw.toUpperCase() : '';
      const body = directChild(root, ns, 'body');
      const sections = body
        ? Array.from(body.getElementsByTagNameNS(ns, 'sectPr')).filter(
            s => s.parentElement === body || s.parentElement?.localName === 'pPr'
          )
        : [];
      const activeSection = sections[sections.length - 1];
      const borders = parsePgBorders(activeSection, ns);
      const colsNode = activeSection ? directChild(activeSection, ns, 'cols') : undefined;
      const colCount = Number.parseInt(wAttr(colsNode, ns, 'num'), 10);
      const colSpace = Number.parseInt(wAttr(colsNode, ns, 'space'), 10);
      const colSep = ['1', 'true', 'on'].includes(wAttr(colsNode, ns, 'sep'));
      return {
        background,
        borders,
        columns: {
          count: Number.isFinite(colCount) && colCount >= 1 ? Math.min(4, colCount) : 1,
          spaceTwips: Number.isFinite(colSpace) && colSpace >= 0 ? colSpace : 720,
          separator: colSep
        }
      };
    }

    // Pure XML tag reader fallback for non-DOM Node test environments
    const bgMatch = /<(?:w:)?background\b([^>]*)\/?>/.exec(xml);
    const bgAttrs = bgMatch ? attrMapFromOpenTag(bgMatch[1]) : {};
    const background = /^[0-9a-fA-F]{6}$/.test(bgAttrs.color || '') ? bgAttrs.color.toUpperCase() : '';

    const sectMatches = [...xml.matchAll(/<(?:w:)?sectPr\b[^>]*>([\s\S]*?)<\/(?:w:)?sectPr>/g)];
    const sectXml = sectMatches[sectMatches.length - 1]?.[1] || '';

    let borders: PageBorderConfig | null = null;
    const pgMatch = /<(?:w:)?pgBorders\b([^>]*)>([\s\S]*?)<\/(?:w:)?pgBorders>/.exec(sectXml);
    if (pgMatch) {
      const pgAttrs = attrMapFromOpenTag(pgMatch[1]);
      const inner = pgMatch[2];
      const top = readEdgeFromTag(inner, 'top');
      const bottom = readEdgeFromTag(inner, 'bottom');
      const left = readEdgeFromTag(inner, 'left');
      const right = readEdgeFromTag(inner, 'right');
      if (top || bottom || left || right) {
        borders = {
          offsetFrom: pgAttrs.offsetFrom === 'page' ? 'page' : 'text',
          display:
            pgAttrs.display === 'firstPage' || pgAttrs.display === 'notFirstPage'
              ? pgAttrs.display
              : 'allPages',
          zOrder: pgAttrs.zOrder === 'back' ? 'back' : 'front',
          shadow: /shadow\s*=\s*"(?:1|true|on)"/.test(inner),
          top,
          bottom,
          left,
          right
        };
      }
    }

    const colMatch = /<(?:w:)?cols\b([^>]*)\/?>/.exec(sectXml);
    const colAttrs = colMatch ? attrMapFromOpenTag(colMatch[1]) : {};
    const colCount = Number.parseInt(colAttrs.num || '', 10);
    const colSpace = Number.parseInt(colAttrs.space || '', 10);
    return {
      background,
      borders,
      columns: {
        count: Number.isFinite(colCount) && colCount >= 1 ? Math.min(4, colCount) : 1,
        spaceTwips: Number.isFinite(colSpace) && colSpace >= 0 ? colSpace : 720,
        separator: ['1', 'true', 'on'].includes(colAttrs.sep || '')
      }
    };
  } catch {
    return fallback;
  }
}

function updateDisplayBackgroundShape(parts: Record<string, Uint8Array>, enabled: boolean) {
  const settingsBytes = parts['word/settings.xml'];
  if (!settingsBytes) return;
  try {
    const settingsDoc = parseXmlDoc(settingsBytes);
    const root = settingsDoc.documentElement;
    const ns = root.namespaceURI || W_NS;
    const existing = directChild(root, ns, 'displayBackgroundShape');
    if (enabled) {
      if (!existing) {
        const el = settingsDoc.createElementNS(ns, 'w:displayBackgroundShape');
        root.prepend(el);
      }
    } else if (existing) {
      existing.remove();
    }
    parts['word/settings.xml'] = strToU8(new XMLSerializer().serializeToString(settingsDoc));
  } catch {
    // Non-fatal if settings.xml uses non-standard shape
  }
}

function collectBodyParagraphs(body: Element, ns: string): Element[] {
  return Array.from(body.getElementsByTagNameNS(ns, 'p')).filter(p => {
    for (let cur = p.parentElement; cur; cur = cur.parentElement) {
      if (cur.localName === 'txbxContent' || cur.localName === 'hdr' || cur.localName === 'ftr') return false;
    }
    return true;
  });
}

// The editor exposes commands for page size/margins/header-footer options, while
// section borders, columns, page color and OOXML math insert cleanly as one undoable step.
export async function layoutChange(editor: Editor, change: LayoutChange) {
  const expected = editor.getDocumentHandle();
  if (editor.getEditingMode() !== 'editing' || editor.snapshot().documentProtection?.enforced) {
    throw new Error('请在未受保护的编辑模式下操作');
  }
  const buffer = await editor.save();
  const parts = safeUnzipDocx(buffer);
  const path = 'header' in change ? change.header.replace(/^\//, '') : 'word/document.xml';
  if (!parts[path]) throw new Error('未找到对应的文档内容');
  const doc = parseXmlDoc(parts[path]);
  const root = doc.documentElement;
  const ns = root.namespaceURI;
  const body =
    'header' in change
      ? root.localName === 'hdr'
        ? root
        : undefined
      : doc.getElementsByTagNameNS(ns || W_NS, 'body')[0];
  if (!ns || !body) throw new Error('无法读取页面设置');
  const make = (name: string) => doc.createElementNS(ns, `w:${name}`);
  const set = (el: Element, name: string, val: string) => el.setAttributeNS(ns, `w:${name}`, val);
  const child = (el: Element, name: string) => directChild(el, ns, name);

  if ('header' in change) {
    // Keep tables, page fields, tabs and unrelated border edges intact.
    const paragraph = body.lastElementChild;
    if (!paragraph || paragraph.localName !== 'p' || body.getElementsByTagNameNS(ns, 'lock').length) {
      throw new Error('请选择末尾为普通段落的未锁定页眉');
    }
    let properties = child(paragraph, 'pPr');
    if (!properties) {
      properties = make('pPr');
      paragraph.prepend(properties);
    }
    let borders = child(properties, 'pBdr');
    if (!borders) {
      borders = make('pBdr');
      const prior = [
        'pStyle',
        'keepNext',
        'keepLines',
        'pageBreakBefore',
        'framePr',
        'widowControl',
        'numPr',
        'suppressLineNumbers'
      ];
      properties.insertBefore(borders, Array.from(properties.children).find(n => !prior.includes(n.localName)) ?? null);
    }
    const line = make('bottom');
    set(line, 'val', change.style);
    if (change.size) {
      set(line, 'sz', String(change.size));
      set(line, 'color', 'auto');
      set(line, 'space', '1');
    }
    const old = child(borders, 'bottom');
    if (old) old.replaceWith(line);
    else borders.insertBefore(line, Array.from(borders.children).find(n => ['right', 'between', 'bar'].includes(n.localName)) ?? null);
  } else if ('background' in change) {
    const old = child(root, 'background');
    if (old?.childElementCount) throw new Error('原文件包含复杂背景，已保留原设置');
    old?.remove();
    const hex = change.background.replace(/^#/, '').toUpperCase();
    if (hex && /^[0-9A-F]{6}$/.test(hex)) {
      const el = make('background');
      set(el, 'color', hex);
      root.prepend(el);
      updateDisplayBackgroundShape(parts, true);
    } else {
      updateDisplayBackgroundShape(parts, false);
    }
  } else if ('pgBorders' in change) {
    if (!child(body, 'sectPr')) body.append(make('sectPr'));
    const allSections = Array.from(body.getElementsByTagNameNS(ns, 'sectPr')).filter(
      s => s.parentElement === body || s.parentElement?.localName === 'pPr'
    );
    const targets =
      change.scope === 'section'
        ? [allSections[Math.min(allSections.length - 1, Math.max(0, change.sectionIndex ?? allSections.length - 1))]]
        : allSections;
    for (const section of targets) {
      if (!section) continue;
      child(section, 'pgBorders')?.remove();
      const cfg = change.pgBorders;
      if (!cfg || (!cfg.top && !cfg.bottom && !cfg.left && !cfg.right)) continue;
      const pgBorders = make('pgBorders');
      set(pgBorders, 'offsetFrom', cfg.offsetFrom);
      if (cfg.display !== 'allPages') set(pgBorders, 'display', cfg.display);
      if (cfg.zOrder === 'back') set(pgBorders, 'zOrder', 'back');
      for (const side of ['top', 'left', 'bottom', 'right'] as const) {
        const edge = cfg[side];
        if (!edge) continue;
        const edgeEl = make(side);
        set(edgeEl, 'val', edge.val || 'single');
        set(edgeEl, 'sz', String(Math.max(2, Math.min(96, Math.round(edge.sz)))));
        set(edgeEl, 'space', String(Math.max(0, Math.min(31, Math.round(edge.space)))));
        const colorHex = edge.color === 'auto' ? 'auto' : edge.color.replace(/^#/, '').toUpperCase();
        set(edgeEl, 'color', /^[0-9A-F]{6}$/.test(colorHex) ? colorHex : '000000');
        if (cfg.shadow && (side === 'bottom' || side === 'right')) set(edgeEl, 'shadow', '1');
        pgBorders.append(edgeEl);
      }
      section.insertBefore(
        pgBorders,
        Array.from(section.children).find(n => SECT_PR_AFTER_PGBORDERS.includes(n.localName)) ?? null
      );
    }
  } else if ('columns' in change) {
    if (!child(body, 'sectPr')) body.append(make('sectPr'));
    for (const section of Array.from(body.getElementsByTagNameNS(ns, 'sectPr'))) {
      if (section.parentElement !== body && section.parentElement?.localName !== 'pPr') continue;
      const cols = make('cols');
      set(cols, 'num', String(Math.max(1, Math.min(4, Math.round(change.columns)))));
      set(cols, 'space', String(Math.max(0, Math.round(change.spaceTwips ?? 720))));
      set(cols, 'equalWidth', '1');
      if (change.separator) set(cols, 'sep', '1');
      const previous = child(section, 'cols');
      if (previous) previous.replaceWith(cols);
      else {
        section.insertBefore(
          cols,
          Array.from(section.children).find(n => SECT_PR_AFTER_COLS.includes(n.localName)) ?? null
        );
      }
    }
  } else if ('oMathXml' in change) {
    const paragraphs = collectBodyParagraphs(body, ns);
    const targetP = paragraphs[change.paragraphIndex] ?? paragraphs[paragraphs.length - 1];
    if (!targetP) throw new Error('请在正文段落中放置光标后再插入公式');
    const parsedMath = new DOMParser().parseFromString(change.oMathXml, 'application/xml');
    if (parsedMath.querySelector('parsererror') || parsedMath.documentElement.namespaceURI !== M_NS) {
      throw new Error('公式结构无效，请检查表达式');
    }
    const mathNode = doc.importNode(parsedMath.documentElement, true);
    if (!root.hasAttribute('xmlns:m')) root.setAttribute('xmlns:m', M_NS);
    targetP.append(mathNode);
  } else {
    // Only wrap a unique, plain body paragraph. Never change an imported lock.
    const matches = Array.from(body.getElementsByTagNameNS(ns, 'p')).filter(
      p => Array.from(p.getElementsByTagNameNS(ns, 't')).map(t => t.textContent).join('') === change.protectParagraph
    );
    const p = matches[0];
    if (!change.protectParagraph.trim() || matches.length !== 1) throw new Error('请在内容唯一的非空正文段落中操作');
    if (change.unlock) {
      const control = p.parentElement?.parentElement;
      const pr = control && child(control, 'sdtPr');
      if (
        control?.parentElement !== body ||
        control.localName !== 'sdt' ||
        !pr ||
        child(pr, 'tag')?.getAttributeNS(ns, 'val') !== 'qianyu:paragraph' ||
        p.parentElement?.childElementCount !== 1
      ) {
        throw new Error('此段落没有编辑器添加的保护');
      }
      control.replaceWith(p);
    } else {
      if (
        p.parentElement !== body ||
        p.getElementsByTagNameNS(ns, 'sectPr').length ||
        Array.from(p.children).some(n => !['pPr', 'r'].includes(n.localName))
      ) {
        throw new Error('仅支持保护没有批注、修订或嵌套控件的普通正文段落');
      }
      const sdt = make('sdt');
      const pr = make('sdtPr');
      const content = make('sdtContent');
      const tag = make('tag');
      const lock = make('lock');
      const id = make('id');
      set(id, 'val', String(crypto.getRandomValues(new Uint32Array(1))[0] >>> 1));
      set(tag, 'val', 'qianyu:paragraph');
      set(lock, 'val', 'sdtContentLocked');
      pr.append(lock, id, tag);
      sdt.append(pr, content);
      p.replaceWith(sdt);
      content.append(p);
    }
  }

  parts[path] = strToU8(new XMLSerializer().serializeToString(doc));
  const restore = rememberSelection(editor);
  if (!editor.exec({ type: 'replaceDocument', docx: zipSync(parts), expected }).ok) {
    throw new Error('无法应用设置，文档可能已发生变化');
  }
  restore();
}
