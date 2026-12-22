// The document editor: one contenteditable element laid over page rectangles.
// Pagination never touches the document DOM: it measures blocks and pushes them to the next
// page through a generated stylesheet (nth-child selectors), so undo, saving and the caret
// are unaffected. Undo is our own snapshot stack (HTML + caret offsets).
import { type PageSetup, pageDims } from '../core/page';
import { sanitizeHtml, textToHtml } from '../core/sanitize';
import { fontSizePt } from '../core/docx';

export const BLOCK_SEL = 'p, h1, h2, h3, h4, blockquote, pre, li, td, th';
const PAGE_GAP = 24;
export const FONT_SIZES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];
export const DEFAULT_FONT = 'Calibri';

interface Snapshot {
  html: string;
  sel: [number, number] | null;
  page: string; // page setup as JSON, so undo also reverts margins, size and header/footer
}

export interface FormatState {
  bold: boolean;
  italic: boolean;
  underline: boolean;
  strike: boolean;
  sub: boolean;
  sup: boolean;
  font: string;
  size: number;
  block: string; // p, h1.., title, subtitle, blockquote, pre
  align: string;
  list: '' | 'ul' | 'ol';
  inTable: boolean;
  link: boolean;
  lineHeight: number;
}

/** Tag/class key of a top-level block for the Styles gallery. */
export function blockKey(el: Element | null): string {
  if (!el) return 'p';
  if (el.tagName === 'P') return el.classList.contains('title') ? 'title' : el.classList.contains('subtitle') ? 'subtitle' : 'p';
  return el.tagName.toLowerCase();
}

const isAtom = (n: Node) => n.nodeType === 1 && ['BR', 'IMG', 'HR'].includes((n as Element).tagName);
const isBlockNode = (n: Node) => n.nodeType === 1 && /^(P|H[1-4]|BLOCKQUOTE|PRE|LI|TD|TH|UL|OL|TABLE|TBODY|THEAD|TR)$/.test((n as Element).tagName);

export class Editor {
  readonly root: HTMLElement;
  private pagesLayer: HTMLElement;
  private host: HTMLElement;
  private sizer: HTMLElement;
  readonly scroller: HTMLElement;
  private pageStyle: HTMLStyleElement;
  private imgBox: HTMLElement;
  page: PageSetup;
  zoom = 1;
  /** True while the zoom follows the window width (Page Width, and narrow screens at start). */
  autoFit = false;
  pageCount = 1;
  private undoStack: Snapshot[] = [];
  private redoStack: Snapshot[] = [];
  private undoBytes = 0;
  private lastTypeTime = 0;
  private lastInputType = '';
  private layoutTimer = 0;
  private layoutRaf = 0;
  private selImg: HTMLImageElement | null = null;
  private lastPageSig = '';
  onChange: () => void = () => {};
  onSelection: () => void = () => {};
  onLayout: () => void = () => {};

  constructor(scroller: HTMLElement, page: PageSetup) {
    this.scroller = scroller;
    this.page = page;
    this.sizer = document.createElement('div');
    this.sizer.id = 'sizer';
    this.host = document.createElement('div');
    this.host.id = 'host';
    this.pagesLayer = document.createElement('div');
    this.pagesLayer.id = 'pages';
    this.root = document.createElement('div');
    this.root.id = 'doc';
    this.root.contentEditable = 'true';
    this.root.spellcheck = true;
    this.root.setAttribute('role', 'textbox');
    this.root.setAttribute('aria-multiline', 'true');
    this.root.setAttribute('aria-label', 'Document');
    this.imgBox = document.createElement('div');
    this.imgBox.id = 'img-box';
    this.imgBox.hidden = true;
    this.imgBox.innerHTML = '<div class="h se"></div><div class="h sw"></div><div class="h ne"></div><div class="h nw"></div><div class="img-size"></div>';
    this.host.append(this.pagesLayer, this.root, this.imgBox);
    this.sizer.append(this.host);
    scroller.append(this.sizer);
    this.pageStyle = document.createElement('style');
    document.head.append(this.pageStyle);
    document.execCommand('defaultParagraphSeparator', false, 'p');
    this.bind();
    this.setHtml('');
    this.applyPage();
  }

  // ================================================================ content

  setHtml(html: string, clean = true): void {
    this.lastSel = null;
    const safe = clean ? sanitizeHtml(html) : html;
    this.root.innerHTML = safe || '<p><br></p>';
    this.ensureContent();
    this.hideImgBox();
    this.scheduleLayout(true);
  }

  getHtml(): string {
    return this.root.innerHTML;
  }

  /** Keeps at least one paragraph and a trailing paragraph after a final table / rule. */
  private ensureContent(): void {
    const r = this.root;
    if (!r.firstChild) r.innerHTML = '<p><br></p>';
    const s = getSelection();
    const keep = s && s.rangeCount ? [s.anchorNode, s.anchorOffset, s.focusNode, s.focusOffset] as const : null;
    let moved = false;
    // stray top-level text or inline nodes (can happen after some native edits)
    for (const n of Array.from(r.childNodes)) {
      if (n.nodeType === 3 && !(n as Text).data.trim()) {
        if (n.parentNode === r && (r.childNodes.length > 1)) n.remove();
        continue;
      }
      if (n.nodeType === 3 || (n.nodeType === 1 && !isBlockNode(n) && (n as Element).tagName !== 'HR' && (n as Element).tagName !== 'DIV')) {
        const p = document.createElement('p');
        r.insertBefore(p, n);
        p.append(n);
        moved = true;
      } else if (n.nodeType === 1 && (n as Element).tagName === 'DIV') {
        const p = document.createElement('p');
        while (n.firstChild) p.append(n.firstChild);
        (n as Element).replaceWith(p);
        moved = true;
      }
    }
    // Chromium's indent puts a list directly inside a list: move it into the previous item
    for (const l of Array.from(r.querySelectorAll(':scope ul > ul, :scope ul > ol, :scope ol > ul, :scope ol > ol, ul > ul, ul > ol, ol > ul, ol > ol'))) {
      const prev = l.previousElementSibling;
      if (prev && prev.tagName === 'LI') prev.append(l);
      else {
        const li = document.createElement('li');
        l.before(li);
        li.append(l);
      }
      moved = true;
    }
    // loose text or inline elements directly in a list go into a list item (Chromium's list commands can hang on them)
    for (const list of Array.from(r.querySelectorAll('ul, ol'))) {
      let li: HTMLElement | null = null;
      for (const c of Array.from(list.childNodes)) {
        if (c.nodeType === 1 && /^(LI|UL|OL)$/.test((c as Element).tagName)) {
          li = null;
          continue;
        }
        if (c.nodeType === 3 && !(c as Text).data.trim() && !li) {
          c.remove();
          continue;
        }
        if (!li) {
          li = document.createElement('li');
          list.insertBefore(li, c);
        }
        li.append(c);
        moved = true;
      }
      if (!list.firstChild) list.remove();
    }
    // block content that ended up inside a paragraph, heading or quote (browser edits) is lifted out after it
    for (const blk of Array.from(r.querySelectorAll(':scope > :is(p, h1, h2, h3, h4, blockquote, pre) :is(p, h1, h2, h3, h4, ul, ol, table, blockquote, pre, hr)'))) {
      if (!blk.isConnected) continue;
      const host = this.topOf(blk)!;
      if (!host || host === blk) continue;
      host.after(blk);
      if (!host.textContent && !host.querySelector('img')) host.remove();
      moved = true;
    }
    // tables, rules and page breaks inside list items move after the list
    for (const blk of Array.from(r.querySelectorAll(':scope :is(ul, ol) :is(table, hr)'))) {
      const host = this.topOf(blk);
      if (!host || host === blk) continue;
      const li = blk.closest('li');
      host.after(blk);
      if (li && !li.textContent && !li.querySelector('img, ul, ol')) li.innerHTML = '<br>';
      moved = true;
    }
    // paragraphs inside list items and table cells become lines of that item / cell
    for (const p of Array.from(r.querySelectorAll(':scope :is(li, td, th) > :is(p, h1, h2, h3, h4, blockquote, pre)'))) {
      const prev = p.previousSibling;
      const frag = document.createDocumentFragment();
      if (prev && !(prev.nodeType === 1 && /^(BR|UL|OL)$/.test((prev as Element).tagName)) && (prev.textContent || prev.nodeType === 1)) frag.append(document.createElement('br'));
      while (p.firstChild) frag.append(p.firstChild);
      if (frag.lastChild && (frag.lastChild as Element).tagName === 'BR' && p.nextSibling && !(p.nextSibling.nodeType === 1 && /^(UL|OL)$/.test((p.nextSibling as Element).tagName))) {
        /* keep the break: separates from the next line */
      } else if (frag.lastChild && (frag.lastChild as Element).tagName === 'BR' && frag.childNodes.length > 1) frag.lastChild.remove();
      p.replaceWith(frag);
      moved = true;
    }
    const only = r.children.length === 1 ? r.firstElementChild : null;
    r.classList.toggle('is-empty', !!only && only.tagName === 'P' && !only.className && !only.textContent && !only.querySelector('img'));
    // wrapping moves the node holding the caret; put the caret back where it was
    if (moved && keep && keep[0]?.isConnected && keep[2]?.isConnected) {
      try {
        s!.setBaseAndExtent(keep[0], keep[1], keep[2], keep[3]);
      } catch {
        /* ignore */
      }
    }
    const last = r.lastElementChild;
    if (last && (last.tagName === 'TABLE' || last.tagName === 'HR')) r.append(Object.assign(document.createElement('p'), { innerHTML: '<br>' }));
    const first = r.firstElementChild;
    if (first && first.tagName === 'TABLE') r.prepend(Object.assign(document.createElement('p'), { innerHTML: '<br>' }));
  }

  focus(): void {
    if (document.activeElement === this.root) return;
    const had = this.range();
    this.root.focus({ preventScroll: true });
    // focusing puts the caret at the start: go back to where the user was before a ribbon box or menu took focus
    if (!had && this.lastSel) this.restoreSel(this.lastSel);
  }

  // ================================================================ selection helpers

  range(): Range | null {
    const s = getSelection();
    if (!s || !s.rangeCount) return null;
    const r = s.getRangeAt(0);
    return this.root.contains(r.commonAncestorContainer) ? r : null;
  }

  /** Ensures the selection is inside the document; puts the caret at the start otherwise. */
  private lastSel: [number, number] | null = null;

  ensureSelection(): Range {
    let r = this.range();
    if (!r && this.lastSel) {
      // focus moved to a ribbon box or menu: go back to where the user was
      this.focus();
      this.restoreSel(this.lastSel);
      r = this.range();
    }
    if (!r) {
      this.focus();
      r = document.createRange();
      const first = this.root.querySelector(BLOCK_SEL) ?? this.root;
      r.setStart(first, 0);
      r.collapse(true);
      const s = getSelection()!;
      s.removeAllRanges();
      s.addRange(r);
    }
    return r;
  }

  private posOf(node: Node, offset: number): number {
    let count = 0;
    let found = -1;
    const walk = (n: Node): boolean => {
      if (n === node && n.nodeType === 3) {
        found = count + offset;
        return true;
      }
      if (n.nodeType === 3) {
        count += (n as Text).data.length;
        return false;
      }
      if (isAtom(n)) {
        count += 1;
        return false;
      }
      if (n !== this.root && isBlockNode(n)) count += 1;
      let i = 0;
      for (let c = n.firstChild; c; c = c.nextSibling, i++) {
        if (n === node && i === offset) {
          found = count;
          return true;
        }
        if (walk(c)) return true;
      }
      if (n === node) {
        found = count;
        return true;
      }
      return false;
    };
    walk(this.root);
    return found < 0 ? count : found;
  }

  private nodeAt(pos: number): [Node, number] {
    let count = 0;
    let res: [Node, number] | null = null;
    const walk = (n: Node): boolean => {
      if (n.nodeType === 3) {
        const len = (n as Text).data.length;
        if (pos <= count + len) {
          res = [n, pos - count];
          return true;
        }
        count += len;
        return false;
      }
      if (isAtom(n)) {
        if (pos === count) {
          const p = n.parentNode!;
          res = [p, Array.prototype.indexOf.call(p.childNodes, n)];
          return true;
        }
        count += 1;
        return false;
      }
      if (n !== this.root && isBlockNode(n)) {
        count += 1;
        if (pos === count && (!n.firstChild || n.firstChild.nodeType !== 3)) {
          res = [n, 0];
          return true;
        }
      }
      for (let c = n.firstChild; c; c = c.nextSibling) if (walk(c)) return true;
      return false;
    };
    walk(this.root);
    if (res) return res;
    const last = this.root.lastElementChild ?? this.root;
    return [last, last.childNodes.length];
  }

  saveSel(): [number, number] | null {
    const r = this.range();
    if (!r) return null;
    const s = getSelection()!;
    const a = this.posOf(s.anchorNode!, s.anchorOffset);
    const f = this.posOf(s.focusNode!, s.focusOffset);
    return [a, f];
  }

  restoreSel(sel: [number, number] | null): void {
    if (!sel) return;
    const [an, ao] = this.nodeAt(sel[0]);
    const [fn, fo] = this.nodeAt(sel[1]);
    const s = getSelection()!;
    try {
      s.setBaseAndExtent(an, ao, fn, fo);
    } catch {
      /* ignore */
    }
  }

  /** Innermost text blocks (p, h*, li, td...) touched by the selection. */
  selectedBlocks(): HTMLElement[] {
    const r = this.ensureSelection();
    const start = this.blockOf(r.startContainer);
    const out: HTMLElement[] = [];
    if (r.collapsed) return start ? [start] : [];
    for (const el of Array.from(this.root.querySelectorAll<HTMLElement>(BLOCK_SEL))) {
      if (!r.intersectsNode(el)) continue;
      // skip containers whose only intersecting content is a nested block
      if (el.tagName === 'LI' || el.tagName === 'TD' || el.tagName === 'TH') {
        const own = Array.from(el.childNodes).some((c) => !isBlockNode(c) && r.intersectsNode(c));
        if (!own && el.querySelector(BLOCK_SEL)) continue;
      }
      // a selection that ends at offset 0 of a block does not include it
      if (el !== start && (r.endContainer === el || el.contains(r.endContainer))) {
        const lead = document.createRange();
        lead.setStart(el, 0);
        lead.setEnd(r.endContainer, r.endOffset);
        if (!lead.toString() && !lead.cloneContents().querySelector('img')) continue;
      }
      out.push(el);
    }
    return out.length ? out : start ? [start] : [];
  }

  blockOf(n: Node | null): HTMLElement | null {
    while (n && n !== this.root) {
      if (n.nodeType === 1 && (n as Element).matches(BLOCK_SEL)) return n as HTMLElement;
      n = n.parentNode;
    }
    return null;
  }

  /** Top-level child of the document containing n. */
  topOf(n: Node | null): HTMLElement | null {
    while (n && n.parentNode !== this.root) n = n.parentNode;
    return n && n.nodeType === 1 ? (n as HTMLElement) : null;
  }

  // ================================================================ undo

  private snapshot(): Snapshot {
    return { html: this.root.innerHTML, sel: this.saveSel(), page: JSON.stringify(this.page) };
  }

  /** Records the current state before a change. */
  checkpoint(): void {
    const s = this.snapshot();
    const top = this.undoStack[this.undoStack.length - 1];
    if (top && top.html === s.html && top.page === s.page) {
      top.sel = s.sel;
    } else {
      this.undoStack.push(s);
      this.undoBytes += s.html.length;
      while (this.undoStack.length > 1 && (this.undoStack.length > 300 || this.undoBytes > 120_000_000)) this.undoBytes -= this.undoStack.shift()!.html.length;
    }
    this.redoStack = [];
  }

  canUndo(): boolean {
    return this.undoStack.length > 0;
  }
  canRedo(): boolean {
    return this.redoStack.length > 0;
  }

  undo(): void {
    const cur = this.snapshot();
    let s = this.undoStack.pop();
    while (s && s.html === cur.html && s.page === cur.page) {
      this.undoBytes -= s.html.length;
      s = this.undoStack.pop();
    }
    if (!s) return;
    this.undoBytes -= s.html.length;
    this.redoStack.push(cur);
    this.apply(s);
  }

  redo(): void {
    const s = this.redoStack.pop();
    if (!s) return;
    const cur = this.snapshot();
    this.undoStack.push(cur);
    this.undoBytes += cur.html.length;
    this.apply(s);
  }

  /** Called after undo or redo changed the page setup. */
  onPageChange: () => void = () => {};

  private apply(s: Snapshot): void {
    if (s.page !== JSON.stringify(this.page)) {
      try {
        this.setPage(JSON.parse(s.page));
        this.onPageChange();
      } catch {
        /* keep the current page */
      }
    }
    this.root.innerHTML = s.html;
    this.focus();
    this.restoreSel(s.sel);
    this.lastTypeTime = 0;
    this.changed();
    this.caretIntoView();
  }

  clearHistory(): void {
    this.undoStack = [];
    this.redoStack = [];
    this.undoBytes = 0;
  }

  /** Runs a document change as one undo step. */
  edit(fn: () => void): void {
    this.focus();
    this.checkpoint();
    fn();
    this.lastTypeTime = 0;
    this.changed();
  }

  autoFormat = true;

  /** Docs/Word-style shortcuts typed at the start of a paragraph: "- " "* " "1. " "# " "> ", and "--" to a dash. */
  private autoformat(): void {
    const r = this.range();
    if (!r || !r.collapsed) return;
    const b = this.blockOf(r.startContainer);
    if (!b) return;
    const lead = document.createRange();
    lead.setStart(b, 0);
    lead.setEnd(r.startContainer, r.startOffset);
    const pre = lead.toString().replace(/ /g, ' ');
    if (pre.endsWith('-- ') && r.startContainer.nodeType === 3 && r.startOffset >= 3) {
      const dash = document.createRange();
      dash.setStart(r.startContainer, r.startOffset - 3);
      dash.setEnd(r.startContainer, r.startOffset);
      if (dash.toString().replace(/ /g, ' ') === '-- ') {
        getSelection()!.removeAllRanges();
        getSelection()!.addRange(dash);
        document.execCommand('insertText', false, '— ');
      }
      return;
    }
    if (b.parentNode !== this.root || b.tagName !== 'P' || b.className || pre.length > 6) return;
    const m = /^(?:([-*•])|(\d{1,4})[.)]|(#{1,4})|(>)) $/.exec(pre);
    if (!m) return;
    this.checkpoint();
    lead.deleteContents();
    if (!b.textContent && !b.querySelector('img')) b.innerHTML = '<br>';
    this.caretIn(b, true);
    if (m[3] || m[4]) this.caretIn(this.retag(b, m[3] ? 'h' + m[3].length : 'blockquote'), true);
    else {
      document.execCommand(m[1] ? 'insertUnorderedList' : 'insertOrderedList');
      const n = Number(m[2]);
      const ol = m[2] ? this.range()?.startContainer : null;
      const list = ol ? (ol.nodeType === 1 ? (ol as Element) : ol.parentElement)?.closest('ol') : null;
      if (list && n > 1) list.setAttribute('start', String(n));
    }
    this.changed();
  }

  private changed(): void {
    this.ensureContent();
    this.scheduleLayout();
    this.onChange();
  }

  // ================================================================ events

  private bind(): void {
    const r = this.root;
    r.addEventListener('beforeinput', (e) => {
      if (e.inputType === 'historyUndo') {
        e.preventDefault();
        this.undo();
        return;
      }
      if (e.inputType === 'historyRedo') {
        e.preventDefault();
        this.redo();
        return;
      }
      // typing is grouped: a new undo step after a pause or when switching between typing and deleting
      const kind = e.inputType.startsWith('delete') ? 'del' : e.inputType.startsWith('insertText') ? 'type' : e.inputType;
      const now = Date.now();
      if (now - this.lastTypeTime > 1200 || kind !== this.lastInputType || kind === 'insertParagraph' || kind === 'insertFromDrop') this.checkpoint();
      this.lastTypeTime = now;
      this.lastInputType = kind;
    });
    r.addEventListener('input', (e) => {
      this.hideImgBox();
      // run after the event: editing commands are refused while another one is still dispatching
      const data = (e as InputEvent).inputType === 'insertText' ? (e as InputEvent).data : null;
      if (data?.endsWith(' ') && this.autoFormat) queueMicrotask(() => this.autoLink() || this.autoformat());
      if ((data === '"' || data === "'") && this.smartQuotes) queueMicrotask(() => this.smartQuote(data));
      this.changed();
    });
    r.addEventListener('paste', (e) => this.onPaste(e));
    // pictures and web fonts change heights after they load
    r.addEventListener('load', () => this.scheduleLayout(), true);
    void document.fonts?.ready.then(() => this.scheduleLayout(true));
    r.addEventListener('drop', (e) => this.onDrop(e));
    r.addEventListener('dragstart', () => (this.dragInside = true));
    r.addEventListener('dragend', () => (this.dragInside = false));
    r.addEventListener('keydown', (e) => this.onKey(e));
    r.addEventListener('click', (e) => {
      const t = e.target as HTMLElement;
      if (t.tagName === 'IMG') this.showImgBox(t as HTMLImageElement);
      else this.hideImgBox();
      // Ctrl+click follows links
      const a = t.closest('a');
      if (a && (e.ctrlKey || e.metaKey) && a.getAttribute('href')) {
        e.preventDefault();
        const href = a.getAttribute('href')!;
        if (href.startsWith('#')) return;
        window.open(href, '_blank', 'noopener');
      }
    });
    // save the selection when focus leaves (selectionchange can arrive too late)
    this.root.addEventListener('blur', () => {
      if (this.range()) this.lastSel = this.saveSel();
    });
    document.addEventListener('selectionchange', () => {
      if (this.range()) {
        this.lastSel = this.saveSel();
        this.onSelection();
      }
    });
    this.scroller.addEventListener(
      'wheel',
      (e) => {
        if (!e.ctrlKey) return;
        e.preventDefault();
        this.setZoom(this.zoom * (e.deltaY < 0 ? 1.1 : 1 / 1.1));
      },
      { passive: false },
    );
    // clicking the grey canvas or a page margin focuses the document
    this.scroller.addEventListener('mousedown', (e) => {
      if (e.target === this.scroller || e.target === this.sizer || e.target === this.host || this.pagesLayer.contains(e.target as Node)) {
        e.preventDefault();
        this.focus();
        const s = getSelection()!;
        const last = this.root.lastElementChild ?? this.root;
        // put the caret at the end of the document when clicking below the text
        const y = e.clientY;
        const rr = this.root.getBoundingClientRect();
        if (y > rr.bottom - this.page.mb * this.zoom - 4) {
          const range = document.createRange();
          range.selectNodeContents(last);
          range.collapse(false);
          s.removeAllRanges();
          s.addRange(range);
        }
      }
    });
    // image resize handles
    let drag: { sx: number; w: number; h: number; dir: number } | null = null;
    this.imgBox.addEventListener('mousedown', (e) => {
      const t = e.target as HTMLElement;
      if (!t.classList.contains('h') || !this.selImg) return;
      e.preventDefault();
      e.stopPropagation();
      const img = this.selImg;
      const w = img.getBoundingClientRect().width / this.zoom;
      drag = { sx: e.clientX, w, h: img.getBoundingClientRect().height / this.zoom, dir: t.classList.contains('se') || t.classList.contains('ne') ? 1 : -1 };
      this.checkpoint();
      const move = (ev: MouseEvent) => {
        if (!drag || !this.selImg) return;
        const maxW = pageDims(this.page).w - this.page.ml - this.page.mr;
        const nw = Math.max(16, Math.min(maxW, drag.w + ((ev.clientX - drag.sx) * drag.dir) / this.zoom));
        this.selImg.setAttribute('width', String(Math.round(nw)));
        this.selImg.setAttribute('height', String(Math.round((drag.h * nw) / drag.w)));
        this.selImg.style.removeProperty('width');
        this.selImg.style.removeProperty('height');
        this.placeImgBox();
      };
      const up = () => {
        drag = null;
        window.removeEventListener('mousemove', move);
        window.removeEventListener('mouseup', up);
        this.changed();
      };
      window.addEventListener('mousemove', move);
      window.addEventListener('mouseup', up);
    });
  }

  private onKey(e: KeyboardEvent): void {
    if (e.key === 'Tab' && !e.ctrlKey && !e.altKey) {
      e.preventDefault();
      const r = this.ensureSelection();
      const cell = (r.startContainer.nodeType === 1 ? (r.startContainer as Element) : r.startContainer.parentElement)?.closest('td, th');
      if (cell && this.root.contains(cell)) {
        this.moveCell(cell as HTMLTableCellElement, e.shiftKey ? -1 : 1);
        return;
      }
      const li = (r.startContainer.nodeType === 1 ? (r.startContainer as Element) : r.startContainer.parentElement)?.closest('li');
      if (li && this.root.contains(li)) {
        if (e.shiftKey) this.outdent();
        else this.indent();
        return;
      }
      if (e.shiftKey) return;
      this.insertText('\t');
      return;
    }
    if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) {
      e.preventDefault();
      this.insertPageBreak();
      return;
    }
    if (e.key === 'Enter' && !e.ctrlKey && this.cell()) {
      e.preventDefault();
      this.edit(() => document.execCommand('insertLineBreak'));
      return;
    }
    if (e.key === 'Enter' && !e.shiftKey) {
      // Enter at the end of a heading continues with a normal paragraph
      const r = this.range();
      const b = r && r.collapsed ? this.blockOf(r.startContainer) : null;
      if (b && (/^H[1-4]$/.test(b.tagName) || b.tagName === 'BLOCKQUOTE' || b.classList.contains('title') || b.classList.contains('subtitle')) && b.parentNode === this.root && this.atEndOf(b, r!)) {
        e.preventDefault();
        this.edit(() => {
          const p = document.createElement('p');
          p.innerHTML = '<br>';
          b.after(p);
          this.caretIn(p, true);
        });
        return;
      }
      // Enter in an empty list item leaves the list
      const li = b?.tagName === 'LI' ? b : null;
      if (li && !li.textContent && !li.querySelector('img') && r!.collapsed) {
        e.preventDefault();
        this.outdent();
        return;
      }
    }
    if ((e.key === 'Backspace' || e.key === 'Delete') && this.selImg) {
      e.preventDefault();
      const img = this.selImg;
      this.edit(() => img.remove());
      this.hideImgBox();
    }
  }

  private atEndOf(el: HTMLElement, r: Range): boolean {
    const after = document.createRange();
    after.setStart(r.endContainer, r.endOffset);
    after.setEnd(el, el.childNodes.length);
    return !after.toString().length && !after.cloneContents().querySelector?.('img');
  }

  caretIn(el: Node, atStart: boolean): void {
    const r = document.createRange();
    r.selectNodeContents(el);
    r.collapse(atStart);
    const s = getSelection()!;
    s.removeAllRanges();
    s.addRange(r);
  }

  private onPaste(e: ClipboardEvent): void {
    const dt = e.clipboardData;
    if (!dt) return;
    e.preventDefault();
    const files = Array.from(dt.files).filter((f) => /^image\/(png|jpeg|gif|webp|bmp)$/.test(f.type));
    // a picture copied from a web page also carries HTML whose remote <img> the sanitizer drops: use the file then
    const htmlKeeps = () => {
      const t = document.createElement('div');
      t.innerHTML = sanitizeHtml(dt.getData('text/html'));
      return !!(t.textContent?.trim() || t.querySelector('img'));
    };
    if (files.length && (!dt.getData('text/html') || !htmlKeeps())) {
      void this.insertImageFiles(files);
      return;
    }
    const html = dt.getData('text/html');
    if (html && !this.plainPaste) this.insertHtml(html);
    else this.insertHtml(textToHtml(dt.getData('text/plain')));
    this.plainPaste = false;
  }
  plainPaste = false;

  /** True while a drag that started inside the document is in progress (a native move is fine then). */
  private dragInside = false;

  private onDrop(e: DragEvent): void {
    const dt = e.dataTransfer;
    const files = Array.from(dt?.files ?? []).filter((f) => /^image\//.test(f.type));
    if (this.dragInside && !files.length) return;
    const html = dt?.getData('text/html') ?? '';
    const text = dt?.getData('text/plain') ?? '';
    if (!files.length && !html && !text) return;
    e.preventDefault();
    const pos = (document as any).caretRangeFromPoint?.(e.clientX, e.clientY) as Range | null;
    if (pos && this.root.contains(pos.startContainer)) {
      const s = getSelection()!;
      s.removeAllRanges();
      s.addRange(pos);
    }
    if (files.length) void this.insertImageFiles(files);
    else this.insertHtml(html || textToHtml(text));
  }

  async insertImageFiles(files: File[]): Promise<void> {
    for (const f of files) {
      if (f.size > 20 * 1024 * 1024) continue;
      const url = await new Promise<string>((res) => {
        const fr = new FileReader();
        fr.onload = () => res(String(fr.result));
        fr.onerror = () => res('');
        fr.readAsDataURL(f);
      });
      if (url) await this.insertImage(url);
    }
  }

  async insertImage(url: string): Promise<void> {
    const img = new Image();
    await new Promise((res) => {
      img.onload = res;
      img.onerror = res;
      img.src = url;
    });
    if (!img.naturalWidth) return;
    // Word cannot show WebP or BMP pictures: store those as PNG
    if (/^data:image\/(webp|bmp)/i.test(url)) {
      const cv = document.createElement('canvas');
      cv.width = img.naturalWidth;
      cv.height = img.naturalHeight;
      cv.getContext('2d')!.drawImage(img, 0, 0);
      url = cv.toDataURL('image/png');
    }
    const maxW = pageDims(this.page).w - this.page.ml - this.page.mr;
    let w = img.naturalWidth || 300;
    let h = img.naturalHeight || 200;
    if (w > maxW) {
      h = (h * maxW) / w;
      w = maxW;
    }
    const maxH = pageDims(this.page).h - this.page.mt - this.page.mb - 4;
    if (h > maxH) {
      w = (w * maxH) / h;
      h = maxH;
    }
    this.insertHtml(`<img src="${url}" width="${Math.round(w)}" height="${Math.round(h)}">`);
  }

  // ================================================================ inserting

  /** Inserts sanitized HTML at the caret as one undo step. */
  insertHtml(html: string, clean = true): void {
    const safe = clean ? sanitizeHtml(html) : html;
    if (!safe) return;
    this.edit(() => {
      this.ensureSelection();
      // a single paragraph is inserted inline so it merges into the current line
      const tmp = document.createElement('div');
      tmp.innerHTML = safe;
      const only = tmp.children.length === 1 && tmp.firstElementChild!.tagName === 'P' && !tmp.firstElementChild!.getAttribute('style') && !tmp.firstElementChild!.className;
      const r = this.range()!;
      const inCell = !!(r.startContainer.nodeType === 1 ? (r.startContainer as Element) : r.startContainer.parentElement)?.closest('td, th, li');
      if (only) document.execCommand('insertHTML', false, tmp.firstElementChild!.innerHTML);
      else if (!inCell) {
        this.insertBlocksNow(safe);
      } else if (inCell) {
        // block content inside cells or list items is flattened into lines
        const flat = Array.from(tmp.children).map((c) => (c.tagName === 'TABLE' || c.tagName === 'UL' || c.tagName === 'OL' ? c.textContent ?? '' : c.innerHTML)).join('<br>');
        document.execCommand('insertHTML', false, flat);
      } else document.execCommand('insertHTML', false, safe);
    });
    // insertHTML can wrap content in spans copying the surrounding style; clean those
    this.caretIntoView();
  }

  insertText(t: string): void {
    this.edit(() => document.execCommand('insertText', false, t));
  }

  insertPageBreak(): void {
    this.insertBlocks('<hr class="pb">');
  }

  insertRule(): void {
    this.insertBlocks('<hr>');
  }

  /** Inserts block HTML at the caret as one undo step, splitting the current paragraph. */
  insertBlocks(html: string): void {
    this.edit(() => this.insertBlocksNow(html));
    this.caretIntoView();
  }

  private insertBlocksNow(html: string): void {
    {
      const r = this.ensureSelection();
      let top = this.topOf(r.startContainer);
      const tmp = document.createElement('div');
      tmp.innerHTML = html;
      const nodes = Array.from(tmp.childNodes);
      if (!top) {
        this.root.append(...nodes);
      } else if (top.tagName === 'P' || /^H[1-4]$/.test(top.tagName) || top.tagName === 'BLOCKQUOTE') {
        // split the paragraph at the caret
        if (!r.collapsed) r.deleteContents();
        const tail = document.createRange();
        tail.setStart(r.startContainer, r.startOffset);
        tail.setEnd(top, top.childNodes.length);
        const frag = tail.extractContents();
        const second = top.cloneNode(false) as HTMLElement;
        second.append(frag);
        if (!second.textContent && !second.querySelector('img')) second.innerHTML = '<br>';
        if (!top.textContent && !top.querySelector('img')) top.innerHTML = '<br>';
        const emptyFirst = top.innerHTML === '<br>';
        top.after(...nodes, second);
        if (emptyFirst && nodes[0] && nodes[0].nodeType === 1 && (nodes[0] as Element).tagName !== 'HR') top.remove();
        this.caretIn(second, true);
        return;
      } else top.after(...nodes);
      const after = nodes[nodes.length - 1] as HTMLElement;
      let next = after?.nextElementSibling as HTMLElement | null;
      if (!next) {
        next = document.createElement('p');
        next.innerHTML = '<br>';
        after.after(next);
      }
      this.caretIn(next, true);
    }
  }

  insertTable(rows: number, cols: number): void {
    rows = Math.max(1, Math.min(200, rows));
    cols = Math.max(1, Math.min(40, cols));
    const row = '<tr>' + '<td><br></td>'.repeat(cols) + '</tr>';
    this.insertBlocks(`<table><tbody>${row.repeat(rows)}</tbody></table>`);
    // move the caret into the first cell of the new table
    const r = this.range();
    const prev = r ? this.topOf(r.startContainer)?.previousElementSibling : null;
    const t = prev?.tagName === 'TABLE' ? prev : null;
    const cell = t?.querySelector('td');
    if (cell) this.caretIn(cell, true);
  }

  insertLink(url: string, text: string): void {
    this.edit(() => {
      const r = this.ensureSelection();
      const a = this.linkAt();
      if (a) {
        a.setAttribute('href', url);
        if (text && text !== a.textContent) a.textContent = text;
        return;
      }
      if (!r.collapsed && (!text || text === r.toString())) document.execCommand('createLink', false, url);
      else {
        const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;');
        document.execCommand('insertHTML', false, `<a href="${esc(url)}">${esc(text || url)}</a>&nbsp;`);
      }
    });
  }

  linkAt(): HTMLAnchorElement | null {
    const r = this.range();
    if (!r) return null;
    const el = (r.startContainer.nodeType === 1 ? (r.startContainer as Element) : r.startContainer.parentElement)?.closest('a');
    return el && this.root.contains(el) ? (el as HTMLAnchorElement) : null;
  }

  removeLink(): void {
    const a = this.linkAt();
    if (!a) return;
    this.edit(() => a.replaceWith(...Array.from(a.childNodes)));
  }

  // ================================================================ inline formatting

  exec(cmd: string, value?: string): void {
    this.edit(() => {
      this.ensureSelection();
      const tagCmd = /^(bold|italic|underline|strikeThrough|subscript|superscript)$/.test(cmd);
      document.execCommand('styleWithCSS', false, !tagCmd as any);
      // sub and sup are exclusive: switching from one to the other removes the first instead of nesting them
      const other = cmd === 'subscript' ? 'superscript' : cmd === 'superscript' ? 'subscript' : '';
      if (other && document.queryCommandState(other)) document.execCommand(other);
      document.execCommand(cmd, false, value);
    });
  }

  /** Wraps the selection in spans carrying the given style (a marker-based fontSize trick). */
  private styleSelection(prop: string, value: string): void {
    this.edit(() => {
      const r = this.ensureSelection();
      if (r.collapsed) {
        // style applies to the next typed text: insert an empty styled span holding a zero-width space
        const span = document.createElement('span');
        span.style.setProperty(prop, value);
        span.textContent = '​';
        r.insertNode(span);
        const rr = document.createRange();
        rr.setStart(span.firstChild!, 1);
        rr.collapse(true);
        getSelection()!.removeAllRanges();
        getSelection()!.addRange(rr);
        return;
      }
      document.execCommand('styleWithCSS', false, true as any);
      // the marker must use the same property, or it would wipe another one (a font change losing the size)
      const byName = prop === 'font-family';
      document.execCommand(byName ? 'fontName' : 'fontSize', false, byName ? 'pagely-mark' : '7');
      const marks = Array.from(
        this.root.querySelectorAll<HTMLElement>(byName ? 'font[face="pagely-mark"], [style*="pagely-mark"]' : 'font[size="7"], [style*="xxx-large"]'),
      );
      const spans: HTMLElement[] = [];
      for (const m of marks) {
        let span: HTMLElement = m;
        if (m.tagName === 'FONT') {
          span = document.createElement('span');
          while (m.firstChild) span.append(m.firstChild);
          m.replaceWith(span);
        }
        if (!byName) span.style.removeProperty('font-size');
        span.style.setProperty(prop, value);
        // inner spans with the same property would override the new value
        for (const inner of Array.from(span.querySelectorAll<HTMLElement>('span'))) {
          inner.style.removeProperty(prop);
          if (!inner.getAttribute('style')) inner.replaceWith(...Array.from(inner.childNodes));
        }
        spans.push(span);
      }
      // keep the selection on the restyled text
      const live = spans.filter((x) => x.isConnected);
      if (live.length) {
        const s = getSelection()!;
        const rr = document.createRange();
        rr.setStartBefore(live[0]);
        rr.setEndAfter(live[live.length - 1]);
        s.removeAllRanges();
        s.addRange(rr);
      }
    });
  }

  setFontSize(pt: number): void {
    pt = Math.max(1, Math.min(1638, Math.round(pt * 2) / 2));
    this.styleSelection('font-size', pt + 'pt');
  }

  setFont(name: string): void {
    this.styleSelection('font-family', /\s/.test(name) ? `'${name}'` : name);
  }

  growFont(dir: 1 | -1): void {
    const cur = this.state().size;
    let next: number;
    if (dir > 0) next = FONT_SIZES.find((s) => s > cur + 0.01) ?? Math.ceil((cur + 10) / 10) * 10;
    else next = [...FONT_SIZES].reverse().find((s) => s < cur - 0.01) ?? Math.max(1, cur - 1);
    this.setFontSize(next);
  }

  setColor(c: string | null): void {
    this.exec('foreColor', c ?? '#1f1f1f');
  }

  setHighlight(c: string | null): void {
    this.exec('hiliteColor', c ?? 'transparent');
  }

  /** Changes the case of the selected text (Word's Change Case). */
  changeCase(mode: 'lower' | 'upper' | 'sentence' | 'title' | 'toggle'): void {
    const r = this.range();
    if (!r || r.collapsed) return;
    const sel = this.saveSel();
    this.edit(() => {
      const texts: Text[] = [];
      const w = document.createTreeWalker(r.commonAncestorContainer, NodeFilter.SHOW_TEXT);
      for (let n = w.nextNode(); n; n = w.nextNode()) if (r.intersectsNode(n)) texts.push(n as Text);
      if (r.commonAncestorContainer.nodeType === 3) texts.push(r.commonAncestorContainer as Text);
      let startSentence = true;
      let startWord = true;
      for (const t of texts) {
        const a = t === r.startContainer ? r.startOffset : 0;
        const b = t === r.endContainer ? r.endOffset : t.data.length;
        let out = '';
        for (const ch of t.data.slice(a, b)) {
          let c = ch;
          if (mode === 'lower') c = ch.toLowerCase();
          else if (mode === 'upper') c = ch.toUpperCase();
          else if (mode === 'toggle') c = ch === ch.toUpperCase() ? ch.toLowerCase() : ch.toUpperCase();
          else if (mode === 'title') c = startWord ? ch.toUpperCase() : ch.toLowerCase();
          else c = startSentence && /\p{L}/u.test(ch) ? ch.toUpperCase() : ch.toLowerCase();
          if (/\p{L}|\d/u.test(ch)) startSentence = startWord = false;
          if (/\s/.test(ch)) startWord = true;
          if (/[.!?]/.test(ch)) startSentence = true;
          out += c;
        }
        if (out !== t.data.slice(a, b)) t.replaceData(a, b - a, out);
      }
    });
    this.restoreSel(sel);
  }

  /** The character formatting at the caret, for the Format Painter. */
  copyFormat(): { bold: boolean; italic: boolean; underline: boolean; strike: boolean; font: string; size: number; color: string; bg: string | null } {
    const s = this.state();
    const r = this.range();
    const node = r?.startContainer;
    const el = node ? (node.nodeType === 1 ? (node as Element) : node.parentElement) : null;
    const cs = el ? getComputedStyle(el) : null;
    let bg: string | null = null;
    for (let e = el; e && e !== this.root; e = e.parentElement) {
      const v = (e as HTMLElement).style?.backgroundColor;
      if (v && v !== 'transparent') {
        bg = v;
        break;
      }
    }
    return { bold: s.bold, italic: s.italic, underline: s.underline, strike: s.strike, font: s.font, size: s.size, color: cs?.color ?? '#1f1f1f', bg };
  }

  pasteFormat(f: ReturnType<Editor['copyFormat']>): void {
    const r = this.range();
    if (!r || r.collapsed) return;
    this.edit(() => {
      document.execCommand('removeFormat');
      document.execCommand('styleWithCSS', false, false as any);
      if (f.bold) document.execCommand('bold');
      if (f.italic) document.execCommand('italic');
      if (f.underline) document.execCommand('underline');
      if (f.strike) document.execCommand('strikeThrough');
      document.execCommand('styleWithCSS', false, true as any);
      document.execCommand('foreColor', false, f.color);
      if (f.bg) document.execCommand('hiliteColor', false, f.bg);
    });
    this.setFont(f.font);
    this.setFontSize(f.size);
  }

  /** Headings with the page each one is on, for a table of contents. */
  headingPages(): { level: number; text: string; page: number }[] {
    const { h } = pageDims(this.page);
    const hostTop = this.host.getBoundingClientRect().top;
    return Array.from(this.root.querySelectorAll<HTMLElement>(':scope > h1, :scope > h2, :scope > h3'))
      .filter((e) => e.textContent!.trim())
      .map((e) => {
        const y = (e.getBoundingClientRect().bottom - hostTop) / this.zoom - 1;
        return { level: Number(e.tagName[1]), text: e.textContent!.trim(), page: Math.max(1, Math.floor(y / (h + PAGE_GAP)) + 1) };
      });
  }

  clearFormatting(): void {
    this.edit(() => {
      this.ensureSelection();
      document.execCommand('removeFormat');
      document.execCommand('unlink');
      for (const b of this.selectedBlocks()) {
        b.removeAttribute('style');
        if (b.parentNode === this.root && b.tagName !== 'P') this.retag(b, 'p');
        else if (b.tagName === 'P') b.removeAttribute('class');
      }
    });
  }

  // ================================================================ block formatting

  private retag(el: HTMLElement, key: string): HTMLElement {
    const tag = key === 'title' || key === 'subtitle' ? 'p' : key;
    let n: HTMLElement = el;
    if (el.tagName.toLowerCase() !== tag) {
      n = document.createElement(tag);
      for (const a of Array.from(el.attributes)) if (a.name === 'style') n.setAttribute(a.name, a.value);
      while (el.firstChild) n.append(el.firstChild);
      el.replaceWith(n);
    }
    n.removeAttribute('class');
    if (key === 'title' || key === 'subtitle') n.className = key;
    if (tag === 'pre') {
      // code blocks hold plain text
      n.textContent = n.innerText ?? n.textContent;
      if (!n.textContent) n.innerHTML = '<br>';
    }
    return n;
  }

  /** Applies a paragraph style (p, h1-h4, title, subtitle, blockquote, pre). */
  setBlock(key: string): void {
    const sel = this.saveSel();
    this.edit(() => {
      for (const b of this.selectedBlocks()) {
        if (b.tagName === 'TD' || b.tagName === 'TH') continue;
        if (b.tagName === 'LI') {
          // a heading inside a list item: take the item out of the list first
          if (key === 'p') continue;
          const li = b;
          const list = li.parentElement!;
          if (list.parentNode !== this.root) continue;
          const el = document.createElement('p');
          for (const c of Array.from(li.childNodes)) if (!(c.nodeType === 1 && /^(UL|OL)$/.test((c as Element).tagName))) el.append(c);
          this.splitListAt(li, el);
          this.retag(el, key);
          continue;
        }
        if (b.parentNode !== this.root) continue;
        this.retag(b, key);
      }
    });
    this.restoreSel(sel);
  }

  /** Replaces list item `li` (in a top-level list) with block `el`, splitting the list around it. */
  private splitListAt(li: HTMLElement, el: HTMLElement): void {
    const list = li.parentElement!;
    const after = list.cloneNode(false) as HTMLElement;
    let n = li.nextSibling;
    while (n) {
      const next = n.nextSibling;
      after.append(n);
      n = next;
    }
    const nested = Array.from(li.children).filter((c) => /^(UL|OL)$/.test(c.tagName));
    li.remove();
    list.after(el);
    let last: HTMLElement = el;
    for (const sub of nested) {
      last.after(sub);
      last = sub as HTMLElement;
    }
    if (after.children.length) {
      if (after.tagName === 'OL') after.setAttribute('start', String(Number(list.getAttribute('start') || 1) + list.children.length));
      last.after(after);
    }
    if (!list.children.length) list.remove();
  }

  setAlign(a: 'left' | 'center' | 'right' | 'justify'): void {
    this.edit(() => {
      for (const b of this.selectedBlocks()) {
        if (a === 'left') b.style.removeProperty('text-align');
        else b.style.textAlign = a;
        if (!b.getAttribute('style')) b.removeAttribute('style');
      }
    });
  }

  setLineHeight(v: number | null): void {
    this.edit(() => {
      for (const b of this.selectedBlocks()) {
        if (v === null) b.style.removeProperty('line-height');
        else b.style.lineHeight = String(v);
        if (!b.getAttribute('style')) b.removeAttribute('style');
      }
    });
  }

  setSpacing(before: number | null, after: number | null): void {
    this.edit(() => {
      for (const b of this.selectedBlocks()) {
        if (before !== null) b.style.marginTop = before + 'px';
        if (after !== null) b.style.marginBottom = after + 'px';
      }
    });
  }

  indent(): void {
    const r = this.ensureSelection();
    const li = (r.startContainer.nodeType === 1 ? (r.startContainer as Element) : r.startContainer.parentElement)?.closest('li');
    if (li && this.root.contains(li)) {
      this.exec('indent');
      // Chromium may wrap in blockquote with margin when indenting the first item; normalize
      this.fixBlockquoteIndent();
      return;
    }
    this.edit(() => {
      for (const b of this.selectedBlocks()) {
        if (b.tagName === 'TD' || b.tagName === 'TH') continue;
        const cur = parseFloat(b.style.marginLeft) || 0;
        b.style.marginLeft = Math.min(cur + 48, 480) + 'px';
      }
    });
  }

  outdent(): void {
    const r = this.ensureSelection();
    const li = (r.startContainer.nodeType === 1 ? (r.startContainer as Element) : r.startContainer.parentElement)?.closest('li');
    if (li && this.root.contains(li)) {
      const list = li.parentElement!;
      if (list.parentNode === this.root) {
        // leaving a top-level list: becomes a paragraph
        const sel = this.saveSel();
        this.edit(() => {
          const p = document.createElement('p');
          for (const c of Array.from(li.childNodes)) if (!(c.nodeType === 1 && /^(UL|OL)$/.test((c as Element).tagName))) p.append(c);
          if (!p.firstChild) p.innerHTML = '<br>';
          this.splitListAt(li as HTMLElement, p);
          this.caretIn(p, false);
        });
        if (sel) this.restoreSel(sel);
        return;
      }
      this.exec('outdent');
      return;
    }
    this.edit(() => {
      for (const b of this.selectedBlocks()) {
        const cur = parseFloat(b.style.marginLeft) || 0;
        if (cur <= 48) b.style.removeProperty('margin-left');
        else b.style.marginLeft = cur - 48 + 'px';
        if (!b.getAttribute('style')) b.removeAttribute('style');
      }
    });
  }

  private fixBlockquoteIndent(): void {
    for (const bq of Array.from(this.root.querySelectorAll('blockquote[style*="margin"]'))) {
      if (bq.querySelector('ul, ol')) bq.replaceWith(...Array.from(bq.childNodes));
    }
  }

  /** Toggles a bulleted or numbered list (with an optional list-style-type). */
  toggleList(kind: 'ul' | 'ol', style?: string): void {
    const st = this.state();
    if (st.list === kind && !style) {
      this.exec(kind === 'ul' ? 'insertUnorderedList' : 'insertOrderedList');
      this.cleanListSpans();
      return;
    }
    this.edit(() => {
      this.ensureSelection();
      if (st.list !== kind) document.execCommand(kind === 'ul' ? 'insertUnorderedList' : 'insertOrderedList');
      this.cleanListSpans();
      if (style !== undefined) {
        const r = this.range();
        const li = r ? (r.startContainer.nodeType === 1 ? (r.startContainer as Element) : r.startContainer.parentElement)?.closest('ul, ol') : null;
        if (li) {
          if (style) (li as HTMLElement).style.listStyleType = style;
          else (li as HTMLElement).style.removeProperty('list-style-type');
          if (!li.getAttribute('style')) li.removeAttribute('style');
        }
      }
    });
  }

  /** Lists created from headings keep the heading inside the item; unwrap to plain text. */
  private cleanListSpans(): void {
    for (const el of Array.from(this.root.querySelectorAll('li > h1, li > h2, li > h3, li > h4, li > p, li > blockquote'))) el.replaceWith(...Array.from(el.childNodes));
    // lists nested in paragraphs (rare Chromium output) are lifted
    for (const l of Array.from(this.root.querySelectorAll('p > ul, p > ol, h1 > ul, h1 > ol, h2 > ul, h2 > ol, h3 > ul, h3 > ol'))) {
      const p = l.parentElement!;
      if (p.childNodes.length === 1) p.replaceWith(l);
    }
  }

  // ================================================================ tables

  cell(): HTMLTableCellElement | null {
    const r = this.range();
    if (!r) return null;
    const c = (r.startContainer.nodeType === 1 ? (r.startContainer as Element) : r.startContainer.parentElement)?.closest('td, th');
    return c && this.root.contains(c) ? (c as HTMLTableCellElement) : null;
  }

  private moveCell(cell: HTMLTableCellElement, dir: 1 | -1): void {
    const table = cell.closest('table')!;
    const cells = Array.from(table.querySelectorAll<HTMLTableCellElement>('td, th'));
    const i = cells.indexOf(cell);
    let target = cells[i + dir];
    if (!target && dir > 0) {
      this.tableOp('rowBelow');
      const again = Array.from(table.querySelectorAll<HTMLTableCellElement>('td, th'));
      target = again[i + 1];
    }
    if (target) {
      const r = document.createRange();
      r.selectNodeContents(target);
      const s = getSelection()!;
      s.removeAllRanges();
      s.addRange(r);
    }
  }

  /** Column index of a cell in the table grid (colspans counted, rowspans ignored). */
  private colIndex(cell: HTMLTableCellElement): number {
    let i = 0;
    for (let c = cell.previousElementSibling as HTMLTableCellElement | null; c; c = c.previousElementSibling as HTMLTableCellElement | null) i += c.colSpan || 1;
    return i;
  }

  tableOp(op: 'rowAbove' | 'rowBelow' | 'colLeft' | 'colRight' | 'delRow' | 'delCol' | 'delTable' | 'headerRow'): void {
    const cell = this.cell();
    if (!cell) return;
    const row = cell.parentElement as HTMLTableRowElement;
    const table = cell.closest('table') as HTMLTableElement;
    this.edit(() => {
      const width = Math.max(...Array.from(table.rows).map((r) => Array.from(r.cells).reduce((a, c) => a + (c.colSpan || 1), 0)));
      const newRow = () => {
        const tr = document.createElement('tr');
        for (let i = 0; i < width; i++) tr.append(Object.assign(document.createElement('td'), { innerHTML: '<br>' }));
        return tr;
      };
      const col = this.colIndex(cell);
      const cellAt = (r: HTMLTableRowElement, c: number): HTMLTableCellElement | null => {
        let i = 0;
        for (const x of Array.from(r.cells)) {
          if (c < i + (x.colSpan || 1)) return x;
          i += x.colSpan || 1;
        }
        return null;
      };
      switch (op) {
        case 'rowAbove':
          row.before(newRow());
          break;
        case 'rowBelow': {
          const tr = newRow();
          row.after(tr);
          this.caretIn(tr.cells[Math.min(col, tr.cells.length - 1)], true);
          break;
        }
        case 'colLeft':
        case 'colRight':
          for (const r of Array.from(table.rows)) {
            const ref = cellAt(r, col);
            const td = document.createElement(r.parentElement?.tagName === 'THEAD' ? 'th' : 'td');
            td.innerHTML = '<br>';
            if (!ref) r.append(td);
            else if (op === 'colLeft') ref.before(td);
            else ref.after(td);
          }
          break;
        case 'delRow': {
          const next = (row.nextElementSibling ?? row.previousElementSibling) as HTMLTableRowElement | null;
          row.remove();
          if (!table.rows.length) {
            this.removeTable(table);
            return;
          }
          if (next?.cells[0]) this.caretIn(next.cells[Math.min(col, next.cells.length - 1)], true);
          break;
        }
        case 'delCol': {
          for (const r of Array.from(table.rows)) {
            const c = cellAt(r, col);
            if (!c) continue;
            if ((c.colSpan || 1) > 1) c.colSpan--;
            else c.remove();
          }
          for (const r of Array.from(table.rows)) if (!r.cells.length) r.remove();
          if (!table.rows.length || !table.querySelector('td, th')) {
            this.removeTable(table);
            return;
          }
          const first = table.querySelector('td, th');
          if (first) this.caretIn(first, true);
          break;
        }
        case 'delTable':
          this.removeTable(table);
          break;
        case 'headerRow': {
          const firstRow = table.rows[0];
          const isHead = firstRow.parentElement?.tagName === 'THEAD';
          if (isHead) {
            const tbody = table.tBodies[0] ?? table.appendChild(document.createElement('tbody'));
            for (const c of Array.from(firstRow.cells)) {
              const td = document.createElement('td');
              for (const a of Array.from(c.attributes)) td.setAttribute(a.name, a.value);
              while (c.firstChild) td.append(c.firstChild);
              c.replaceWith(td);
            }
            tbody.prepend(firstRow);
            table.tHead?.remove();
          } else {
            const thead = table.createTHead();
            for (const c of Array.from(firstRow.cells)) {
              const th = document.createElement('th');
              for (const a of Array.from(c.attributes)) th.setAttribute(a.name, a.value);
              while (c.firstChild) th.append(c.firstChild);
              c.replaceWith(th);
            }
            thead.append(firstRow);
          }
          break;
        }
      }
    });
  }

  private removeTable(table: HTMLTableElement): void {
    const p = document.createElement('p');
    p.innerHTML = '<br>';
    table.replaceWith(p);
    this.caretIn(p, true);
  }

  setCellShading(c: string | null): void {
    const cells = this.selectedBlocks().filter((b) => b.tagName === 'TD' || b.tagName === 'TH');
    const cur = this.cell();
    if (!cells.length && cur) cells.push(cur);
    if (!cells.length) return;
    this.edit(() => {
      for (const cell of cells) {
        if (c) cell.style.backgroundColor = c;
        else cell.style.removeProperty('background-color');
        if (!cell.getAttribute('style')) cell.removeAttribute('style');
      }
    });
  }

  // ================================================================ state

  state(): FormatState {
    const r = this.range();
    let startNode: Node | null = r ? r.startContainer : null;
    if (r && startNode && startNode.nodeType === 1) {
      // a selection that starts between elements: use the first text inside it
      const w = document.createTreeWalker(startNode.childNodes[r.startOffset] ?? startNode, NodeFilter.SHOW_TEXT);
      const t = w.nextNode();
      if (t && r.intersectsNode(t)) startNode = t;
    }
    const el = startNode ? (startNode.nodeType === 1 ? (startNode as Element) : startNode.parentElement) : null;
    const cs = el && this.root.contains(el) ? getComputedStyle(el) : null;
    const q = (c: string) => {
      try {
        return document.queryCommandState(c);
      } catch {
        return false;
      }
    };
    const block = el ? this.blockOf(el) : null;
    const topBlock = el ? this.topOf(el) : null;
    const list = el?.closest('li')?.parentElement;
    const family = cs ? cs.fontFamily.split(',')[0].replace(/['"]/g, '').trim() : DEFAULT_FONT;
    const size = cs ? Math.round(((parseFloat(cs.fontSize) * 3) / 4) * 2) / 2 : 11;
    const align = block ? block.style.textAlign || (cs?.textAlign === 'start' ? 'left' : cs?.textAlign ?? 'left') : 'left';
    return {
      bold: q('bold'),
      italic: q('italic'),
      underline: q('underline'),
      strike: q('strikeThrough'),
      sub: q('subscript'),
      sup: q('superscript'),
      font: family,
      size,
      block: topBlock && topBlock.tagName !== 'UL' && topBlock.tagName !== 'OL' && topBlock.tagName !== 'TABLE' ? blockKey(topBlock) : 'p',
      align: align === 'start' ? 'left' : align === 'end' ? 'right' : align,
      list: list && list.tagName === 'UL' ? 'ul' : list && list.tagName === 'OL' ? 'ol' : '',
      inTable: !!el?.closest('td, th'),
      link: !!el?.closest('a'),
      lineHeight: block && block.style.lineHeight ? Number(block.style.lineHeight) || 0 : 0,
    };
  }

  // ================================================================ page layout

  setPage(p: PageSetup): void {
    this.page = p;
    this.applyPage();
  }

  private applyPage(): void {
    const { w } = pageDims(this.page);
    const p = this.page;
    this.host.style.width = w + 'px';
    this.root.style.padding = `${p.mt}px ${p.mr}px ${p.mb}px ${p.ml}px`;
    this.root.style.setProperty('--content-h', `${pageDims(p).h - p.mt - p.mb}px`);
    this.lastPageSig = '';
    this.scheduleLayout(true);
    if (this.autoFit) this.fitWidth(true);
  }

  setZoom(z: number, auto = false): void {
    this.autoFit = auto;
    this.zoom = Math.max(0.25, Math.min(5, Math.round(z * 100) / 100));
    this.host.style.transform = `scale(${this.zoom})`;
    this.sizeSizer();
    this.placeImgBox();
    this.onLayout();
  }

  /** Zooms so the page fills the window width; with `keep` it refits when the window or page size changes. */
  fitWidth(keep = false): void {
    const { w } = pageDims(this.page);
    const cs = getComputedStyle(this.scroller);
    const pad = (parseFloat(cs.paddingLeft) || 0) + (parseFloat(cs.paddingRight) || 0);
    // rounded down so the page never ends up a few pixels wider than the window
    this.setZoom(Math.floor(((this.scroller.clientWidth - pad) / w) * 100) / 100, keep);
  }

  private sizeSizer(): void {
    const { w, h } = pageDims(this.page);
    const total = this.pageCount * (h + PAGE_GAP) - PAGE_GAP;
    this.sizer.style.width = w * this.zoom + 'px';
    this.sizer.style.height = total * this.zoom + 'px';
    this.root.style.minHeight = total + 'px';
  }

  scheduleLayout(now = false): void {
    clearTimeout(this.layoutTimer);
    cancelAnimationFrame(this.layoutRaf);
    // timers instead of animation frames: frames do not run in hidden windows, which left pages stale
    this.layoutTimer = window.setTimeout(() => this.layout(), now ? 0 : 90);
  }

  /** Measures blocks and pushes the ones crossing a page bottom onto the next page. */
  layout(): void {
    const { h: PH } = pageDims(this.page);
    const { mt, mb } = this.page;
    const pitch = PH + PAGE_GAP;
    const contentH = PH - mt - mb;
    this.pageStyle.textContent = '';
    // collect units: top-level blocks, but list items of top-level lists individually
    type Unit = { el: HTMLElement; sel: string; top: number; h: number; breakBefore: boolean; margin: boolean };
    const units: Unit[] = [];
    const kids = this.root.children;
    let pendingBreak = false;
    for (let i = 0; i < kids.length; i++) {
      const el = kids[i] as HTMLElement;
      const sel = `#doc > :nth-child(${i + 1})`;
      if (el.tagName === 'HR' && el.classList.contains('pb')) {
        pendingBreak = true;
        continue;
      }
      if ((el.tagName === 'UL' || el.tagName === 'OL') && el.children.length > 1) {
        const items = el.children;
        for (let j = 0; j < items.length; j++) {
          const li = items[j] as HTMLElement;
          // the first item moves with its list (its margin would collapse through the list)
          if (j === 0) units.push({ el, sel, top: el.offsetTop, h: li.offsetTop + li.offsetHeight - el.offsetTop, breakBefore: pendingBreak, margin: false });
          else units.push({ el: li, sel: `${sel} > :nth-child(${j + 1})`, top: li.offsetTop, h: li.offsetHeight, breakBefore: false, margin: false });
          pendingBreak = false;
        }
        continue;
      }
      units.push({ el, sel, top: el.offsetTop, h: el.offsetHeight, breakBefore: pendingBreak, margin: /^(TABLE|PRE|BLOCKQUOTE|HR)$/.test(el.tagName) });
      pendingBreak = false;
    }
    let shift = 0;
    let rules = '';
    let lastBottom = 0;
    for (const u of units) {
      const top = u.top + shift;
      const page = Math.floor(top / pitch);
      const pageTop = page * pitch;
      const contentEnd = pageTop + PH - mb;
      const nextTop = (page + 1) * pitch + mt;
      let push = 0;
      const imgs = u.h > contentH && top + u.h > contentEnd + 0.5 && !u.breakBefore ? Array.from(u.el.children).filter((c) => c.tagName === 'IMG') as HTMLElement[] : [];
      if (imgs.length) {
        // a block taller than a page made of pictures: move each picture that crosses a page bottom
        imgs.forEach((img, k) => {
          const it = img.offsetTop + shift;
          const ih = img.offsetHeight;
          const pg = Math.floor(it / pitch);
          const end = pg * pitch + PH - mb;
          if (it + ih > end + 0.5 && (it > pg * pitch + mt + 2 || it >= end)) {
            const p = (pg + 1) * pitch + mt - it;
            rules += `${u.sel} > img:nth-of-type(${k + 1}){margin-top:${p}px!important}`;
            shift += p;
          }
        });
        lastBottom = u.top + shift + u.h;
        continue;
      }
      if (u.breakBefore) push = nextTop - top;
      else if (top >= contentEnd) push = nextTop - top; // starts in the bottom margin or gap
      else if (top + u.h > contentEnd + 0.5 && (u.h <= contentH || top > pageTop + mt + 2)) push = nextTop - top;
      if (push > 0) {
        if (u.margin) {
          const prev = u.el.previousElementSibling;
          const prevMb = prev ? parseFloat(getComputedStyle(prev).marginBottom) || 0 : 0;
          const myMt = parseFloat(getComputedStyle(u.el).marginTop) || 0;
          rules += `${u.sel}{margin-top:${Math.max(prevMb, myMt) + push}px!important}`;
        } else {
          const pad = parseFloat(getComputedStyle(u.el).paddingTop) || 0;
          rules += `${u.sel}{padding-top:${pad + push}px!important}`;
        }
        shift += push;
      }
      lastBottom = top + push + u.h;
    }
    if (pendingBreak) lastBottom = (Math.floor(lastBottom / pitch) + 1) * pitch + mt;
    this.pageStyle.textContent = rules;
    const count = Math.max(1, Math.floor(Math.max(0, lastBottom + mb - 1) / pitch) + 1);
    this.pageCount = count;
    this.drawPages();
    this.sizeSizer();
    this.placeImgBox();
    this.onLayout();
  }

  private drawPages(): void {
    const { w, h } = pageDims(this.page);
    const p = this.page;
    const sig = `${this.pageCount}|${w}|${h}|${p.header}|${p.footer}|${p.pageNumbers}|${p.mt}|${p.mb}|${p.ml}|${p.mr}`;
    if (sig === this.lastPageSig) return;
    this.lastPageSig = sig;
    const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;');
    const fill = (s: string, i: number) => esc(s).replace(/\{page\}/g, String(i + 1)).replace(/\{pages\}/g, String(this.pageCount));
    let html = '';
    for (let i = 0; i < this.pageCount; i++) {
      let marks = '';
      const top = Math.max(8, p.mt / 2 - 8);
      const bottom = Math.max(8, p.mb / 2 - 8);
      if (p.header) marks += `<div class="hf" style="top:${top}px;left:${p.ml}px;right:${p.mr}px">${fill(p.header, i)}</div>`;
      if (p.footer) marks += `<div class="hf" style="bottom:${bottom}px;left:${p.ml}px;right:${p.mr}px">${fill(p.footer, i)}</div>`;
      const hasNum = /\{page\}/.test(p.header + p.footer);
      if (hasNum) {
        /* the header or footer text already shows the number */
      } else if (p.pageNumbers === 'bottom-center') marks += `<div class="hf pn" style="bottom:${p.footer ? bottom + 16 : bottom}px;left:0;right:0">${i + 1}</div>`;
      else if (p.pageNumbers === 'bottom-right') marks += `<div class="hf pn" style="bottom:${p.footer ? bottom + 16 : bottom}px;right:${p.mr}px;text-align:right">${i + 1}</div>`;
      else if (p.pageNumbers === 'top-right') marks += `<div class="hf pn" style="top:${p.header ? top + 16 : top}px;right:${p.mr}px;text-align:right">${i + 1}</div>`;
      html += `<div class="page" style="top:${i * (h + PAGE_GAP)}px;height:${h}px">${marks}</div>`;
    }
    this.pagesLayer.innerHTML = html;
  }

  /** 1-based page number of the caret. */
  caretPage(): number {
    const r = this.range();
    if (!r) return 1;
    const rect = this.caretRect(r);
    if (!rect) return 1;
    const hostTop = this.host.getBoundingClientRect().top;
    const y = (rect.top - hostTop) / this.zoom;
    const { h } = pageDims(this.page);
    return Math.max(1, Math.min(this.pageCount, Math.floor(y / (h + PAGE_GAP)) + 1));
  }

  private caretRect(r: Range): DOMRect | null {
    const rects = r.getClientRects();
    if (rects.length) return rects[rects.length - 1];
    const el = r.startContainer.nodeType === 1 ? (r.startContainer as Element) : r.startContainer.parentElement;
    const node = el && r.startContainer.nodeType === 1 ? (r.startContainer.childNodes[r.startOffset] as Element | undefined) ?? el : el;
    return node && node.nodeType === 1 ? (node as Element).getBoundingClientRect() : el?.getBoundingClientRect() ?? null;
  }

  caretIntoView(): void {
    requestAnimationFrame(() => {
      const r = this.range();
      if (!r) return;
      const rect = this.caretRect(r);
      if (!rect) return;
      const sr = this.scroller.getBoundingClientRect();
      if (rect.bottom > sr.bottom - 24) this.scroller.scrollTop += rect.bottom - sr.bottom + 60;
      else if (rect.top < sr.top + 8) this.scroller.scrollTop -= sr.top - rect.top + 60;
    });
  }

  scrollToPage(n: number): void {
    const { h } = pageDims(this.page);
    this.scroller.scrollTop = (n - 1) * (h + PAGE_GAP) * this.zoom;
  }

  scrollToEl(el: Element): void {
    const er = el.getBoundingClientRect();
    const sr = this.scroller.getBoundingClientRect();
    this.scroller.scrollTop += er.top - sr.top - 40;
    this.focus();
    this.caretIn(el, true);
  }

  // ================================================================ images

  private showImgBox(img: HTMLImageElement): void {
    this.selImg = img;
    this.imgBox.hidden = false;
    this.placeImgBox();
    const r = document.createRange();
    r.selectNode(img);
    const s = getSelection()!;
    s.removeAllRanges();
    s.addRange(r);
  }

  hideImgBox(): void {
    this.selImg = null;
    this.imgBox.hidden = true;
  }

  selectedImage(): HTMLImageElement | null {
    return this.selImg && this.selImg.isConnected ? this.selImg : null;
  }

  private placeImgBox(): void {
    const img = this.selImg;
    if (!img || !img.isConnected) {
      this.imgBox.hidden = true;
      return;
    }
    const hr = this.host.getBoundingClientRect();
    const ir = img.getBoundingClientRect();
    Object.assign(this.imgBox.style, {
      left: (ir.left - hr.left) / this.zoom + 'px',
      top: (ir.top - hr.top) / this.zoom + 'px',
      width: ir.width / this.zoom + 'px',
      height: ir.height / this.zoom + 'px',
    });
    (this.imgBox.querySelector('.img-size') as HTMLElement).textContent = `${Math.round(ir.width / this.zoom)} × ${Math.round(ir.height / this.zoom)}`;
  }

  setImageWidth(img: HTMLImageElement, w: number): void {
    this.edit(() => {
      const ratio = (img.naturalHeight || Number(img.getAttribute('height')) || 1) / (img.naturalWidth || Number(img.getAttribute('width')) || 1);
      img.setAttribute('width', String(Math.round(w)));
      img.setAttribute('height', String(Math.round(w * ratio)));
    });
    this.placeImgBox();
  }

  // ================================================================ find

  /** Highlights all matches with the CSS Custom Highlight API (no DOM changes). Returns the ranges. */
  find(query: string, opts: { matchCase: boolean; wholeWord: boolean }): Range[] {
    const hl = (CSS as any).highlights as Map<string, unknown> | undefined;
    const ranges: Range[] = [];
    if (query) {
      const esc = query.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      const re = new RegExp(opts.wholeWord ? `(?<![\\p{L}\\p{N}_])${esc}(?![\\p{L}\\p{N}_])` : esc, 'gu' + (opts.matchCase ? '' : 'i'));
      // search per text block so matches can span inline formatting
      for (const block of Array.from(this.root.querySelectorAll<HTMLElement>(BLOCK_SEL))) {
        const texts: Text[] = [];
        const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT, {
          acceptNode: (n) => (this.blockOf(n) === block ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_REJECT),
        });
        let s = '';
        const starts: number[] = [];
        for (let n = walker.nextNode(); n; n = walker.nextNode()) {
          texts.push(n as Text);
          starts.push(s.length);
          s += (n as Text).data;
        }
        if (!s) continue;
        re.lastIndex = 0;
        let m: RegExpExecArray | null;
        while ((m = re.exec(s))) {
          if (!m[0].length) {
            re.lastIndex++;
            continue;
          }
          const at = (pos: number, end: boolean): [Text, number] => {
            let k = 0;
            while (k + 1 < texts.length && (end ? starts[k + 1] < pos : starts[k + 1] <= pos)) k++;
            return [texts[k], pos - starts[k]];
          };
          const [sn, so] = at(m.index, false);
          const [en, eo] = at(m.index + m[0].length, true);
          const r = document.createRange();
          r.setStart(sn, so);
          r.setEnd(en, eo);
          ranges.push(r);
          if (ranges.length >= 20000) break;
        }
      }
    }
    if (hl) {
      if (ranges.length) hl.set('find', new (window as any).Highlight(...ranges));
      else hl.delete('find');
    }
    return ranges;
  }

  clearFind(): void {
    ((CSS as any).highlights as Map<string, unknown> | undefined)?.delete('find');
    ((CSS as any).highlights as Map<string, unknown> | undefined)?.delete('find-cur');
  }

  markCurrent(r: Range | null): void {
    const hl = (CSS as any).highlights as Map<string, unknown> | undefined;
    if (!hl) return;
    if (r) hl.set('find-cur', new (window as any).Highlight(r));
    else hl.delete('find-cur');
  }

  // ================================================================ stats & outline

  /** Text of the document (or of `range`) with a line break between blocks, so words in neighbouring paragraphs stay apart. */
  private plainText(range?: Range): string {
    let out = '';
    let lastBlock: HTMLElement | null = null;
    const w = document.createTreeWalker(range ? range.commonAncestorContainer : this.root, NodeFilter.SHOW_TEXT);
    const nodes: Text[] = [];
    if (range && range.commonAncestorContainer.nodeType === 3) nodes.push(range.commonAncestorContainer as Text);
    for (let n = w.nextNode(); n; n = w.nextNode()) if (!range || range.intersectsNode(n)) nodes.push(n as Text);
    for (const t of nodes) {
      const b = this.blockOf(t);
      if (out && b !== lastBlock) out += '\n';
      lastBlock = b;
      const a = range && t === range.startContainer ? range.startOffset : 0;
      const e = range && t === range.endContainer ? range.endOffset : t.data.length;
      out += t.data.slice(a, e);
    }
    return out;
  }

  stats(selection = false): { words: number; chars: number; charsNoSpaces: number; paragraphs: number; lines: number } {
    const r = selection ? this.range() : null;
    if (selection && (!r || r.collapsed)) return { words: 0, chars: 0, charsNoSpaces: 0, paragraphs: 0, lines: 0 };
    const text = this.plainText(r ?? undefined);
    const words = (text.match(/[\p{L}\p{N}][\p{L}\p{N}'’\-_.]*/gu) ?? []).length;
    const chars = text.replace(/[\u200b\n]/g, '').length;
    const charsNoSpaces = text.replace(/[\s\u200b]/g, '').length;
    const paragraphs = text.split('\n').filter((l) => l.trim()).length;
    return { words, chars, charsNoSpaces, paragraphs, lines: 0 };
  }

  // ================================================================ Word extras

  /** Show/hide formatting marks (¶ at paragraph ends, → for tabs is not possible in CSS, page breaks labelled). */
  setShowMarks(on: boolean): void {
    this.root.classList.toggle('show-marks', on);
  }
  get showMarks(): boolean {
    return this.root.classList.contains('show-marks');
  }

  /**
   * Sorts like Word's Sort: table rows by the caret's column (header row stays), the selected items of one
   * list, or the selected top-level paragraphs. Returns what was sorted, or '' when there is nothing to sort.
   */
  sort(desc: boolean): 'rows' | 'items' | 'paragraphs' | '' {
    const coll = new Intl.Collator(undefined, { numeric: true, sensitivity: 'base' });
    const cmp = (a: string, b: string) => (desc ? -1 : 1) * coll.compare(a.trim(), b.trim());
    const cell = this.cell();
    if (cell) {
      const table = cell.closest('table') as HTMLTableElement;
      const col = this.colIndex(cell);
      const body = table.tBodies[0];
      if (!body) return '';
      const rows = Array.from(body.rows);
      if (rows.length < 2 || rows.some((r) => Array.from(r.cells).some((c) => (c.rowSpan || 1) > 1))) return '';
      const key = (r: HTMLTableRowElement) => {
        let i = 0;
        for (const c of Array.from(r.cells)) {
          if (col < i + (c.colSpan || 1)) return c.textContent ?? '';
          i += c.colSpan || 1;
        }
        return '';
      };
      this.edit(() => body.append(...rows.sort((a, b) => cmp(key(a), key(b)))));
      return 'rows';
    }
    const r = this.ensureSelection();
    const blocks = this.selectedBlocks();
    const lis = blocks.filter((b) => b.tagName === 'LI');
    if (lis.length && lis.length === blocks.length) {
      const list = lis[0].parentElement!;
      const items = r.collapsed ? (Array.from(list.children).filter((c) => c.tagName === 'LI') as HTMLElement[]) : lis.filter((l) => l.parentElement === list);
      if (items.length < 2) return '';
      const text = (li: HTMLElement) => Array.from(li.childNodes).filter((c) => !(c.nodeType === 1 && /^(UL|OL)$/.test((c as Element).tagName))).map((c) => c.textContent).join('');
      const anchor = document.createComment('');
      items[0].before(anchor);
      this.edit(() => {
        anchor.after(...items.sort((a, b) => cmp(text(a), text(b))));
        anchor.remove();
      });
      return 'items';
    }
    if (r.collapsed) return '';
    const tops = Array.from(new Set(blocks.map((b) => this.topOf(b)).filter((t): t is HTMLElement => !!t && /^(P|H[1-4]|BLOCKQUOTE|PRE)$/.test(t.tagName))));
    if (tops.length < 2) return '';
    const anchor = document.createComment('');
    tops[0].before(anchor);
    this.edit(() => {
      anchor.after(...tops.sort((a, b) => cmp(a.textContent ?? '', b.textContent ?? '')));
      anchor.remove();
    });
    return 'paragraphs';
  }

  smartQuotes = true;

  /** AutoCorrect: a straight quote just typed becomes a curly opening or closing quote. */
  private smartQuote(ch: string): void {
    const r = this.range();
    if (!r || !r.collapsed || r.startContainer.nodeType !== 3 || r.startOffset < 1) return;
    const t = r.startContainer as Text;
    if (t.data[r.startOffset - 1] !== ch || t.parentElement?.closest('pre, code')) return;
    const prev = r.startOffset >= 2 ? t.data[r.startOffset - 2] : '';
    const open = !prev || /[\s([{\u201c\u2018\u2014\u2013-]/.test(prev);
    const rep = ch === '"' ? (open ? '\u201c' : '\u201d') : open ? '\u2018' : '\u2019';
    const q = document.createRange();
    q.setStart(t, r.startOffset - 1);
    q.setEnd(t, r.startOffset);
    getSelection()!.removeAllRanges();
    getSelection()!.addRange(q);
    document.execCommand('insertText', false, rep);
  }

  /** AutoCorrect: a web address followed by a space becomes a link. Returns true when it made one. */
  private autoLink(): boolean {
    const r = this.range();
    if (!r || !r.collapsed || r.startContainer.nodeType !== 3) return false;
    const t = r.startContainer as Text;
    if (t.parentElement?.closest('a, pre, code')) return false;
    const before = t.data.slice(0, r.startOffset).replace(/\u00a0/g, ' ');
    const m = /(?:^|\s)((?:https?:\/\/|www\.)[^\s<>"]+[^\s<>".,;:!?)\]'])\s$/i.exec(before);
    if (!m) return false;
    const end = r.startOffset - 1;
    const start = end - m[1].length;
    this.checkpoint();
    const range = document.createRange();
    range.setStart(t, start);
    range.setEnd(t, end);
    const a = document.createElement('a');
    a.href = /^www\./i.test(m[1]) ? 'https://' + m[1] : m[1];
    range.surroundContents(a);
    const after = a.nextSibling;
    if (after && after.nodeType === 3) {
      const c = document.createRange();
      c.setStart(after, Math.min(1, (after as Text).data.length));
      c.collapse(true);
      getSelection()!.removeAllRanges();
      getSelection()!.addRange(c);
    }
    this.changed();
    return true;
  }

  /** Text blocks to read aloud: the selection, or from the caret's block to the end. */
  readingBlocks(): HTMLElement[] {
    const all = Array.from(this.root.querySelectorAll<HTMLElement>(BLOCK_SEL)).filter((b) => !b.querySelector(BLOCK_SEL) || Array.from(b.childNodes).some((c) => c.nodeType === 3 && (c as Text).data.trim()));
    const r = this.range();
    if (!r) return all;
    if (!r.collapsed) return this.selectedBlocks();
    const start = this.blockOf(r.startContainer);
    const i = start ? all.indexOf(start) : 0;
    return all.slice(Math.max(0, i));
  }

  /** Marks (or clears) the block being read aloud. */
  markReading(el: HTMLElement | null): void {
    const hl = (CSS as any).highlights as Map<string, unknown> | undefined;
    if (!hl) return;
    if (!el) {
      hl.delete('read-aloud');
      return;
    }
    const r = document.createRange();
    r.selectNodeContents(el);
    hl.set('read-aloud', new (window as any).Highlight(r));
    const er = el.getBoundingClientRect();
    const sr = this.scroller.getBoundingClientRect();
    if (er.top < sr.top || er.bottom > sr.bottom) this.scroller.scrollTop += er.top - sr.top - sr.height / 3;
  }

  /** Text of a block without nested lists, for reading aloud. */
  blockText(el: HTMLElement): string {
    let s = '';
    for (const c of Array.from(el.childNodes)) if (!(c.nodeType === 1 && /^(UL|OL|TABLE)$/.test((c as Element).tagName))) s += c.textContent ?? '';
    return s.replace(/[\u200b]/g, '').trim();
  }

  headings(): HTMLElement[] {
    return Array.from(this.root.querySelectorAll<HTMLElement>(':scope > h1, :scope > h2, :scope > h3, :scope > h4, :scope > p.title')).filter((h) => (h.textContent ?? '').trim());
  }
}

export { fontSizePt };
