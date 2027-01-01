// Application controller: window chrome, ribbon tabs, file handling, dialogs, status bar.
import { Editor, FONT_SIZES, DEFAULT_FONT } from './editor';
import { h, clear, showMenu, showMenuBelow, showPopup, showColorMenu, closeMenus, openDialog, messageBox, promptBox, toast, type MenuItem } from './dom';
import { icon, appMark } from './icons';
import { type Tab, type Ctl, bigBtn, btn, splitBtn, combo, renderRibbon } from './ribbon';
import * as fs from './fsapi';
import { type PageSetup, defaultPage, normalizePage, serializePagely, parsePagely, pageDims, SIZES, MARGIN_PRESETS, fitMargins, pxToCm, cmToPx, type PageSizeName } from '../core/page';
import { readDocx, readFlatOpc, writeDocx, writeFlatOpc, headerFooterText } from '../core/docx';
import { toPlainText, toMarkdown, markdownToHtml, toHtmlDocument, toMht } from '../core/textfmt';
import { writeOdt } from '../core/odt';
import { writeRtf } from '../core/rtf';
import { textToHtml } from '../core/sanitize';
import { type Look, loadLook, saveLook, applyCss, isDark, preset, clone, palette, mix, loadImage } from './theme';
import { Wallpaper } from './wallpaper';
import { Studio } from './studio';

const APP_VERSION = '0.3.0';

type Format = 'pagely' | 'docx' | 'txt' | 'md' | 'html';
/** Formats offered under File > Export only (Pagely does not open them, so they never become the document's format). */
type ExportFormat = Format | 'dotx' | 'odt' | 'rtf' | 'mht' | 'xml';

interface DocState {
  name: string;
  path: string | null;
  format: Format;
  dirty: boolean;
  /** What the Word file at `path` still contains that saving over it would remove. */
  lost?: string[];
}

const FONTS = ['Aptos', 'Arial', 'Arial Black', 'Bahnschrift', 'Calibri', 'Calibri Light', 'Cambria', 'Candara', 'Comic Sans MS', 'Consolas', 'Constantia', 'Corbel', 'Courier New', 'Ebrima', 'Franklin Gothic Medium', 'Gabriola', 'Georgia', 'Impact', 'Lucida Console', 'Lucida Sans Unicode', 'Palatino Linotype', 'Segoe Print', 'Segoe Script', 'Segoe UI', 'Sitka Text', 'Sylfaen', 'Tahoma', 'Times New Roman', 'Trebuchet MS', 'Verdana'];

const STYLES: { key: string; label: string; shortcut?: string }[] = [
  { key: 'p', label: 'Normal', shortcut: 'Ctrl+Alt+0' },
  { key: 'title', label: 'Title' },
  { key: 'subtitle', label: 'Subtitle' },
  { key: 'h1', label: 'Heading 1', shortcut: 'Ctrl+Alt+1' },
  { key: 'h2', label: 'Heading 2', shortcut: 'Ctrl+Alt+2' },
  { key: 'h3', label: 'Heading 3', shortcut: 'Ctrl+Alt+3' },
  { key: 'h4', label: 'Heading 4' },
  { key: 'blockquote', label: 'Quote' },
  { key: 'pre', label: 'Code' },
];

const SYMBOLS = '©®™°±×÷≠≤≥≈∞µ¶§†‡•…–—‘’“”«»€£¥¢₹←↑→↓↔⇒✓✔✗★☆♥☐☑αβγδεθλπσφωΩΔΣ½¼¾¹²³‰√∑∫∂∆∇∈∉∩∪⊂⊃∀∃¬∧∨'.split('');

export class App {
  ed: Editor;
  doc: DocState = { name: 'Document1', path: null, format: 'pagely', dirty: false };
  private tabs: Tab[];
  private activeTab = 'home';
  private ctls: Ctl[] = [];
  private el = {
    title: document.getElementById('doc-title')!,
    tabs: document.getElementById('tabs')!,
    ribbon: document.getElementById('ribbon')!,
    canvas: document.getElementById('canvas')!,
    side: document.getElementById('sidebar')!,
    sideList: document.getElementById('outline-list')!,
    status: document.getElementById('statusbar')!,
    backstage: document.getElementById('backstage')!,
    findBar: document.getElementById('findbar')!,
  };
  private stUpdate = 0;
  private outlineTimer = 0;
  private autosaveTimer = 0;
  private dirtySinceAutosave = false;
  private untitledCount = 1;
  private findState: { ranges: Range[]; idx: number } = { ranges: [], idx: -1 };
  look: Look = loadLook();
  wallpaper = new Wallpaper();
  studio!: Studio;
  private lookTimer = 0;
  private otherMode: { light?: Look; dark?: Look } = {};

  constructor() {
    this.ed = new Editor(this.el.canvas, defaultPage());
    this.ed.onChange = () => {
      if (!this.doc.dirty) {
        this.doc.dirty = true;
        this.updateTitle();
      }
      this.dirtySinceAutosave = true;
      this.scheduleUi();
      clearTimeout(this.outlineTimer);
      this.outlineTimer = window.setTimeout(() => this.renderOutline(), 400);
      if (!this.el.findBar.hidden) this.runFind(false);
    };
    this.ed.onSelection = () => this.scheduleUi();
    this.ed.onLayout = () => this.updateStatus();
    this.ed.onPageChange = () => {
      this.markDirty();
      this.scheduleUi();
    };
    this.tabs = this.buildTabs();
    this.setLook(this.look);
    this.studio = new Studio(this);
    this.el.side.hidden = localStorage.getItem('pagely.outline') !== '1';
    this.renderTabs();
    // the ribbon scrolls sideways with the mouse wheel when the window is narrow
    this.el.ribbon.addEventListener('wheel', (e) => {
      if (this.el.ribbon.scrollWidth > this.el.ribbon.clientWidth && Math.abs(e.deltaY) > Math.abs(e.deltaX) && !(e.target as HTMLElement).closest('.styles-gal')) {
        this.el.ribbon.scrollLeft += e.deltaY;
        e.preventDefault();
      }
    }, { passive: false });
    this.buildStatus();
    this.bindKeys();
    this.bindContextMenu();
    this.buildFindBar();
    this.updateTitle();
    this.renderOutline();
    void this.initWindow();
    this.autosaveTimer = window.setInterval(() => void this.autosave(), 3000);
    document.addEventListener('visibilitychange', () => {
      if (document.hidden) void this.autosave();
    });
    window.addEventListener('pagehide', () => void this.autosave());
    setTimeout(() => this.ed.focus(), 50);
  }

  // ================================================================ ribbon

  private renderTabs(): void {
    clear(this.el.tabs);
    const file = h('button', { class: 'tab file', type: 'button' }, 'File');
    file.addEventListener('click', () => this.openBackstage());
    this.el.tabs.append(file);
    for (const t of this.tabs) {
      const b = h('button', { class: 'tab' + (t.id === this.activeTab ? ' active' : ''), type: 'button', role: 'tab' }, t.label);
      b.addEventListener('mousedown', (e) => e.preventDefault());
      b.addEventListener('click', () => {
        this.activeTab = t.id;
        document.getElementById('app')!.classList.remove('no-ribbon');
        this.renderTabs();
      });
      this.el.tabs.append(b);
    }
    const tab = this.tabs.find((t) => t.id === this.activeTab)!;
    this.ctls = renderRibbon(this.el.ribbon, tab);
    this.updateUi();
  }

  private scheduleUi(): void {
    cancelAnimationFrame(this.stUpdate);
    this.stUpdate = requestAnimationFrame(() => this.updateUi());
  }

  private updateUi(): void {
    for (const c of this.ctls) c.update?.();
    this.updateStatus();
  }

  private colorState = { font: '#c00000', hl: '#ffff00', shade: '#dbe5f1' };

  private buildTabs(): Tab[] {
    const ed = this.ed;
    let st = ed.state();
    const refresh = () => (st = ed.state());
    const fresh = <T,>(f: () => T) => () => {
      refresh();
      return f();
    };
    const styleGallery = (): Ctl => {
      const el = h('div', { class: 'styles-gal' });
      const items: HTMLElement[] = [];
      for (const s of STYLES) {
        const b = h('button', { class: 'sty sty-' + s.key, type: 'button', title: s.label + (s.shortcut ? ` (${s.shortcut})` : '') }, h('span', {}, s.label));
        b.addEventListener('mousedown', (e) => e.preventDefault());
        b.addEventListener('click', () => ed.setBlock(s.key));
        items.push(b);
        el.append(b);
      }
      return { el, update: () => items.forEach((b, i) => b.classList.toggle('on', st.block === STYLES[i].key)) };
    };
    const fontCombo = combo(132, 'Font', () => FONTS, (v) => v && ed.setFont(v), () => st.font, {
      renderItem: (v) => h('span', { class: 'mi-label', style: { fontFamily: `'${v}'`, fontSize: '14px' } }, v),
    });
    const sizeCombo = combo(38, 'Font Size', () => FONT_SIZES.map(String), (v) => {
      const n = Number(v);
      if (n > 0 && n <= 1638) ed.setFontSize(n);
      else toast('Enter a font size between 1 and 1638.');
    }, () => String(st.size));

    const home: Tab = {
      id: 'home',
      label: 'Home',
      groups: () => [
        {
          label: 'Clipboard',
          rows: 'big',
          ctls: [
            bigBtn('paste', 'Paste', 'Paste (Ctrl+V)', (a) => showMenuBelow(a, [
              { label: 'Paste', icon: 'paste', shortcut: 'Ctrl+V', cmd: () => void this.pasteFromClipboard(false) },
              { label: 'Paste as plain text', icon: 'pasteText', shortcut: 'Ctrl+Shift+V', cmd: () => void this.pasteFromClipboard(true) },
            ]), { menu: true }),
            [btn('cut', 'Cut (Ctrl+X)', () => this.clip('cut'))],
            [btn('copy', 'Copy (Ctrl+C)', () => this.clip('copy'))],
            [btn('painter', 'Format Painter: copy the formatting here, then select text to apply it', () => this.formatPainter(), { active: () => !!this.painter })],
          ],
        },
        {
          label: 'Font',
          rows: 'stack',
          ctls: [
            [fontCombo, sizeCombo, btn('grow', 'Increase Font Size (Ctrl+])', () => ed.growFont(1)), btn('shrink', 'Decrease Font Size (Ctrl+[)', () => ed.growFont(-1)), btn('caseChange', 'Change Case', (a) => showMenuBelow(a, [
              { label: 'Sentence case.', cmd: () => ed.changeCase('sentence') },
              { label: 'lowercase', cmd: () => ed.changeCase('lower') },
              { label: 'UPPERCASE', cmd: () => ed.changeCase('upper') },
              { label: 'Capitalize Each Word', cmd: () => ed.changeCase('title') },
              { label: 'tOGGLE cASE', cmd: () => ed.changeCase('toggle') },
            ]), { menu: true }), btn('clearfmt', 'Clear All Formatting (Ctrl+Space)', () => ed.clearFormatting())],
            [
              btn('bold', 'Bold (Ctrl+B)', () => ed.exec('bold'), { active: fresh(() => st.bold) }),
              btn('italic', 'Italic (Ctrl+I)', () => ed.exec('italic'), { active: () => st.italic }),
              btn('underline', 'Underline (Ctrl+U)', () => ed.exec('underline'), { active: () => st.underline }),
              btn('strike', 'Strikethrough', () => ed.exec('strikeThrough'), { active: () => st.strike }),
              btn('sub', 'Subscript (Ctrl+=)', () => ed.exec('subscript'), { active: () => st.sub }),
              btn('sup', 'Superscript (Ctrl+Shift+=)', () => ed.exec('superscript'), { active: () => st.sup }),
              splitBtn('highlight', 'Text Highlight Color', () => ed.setHighlight(this.colorState.hl), (a) => showColorMenu(a, { noneLabel: 'No Color', onPick: (c) => {
                if (c) this.colorState.hl = c;
                ed.setHighlight(c);
                this.scheduleUi();
              } }), { swatch: () => this.colorState.hl }),
              splitBtn('fontcolor', 'Font Color', () => ed.setColor(this.colorState.font), (a) => showColorMenu(a, { noneLabel: 'Automatic', onPick: (c) => {
                if (c) this.colorState.font = c;
                ed.setColor(c);
                this.scheduleUi();
              } }), { swatch: () => this.colorState.font }),
            ],
          ],
        },
        {
          label: 'Paragraph',
          rows: 'stack',
          ctls: [
            [
              splitBtn('bullets', 'Bullets', () => ed.toggleList('ul'), (a) => this.listMenu(a, 'ul'), { active: () => st.list === 'ul' }),
              splitBtn('numbering', 'Numbering', () => ed.toggleList('ol'), (a) => this.listMenu(a, 'ol'), { active: () => st.list === 'ol' }),
              btn('outdent', 'Decrease Indent (Shift+Tab in lists)', () => ed.outdent()),
              btn('indent', 'Increase Indent (Tab in lists)', () => ed.indent()),
              btn('sort', 'Sort: put the selected paragraphs, list items or table rows in order', () => this.sortDialog()),
              btn('pilcrow', 'Show/Hide formatting marks (¶)', () => this.toggleMarks(), { active: () => ed.showMarks }),
            ],
            [
              btn('alignLeft', 'Align Left (Ctrl+L)', () => ed.setAlign('left'), { active: () => st.align === 'left' }),
              btn('alignCenter', 'Center (Ctrl+E)', () => ed.setAlign('center'), { active: () => st.align === 'center' }),
              btn('alignRight', 'Align Right (Ctrl+R)', () => ed.setAlign('right'), { active: () => st.align === 'right' }),
              btn('alignJustify', 'Justify (Ctrl+J)', () => ed.setAlign('justify'), { active: () => st.align === 'justify' }),
              btn('lineSpacing', 'Line and Paragraph Spacing', (a) => this.spacingMenu(a), { menu: true }),
            ],
          ],
        },
        { label: 'Styles', rows: 'big', ctls: [styleGallery()] },
        {
          label: 'Editing',
          rows: 'stack',
          ctls: [[btn('find', 'Find (Ctrl+F)', () => this.openFind(false), { label: 'Find' })], [btn('replace', 'Replace (Ctrl+H)', () => this.openFind(true), { label: 'Replace' })], [btn('select', 'Select All (Ctrl+A)', () => this.selectAll(), { label: 'Select all' })]],
        },
      ],
    };

    const insert: Tab = {
      id: 'insert',
      label: 'Insert',
      groups: () => [
        { label: 'Pages', rows: 'big', ctls: [bigBtn('pageBreak', 'Page Break', 'Page Break (Ctrl+Enter)', () => ed.insertPageBreak()), bigBtn('outline', 'Contents', 'Table of Contents: lists the headings with their page numbers', () => this.insertToc())] },
        { label: 'Tables', rows: 'big', ctls: [bigBtn('table', 'Table', 'Insert Table', (a) => this.tablePicker(a), { menu: true })] },
        { label: 'Illustrations', rows: 'big', ctls: [bigBtn('image', 'Picture', 'Insert a picture from this device', () => void this.pickImage())] },
        { label: 'Links', rows: 'big', ctls: [bigBtn('link', 'Link', 'Insert Link (Ctrl+K)', () => this.linkDialog())] },
        {
          label: 'Text',
          rows: 'stack',
          ctls: [
            [btn('hline', 'Horizontal Line', () => ed.insertRule(), { label: 'Horizontal line' })],
            [btn('date', 'Insert the current date', (a) => this.dateMenu(a), { label: 'Date & time', menu: true })],
            [btn('checklist', 'Insert a checkbox', () => ed.insertText('☐ '), { label: 'Checkbox' })],
          ],
        },
        { label: 'Symbols', rows: 'big', ctls: [bigBtn('symbol', 'Symbol', 'Insert Symbol', (a) => this.symbolPicker(a), { menu: true })] },
        {
          label: 'Header & Footer',
          rows: 'stack',
          ctls: [[btn('header', 'Edit header', () => this.pageSetupDialog('hf'), { label: 'Header' })], [btn('footer', 'Edit footer', () => this.pageSetupDialog('hf'), { label: 'Footer' })], [btn('pageNum', 'Page numbers', (a) => this.pageNumMenu(a), { label: 'Page Number', menu: true })]],
        },
      ],
    };

    const layout: Tab = {
      id: 'layout',
      label: 'Layout',
      groups: () => [
        {
          label: 'Page Setup',
          rows: 'big',
          ctls: [
            bigBtn('margins', 'Margins', 'Margins', (a) => this.marginsMenu(a), { menu: true }),
            bigBtn('orientation', 'Orientation', 'Orientation', (a) => showMenuBelow(a, [
              { label: 'Portrait', checked: !ed.page.landscape, cmd: () => this.updatePage({ landscape: false }) },
              { label: 'Landscape', checked: ed.page.landscape, cmd: () => this.updatePage({ landscape: true }) },
            ]), { menu: true }),
            bigBtn('pageSize', 'Size', 'Page Size', (a) => this.sizeMenu(a), { menu: true }),
            bigBtn('pageNum', 'Page Setup', 'Page Setup dialog', () => this.pageSetupDialog('page')),
          ],
        },
        {
          label: 'Paragraph',
          rows: 'stack',
          ctls: [
            [btn('outdent', 'Decrease Indent', () => ed.outdent(), { label: 'Indent less' }), btn('indent', 'Increase Indent', () => ed.indent(), { label: 'Indent more' })],
            [btn('lineSpacing', 'Spacing', (a) => this.spacingMenu(a), { label: 'Spacing', menu: true })],
            [btn('pageBreak', 'Insert a page break', () => ed.insertPageBreak(), { label: 'Break' })],
          ],
        },
        {
          label: 'Table',
          rows: 'stack',
          ctls: [
            [btn('rowAbove', 'Insert Row Above', () => ed.tableOp('rowAbove'), { enabled: () => st.inTable }), btn('rowBelow', 'Insert Row Below', () => ed.tableOp('rowBelow'), { enabled: () => st.inTable }), btn('colLeft', 'Insert Column Left', () => ed.tableOp('colLeft'), { enabled: () => st.inTable }), btn('colRight', 'Insert Column Right', () => ed.tableOp('colRight'), { enabled: () => st.inTable })],
            [btn('delRow', 'Delete Row', () => ed.tableOp('delRow'), { enabled: () => st.inTable }), btn('delCol', 'Delete Column', () => ed.tableOp('delCol'), { enabled: () => st.inTable }), btn('delTable', 'Delete Table', () => ed.tableOp('delTable'), { enabled: () => st.inTable }), splitBtn('shading', 'Cell Shading', () => ed.setCellShading(this.colorState.shade), (a) => showColorMenu(a, { noneLabel: 'No Color', onPick: (c) => {
              if (c) this.colorState.shade = c;
              ed.setCellShading(c);
            } }), { swatch: () => this.colorState.shade })],
          ],
        },
      ],
    };

    const review: Tab = {
      id: 'review',
      label: 'Review',
      groups: () => [
        {
          label: 'Proofing',
          rows: 'big',
          ctls: [
            bigBtn('check', 'Spelling', 'Underline misspelled words', () => this.toggleSpell(), { active: () => ed.root.spellcheck }),
            bigBtn('wordCount', 'Word Count', 'Word Count (Ctrl+Shift+C)', () => this.wordCountDialog()),
          ],
        },
        {
          label: 'Speech',
          rows: 'big',
          ctls: [bigBtn('speak', 'Read Aloud', 'Read the document aloud from the cursor, or the selected text (Ctrl+Alt+Space)', () => this.toggleReadAloud(), { active: () => this.reading })],
        },
        {
          label: 'AutoCorrect',
          rows: 'stack',
          ctls: [
            [btn('quote', 'Replace straight quotes with curly quotes as you type', () => this.setAutoCorrect('quotes', !ed.smartQuotes), { label: 'Smart quotes', active: () => ed.smartQuotes })],
            [btn('link', 'Turn web addresses into links, and "- ", "1. ", "# " into lists and headings as you type', () => this.setAutoCorrect('format', !ed.autoFormat), { label: 'AutoFormat as you type', active: () => ed.autoFormat })],
          ],
        },
      ],
    };

    const view: Tab = {
      id: 'view',
      label: 'View',
      groups: () => [
        {
          label: 'Show',
          rows: 'stack',
          ctls: [
            [btn('outline', 'Navigation pane with the document headings', () => this.toggleOutline(), { label: 'Navigation pane', active: () => !this.el.side.hidden }), btn('pilcrow', 'Show/Hide formatting marks (¶)', () => this.toggleMarks(), { label: 'Formatting marks', active: () => ed.showMarks })],
            [btn('check', 'Underline misspelled words', () => this.toggleSpell(), { label: 'Spell check', active: () => ed.root.spellcheck })],
            [btn('wordCount', 'Word Count (Ctrl+Shift+C)', () => this.wordCountDialog(), { label: 'Word count' })],
          ],
        },
        {
          label: 'Zoom',
          rows: 'big',
          ctls: [
            bigBtn('zoomIn', 'Zoom', 'Zoom options', (a) => this.zoomMenu(a), { menu: true }),
            bigBtn('zoom100', '100%', 'Zoom to 100%', () => ed.setZoom(1)),
            bigBtn('pageWidth', 'Page Width', 'Fit the page width to the window', () => ed.fitWidth(true)),
          ],
        },
        {
          label: 'Appearance',
          rows: 'big',
          ctls: [
            bigBtn('palette', 'Themes', 'Themes, colors and animated backgrounds', () => this.studio.toggle(), { active: () => this.studio?.isOpen }),
            bigBtn('dark', 'Dark Mode', 'Switch between light and dark interface', () => this.setDark(!isDark(this.look)), { active: () => isDark(this.look) }),
            bigBtn('focus', 'Focus', 'Hide the ribbon (Ctrl+F1)', () => this.toggleRibbon()),
          ],
        },
      ],
    };
    // refresh state once per UI update: the first control's update refreshes `st`
    const first: Ctl = { el: h('span', { hidden: true }), update: refresh };
    const wrap = (t: Tab): Tab => ({ ...t, groups: () => {
      const gs = t.groups();
      gs[0].ctls.unshift(first);
      return gs;
    } });
    return [wrap(home), wrap(insert), wrap(layout), wrap(review), wrap(view)];
  }

  // ================================================================ menus and pickers

  private listMenu(anchor: HTMLElement, kind: 'ul' | 'ol'): void {
    const opts = kind === 'ul'
      ? [['disc', '● Filled circle'], ['circle', '○ Hollow circle'], ['square', '■ Square']]
      : [['decimal', '1. 2. 3.'], ['lower-alpha', 'a. b. c.'], ['upper-alpha', 'A. B. C.'], ['lower-roman', 'i. ii. iii.'], ['upper-roman', 'I. II. III.']];
    showMenuBelow(anchor, [
      ...opts.map(([v, l]) => ({ label: l, cmd: () => this.ed.toggleList(kind, v === 'disc' || v === 'decimal' ? '' : v) })),
      { sep: true },
      { label: kind === 'ol' ? 'Restart numbering at…' : 'Remove list', cmd: () => (kind === 'ol' ? void this.restartNumbering() : this.ed.toggleList('ul')), disabled: kind === 'ul' && this.ed.state().list !== 'ul' },
    ]);
  }

  private async restartNumbering(): Promise<void> {
    const r = this.ed.range();
    const ol = r ? (r.startContainer.nodeType === 1 ? (r.startContainer as Element) : r.startContainer.parentElement)?.closest('ol') : null;
    if (!ol) return toast('Put the cursor in a numbered list first.');
    const v = await promptBox('Set Numbering Value', 'Start at:', ol.getAttribute('start') ?? '1', (s) => (/^\d{1,6}$/.test(s.trim()) ? null : 'Enter a whole number.'));
    if (v === null) return;
    this.ed.edit(() => (Number(v) === 1 ? ol.removeAttribute('start') : ol.setAttribute('start', String(Number(v)))));
  }

  private spacingMenu(anchor: HTMLElement): void {
    const cur = this.ed.state().lineHeight;
    showMenuBelow(anchor, [
      ...[1, 1.15, 1.5, 2, 2.5, 3].map((v) => ({ label: v === 1 ? 'Single (1.0)' : v === 2 ? 'Double (2.0)' : String(v), checked: cur === v, cmd: () => this.ed.setLineHeight(v) })),
      { label: 'Default', checked: !cur, cmd: () => this.ed.setLineHeight(null) },
      { sep: true },
      { label: 'Add space before paragraph', cmd: () => this.ed.setSpacing(16, null) },
      { label: 'Remove space before paragraph', cmd: () => this.ed.setSpacing(0, null) },
      { label: 'Add space after paragraph', cmd: () => this.ed.setSpacing(null, 16) },
      { label: 'Remove space after paragraph', cmd: () => this.ed.setSpacing(null, 0) },
    ]);
  }

  private tablePicker(anchor: HTMLElement): void {
    const COLS = 10;
    const ROWS = 8;
    const label = h('div', { class: 'tp-label' }, 'Insert Table');
    const grid = h('div', { class: 'tp-grid' });
    const cells: HTMLElement[] = [];
    for (let r = 0; r < ROWS; r++)
      for (let c = 0; c < COLS; c++) {
        const cell = h('div', { class: 'tp-cell' });
        cell.addEventListener('mouseenter', () => {
          cells.forEach((x, i) => x.classList.toggle('on', Math.floor(i / COLS) <= r && i % COLS <= c));
          label.textContent = `${c + 1} × ${r + 1} Table`;
        });
        cell.addEventListener('click', () => {
          closeMenus();
          this.ed.insertTable(r + 1, c + 1);
        });
        cells.push(cell);
        grid.append(cell);
      }
    const more = h('div', { class: 'menu-item' }, h('span', { class: 'mi-icon', html: icon('table', 16) }), h('span', { class: 'mi-label' }, 'Insert Table…'));
    more.addEventListener('click', () => {
      closeMenus();
      this.tableDialog();
    });
    showPopup(anchor, h('div', { class: 'tp' }, label, grid, h('div', { class: 'menu-sep' }), more));
  }

  private tableDialog(): void {
    const rows = h('input', { type: 'number', class: 'txt num', value: '3', min: '1', max: '200' });
    const cols = h('input', { type: 'number', class: 'txt num', value: '3', min: '1', max: '40' });
    const content = h('div', { class: 'form' }, h('label', {}, 'Number of columns:', cols), h('label', {}, 'Number of rows:', rows));
    openDialog({ title: 'Insert Table', content, width: 300, buttons: [{ label: 'OK', primary: true, onClick: () => this.ed.insertTable(Number(rows.value) || 1, Number(cols.value) || 1) }, { label: 'Cancel' }] });
  }

  private symbolPicker(anchor: HTMLElement): void {
    const grid = h('div', { class: 'sym-grid' });
    for (const s of SYMBOLS) {
      const b = h('button', { class: 'sym', type: 'button', title: 'U+' + s.codePointAt(0)!.toString(16).toUpperCase().padStart(4, '0') }, s);
      b.addEventListener('mousedown', (e) => e.preventDefault());
      b.addEventListener('click', () => {
        closeMenus();
        this.ed.insertText(s);
      });
      grid.append(b);
    }
    showPopup(anchor, grid);
  }

  private dateMenu(anchor: HTMLElement): void {
    const d = new Date();
    const fmts = [
      d.toLocaleDateString(),
      d.toLocaleDateString(undefined, { day: 'numeric', month: 'long', year: 'numeric' }),
      d.toLocaleDateString(undefined, { weekday: 'long', day: 'numeric', month: 'long', year: 'numeric' }),
      d.toISOString().slice(0, 10),
      d.toLocaleTimeString(undefined, { hour: '2-digit', minute: '2-digit' }),
      d.toLocaleString(undefined, { dateStyle: 'medium', timeStyle: 'short' }),
    ];
    showMenuBelow(anchor, fmts.map((f) => ({ label: f, cmd: () => this.ed.insertText(f) })));
  }

  private pageNumMenu(anchor: HTMLElement): void {
    const p = this.ed.page.pageNumbers;
    showMenuBelow(anchor, [
      { label: 'Bottom of page, center', checked: p === 'bottom-center', cmd: () => this.updatePage({ pageNumbers: 'bottom-center' }) },
      { label: 'Bottom of page, right', checked: p === 'bottom-right', cmd: () => this.updatePage({ pageNumbers: 'bottom-right' }) },
      { label: 'Top of page, right', checked: p === 'top-right', cmd: () => this.updatePage({ pageNumbers: 'top-right' }) },
      { sep: true },
      { label: 'Remove page numbers', disabled: p === 'none', cmd: () => this.updatePage({ pageNumbers: 'none' }) },
    ]);
  }

  private marginsMenu(anchor: HTMLElement): void {
    const p = this.ed.page;
    showMenuBelow(anchor, [
      ...MARGIN_PRESETS.map((m) => ({
        label: `${m.name}  —  ${m.desc}`,
        checked: p.mt === m.m[0] && p.mr === m.m[1] && p.mb === m.m[2] && p.ml === m.m[3],
        cmd: () => this.updatePage({ mt: m.m[0], mr: m.m[1], mb: m.m[2], ml: m.m[3] }),
      })),
      { sep: true },
      { label: 'Custom Margins…', cmd: () => this.pageSetupDialog('page') },
    ]);
  }

  private sizeMenu(anchor: HTMLElement): void {
    const p = this.ed.page;
    showMenuBelow(anchor, [
      ...(Object.keys(SIZES) as (keyof typeof SIZES)[]).map((k) => ({ label: `${k}  —  ${SIZES[k][2]}`, checked: p.size === k, cmd: () => this.updatePage({ size: k, width: SIZES[k][0], height: SIZES[k][1] }) })),
      { sep: true },
      { label: 'More Paper Sizes…', cmd: () => this.pageSetupDialog('page') },
    ]);
  }

  private zoomMenu(anchor: HTMLElement): void {
    showMenuBelow(anchor, [
      ...[50, 75, 90, 100, 125, 150, 200].map((z) => ({ label: z + '%', checked: Math.round(this.ed.zoom * 100) === z, cmd: () => this.ed.setZoom(z / 100) })),
      { sep: true },
      { label: 'Page width', cmd: () => this.ed.fitWidth(true) },
      { label: 'Whole page', cmd: () => this.fitPage() },
    ]);
  }

  private fitPage(): void {
    const { w, h: hh } = pageDims(this.ed.page);
    this.ed.setZoom(Math.min((this.el.canvas.clientWidth - 48) / w, (this.el.canvas.clientHeight - 32) / hh));
  }

  private updatePage(patch: Partial<PageSetup>): void {
    const p = { ...this.ed.page, ...patch };
    fitMargins(p);
    this.ed.checkpoint();
    this.ed.setPage(p);
    this.markDirty();
  }

  private markDirty(): void {
    this.doc.dirty = true;
    this.dirtySinceAutosave = true;
    this.updateTitle();
  }

  // ================================================================ dialogs

  private linkDialog(): void {
    const ed = this.ed;
    const existing = ed.linkAt();
    const r = ed.range();
    const sel = r && !r.collapsed ? r.toString() : '';
    const savedSel = ed.saveSel();
    const text = h('input', { type: 'text', class: 'txt', value: existing?.textContent ?? sel, style: { width: '100%' } });
    const url = h('input', { type: 'text', class: 'txt', value: existing?.getAttribute('href') ?? '', placeholder: 'https://example.com', style: { width: '100%' } });
    const err = h('div', { class: 'err' });
    const content = h('div', { class: 'form col' }, h('label', { class: 'lbl' }, 'Text to display'), text, h('label', { class: 'lbl' }, 'Address'), url, err);
    const buttons = [
      {
        label: 'OK',
        primary: true,
        onClick: () => {
          let u = url.value.trim();
          if (!u) {
            err.textContent = 'Enter a web address.';
            return false;
          }
          if (/^www\./i.test(u)) u = 'https://' + u;
          else if (/^[^\s:/]+@[^\s:/]+\.[a-z]{2,}$/i.test(u)) u = 'mailto:' + u;
          else if (!/^(https?:|mailto:|#)/i.test(u)) u = 'https://' + u;
          ed.focus();
          ed.restoreSel(savedSel);
          ed.insertLink(u, text.value);
        },
      },
      { label: 'Cancel' },
    ];
    if (existing) buttons.splice(1, 0, { label: 'Remove Link', primary: false, onClick: () => {
      ed.focus();
      ed.restoreSel(savedSel);
      ed.removeLink();
    } } as any);
    openDialog({ title: existing ? 'Edit Link' : 'Insert Link', content, width: 420, buttons });
    if (sel || existing) setTimeout(() => url.focus(), 10);
  }

  private wordCountDialog(): void {
    const sel = this.ed.stats(true);
    // like Word: with text selected, the counts are for the selection
    const s = sel.words || sel.chars ? sel : this.ed.stats();
    const row = (k: string, v: number) => h('tr', {}, h('td', {}, k), h('td', { class: 'num' }, v.toLocaleString()));
    const content = h('div', {},
      sel.words || sel.chars ? h('div', { class: 'hint' }, 'Statistics for the selected text.') : null,
      h('table', { class: 'wc' }, row('Pages', this.ed.pageCount), row('Words', s.words), row('Characters (no spaces)', s.charsNoSpaces), row('Characters (with spaces)', s.chars), row('Paragraphs', s.paragraphs)));
    openDialog({ title: 'Word Count', content, width: 320, buttons: [{ label: 'Close', primary: true }] });
  }

  private sortDialog(): void {
    const ed = this.ed;
    const kind = ed.cell() ? 'table rows (by the column with the cursor; a header row stays on top)' : ed.state().list ? 'list items (the selected ones, or the whole list)' : 'selected paragraphs';
    const asc = h('input', { type: 'radio', name: 'sort-dir', checked: true });
    const desc = h('input', { type: 'radio', name: 'sort-dir' });
    const saved = ed.saveSel();
    const content = h('div', { class: 'form col' }, h('div', {}, `Sort the ${kind}.`), h('label', {}, asc, ' Ascending (A to Z, 1 to 9)'), h('label', {}, desc, ' Descending (Z to A, 9 to 1)'));
    openDialog({
      title: 'Sort Text',
      content,
      width: 380,
      buttons: [
        {
          label: 'OK',
          primary: true,
          onClick: () => {
            ed.focus();
            ed.restoreSel(saved);
            if (!ed.sort(desc.checked)) toast('Select two or more paragraphs, or put the cursor in a list or table, to sort.');
          },
        },
        { label: 'Cancel' },
      ],
    });
  }

  private toggleMarks(): void {
    this.ed.setShowMarks(!this.ed.showMarks);
    try {
      localStorage.setItem('pagely.marks', this.ed.showMarks ? '1' : '0');
    } catch {
      /* private mode */
    }
    this.scheduleUi();
  }

  private setAutoCorrect(which: 'quotes' | 'format', on: boolean): void {
    if (which === 'quotes') this.ed.smartQuotes = on;
    else this.ed.autoFormat = on;
    try {
      localStorage.setItem(which === 'quotes' ? 'pagely.smartQuotes' : 'pagely.autoFormat', on ? '1' : '0');
    } catch {
      /* private mode */
    }
    this.scheduleUi();
  }

  reading = false;

  /** Word's Read Aloud: speaks block by block with the browser's voices and marks the block being read. */
  private toggleReadAloud(): void {
    const synth = window.speechSynthesis;
    if (!synth) return void toast('Read Aloud needs speech support, which this browser does not have.');
    if (this.reading) return this.stopReadAloud();
    const blocks = this.ed.readingBlocks().filter((b) => this.ed.blockText(b));
    if (!blocks.length) return void toast('There is no text to read.');
    this.reading = true;
    this.scheduleUi();
    let i = 0;
    const next = () => {
      if (!this.reading) return;
      const b = blocks[i++];
      if (!b || !b.isConnected) return this.stopReadAloud();
      this.ed.markReading(b);
      const u = new SpeechSynthesisUtterance(this.ed.blockText(b));
      u.lang = document.documentElement.lang || navigator.language;
      u.onend = next;
      u.onerror = () => this.stopReadAloud();
      synth.speak(u);
    };
    synth.cancel();
    next();
  }

  private stopReadAloud(): void {
    this.reading = false;
    window.speechSynthesis?.cancel();
    this.ed.markReading(null);
    this.scheduleUi();
  }

  private pageSetupDialog(tab: 'page' | 'hf'): void {
    const p: PageSetup = { ...this.ed.page };
    const cmIn = (v: number) => h('input', { type: 'number', class: 'txt num', step: '0.1', min: '0', value: String(pxToCm(v)) });
    const mt = cmIn(p.mt), mb = cmIn(p.mb), ml = cmIn(p.ml), mr = cmIn(p.mr);
    const orient = h('select', { class: 'txt' }, h('option', { value: 'p', selected: !p.landscape }, 'Portrait'), h('option', { value: 'l', selected: p.landscape }, 'Landscape'));
    const size = h('select', { class: 'txt' }, ...(['A4', 'Letter', 'Legal', 'A5', 'Custom'] as PageSizeName[]).map((s) => h('option', { value: s, selected: p.size === s }, s === 'Custom' ? 'Custom size' : `${s} (${SIZES[s as keyof typeof SIZES][2]})`)));
    const shown = pageDims(p);
    const pw = cmIn(shown.w), ph = cmIn(shown.h);
    const customRow = h('div', { class: 'form' }, h('label', {}, 'Width (cm):', pw), h('label', {}, 'Height (cm):', ph));
    const syncCustom = () => {
      customRow.hidden = size.value !== 'Custom';
    };
    size.addEventListener('change', syncCustom);
    syncCustom();
    const header = h('input', { type: 'text', class: 'txt', value: p.header, style: { width: '100%' }, placeholder: 'e.g. Project report' });
    const footer = h('input', { type: 'text', class: 'txt', value: p.footer, style: { width: '100%' }, placeholder: 'e.g. Page {page} of {pages}' });
    const pn = h('select', { class: 'txt' }, ...([['none', 'No page numbers'], ['bottom-center', 'Bottom, center'], ['bottom-right', 'Bottom, right'], ['top-right', 'Top, right']] as const).map(([v, l]) => h('option', { value: v, selected: p.pageNumbers === v }, l)));
    const pagePane = h('div', { class: 'pane' },
      h('div', { class: 'sec' }, 'Margins (cm)'),
      h('div', { class: 'form grid2' }, h('label', {}, 'Top:', mt), h('label', {}, 'Bottom:', mb), h('label', {}, 'Left:', ml), h('label', {}, 'Right:', mr)),
      h('div', { class: 'sec' }, 'Paper'),
      h('div', { class: 'form' }, h('label', {}, 'Orientation:', orient), h('label', {}, 'Size:', size)),
      customRow,
    );
    const hfPane = h('div', { class: 'pane' },
      h('div', { class: 'sec' }, 'Header'), header,
      h('div', { class: 'sec' }, 'Footer'), footer,
      h('div', { class: 'hint' }, 'Use {page} for the page number and {pages} for the page count.'),
      h('div', { class: 'sec' }, 'Page numbers'), pn,
    );
    const tabs = h('div', { class: 'dlg-tabs' });
    const panes: Record<string, HTMLElement> = { page: pagePane, hf: hfPane };
    const show = (k: string) => {
      for (const [n, el] of Object.entries(panes)) el.hidden = n !== k;
      tabs.querySelectorAll('button').forEach((b) => b.classList.toggle('on', b.dataset.k === k));
    };
    for (const [k, l] of [['page', 'Page'], ['hf', 'Header & Footer']]) {
      const b = h('button', { type: 'button', 'data-k': k }, l);
      b.addEventListener('click', () => show(k));
      tabs.append(b);
    }
    show(tab);
    const content = h('div', { class: 'page-setup' }, tabs, pagePane, hfPane);
    openDialog({
      title: 'Page Setup',
      content,
      width: 440,
      buttons: [
        {
          label: 'OK',
          primary: true,
          onClick: () => {
            const num = (i: HTMLInputElement, d: number) => (Number.isFinite(parseFloat(i.value)) ? cmToPx(Math.max(0, parseFloat(i.value))) : d);
            const sz = size.value as PageSizeName;
            // custom width/height are the page as shown; stored portrait plus an orientation flag
            const cw = num(pw, shown.w);
            const ch = num(ph, shown.h);
            const next: PageSetup = normalizePage({
              ...p,
              size: sz,
              width: sz === 'Custom' ? Math.min(cw, ch) : SIZES[sz as keyof typeof SIZES][0],
              height: sz === 'Custom' ? Math.max(cw, ch) : SIZES[sz as keyof typeof SIZES][1],
              landscape: sz === 'Custom' ? cw > ch : orient.value === 'l',
              mt: num(mt, p.mt),
              mb: num(mb, p.mb),
              ml: num(ml, p.ml),
              mr: num(mr, p.mr),
              header: header.value,
              footer: footer.value,
              pageNumbers: pn.value,
            });
            this.updatePage(next);
          },
        },
        { label: 'Cancel' },
      ],
    });
  }

  private shortcutsDialog(): void {
    const rows: [string, string][] = [
      ['Ctrl+N / Ctrl+O / Ctrl+S', 'New, open, save'],
      ['F12', 'Save As'],
      ['Ctrl+P', 'Print / Save as PDF'],
      ['Ctrl+Z / Ctrl+Y', 'Undo, redo'],
      ['Ctrl+B / I / U', 'Bold, italic, underline'],
      ['Ctrl+= / Ctrl+Shift+=', 'Subscript, superscript'],
      ['Ctrl+[ / Ctrl+]', 'Smaller / larger font'],
      ['Ctrl+Space', 'Clear formatting'],
      ['Ctrl+L / E / R / J', 'Align left, center, right, justify'],
      ['Ctrl+Alt+0 … 3', 'Normal text, Heading 1–3'],
      ['Ctrl+Shift+7 / 8', 'Numbered / bulleted list'],
      ['Tab / Shift+Tab', 'Indent list item / next table cell'],
      ['Ctrl+Enter', 'Page break'],
      ['Ctrl+K', 'Insert link'],
      ['Ctrl+F / Ctrl+H', 'Find, replace'],
      ['Ctrl+Shift+C', 'Word count'],
      ['Ctrl+G', 'Go to page'],
      ['Shift+F3', 'Change case (lower, UPPER, Capitalized)'],
      ['Ctrl+Alt+Space', 'Read aloud, Esc stops'],
      ['Ctrl+Shift+V', 'Paste as plain text'],
      ['Ctrl+Wheel / Ctrl+0', 'Zoom, reset zoom'],
      ['Ctrl+F1 / Esc', 'Focus mode on / off (hides the ribbon)'],
    ];
    const content = h('table', { class: 'wc keys' }, ...rows.map(([k, v]) => h('tr', {}, h('td', { class: 'kbd' }, k), h('td', {}, v))));
    openDialog({ title: 'Keyboard Shortcuts', content, width: 440, buttons: [{ label: 'Close', primary: true }] });
  }

  // ================================================================ find & replace

  private buildFindBar(): void {
    const bar = this.el.findBar;
    bar.innerHTML = '';
    const q = h('input', { type: 'text', class: 'txt', id: 'find-q', placeholder: 'Find in document', spellcheck: 'false' });
    const rep = h('input', { type: 'text', class: 'txt', id: 'find-r', placeholder: 'Replace with', spellcheck: 'false' });
    const count = h('span', { class: 'find-count' });
    const mc = h('input', { type: 'checkbox' });
    const ww = h('input', { type: 'checkbox' });
    const mk = (ic: string, title: string, f: () => void, label?: string) => {
      const b = h('button', { type: 'button', class: 'rb small' + (label ? ' wide' : ''), title }, h('span', { class: 'rb-ic', html: icon(ic, 14) }), label ? h('span', { class: 'rb-lbl' }, label) : null);
      b.addEventListener('click', f);
      return b;
    };
    const repRow = h('div', { class: 'find-row rep' }, rep, mk('replace', 'Replace this match', () => this.replaceOne(), 'Replace'), mk('replace', 'Replace all matches', () => this.replaceAll(), 'All'));
    bar.append(
      h('div', { class: 'find-row' }, q, count, mk('up', 'Previous (Shift+Enter)', () => this.findStep(-1)), mk('down', 'Next (Enter)', () => this.findStep(1)), mk('close', 'Close (Esc)', () => this.closeFind())),
      repRow,
      h('div', { class: 'find-row opts' }, h('label', {}, mc, 'Match case'), h('label', {}, ww, 'Whole words')),
    );
    q.addEventListener('input', () => this.runFind(true));
    mc.addEventListener('change', () => this.runFind(true));
    ww.addEventListener('change', () => this.runFind(true));
    q.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') {
        e.preventDefault();
        this.findStep(e.shiftKey ? -1 : 1);
      } else if (e.key === 'Escape') this.closeFind();
    });
    rep.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') {
        e.preventDefault();
        this.replaceOne();
      } else if (e.key === 'Escape') this.closeFind();
    });
    (this as any)._find = { q, rep, count, mc, ww, repRow };
  }

  private get f() {
    return (this as any)._find as { q: HTMLInputElement; rep: HTMLInputElement; count: HTMLElement; mc: HTMLInputElement; ww: HTMLInputElement; repRow: HTMLElement };
  }

  openFind(replace: boolean): void {
    this.el.findBar.hidden = false;
    this.f.repRow.hidden = !replace;
    const r = this.ed.range();
    if (r && !r.collapsed && r.toString().length < 200 && !r.toString().includes('\n')) this.f.q.value = r.toString();
    this.f.q.focus();
    this.f.q.select();
    this.runFind(true);
  }

  closeFind(): void {
    this.el.findBar.hidden = true;
    this.ed.clearFind();
    this.findState = { ranges: [], idx: -1 };
    this.ed.focus();
  }

  private runFind(resetIdx: boolean): void {
    if (this.el.findBar.hidden) return;
    const ranges = this.ed.find(this.f.q.value, { matchCase: this.f.mc.checked, wholeWord: this.f.ww.checked });
    let idx = resetIdx ? -1 : Math.min(this.findState.idx, ranges.length - 1);
    if (resetIdx && ranges.length) {
      // first match at or after the caret
      const caret = this.ed.range();
      idx = 0;
      if (caret) {
        const i = ranges.findIndex((r) => r.compareBoundaryPoints(Range.START_TO_START, caret) >= 0);
        if (i >= 0) idx = i;
      }
    }
    this.findState = { ranges, idx };
    this.showFindCurrent(resetIdx);
  }

  private showFindCurrent(scroll: boolean): void {
    const { ranges, idx } = this.findState;
    const q = this.f.q.value;
    this.f.count.textContent = !q ? '' : ranges.length ? `${idx + 1} of ${ranges.length}${ranges.length >= 20000 ? '+' : ''}` : 'No results';
    this.f.count.classList.toggle('none', !!q && !ranges.length);
    const r = ranges[idx] ?? null;
    this.ed.markCurrent(r);
    if (r && scroll) {
      const rect = r.getBoundingClientRect();
      const sr = this.el.canvas.getBoundingClientRect();
      if (rect.top < sr.top + 20 || rect.bottom > sr.bottom - 20) this.el.canvas.scrollTop += rect.top - sr.top - sr.height / 3;
    }
  }

  private findStep(d: 1 | -1): void {
    const n = this.findState.ranges.length;
    if (!n) return;
    this.findState.idx = (this.findState.idx + d + n) % n;
    this.showFindCurrent(true);
  }

  private replaceOne(): void {
    const { ranges, idx } = this.findState;
    const r = ranges[idx];
    if (!r) return;
    const s = getSelection()!;
    this.ed.focus();
    s.removeAllRanges();
    s.addRange(r);
    this.ed.insertText(this.f.rep.value);
    this.runFind(false);
    if (this.findState.idx < 0 && this.findState.ranges.length) this.findState.idx = 0;
    this.showFindCurrent(true);
    this.f.rep.focus();
  }

  private replaceAll(): void {
    const { ranges } = this.findState;
    if (!ranges.length) return;
    const n = ranges.length;
    const text = this.f.rep.value;
    this.ed.edit(() => {
      // replace from the end so earlier ranges stay valid
      for (let i = ranges.length - 1; i >= 0; i--) {
        const r = ranges[i];
        r.deleteContents();
        if (text) r.insertNode(document.createTextNode(text));
      }
      this.ed.root.normalize();
    });
    this.runFind(true);
    toast(`Replaced ${n.toLocaleString()} ${n === 1 ? 'match' : 'matches'}.`);
  }

  // ================================================================ outline / status

  private toggleOutline(): void {
    this.el.side.hidden = !this.el.side.hidden;
    localStorage.setItem('pagely.outline', this.el.side.hidden ? '0' : '1');
    this.renderOutline();
    this.scheduleUi();
  }

  private renderOutline(): void {
    if (this.el.side.hidden) return;
    const list = this.el.sideList;
    clear(list);
    const hs = this.ed.headings();
    if (!hs.length) {
      list.append(h('div', { class: 'ol-empty' }, 'Headings you add to the document appear here. Use the Styles gallery to make a heading.'));
      return;
    }
    for (const el of hs) {
      const lvl = el.tagName === 'P' ? 0 : Number(el.tagName[1]) - 1;
      const item = h('button', { type: 'button', class: 'ol-item lvl' + lvl, title: el.textContent ?? '' }, (el.textContent ?? '').trim().slice(0, 120));
      item.addEventListener('click', () => this.ed.scrollToEl(el));
      list.append(item);
    }
  }

  private statusEls: Record<string, HTMLElement> = {};

  private buildStatus(): void {
    const sb = this.el.status;
    const page = h('button', { type: 'button', class: 'sb-item', title: 'Go to page' });
    page.addEventListener('click', () => void this.gotoPage());
    const words = h('button', { type: 'button', class: 'sb-item', title: 'Word count' });
    words.addEventListener('click', () => this.wordCountDialog());
    const zoomOut = h('button', { type: 'button', class: 'sb-btn', title: 'Zoom out', html: icon('minimize', 12) });
    const zoomIn = h('button', { type: 'button', class: 'sb-btn', title: 'Zoom in', html: icon('zoomIn', 12).replace(/<circle[^>]*\/>/, '').replace('M14.5 14.5L21 21', '') });
    zoomIn.innerHTML = '<svg class="ic" width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><path d="M5 12h14M12 5v14"/></svg>';
    const slider = h('input', { type: 'range', class: 'zoom-slider', min: '25', max: '300', step: '5', value: '100', title: 'Zoom' });
    const zl = h('button', { type: 'button', class: 'sb-item zl', title: 'Zoom options' });
    zoomOut.addEventListener('click', () => this.ed.setZoom(this.ed.zoom - 0.1));
    zoomIn.addEventListener('click', () => this.ed.setZoom(this.ed.zoom + 0.1));
    slider.addEventListener('input', () => this.ed.setZoom(Number(slider.value) / 100));
    zl.addEventListener('click', () => this.zoomMenu(zl));
    const saved = h('span', { class: 'sb-item muted' });
    sb.append(page, words, saved, h('div', { class: 'sb-fill' }), zoomOut, slider, zoomIn, zl);
    this.statusEls = { page, words, zoom: zl, slider, saved };
  }

  private wordTimer = 0;

  private updateStatus(): void {
    const s = this.statusEls;
    if (!s.page) return;
    s.page.textContent = `Page ${this.ed.caretPage()} of ${this.ed.pageCount}`;
    clearTimeout(this.wordTimer);
    this.wordTimer = window.setTimeout(() => {
      const n = this.ed.stats().words;
      const sel = this.ed.stats(true).words;
      s.words.textContent = sel ? `${sel.toLocaleString()} of ${n.toLocaleString()} words` : `${n.toLocaleString()} ${n === 1 ? 'word' : 'words'}`;
    }, 250);
    s.zoom.textContent = Math.round(this.ed.zoom * 100) + '%';
    (s.slider as HTMLInputElement).value = String(Math.round(this.ed.zoom * 100));
    s.saved.textContent = this.doc.dirty ? '' : this.doc.path ? 'Saved' : '';
  }

  private async gotoPage(): Promise<void> {
    const v = await promptBox('Go To Page', `Page number (1–${this.ed.pageCount}):`, String(this.ed.caretPage()), (s) => {
      const n = Number(s);
      return Number.isInteger(n) && n >= 1 && n <= this.ed.pageCount ? null : 'Enter a page number in range.';
    });
    if (v) this.ed.scrollToPage(Number(v));
  }

  // ================================================================ keyboard

  private bindKeys(): void {
    document.addEventListener('keydown', (e) => {
      const mod = e.ctrlKey || e.metaKey;
      const k = e.key.toLowerCase();
      const inDoc = this.ed.root.contains(document.activeElement) || document.activeElement === this.ed.root;
      const inDialog = !!document.querySelector('.dlg-backdrop');
      if (inDialog) return;
      if (e.key === 'Escape' && this.reading) {
        this.stopReadAloud();
        return;
      }
      if (e.key === 'F3' && e.shiftKey && !mod && inDoc) {
        // Word's Shift+F3 cycles lowercase, UPPERCASE and Capitalize Each Word
        e.preventDefault();
        const t = this.ed.range()?.toString() ?? '';
        this.ed.changeCase(t === t.toLowerCase() && t !== t.toUpperCase() ? 'upper' : t === t.toUpperCase() ? 'title' : 'lower');
        return;
      }
      if (e.key === 'Escape' && this.painter) {
        this.stopPainter();
        return;
      }
      if (e.key === 'Escape' && !this.el.backstage.hidden) {
        this.closeBackstage();
        return;
      }
      if (e.key === 'Escape' && !this.el.findBar.hidden) {
        this.closeFind();
        return;
      }
      if (e.key === 'Escape' && document.getElementById('app')!.classList.contains('no-ribbon')) {
        this.toggleRibbon();
        return;
      }
      if (e.key === 'F12') {
        e.preventDefault();
        void this.saveAs();
        return;
      }
      if (!mod) return;
      const run = (f: () => void) => {
        e.preventDefault();
        e.stopPropagation();
        f();
      };
      if (e.shiftKey && !e.altKey && (e.code === 'Digit7' || e.code === 'Digit8') && inDoc) return run(() => this.ed.toggleList(e.code === 'Digit7' ? 'ol' : 'ul'));
      if (e.altKey) {
        if (e.code === 'Space') return run(() => this.toggleReadAloud());
        if (k === '0') return run(() => this.ed.setBlock('p'));
        if (k === '1' || k === '2' || k === '3') return run(() => this.ed.setBlock('h' + k));
        return;
      }
      switch (k) {
        case 'n': return run(() => void this.newDoc());
        case 'o': return run(() => void this.open());
        case 's': return run(() => void (e.shiftKey ? this.saveAs() : this.save()));
        case 'p': return run(() => this.print());
        case 'f': return run(() => this.openFind(false));
        case 'g': return run(() => void this.gotoPage());
        case 'h': return run(() => this.openFind(true));
        case 'f1': return run(() => this.toggleRibbon());
        case '0': return run(() => this.ed.setZoom(1));
        case '/': return run(() => this.shortcutsDialog());
      }
      if (!inDoc) return;
      switch (k) {
        case 'z': return run(() => (e.shiftKey ? this.ed.redo() : this.ed.undo()));
        case 'y': return run(() => this.ed.redo());
        case 'b': return run(() => this.ed.exec('bold'));
        case 'i': return run(() => this.ed.exec('italic'));
        case 'u': return run(() => this.ed.exec('underline'));
        case 'l': return run(() => this.ed.setAlign('left'));
        case 'e': return run(() => this.ed.setAlign('center'));
        case 'r': return run(() => this.ed.setAlign('right'));
        case 'j': return run(() => this.ed.setAlign('justify'));
        case 'k': return run(() => this.linkDialog());
        case ']': return run(() => this.ed.growFont(1));
        case '[': return run(() => this.ed.growFont(-1));
        case ' ': return run(() => this.ed.clearFormatting());
        case '=':
        case '+': return run(() => this.ed.exec(e.shiftKey || k === '+' ? 'superscript' : 'subscript'));
        case 'c':
          if (e.shiftKey) return run(() => this.wordCountDialog());
          return;
        case 'v':
          if (e.shiftKey) {
            this.ed.plainPaste = true; // the native paste event follows and reads this flag
            setTimeout(() => (this.ed.plainPaste = false), 500);
          }
          return;
        case 'a': return run(() => this.selectAll());
      }
    });
  }

  private selectAll(): void {
    this.ed.focus();
    const r = document.createRange();
    r.selectNodeContents(this.ed.root);
    const s = getSelection()!;
    s.removeAllRanges();
    s.addRange(r);
  }

  private clip(cmd: 'cut' | 'copy'): void {
    this.ed.focus();
    if (cmd === 'cut') this.ed.checkpoint();
    if (!document.execCommand(cmd)) toast(`Use Ctrl+${cmd === 'cut' ? 'X' : 'C'} to ${cmd}.`);
  }

  private async pasteFromClipboard(plain: boolean): Promise<void> {
    this.ed.focus();
    try {
      if (!plain && 'read' in navigator.clipboard) {
        const items = await navigator.clipboard.read();
        for (const it of items) {
          if (it.types.includes('text/html')) {
            this.ed.insertHtml(await (await it.getType('text/html')).text());
            return;
          }
          const img = it.types.find((t) => /^image\//.test(t));
          if (img) {
            const blob = await it.getType(img);
            await this.ed.insertImageFiles([new File([blob], 'image', { type: img })]);
            return;
          }
        }
      }
      const text = await navigator.clipboard.readText();
      this.ed.insertHtml(textToHtml(text));
    } catch {
      toast('Use Ctrl+V to paste (Ctrl+Shift+V for plain text).');
    }
  }

  private toggleRibbon(): void {
    document.getElementById('app')!.classList.toggle('no-ribbon');
    this.ed.scheduleLayout();
  }

  private toggleSpell(): void {
    this.ed.root.spellcheck = !this.ed.root.spellcheck;
    localStorage.setItem('pagely.spell', this.ed.root.spellcheck ? '1' : '0');
    // force the browser to re-check
    const html = this.ed.root.innerHTML;
    const sel = this.ed.saveSel();
    this.ed.setHtml(html, false);
    this.ed.restoreSel(sel);
    this.scheduleUi();
  }

  /** Applies a look to the whole app and saves it shortly after. */
  setLook(l: Look): void {
    this.look = l;
    applyCss(l);
    this.wallpaper.apply(l, l.wall.mode === 'image' ? loadImage() : null);
    this.scheduleUi();
    clearTimeout(this.lookTimer);
    this.lookTimer = window.setTimeout(() => saveLook(this.look), 250);
  }

  applyLookImage(): void {
    this.wallpaper.apply(this.look, this.look.wall.mode === 'image' ? loadImage() : null);
  }

  /** The Appearance panel opened or closed: the document area got narrower or wider. */
  onStudio(open: boolean): void {
    this.scheduleUi();
    
    if (!open) this.ed.focus();
  }

  /** Light/dark switch that keeps the accent and backdrop, and restores the look it left when flipped back. */
  setDark(dark: boolean): void {
    if (dark === isDark(this.look)) return;
    this.otherMode[dark ? 'light' : 'dark'] = clone(this.look);
    let next = this.otherMode[dark ? 'dark' : 'light'];
    if (!next) {
      const cur = this.look;
      if (cur.id === 'classic' || cur.id === 'dark') next = preset(dark ? 'dark' : 'classic');
      else {
        next = clone(cur);
        next.id = 'custom';
        next.name = 'Custom';
        next.c = palette(cur.c.accent, dark, 0.09);
        next.barGrad.to = cur.barGrad.on ? cur.barGrad.to : mix(next.c.bar, '#000000', 0.25);
        next.ribbonGrad.to = mix(next.c.ribbon, cur.c.accent, 0.12);
      }
    }
    this.setLook(next);
    this.studio?.refresh();
  }

  // ================================================================ context menu

  private bindContextMenu(): void {
    this.ed.root.addEventListener('contextmenu', (e) => {
      e.preventDefault();
      const ed = this.ed;
      // right-click outside the current selection moves the caret there
      const r = ed.range();
      const inSel = r && !r.collapsed && Array.from(r.getClientRects()).some((rc) => e.clientX >= rc.left && e.clientX <= rc.right && e.clientY >= rc.top && e.clientY <= rc.bottom);
      if (!inSel) {
        const pos = (document as any).caretRangeFromPoint?.(e.clientX, e.clientY) as Range | null;
        if (pos && ed.root.contains(pos.startContainer)) {
          const s = getSelection()!;
          s.removeAllRanges();
          s.addRange(pos);
        }
      }
      const st = ed.state();
      const img = (e.target as HTMLElement).tagName === 'IMG' ? (e.target as HTMLImageElement) : null;
      const items: MenuItem[] = [
        { label: 'Cut', icon: 'cut', shortcut: 'Ctrl+X', cmd: () => this.clip('cut') },
        { label: 'Copy', icon: 'copy', shortcut: 'Ctrl+C', cmd: () => this.clip('copy') },
        { label: 'Paste', icon: 'paste', shortcut: 'Ctrl+V', cmd: () => void this.pasteFromClipboard(false) },
        { label: 'Paste as plain text', icon: 'pasteText', shortcut: 'Ctrl+Shift+V', cmd: () => void this.pasteFromClipboard(true) },
        { sep: true },
      ];
      if (img) {
        const maxW = pageDims(ed.page).w - ed.page.ml - ed.page.mr;
        items.push({ label: 'Picture size', icon: 'image', submenu: [
          { label: 'Small (25% of line)', cmd: () => ed.setImageWidth(img, maxW * 0.25) },
          { label: 'Medium (50%)', cmd: () => ed.setImageWidth(img, maxW * 0.5) },
          { label: 'Large (75%)', cmd: () => ed.setImageWidth(img, maxW * 0.75) },
          { label: 'Full width', cmd: () => ed.setImageWidth(img, maxW) },
          { label: 'Original size', cmd: () => ed.setImageWidth(img, Math.min(maxW, img.naturalWidth || maxW)) },
        ] });
        items.push({ label: 'Delete picture', icon: 'trash', cmd: () => {
          ed.edit(() => img.remove());
          ed.hideImgBox();
        } });
        items.push({ sep: true });
      }
      if (st.inTable) {
        items.push({ label: 'Insert', icon: 'table', submenu: [
          { label: 'Row above', icon: 'rowAbove', cmd: () => ed.tableOp('rowAbove') },
          { label: 'Row below', icon: 'rowBelow', cmd: () => ed.tableOp('rowBelow') },
          { label: 'Column left', icon: 'colLeft', cmd: () => ed.tableOp('colLeft') },
          { label: 'Column right', icon: 'colRight', cmd: () => ed.tableOp('colRight') },
        ] });
        items.push({ label: 'Delete', icon: 'trash', submenu: [
          { label: 'Row', icon: 'delRow', cmd: () => ed.tableOp('delRow') },
          { label: 'Column', icon: 'delCol', cmd: () => ed.tableOp('delCol') },
          { label: 'Table', icon: 'delTable', cmd: () => ed.tableOp('delTable') },
        ] });
        items.push({ label: 'Header row', icon: 'table', cmd: () => ed.tableOp('headerRow') });
        items.push({ sep: true });
      }
      const link = ed.linkAt();
      items.push({ label: link ? 'Edit link…' : 'Link…', icon: 'link', shortcut: 'Ctrl+K', cmd: () => this.linkDialog() });
      if (link) {
        items.push({ label: 'Open link', cmd: () => window.open(link.href, '_blank', 'noopener') });
        items.push({ label: 'Remove link', cmd: () => ed.removeLink() });
      }
      items.push({ label: 'Paragraph style', icon: 'styles', submenu: STYLES.map((s) => ({ label: s.label, checked: st.block === s.key, cmd: () => ed.setBlock(s.key) })) });
      items.push({ label: 'Clear formatting', icon: 'clearfmt', shortcut: 'Ctrl+Space', cmd: () => ed.clearFormatting() });
      showMenu(e.clientX, e.clientY, items);
    });
  }

  // ================================================================ files

  private async confirmDiscard(): Promise<boolean> {
    if (!this.doc.dirty) return true;
    const r = await messageBox('Pagely', `Do you want to save the changes to “${this.doc.name}”?`, ['Save', "Don't Save", 'Cancel']);
    if (r === 'Save') return this.save();
    return r === "Don't Save";
  }

  async newDoc(): Promise<void> {
    if (!(await this.confirmDiscard())) return;
    this.closeBackstage();
    this.untitledCount++;
    this.loadContent('', defaultPage(), { name: 'Document' + this.untitledCount, path: null, format: 'pagely', dirty: false });
  }

  private loadContent(html: string, page: PageSetup, doc: DocState): void {
    this.ed.setPage(page);
    this.ed.setHtml(html);
    this.ed.clearHistory();
    this.doc = doc;
    this.updateTitle();
    this.renderOutline();
    this.closeFind();
    this.el.canvas.scrollTop = 0;
    this.ed.caretIn(this.ed.root.firstElementChild ?? this.ed.root, true);
    this.scheduleUi();
    void fs.dataDelete('recovery.json');
  }

  async open(): Promise<void> {
    if (!(await this.confirmDiscard())) return;
    const pick = await fs.pickOpen();
    if (!pick) return;
    this.closeBackstage();
    if ('path' in pick) await this.openPath(pick.path, true);
    else {
      const bytes = new Uint8Array(await pick.file.arrayBuffer());
      await this.openBytes(pick.file.name, null, bytes);
    }
  }

  async openPath(path: string, skipConfirm: boolean): Promise<void> {
    if (!skipConfirm && !(await this.confirmDiscard())) return;
    try {
      const bytes = await fs.readBytes(path);
      await this.openBytes(fs.baseName(path), path, bytes);
      fs.pushRecent(path);
    } catch (e) {
      fs.removeRecent(path);
      await messageBox('Pagely', `Could not open “${fs.baseName(path)}”.\n\n${(e as Error)?.message ?? e}`);
    }
  }

  private async openBytes(name: string, path: string | null, bytes: Uint8Array): Promise<void> {
    const extn = fs.ext(name);
    let html = '';
    let page = defaultPage();
    let format: Format = 'pagely';
    const text = () => new TextDecoder().decode(bytes).replace(/^\ufeff/, '');
    let fromTemplate = false;
    let lost: string[] = [];
    if (extn === 'docx' || extn === 'dotx' || extn === 'docm' || extn === 'dotm') {
      const r = readDocx(bytes);
      html = r.html;
      page = r.page;
      lost = r.lost;
      format = 'docx';
      // templates and macro files open as a new document, so saving never overwrites them as plain .docx
      fromTemplate = extn !== 'docx';
    } else if (extn === 'xml') {
      const r = readFlatOpc(text());
      html = r.html;
      page = r.page;
      lost = r.lost;
      format = 'docx';
      fromTemplate = true;
    } else if (extn === 'pagely') {
      const r = parsePagely(text());
      html = r.html;
      page = r.page;
    } else if (extn === 'md') {
      html = markdownToHtml(text());
      format = 'md';
    } else if (extn === 'html' || extn === 'htm') {
      html = text();
      format = 'html';
    } else if (extn === 'txt' || !extn) {
      html = textToHtml(text());
      format = 'txt';
    } else throw new Error('Pagely cannot open this type of file.');
    const base = name.replace(/\.[^.]+$/, '');
    this.loadContent(html, page, { name: base, path: fromTemplate ? null : path, format, dirty: false, lost: fromTemplate ? [] : lost });
    if (extn === 'docm' || extn === 'dotm') toast('Opened as a new document. Pagely does not run or keep macros.');
    else if (lost.length) toast('This document has content Pagely cannot keep. The original stays as it is until you save over it.');
    else if (fromTemplate) toast(`Opened as a new document. Save it as .docx or .pagely.`);
    if (format === 'txt' || format === 'md' || format === 'html') toast(`Opened as ${format.toUpperCase()}. Some formatting may not be kept when saving in this format.`);
  }

  private encode(format: ExportFormat): Uint8Array {
    const root = this.cleanRoot();
    switch (format) {
      case 'docx': return writeDocx(root, this.ed.page);
      case 'dotx': return writeDocx(root, this.ed.page, 'dotx');
      case 'xml': return writeFlatOpc(root, this.ed.page);
      case 'odt': return writeOdt(root, this.ed.page, this.doc.name);
      case 'rtf': return writeRtf(root, this.ed.page);
      case 'mht': return toMht(root, this.ed.page, this.doc.name);
      case 'txt': return new TextEncoder().encode(toPlainText(root).replace(/\n/g, '\r\n'));
      case 'md': return new TextEncoder().encode(toMarkdown(root));
      case 'html': return new TextEncoder().encode(toHtmlDocument(root, this.ed.page, this.doc.name));
      default: return new TextEncoder().encode(serializePagely({ html: root.innerHTML, page: this.ed.page }));
    }
  }

  /** A detached copy of the document without editor-only artifacts (zero-width spaces, empty spans). */
  private cleanRoot(): HTMLElement {
    const c = this.ed.root.cloneNode(true) as HTMLElement;
    const walker = document.createTreeWalker(c, NodeFilter.SHOW_TEXT);
    const empties: Text[] = [];
    for (let n = walker.nextNode() as Text | null; n; n = walker.nextNode() as Text | null) {
      if (n.data.includes('\u200b')) n.data = n.data.replace(/\u200b/g, '');
      if (!n.data) empties.push(n);
    }
    empties.forEach((t) => t.remove());
    for (const s of Array.from(c.querySelectorAll('strike'))) {
      // the browser's Strikethrough command still makes this old tag
      const n = document.createElement('s');
      if (s.getAttribute('style')) n.setAttribute('style', s.getAttribute('style')!);
      n.append(...Array.from(s.childNodes));
      s.replaceWith(n);
    }
    for (const s of Array.from(c.querySelectorAll('span, b, strong, i, em, u, s, sub, sup, a, code, font')).reverse()) if (!s.childNodes.length) s.remove();
    for (const b of Array.from(c.querySelectorAll(':is(p, h1, h2, h3, h4, blockquote, pre, li, td, th):empty'))) b.append(document.createElement('br')); // blank lines stay
    return c;
  }

  async save(): Promise<boolean> {
    if (!fs.canSaveInPlace(this.doc.path)) return this.saveAs();
    const ok = await this.confirmLoss();
    if (ok === 'copy') return this.saveAs('docx', `${this.doc.name} (copy)`);
    return ok === 'save' && this.writeTo(this.doc.path!, this.doc.format);
  }

  /** Before writing over a Word file with content Pagely cannot keep: says what goes and offers a copy. */
  private confirmLoss(): Promise<'save' | 'copy' | 'cancel'> {
    const lost = this.doc.lost ?? [];
    if (!lost.length) return Promise.resolve('save');
    return new Promise((resolve) => {
      let result: 'save' | 'copy' | 'cancel' = 'cancel';
      const pick = (r: typeof result) => () => {
        result = r;
      };
      openDialog({
        title: 'Some content will be lost',
        content: h('div', { class: 'msg' },
          h('div', { class: 'msg-text' }, `Saving over “${this.doc.name}” removes these from the file, because Pagely cannot keep them:`),
          h('ul', { class: 'loss-list' }, ...lost.map((l) => h('li', {}, l))),
          h('div', { class: 'msg-text' }, 'Save a copy to keep the original as it is.')),
        width: 440,
        buttons: [
          { label: 'Save a Copy', primary: true, onClick: pick('copy') },
          { label: 'Overwrite', onClick: pick('save') },
          { label: 'Cancel', onClick: pick('cancel') },
        ],
        onClose: () => resolve(result),
      });
    });
  }

  async saveAs(format?: Format, name = this.doc.name): Promise<boolean> {
    const fmt: Format = format ?? (this.doc.format === 'pagely' || this.doc.format === 'docx' ? this.doc.format : 'docx');
    const filters: Record<Format, fs.FileFilter> = {
      docx: { name: 'Word Document', extensions: ['docx'] },
      pagely: { name: 'Pagely Document', extensions: ['pagely'] },
      txt: { name: 'Plain Text', extensions: ['txt'] },
      md: { name: 'Markdown', extensions: ['md'] },
      html: { name: 'Web Page', extensions: ['html'] },
    };
    const order: Format[] = [fmt, ...(['docx', 'pagely', 'txt', 'md', 'html'] as Format[]).filter((f) => f !== fmt)];
    const path = await fs.pickSave(`${name}.${fmt}`, format ? [filters[fmt]] : order.map((f) => filters[f]));
    if (!path) return false;
    let real = path;
    let chosen = (fs.ext(path) as Format) || fmt;
    if (!(chosen in filters)) {
      chosen = fmt;
      real = path + '.' + fmt;
    }
    this.closeBackstage();
    if (this.doc.lost?.length && (await fs.isSameFile(real, this.doc.path))) {
      // the original was picked again
      const c = await this.confirmLoss();
      if (c === 'copy') return this.saveAs('docx', `${this.doc.name} (copy)`);
      if (c === 'cancel') return false;
    }
    const ok = await this.writeTo(real, chosen);
    if (ok && fs.canSaveInPlace(real)) {
      this.doc.path = real;
      this.doc.format = chosen;
      this.doc.lost = []; // this file was written by Pagely
      this.doc.name = fs.baseName(real).replace(/\.[^.]+$/, '');
      fs.pushRecent(real);
      this.updateTitle();
    }
    return ok;
  }

  private async writeTo(path: string, format: Format): Promise<boolean> {
    try {
      await fs.writeBytes(path, this.encode(format));
      this.doc.dirty = false;
      this.dirtySinceAutosave = false;
      if (path === this.doc.path) this.doc.lost = []; // gone from the file now, so no more warnings
      void fs.dataDelete('recovery.json');
      this.updateTitle();
      this.updateStatus();
      if (format === 'txt' || format === 'md') toast(`Saved as ${format.toUpperCase()}: formatting such as fonts, colors and pictures is not kept in this format.`);
      return true;
    } catch (e) {
      await messageBox('Pagely', `Could not save “${fs.baseName(path)}”.\n\n${(e as Error)?.message ?? e}`);
      return false;
    }
  }

  private async exportAs(format: ExportFormat, label: string): Promise<void> {
    const path = await fs.pickSave(`${this.doc.name}.${format}`, [{ name: label, extensions: [format] }]);
    if (!path) return;
    this.closeBackstage();
    try {
      await fs.writeBytes(path, this.encode(format));
      toast(`Exported ${fs.baseName(path)}`);
    } catch (e) {
      await messageBox('Pagely', `Could not export.\n\n${(e as Error)?.message ?? e}`);
    }
  }

  // ================================================================ print

  print(): void {
    this.closeBackstage();
    const area = document.getElementById('print-area')!;
    const p = this.ed.page;
    const { w, h: hh } = pageDims(p);
    area.innerHTML = this.cleanRoot().innerHTML;
    const hf = headerFooterText(p);
    const cssStr = (s: string) => {
      const parts = s.split(/(\{page\}|\{pages\})/).filter(Boolean);
      return parts.map((x) => (x === '{page}' ? 'counter(page)' : x === '{pages}' ? 'counter(pages)' : JSON.stringify(x))).join(' ') || '""';
    };
    const pos = (a: string, top: boolean) => (top ? (a === 'right' ? 'top-right' : a === 'left' ? 'top-left' : 'top-center') : a === 'right' ? 'bottom-right' : a === 'left' ? 'bottom-left' : 'bottom-center');
    let margins = '';
    if (hf.header) margins += `@${pos(hf.headerAlign, true)}{content:${cssStr(hf.header)};font:9pt Calibri,Arial,sans-serif;color:#555}`;
    if (hf.footer) margins += `@${pos(hf.footerAlign, false)}{content:${cssStr(hf.footer)};font:9pt Calibri,Arial,sans-serif;color:#555}`;
    // claim the other margin boxes so the browser does not add its own date, title and URL there
    for (const box of ['top-left', 'top-center', 'top-right', 'bottom-left', 'bottom-center', 'bottom-right']) if (!margins.includes('@' + box + '{')) margins += `@${box}{content:""}`;
    let style = document.getElementById('print-style') as HTMLStyleElement | null;
    if (!style) {
      style = document.createElement('style');
      style.id = 'print-style';
      document.head.append(style);
    }
    style.textContent = `@page{size:${w / 96}in ${hh / 96}in;margin:${p.mt / 96}in ${p.mr / 96}in ${p.mb / 96}in ${p.ml / 96}in;${margins}}`;
    const oldTitle = document.title;
    document.title = this.doc.name; // used as the PDF file name
    window.addEventListener('afterprint', () => {
      area.innerHTML = '';
      document.title = oldTitle;
    }, { once: true });
    window.print();
  }

  private async pickImage(): Promise<void> {
    const inp = h('input', { type: 'file', accept: 'image/png,image/jpeg,image/gif,image/webp,image/bmp', multiple: true });
    inp.addEventListener('change', () => {
      const files = Array.from(inp.files ?? []);
      if (files.some((f) => f.size > 20 * 1024 * 1024)) toast('Pictures over 20 MB are skipped.');
      this.ed.focus();
      void this.ed.insertImageFiles(files);
    });
    inp.click();
  }

  // ================================================================ backstage

  private openBackstage(section = 'info'): void {
    const bs = this.el.backstage;
    bs.hidden = false;
    clear(bs);
    const nav = h('nav', { class: 'bs-nav' });
    const main = h('div', { class: 'bs-main' });
    const back = h('button', { type: 'button', class: 'bs-back', title: 'Back to document' }, h('span', { html: icon('left', 18) }), 'Back');
    back.addEventListener('click', () => this.closeBackstage());
    nav.append(back);
    const sections: [string, string, string, () => void][] = [
      ['info', 'Home', 'home', () => this.bsHome(main)],
      ['new', 'New', 'newDoc', () => void this.newDoc()],
      ['open', 'Open', 'open', () => this.bsOpen(main)],
      ['save', 'Save', 'save', () => void this.save()],
      ['saveas', 'Save As', 'saveAs', () => void this.saveAs()],
      ['export', 'Export', 'exportDoc', () => this.bsExport(main)],
      ['print', 'Print', 'print', () => this.print()],
      ['options', 'Options', 'window', () => this.bsOptions(main)],
    ];
    const buttons: HTMLElement[] = [];
    for (const [id, label, ic, f] of sections) {
      const b = h('button', { type: 'button', class: 'bs-item' }, h('span', { html: icon(ic, 18) }), label);
      b.addEventListener('click', () => {
        if (['info', 'open', 'export', 'options'].includes(id)) buttons.forEach((x) => x.classList.toggle('on', x === b));
        f();
      });
      if (id === section) b.classList.add('on');
      buttons.push(b);
      nav.append(b);
    }
    bs.append(nav, main);
    if (section === 'open') this.bsOpen(main);
    else if (section === 'export') this.bsExport(main);
    else if (section === 'options') this.bsOptions(main);
    else this.bsHome(main);
  }

  private closeBackstage(): void {
    if (this.el.backstage.hidden) return;
    this.el.backstage.hidden = true;
    this.ed.focus();
  }

  private recentList(): HTMLElement {
    const list = h('div', { class: 'bs-recent' });
    const recent = fs.loadRecent();
    if (!recent.length) list.append(h('div', { class: 'muted' }, 'Documents you open or save appear here.'));
    for (const r of recent) {
      const b = h('button', { type: 'button', class: 'bs-file', title: r.path }, h('span', { class: 'bs-fic', html: icon('newDoc', 22) }), h('span', { class: 'bs-fname' }, h('b', {}, r.name), h('small', {}, r.path)));
      b.addEventListener('click', () => {
        void (async () => {
          if (!(await this.confirmDiscard())) return;
          this.closeBackstage();
          await this.openPath(r.path, true);
        })();
      });
      list.append(b);
    }
    return list;
  }

  private bsHome(main: HTMLElement): void {
    clear(main);
    const blank = h('button', { type: 'button', class: 'bs-tpl' }, h('span', { class: 'tpl-page' }), h('span', {}, 'Blank document'));
    blank.addEventListener('click', () => void this.newDoc());
    const tpls: [string, string][] = [
      ['Letter', '<p class="title">Your Name</p><p>Street Address · City · email@example.com</p><p><br></p><p>' + new Date().toLocaleDateString(undefined, { dateStyle: 'long' }) + '</p><p><br></p><p>Dear Recipient,</p><p>Write your letter here.</p><p><br></p><p>Sincerely,</p><p>Your Name</p>'],
      ['Report', '<p class="title">Report Title</p><p class="subtitle">Subtitle or date</p><h1>Summary</h1><p>Short overview of the report.</p><h1>Details</h1><h2>First topic</h2><p>Text.</p><h2>Second topic</h2><p>Text.</p><h1>Conclusion</h1><p>Text.</p>'],
      ['Meeting notes', '<h1>Meeting notes</h1><p><b>Date:</b> ' + new Date().toLocaleDateString() + '</p><p><b>Attendees:</b> </p><h2>Agenda</h2><ul><li>Topic</li></ul><h2>Notes</h2><ul><li><br></li></ul><h2>Action items</h2><p>☐ Task — owner</p>'],
    ];
    const row = h('div', { class: 'bs-tpls' }, blank);
    for (const [name, html] of tpls) {
      const b = h('button', { type: 'button', class: 'bs-tpl' }, h('span', { class: 'tpl-page t-' + name.split(' ')[0].toLowerCase() }), h('span', {}, name));
      b.addEventListener('click', () => {
        void (async () => {
          if (!(await this.confirmDiscard())) return;
          this.closeBackstage();
          this.untitledCount++;
          this.loadContent(html, defaultPage(), { name: `${name} ${this.untitledCount}`, path: null, format: 'pagely', dirty: true });
        })();
      });
      row.append(b);
    }
    main.append(h('h2', {}, 'New'), row, h('h2', {}, 'Recent'), this.recentList());
  }

  private bsOpen(main: HTMLElement): void {
    clear(main);
    const browse = h('button', { type: 'button', class: 'btn primary' }, 'Browse…');
    browse.addEventListener('click', () => void this.open());
    main.append(h('h2', {}, 'Open'), h('p', { class: 'muted' }, 'Opens Word documents (.docx), Pagely documents, text, Markdown and HTML files.'), browse, h('h2', {}, 'Recent'), this.recentList());
  }

  private bsExport(main: HTMLElement): void {
    clear(main);
    const item = (ic: string, title: string, desc: string, f: () => void) => {
      const b = h('button', { type: 'button', class: 'bs-exp' }, h('span', { html: icon(ic, 28) }), h('span', {}, h('b', {}, title), h('small', {}, desc)));
      b.addEventListener('click', f);
      return b;
    };
    main.append(
      h('h2', {}, 'Export'),
      item('pdf', 'PDF', 'Opens the print dialog: choose “Save as PDF” (Microsoft Print to PDF).', () => this.print()),
      item('newDoc', 'Word Document (.docx)', 'Opens in Microsoft Word, Google Docs and LibreOffice.', () => void this.exportAs('docx', 'Word Document')),
      item('newDoc', 'Word Template (.dotx)', 'Word opens a new document based on it each time.', () => void this.exportAs('dotx', 'Word Template')),
      item('newDoc', 'OpenDocument Text (.odt)', 'The LibreOffice and OpenOffice format; Word and Google Docs open it too.', () => void this.exportAs('odt', 'OpenDocument Text')),
      item('newDoc', 'Rich Text Format (.rtf)', 'Opens almost everywhere, including WordPad and TextEdit. Lists become plain text markers.', () => void this.exportAs('rtf', 'Rich Text Format')),
      item('code', 'Word XML Document (.xml)', 'The Word document as one XML file, for tools and scripts.', () => void this.exportAs('xml', 'Word XML Document')),
      item('exportDoc', 'Web Page (.html)', 'A single file with the text, pictures and styles.', () => void this.exportAs('html', 'Web Page')),
      item('exportDoc', 'Single File Web Page (.mht)', 'A web archive with the pictures as separate parts. Opens in Word, Edge and Chrome.', () => void this.exportAs('mht', 'Single File Web Page')),
      item('code', 'Markdown (.md)', 'Headings, lists, links, bold and italic as plain text markup.', () => void this.exportAs('md', 'Markdown')),
      item('wordCount', 'Plain Text (.txt)', 'Text only, without formatting.', () => void this.exportAs('txt', 'Plain Text')),
    );
  }

  private bsCard(ic: string, title: string, desc: string, f: () => void): HTMLElement {
    const b = h('button', { type: 'button', class: 'bs-card' }, h('span', { html: icon(ic, 26) }), h('span', {}, h('b', {}, title), h('small', {}, desc)));
    b.addEventListener('click', f);
    return b;
  }

  private bsOptions(main: HTMLElement): void {
    clear(main);
    const dark = isDark(this.look);
    main.append(
      h('h2', {}, 'Options'),
      this.bsCard('palette', 'Appearance', 'Themes, colors, gradients, textures and animated backgrounds.', () => {
        this.closeBackstage();
        this.studio.show();
      }),
      this.bsCard(dark ? 'sun' : 'moon', dark ? 'Switch to the light theme' : 'Switch to the dark theme', 'Change the color scheme of Pagely.', () => {
        this.setDark(!dark);
        this.bsOptions(main);
      }),
      this.bsCard('quote', `Smart quotes: ${this.ed.smartQuotes ? 'on' : 'off'}`, 'Replace straight quotes with curly quotes as you type.', () => {
        this.setAutoCorrect('quotes', !this.ed.smartQuotes);
        this.bsOptions(main);
      }),
      this.bsCard('link', `AutoFormat as you type: ${this.ed.autoFormat ? 'on' : 'off'}`, 'Web addresses become links; "- ", "1. ", "# " and "> " start lists, headings and quotes; "--" becomes a dash.', () => {
        this.setAutoCorrect('format', !this.ed.autoFormat);
        this.bsOptions(main);
      }),
      this.bsCard('keyboard', 'Keyboard shortcuts', 'Every shortcut Pagely understands.', () => this.shortcutsDialog()),
      this.bsCard('info', 'About Pagely', 'Version and license information.', () => this.aboutDialog()),
    );
  }

  painter: ReturnType<Editor['copyFormat']> | null = null;

  /** Format Painter: the next text selection made with the mouse gets this formatting. */
  private formatPainter(): void {
    if (this.painter) return this.stopPainter();
    this.painter = this.ed.copyFormat();
    this.ed.root.classList.add('painting');
    const up = () => {
      setTimeout(() => {
        const r = this.ed.range();
        if (!this.painter) return;
        if (r && !r.collapsed) this.ed.pasteFormat(this.painter);
        this.stopPainter();
      });
    };
    this.ed.root.addEventListener('mouseup', up, { once: true });
    this.painterUp = up;
    this.scheduleUi();
  }
  private painterUp: (() => void) | null = null;
  private stopPainter(): void {
    this.painter = null;
    this.ed.root.classList.remove('painting');
    if (this.painterUp) this.ed.root.removeEventListener('mouseup', this.painterUp);
    this.painterUp = null;
    this.scheduleUi();
  }

  private insertToc(): void {
    this.ed.layout();
    const heads = this.ed.headingPages();
    if (!heads.length) return toast('Add some headings first (Home > Styles > Heading 1, 2 or 3).');
    const esc = (t: string) => t.replace(/&/g, '&amp;').replace(/</g, '&lt;');
    const rows = heads.map((x) => `<p style="margin-left:${(x.level - 1) * 24}px">${x.level === 1 ? '<b>' + esc(x.text) + '</b>' : esc(x.text)} · ${x.page}</p>`).join('');
    this.ed.insertHtml(`<h2>Contents</h2>${rows}<p><br></p>`);
  }

  private aboutDialog(): void {
    const content = h('div', { class: 'about' },
      h('div', { class: 'about-head' }, h('span', { html: appMark(40) }), h('div', {}, h('b', {}, 'Pagely'), h('small', {}, 'Version ' + APP_VERSION))),
      h('p', {}, 'A fast, lightweight word processor. Opens and saves Word documents (.docx), and works with Google Docs.'),
      h('p', { class: 'muted' }, 'Free software under the MIT License. Made by Zecay.'),
    );
    openDialog({ title: 'About Pagely', content, width: 380, buttons: [{ label: 'Close', primary: true }] });
  }

  // ================================================================ window, title, recovery

  private async initWindow(): Promise<void> {
    document.getElementById('app-mark')!.innerHTML = appMark(18);
    const qat = document.getElementById('qat')!;
    const q = (ic: string, title: string, f: () => void) => {
      const b = h('button', { type: 'button', class: 'qat-btn', title, html: icon(ic, 14) });
      b.addEventListener('mousedown', (e) => e.preventDefault());
      b.addEventListener('click', f);
      qat.append(b);
    };
    if (!fs.isTauri) q('newDoc', 'New document (Ctrl+N is reserved by the browser)', () => void this.newDoc());
    q('save', 'Save (Ctrl+S)', () => void this.save());
    q('undo', 'Undo (Ctrl+Z)', () => this.ed.undo());
    q('redo', 'Redo (Ctrl+Y)', () => this.ed.redo());
    if (localStorage.getItem('pagely.spell') === '0') this.ed.root.spellcheck = false;
    if (localStorage.getItem('pagely.marks') === '1') this.ed.setShowMarks(true);
    if (localStorage.getItem('pagely.smartQuotes') === '0') this.ed.smartQuotes = false;
    if (localStorage.getItem('pagely.autoFormat') === '0') this.ed.autoFormat = false;
    const min = document.getElementById('win-min')!;
    const max = document.getElementById('win-max')!;
    const close = document.getElementById('win-close')!;
    min.innerHTML = icon('minimize', 14);
    max.innerHTML = icon('maximize', 12);
    close.innerHTML = icon('close', 14);
    window.addEventListener('resize', () => {
      if (this.ed.autoFit) this.ed.fitWidth(true);
      this.ed.scheduleLayout();
    });
    // phones and narrow windows: start with the whole page width visible instead of scrolling sideways
    if (this.ed.scroller.clientWidth < pageDims(this.ed.page).w * this.ed.zoom) this.ed.fitWidth(true);
    if (!fs.isTauri) {
      (document.querySelector('.tb-ctrl') as HTMLElement).style.display = 'none';
      window.addEventListener('beforeunload', (e) => {
        if (this.doc.dirty) {
          e.preventDefault();
          e.returnValue = ''; // some browsers only warn when this is set
        }
      });
      await this.checkRecovery();
      return;
    }
    const { getCurrentWindow } = await import('@tauri-apps/api/window');
    const win = getCurrentWindow();
    min.addEventListener('click', () => void win.minimize());
    max.addEventListener('click', () => void win.toggleMaximize());
    close.addEventListener('click', () => void win.close());
    const updateMax = async () => {
      const m = await win.isMaximized();
      max.innerHTML = icon(m ? 'restore' : 'maximize', 12);
      max.title = m ? 'Restore Down' : 'Maximize';
    };
    void updateMax();
    void win.onResized(() => void updateMax());
    await win.onCloseRequested(async (ev) => {
      ev.preventDefault();
      if (await this.confirmDiscard()) {
        clearInterval(this.autosaveTimer);
        await fs.dataDelete('recovery.json');
        await win.destroy();
      }
    });
    const p = await fs.cliFile();
    const recovered = await this.checkRecovery();
    if (p && (!recovered || (await this.confirmDiscard()))) await this.openPath(p, true);
  }

  updateTitle(): void {
    const t = `${this.doc.name}${this.doc.dirty ? ' •' : ''} - Pagely`;
    this.el.title.textContent = t;
    document.title = t;
    if (fs.isTauri) void import('@tauri-apps/api/window').then(({ getCurrentWindow }) => getCurrentWindow().setTitle(t));
  }

  private async autosave(): Promise<void> {
    if (!this.dirtySinceAutosave || !this.doc.dirty) return;
    this.dirtySinceAutosave = false;
    const data = JSON.stringify({ doc: this.doc, file: serializePagely({ html: this.ed.getHtml(), page: this.ed.page }), time: Date.now() });
    if (data.length > 200_000_000) return;
    try {
      await fs.dataWrite('recovery.json', data);
    } catch {
      /* best effort */
    }
  }

  private async checkRecovery(): Promise<boolean> {
    const raw = await fs.dataRead('recovery.json');
    if (!raw) return false;
    try {
      const v = JSON.parse(raw);
      const f = parsePagely(v.file);
      const when = new Date(Number(v.time) || Date.now()).toLocaleString();
      const name = typeof v.doc?.name === 'string' ? v.doc.name : 'Document';
      const r = await messageBox('Document Recovery', `Pagely closed before “${name}” was saved (last change ${when}). Do you want to recover it?`, ['Recover', 'Discard']);
      if (r === 'Recover') {
        const fmt = (['pagely', 'docx', 'txt', 'md', 'html'] as Format[]).find((x) => x === v.doc?.format) ?? 'pagely';
        this.loadContent(f.html, f.page, { name, path: typeof v.doc?.path === 'string' ? v.doc.path : null, format: fmt, dirty: true, lost: Array.isArray(v.doc?.lost) ? v.doc.lost.filter((x: unknown) => typeof x === 'string') : [] });
        this.dirtySinceAutosave = true;
        return true;
      }
      await fs.dataDelete('recovery.json');
    } catch {
      await fs.dataWrite('recovery.bad.json', raw).catch(() => {});
      await fs.dataDelete('recovery.json');
    }
    return false;
  }
}

void DEFAULT_FONT;
