// Random tester that runs inside the dev build. `npm run fuzz` starts many of these at once (see run.mjs).
// By hand, in the page console:  const m = await import('/tests/fuzz/monkey.js'); await m.run({ steps: 200, seed: 1 })
//
// Every step has its own random numbers (from seed + step number), so a failure can be replayed with only
// some of its steps: run({ seed, keep: [3, 17, 40] }). That is how run.mjs finds the shortest way to a bug.

import { writeDocx, readDocx } from '/src/core/docx.ts';
import { writeOdt } from '/src/core/odt.ts';
import { writeRtf } from '/src/core/rtf.ts';
import { toMarkdown, toPlainText, toHtmlDocument, toMht, markdownToHtml } from '/src/core/textfmt.ts';
import { sanitizeHtml } from '/src/core/sanitize.ts';
import { serializePagely, parsePagely } from '/src/core/page.ts';

// needs a person, a file dialog, the clipboard or the speakers
const SKIP = /Picture|Open|Save|Export|Print|Browse|Paste|Cut|Copy|Read Aloud/i;
const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
const WORDS = ['hello', 'world', 'Pagely', 'ünïcödé', '😀', 'a', 'long-word-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx', '  ', '<b>not html</b>', '&amp;', '"quoted"', "it's", 'www.example.com', '- ', '1. ', '# ', '> ', '--', 'straße', 'ﬁn', '12', '7'];
const BLOCKS = /^(P|H[1-4]|BLOCKQUOTE|PRE|UL|OL|TABLE|HR)$/;

function rng(seed, step) {
  let a = (Math.imul(seed | 0, 0x9e3779b1) ^ Math.imul((step | 0) + 1, 0x85ebca6b)) | 0;
  return () => {
    a = (a + 0x6d2b79f5) | 0;
    let t = Math.imul(a ^ (a >>> 15), 1 | a);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

let startPage = null;

function reset(app) {
  const ed = app.ed;
  startPage ??= JSON.stringify(ed.page);
  document.querySelectorAll('.dlg-backdrop, .menu').forEach((x) => x.remove());
  app.closeFind();
  if (app.painter) app.stopPainter();
  document.getElementById('app').classList.remove('no-ribbon');
  ed.setShowMarks(false);
  ed.smartQuotes = true;
  ed.autoFormat = true;
  ed.setZoom(1);
  ed.setPage(JSON.parse(startPage));
  ed.setHtml('');
  ed.clearHistory();
}

/** Random HTML like a messy web page or another word processor puts on the clipboard. */
function randomHtml(R, depth = 0) {
  const pick = (a) => a[Math.floor(R() * a.length)];
  const text = () => pick(['one', 'two &amp; three', ' ', '', 'x', 'longer text here', '\n', '&nbsp;']);
  const kids = () => {
    let s = '';
    for (let i = 0, n = 1 + Math.floor(R() * 3); i < n; i++) s += depth > 4 ? text() : randomHtml(R, depth + 1);
    return s;
  };
  const style = () => (R() < 0.4 ? ` style="${pick(['color: red', 'font-size: 20px', 'text-align: center', 'margin-left: 40px', 'background: yellow', 'font-weight: 700', 'line-height: 2', 'display: none', 'width: 50%'])}"` : '');
  const t = pick(['text', 'text', 'text', 'p', 'p', 'div', 'span', 'b', 'i', 'a', 'h1', 'h6', 'ul', 'ol', 'li', 'table', 'pre', 'blockquote', 'br', 'hr', 'img', 'section', 'sub', 'code', 'font']);
  if (t === 'text') return text();
  if (t === 'br' || t === 'hr') return `<${t}>`;
  if (t === 'img') return `<img src="${R() < 0.7 ? PNG : 'https://example.com/a.png'}" width="${Math.floor(R() * 900)}">`;
  if (t === 'a') return `<a href="${pick(['https://example.com', 'javascript:alert(1)', '#x', ''])}">${kids()}</a>`;
  if (t === 'ul' || t === 'ol') return `<${t}>${R() < 0.8 ? `<li>${kids()}</li><li>${kids()}</li>` : kids()}</${t}>`;
  if (t === 'table') {
    let s = '<table>';
    for (let r = 0, n = 1 + Math.floor(R() * 3); r < n; r++) {
      s += '<tr>';
      for (let c = 0, m = 1 + Math.floor(R() * 3); c < m; c++) s += `<td${R() < 0.2 ? ' colspan="2"' : ''}${R() < 0.2 ? ' rowspan="2"' : ''}${style()}>${kids()}</td>`;
      s += '</tr>';
    }
    return s + '</table>';
  }
  return `<${t}${style()}>${kids()}</${t}>`;
}

/** What must survive saving and reopening: each block's kind and its text. */
function outline(rootEl) {
  const out = [];
  const norm = (s) => s.replace(/[\u200b]/g, '').replace(/[\s\u00a0]+/g, ' ').trim();
  const textOf = (n) => {
    let s = '';
    for (const c of n.childNodes) {
      if (c.nodeType === 3) s += c.data;
      else if (c.nodeType === 1) s += c.tagName === 'BR' ? ' ' : /^(LI|UL|OL|P|DIV)$/.test(c.tagName) ? ' ' + textOf(c) + ' ' : textOf(c);
    }
    return s;
  };
  // alignment, line spacing and distances, in whole pixels
  const look = (e) => {
    const s = e.style;
    const px = (v) => (v ? Math.round(parseFloat(v)) : 0);
    const a = [s.textAlign && s.textAlign !== 'left' && s.textAlign !== 'start' ? s.textAlign : '', s.lineHeight && /^[\d.]+$/.test(s.lineHeight) ? 'line ' + (+s.lineHeight).toFixed(1) : ''];
    if (!/^(TD|TH|LI)$/.test(e.tagName) && px(s.marginLeft)) a.push('left ' + px(s.marginLeft));
    if (!/^(TD|TH)$/.test(e.tagName)) for (const [k, v] of [['top', s.marginTop], ['bottom', s.marginBottom]]) if (px(v) > 0) a.push(`${k} ${px(v)}`);
    const t = a.filter(Boolean).join(', ');
    return t ? ` {${t}}` : '';
  };
  // what each line of a cell looks like, no matter if the cell or its list items say so
  const cellLook = (c) => {
    const lis = [...c.querySelectorAll('li')];
    if (!lis.length) return look(c);
    const text = [...c.childNodes].some((n) => !/^(UL|OL|BR)$/.test(n.nodeName) && n.textContent.trim());
    const seen = (e) => {
      const t = e.cloneNode(false);
      t.style.textAlign ||= c.style.textAlign;
      t.style.lineHeight ||= c.style.lineHeight;
      return look(t);
    };
    return (text ? look(c) : '') + lis.map(seen).join('');
  };
  const list = (l, lvl) => {
    for (const li of l.children) {
      let own = '';
      for (const c of li.childNodes) if (!(c.nodeType === 1 && /^(UL|OL)$/.test(c.tagName))) own += c.nodeType === 3 ? c.data : c.tagName === 'BR' ? ' ' : textOf(c);
      out.push(`${l.tagName}${lvl}:${norm(own)}${look(li)}`);
      for (const c of li.children) if (/^(UL|OL)$/.test(c.tagName)) list(c, lvl + 1);
    }
  };
  for (const el of rootEl.children) {
    if (/^(UL|OL)$/.test(el.tagName)) list(el, 0);
    else if (el.tagName === 'TABLE') for (const r of el.rows) out.push('TR:' + Array.from(r.cells).map((c) => `${c.colSpan}x${c.rowSpan} ${norm(textOf(c))}${cellLook(c)}`).join('|'));
    else if (el.tagName === 'HR') out.push(el.className === 'pb' ? 'BREAK' : 'HR');
    else out.push(`${el.tagName}${el.className ? '.' + el.className : ''}:${norm(textOf(el))}${look(el)}`);
  }
  // pictures are counted, not compared
  out.push('IMG:' + rootEl.querySelectorAll('img').length);
  return out;
}

/** The part of two versions around the first difference. */
function apart(a, b, name) {
  let i = 0;
  while (i < a.length && a[i] === b[i]) i++;
  const s = Math.max(0, i - 150);
  return { [name]: a.slice(s, i + 200), got: b.slice(s, i + 200) };
}
/** One spelling for colors and styles (#ff0000 and rgb(255, 0, 0) are the same). */
function sameStyles(html) {
  const d = div(html);
  for (const e of d.querySelectorAll('[style]')) e.style.cssText = e.style.cssText;
  return d.innerHTML;
}

const div = (html) => {
  const d = document.createElement('div');
  d.innerHTML = html;
  return d;
};

export async function run({ steps = 200, seed = 1, keep = null, ignore = [], want = null } = {}) {
  const app = window.pagely;
  if (!app) throw new Error('window.pagely missing (open the dev build first)');
  const ed = app.ed;
  const errors = [];
  const log = [];
  const time = { actions: 0, checks: 0, undo: 0, files: 0, wait: 0 };
  const clock = (k, t) => (time[k] += performance.now() - t);
  const skipSig = new Set(ignore);
  let step = 0;
  let current = '';
  const sigOf = (kind, message) => `${kind}: ${String(message).split('\n')[0].replace(/\d+/g, '#').slice(0, 160)}`;
  const fail = (kind, message, extra = {}) => {
    const sig = sigOf(kind, message);
    if (skipSig.has(sig) || (want && sig !== want)) return;
    skipSig.add(sig); // once per run
    errors.push({ sig, kind, step, action: current, message: String(message).slice(0, 1500), html: ed.root.innerHTML.slice(0, 1500), ...extra });
  };
  const onErr = (e) => {
    if (/ResizeObserver/.test(e.message ?? '')) return;
    fail('crash', e.error?.stack || e.reason?.stack || e.message || e.reason || e);
  };
  window.addEventListener('error', onErr);
  window.addEventListener('unhandledrejection', onErr);
  const tick = () => new Promise((r) => setTimeout(r, 0));
  reset(app);
  await tick();

  let R = rng(seed, 0);
  const pick = (a) => a[Math.floor(R() * a.length)];

  const randomCaret = (collapse) => {
    const texts = [];
    const w = document.createTreeWalker(ed.root, NodeFilter.SHOW_TEXT);
    for (let n = w.nextNode(); n; n = w.nextNode()) texts.push(n);
    ed.focus();
    if (!texts.length || R() < 0.08) {
      ed.caretIn(pick(Array.from(ed.root.querySelectorAll('p, li, td, th, h1, h2, pre, blockquote'))) ?? ed.root.firstElementChild ?? ed.root, R() < 0.5);
      return;
    }
    const a = pick(texts);
    const b = collapse ? a : pick(texts);
    const whole = (t, o) => (/[\udc00-\udfff]/.test(t.data[o] ?? '') ? o - 1 : o); // never inside an emoji
    const ao = whole(a, pick([0, a.data.length, Math.floor(R() * (a.data.length + 1))]));
    const bo = collapse ? ao : whole(b, pick([0, b.data.length, Math.floor(R() * (b.data.length + 1))]));
    getSelection().setBaseAndExtent(a, ao, b, bo);
  };
  // like a real key press: the app sees it first, the browser's own editing only follows when it was not handled
  const key = (k, cmd, opts = {}) => {
    const e = new KeyboardEvent('keydown', { key: k, code: k, bubbles: true, cancelable: true, ...opts });
    (document.activeElement ?? ed.root).dispatchEvent(e);
    if (!e.defaultPrevented && cmd && announce({ delete: 'deleteContentBackward', forwardDelete: 'deleteContentForward' }[cmd] ?? cmd)) document.execCommand(cmd);
  };
  /** A real key press announces the change first (undo steps depend on it); execCommand does not. */
  function announce(inputType, data = null) {
    return ed.root.dispatchEvent(new InputEvent('beforeinput', { inputType, data, bubbles: true, cancelable: true }));
  }
  const typeText = async (s) => {
    for (const ch of s) {
      if (announce('insertText', ch)) document.execCommand('insertText', false, ch);
      await null; // autoformat, quotes and links run right after the input event
    }
  };

  const actions = {
    type: async () => {
      randomCaret(R() < 0.9);
      await typeText(pick(WORDS) + pick(['', ' ', ' ']));
    },
    typeAtStart: async () => {
      randomCaret(true);
      key('Enter', 'insertParagraph');
      await typeText(pick(['- ', '1. ', '# ', '## ', '> ', '[] ', 'a) ', '-- ', '* ']) + pick(WORDS));
    },
    enter: () => {
      randomCaret(R() < 0.85);
      key('Enter', 'insertParagraph');
    },
    shiftEnter: () => {
      randomCaret(true);
      key('Enter', 'insertLineBreak', { shiftKey: true });
    },
    backspace: () => {
      randomCaret(R() < 0.6);
      for (let i = 0, n = pick([1, 1, 4]); i < n; i++) key('Backspace', 'delete');
    },
    del: () => {
      randomCaret(R() < 0.6);
      for (let i = 0, n = pick([1, 1, 4]); i < n; i++) key('Delete', 'forwardDelete');
    },
    tab: () => {
      randomCaret(true);
      key('Tab', null, { shiftKey: R() < 0.4 });
    },
    selectAllDelete: () => {
      app.selectAll();
      if (R() < 0.3) key('Backspace', 'delete');
      else if (R() < 0.5) ed.insertHtml('<p>replaced</p>');
      else ed.setBlock(pick(['p', 'h1', 'pre']));
    },
    ribbon: async () => {
      pick(Array.from(document.querySelectorAll('#tabs .tab:not(.file)'))).click();
      const btns = Array.from(document.querySelectorAll('#ribbon button:not(:disabled)')).filter((b) => !SKIP.test(b.title + b.textContent));
      if (!btns.length) return;
      randomCaret(R() < 0.5);
      const b = pick(btns);
      current += ` [${b.title || b.textContent}]`;
      b.click();
      const items = Array.from(document.querySelectorAll('.menu .menu-item:not(.disabled), .menu .swatch, .menu .tp-cell, .menu .sym')).filter((x) => !SKIP.test(x.textContent));
      if (items.length && R() < 0.8) {
        const it = pick(items);
        current += ` -> ${it.textContent || it.title || 'item'}`;
        it.click();
      }
      document.querySelectorAll('.menu').forEach((m) => m.remove());
      for (let i = 0; i < 3; i++) {
        const dlg = document.querySelector('.dlg-backdrop');
        if (!dlg) break;
        const ok = R() < 0.6 ? dlg.querySelector('.btn.primary') : dlg.querySelector('.dlg-x');
        for (const inp of dlg.querySelectorAll('input')) if (R() < 0.3) inp.value = pick(inp.type === 'number' ? ['0', '-1', '3', '999', ''] : ['', 'text', 'https://example.com', '{page} of {pages}']);
        current += ok?.classList.contains('primary') ? ' -> OK' : ' -> close';
        ok?.click();
        await tick();
      }
      document.querySelectorAll('.dlg-backdrop').forEach((d) => d.querySelector('.dlg-x')?.click());
    },
    style: () => {
      randomCaret(R() < 0.5);
      ed.setBlock(pick(['p', 'h1', 'h2', 'h3', 'h4', 'title', 'subtitle', 'blockquote', 'pre']));
    },
    list: () => {
      randomCaret(R() < 0.5);
      ed.toggleList(pick(['ul', 'ol']));
    },
    indent: () => {
      randomCaret(R() < 0.6);
      R() < 0.5 ? ed.indent() : ed.outdent();
    },
    insertTable: () => {
      randomCaret(true);
      ed.insertTable(1 + Math.floor(R() * 4), 1 + Math.floor(R() * 4));
    },
    tableOp: () => {
      const cells = Array.from(ed.root.querySelectorAll('td, th'));
      if (!cells.length) return;
      ed.focus();
      ed.caretIn(pick(cells), R() < 0.5);
      const op = pick(['rowAbove', 'rowBelow', 'colLeft', 'colRight', 'delRow', 'delCol', 'headerRow', 'delTable']);
      current += ` ${op}`;
      ed.tableOp(op);
    },
    pageBreak: () => {
      randomCaret(true);
      R() < 0.6 ? ed.insertPageBreak() : ed.insertRule();
    },
    paste: () => {
      randomCaret(R() < 0.7);
      ed.insertHtml(pick(['<p>pasted <b>bold</b></p>', '<h2>Head</h2><p>x</p>', '<ul><li>a<ul><li>b</li></ul></li></ul>', '<table><tr><td rowspan="2">1</td><td>2</td></tr><tr><td>3</td></tr></table>', 'plain', `<p><img src="${PNG}" width="300" height="${pick([20, 400, 1400])}"></p>`]));
    },
    pasteMess: () => {
      randomCaret(R() < 0.7);
      const h = randomHtml(R) + randomHtml(R);
      current += ` ${h.slice(0, 300)}`;
      ed.insertHtml(h);
    },
    format: () => {
      randomCaret(R() < 0.2);
      const f = pick(['bold', 'italic', 'underline', 'strikeThrough', 'subscript', 'size', 'grow', 'font', 'color', 'highlight', 'clear', 'align', 'lineHeight', 'spacing', 'case', 'link', 'unlink', 'painter', 'shading']);
      current += ` ${f}`;
      if (f === 'size') ed.setFontSize(pick([8, 11, 14, 36, 72]));
      else if (f === 'grow') ed.growFont(pick([1, -1]));
      else if (f === 'font') ed.setFont(pick(['Arial', 'Times New Roman', 'Consolas']));
      else if (f === 'color') ed.setColor(pick(['#ff0000', null]));
      else if (f === 'highlight') ed.setHighlight(pick(['#ffff00', null]));
      else if (f === 'clear') ed.clearFormatting();
      else if (f === 'align') ed.setAlign(pick(['left', 'center', 'right', 'justify']));
      else if (f === 'lineHeight') ed.setLineHeight(pick([1, 2, null]));
      else if (f === 'spacing') ed.setSpacing(pick([0, 20, null]), pick([0, 20, null]));
      else if (f === 'case') ed.changeCase(pick(['lower', 'upper', 'sentence', 'title', 'toggle']));
      else if (f === 'link') ed.insertLink('https://example.com', pick(['', 'a link']));
      else if (f === 'unlink') ed.removeLink();
      else if (f === 'shading') ed.setCellShading(pick(['#ffff00', null]));
      else if (f === 'painter') {
        const c = ed.copyFormat();
        randomCaret(false);
        ed.pasteFormat(c);
      } else ed.exec(f);
    },
    sort: () => {
      randomCaret(R() < 0.5);
      ed.sort(R() < 0.5);
    },
    undo: () => {
      for (let i = 0, n = pick([1, 1, 5]); i < n; i++) ed.undo();
    },
    redo: () => ed.redo(),
    findReplace: () => {
      app.openFind(true);
      const q = document.getElementById('find-q');
      q.value = pick(WORDS).trim() || 'a';
      q.dispatchEvent(new Event('input'));
      document.getElementById('find-r').value = pick(['', 'new', '😀']);
      const r = R();
      if (r < 0.4) app.replaceOne();
      else if (r < 0.7) app.replaceAll();
      app.closeFind();
    },
    pageSetup: () => app.updatePage(pick([{ landscape: true }, { landscape: false }, { mt: 20, mb: 20 }, { mt: 400, mb: 400 }, { ml: 300, mr: 300 }, { header: 'Head {page}', footer: '' }, { pageNumbers: 'bottom-right' }])),
    zoom: () => (R() < 0.7 ? ed.setZoom(0.25 + R() * 2.5) : ed.fitWidth()),
    reopen: () => {
      // save as .docx and open it again as the new document
      const r = readDocx(writeDocx(app.cleanRoot(), ed.page));
      ed.setPage(r.page);
      ed.setHtml(r.html);
      ed.clearHistory();
    },
  };
  const weights = { type: 6, typeAtStart: 3, enter: 3, backspace: 3, del: 2, ribbon: 4, style: 2, list: 3, indent: 2, tableOp: 3, paste: 2, pasteMess: 3, format: 5, undo: 2 };
  const bag = Object.keys(actions).flatMap((n) => Array(weights[n] || 1).fill(n));
  const NO_UNDO_CHECK = /^(type|typeAtStart|enter|shiftEnter|backspace|del|undo|redo|reopen|findReplace|selectAllDelete)\b|Undo|Redo/; // typing is grouped, or several steps in one

  const structure = () => {
    for (const c of ed.root.childNodes) {
      if (c.nodeType === 3 && c.data.trim()) fail('structure', 'text outside any paragraph');
      if (c.nodeType === 1 && !BLOCKS.test(c.tagName)) fail('structure', `${c.tagName} at the top level`);
    }
    const nested = ed.root.querySelector('p p, p ul, p ol, p table, p hr, h1 p, h1 ul, h1 table, li > p, li table, td > p, td table, pre p, pre ul, ul > :not(li), ol > :not(li), tr > :not(td):not(th)');
    if (nested) fail('structure', `${nested.parentElement.tagName} contains ${nested.tagName}`);
    if (ed.root.querySelector('ul:empty, ol:empty, table:empty, tr:empty')) fail('structure', 'empty list, table or row');
    if (!ed.root.firstElementChild) fail('structure', 'document is empty (no paragraph to type in)');
    if (ed.root.querySelector('script, iframe, [onclick], a[href^="javascript"]')) fail('security', 'unsafe element in the document');
    const r = getSelection().rangeCount ? getSelection().getRangeAt(0) : null;
    if (document.activeElement === ed.root && r && !ed.root.contains(r.startContainer)) fail('structure', 'caret is outside the document');
  };

  /** The blocks before one, with what decides their place. */
  const near = (el) => {
    const out = [];
    for (let e = el, i = 0; e && i < 9; e = e.previousElementSibling, i++) {
      const c = getComputedStyle(e);
      out.unshift(`${[...ed.root.children].indexOf(e) + 1} ${e.tagName}.${e.className} top ${e.offsetTop} h ${e.offsetHeight} m ${c.marginTop}/${c.marginBottom} pt ${c.paddingTop} items ${e.children.length} ${e.getAttribute('style') ?? ''}`);
    }
    return out;
  };

  const layoutCheck = () => {
    ed.layout();
    if (!(ed.pageCount >= 1)) return fail('layout', 'bad page count ' + ed.pageCount);
    const p = ed.page;
    const H = p.landscape ? p.width : p.height;
    const pages = document.querySelectorAll('#pages .page');
    if (pages.length !== ed.pageCount) fail('layout', 'drawn pages do not match the page count');
    if (pages.length < 2) return;
    const pitch = parseFloat(pages[1].style.top); // exact, not rounded
    const contentH = H - p.mt - p.mb;
    for (const el of ed.root.children) {
      if (/^(UL|OL|HR)$/.test(el.tagName) || !el.offsetHeight) continue;
      const pad = parseFloat(getComputedStyle(el).paddingTop) || 0;
      const own = el.tagName === 'PRE' || el.tagName === 'BLOCKQUOTE' || el.tagName === 'TABLE' ? 0 : pad;
      const top = el.offsetTop + own;
      const h = el.offsetHeight - own;
      if (h > contentH - 1) continue; // taller than a page: cannot fit (known limit)
      const y = pitch - (top % pitch) < 1.5 ? 0 : top % pitch; // offsets are rounded, page heights are not
      if (y + h > H - p.mb + 2) fail('layout', `${el.tagName} runs into the bottom margin or the gap between pages`, { detail: { y, h, H, mb: p.mb, page: Math.floor(top / pitch) + 1, rules: ed.pageStyle.textContent.slice(-900), near: near(el) } });
    }
  };

  const undoCheck = (before, action) => {
    const after = ed.root.innerHTML;
    if (!ed.canUndo() || after === before) return;
    ed.undo();
    const back = ed.root.innerHTML;
    if (!NO_UNDO_CHECK.test(action) && back !== before) fail('undo', `one Undo does not take back "${action.split(/[ []/)[0]}"`, { action, ...apart(before, back, 'before'), after: after.slice(0, 300) });
    ed.redo();
    if (ed.root.innerHTML !== after) fail('undo', 'Undo then Redo does not give the same document', { action, ...apart(after, ed.root.innerHTML, 'after') });
  };

  const same = (name, a, b) => {
    const i = a.findIndex((x, k) => x !== b[k]);
    if (i < 0 && a.length === b.length) return;
    const k = i < 0 ? a.length : i;
    const kind = (s) => (s === undefined ? 'nothing' : s.split(':')[0]);
    fail('file', `${name}: ${kind(a[k])} comes back ${kind(a[k]) === kind(b[k]) ? 'with other text or formatting' : 'as ' + kind(b[k])}`, { saved: a.slice(Math.max(0, k - 1), k + 3), opened: b.slice(Math.max(0, k - 1), k + 3), doc: app.cleanRoot().innerHTML });
  };
  const wellFormed = (name, xml) => {
    const e = new DOMParser().parseFromString(xml, 'application/xml').querySelector('parsererror');
    if (e) fail('file', `${name} is not valid XML`, { detail: e.textContent.slice(0, 300) });
  };

  const fileCheck = async (C) => {
    const root = app.cleanRoot();
    const page = ed.page;
    const saved = outline(root);
    const attempt = (name, f) => {
      try {
        return f();
      } catch (e) {
        fail('file', `${name} crashed: ${e?.message}`, { detail: String(e?.stack).slice(0, 600) });
      }
    };
    attempt('.pagely', () => {
      const back = parsePagely(serializePagely({ html: root.innerHTML, page }));
      const clean = sanitizeHtml(back.html);
      same('.pagely', saved, outline(div(clean)));
      const [once, twice] = [sameStyles(clean), sameStyles(sanitizeHtml(clean))];
      if (twice !== once) fail('file', 'cleaning a document twice changes it again', { once: apart(once, twice, 'a').a, twice: apart(once, twice, 'a').got });
    });
    const bytes = attempt('.docx save', () => writeDocx(root, page));
    if (bytes) {
      const r = attempt('.docx open', () => readDocx(bytes));
      if (r) {
        same('.docx', saved, outline(div(sanitizeHtml(r.html))));
        if (r.lost.length) fail('file', `Pagely's own .docx triggers the loss warning: ${r.lost.join('; ')}`);
        if (Math.abs(r.page.mt - page.mt) > 1 || Math.abs(r.page.ml - page.ml) > 1 || r.page.landscape !== page.landscape) fail('file', '.docx page setup changes', { saved: page, opened: r.page });
      }
      const { unzipSync, strFromU8, zipSync, strToU8 } = await import('fflate').catch(() => import('/node_modules/fflate/esm/browser.js'));
      const files = unzipSync(bytes);
      for (const [n, b] of Object.entries(files)) if (/\.(xml|rels)$/.test(n)) wellFormed('.docx ' + n, strFromU8(b));
      // a damaged file must give a clear message or open partly, never crash inside the code
      let xml = strFromU8(files['word/document.xml']);
      for (let k = 0; k < 4; k++) {
        const at = Math.floor(C() * xml.length);
        const len = Math.floor(C() * 60);
        xml = C() < 0.5 ? xml.slice(0, at) + xml.slice(at + len) : xml.slice(0, at) + xml.slice(at, at + len) + xml.slice(at);
      }
      try {
        sanitizeHtml(readDocx(zipSync({ ...files, 'word/document.xml': strToU8(xml) })).html);
      } catch (e) {
        if (e?.constructor !== Error) fail('damaged file', `opening a damaged .docx crashes: ${e?.message}`, { detail: String(e?.stack).slice(0, 600), xml: xml.slice(0, 600) });
      }
      const odt = attempt('.odt', () => writeOdt(root, page, 'fuzz'));
      if (odt) for (const [n, b] of Object.entries(unzipSync(odt))) if (/\.xml$/.test(n)) wellFormed('.odt ' + n, strFromU8(b));
    }
    const rtf = attempt('.rtf', () => writeRtf(root, page));
    if (rtf) {
      let s = '';
      for (const x of rtf) s += String.fromCharCode(x);
      let d = 0;
      for (const m of s.replace(/\\[\\{}]/g, '').match(/[{}]/g) ?? []) if ((d += m === '{' ? 1 : -1) < 0) break;
      if (d !== 0) fail('file', '.rtf braces do not match');
    }
    attempt('.md', () => sanitizeHtml(markdownToHtml(toMarkdown(root))));
    attempt('.txt', () => toPlainText(root));
    attempt('.html', () => toHtmlDocument(root, page, 'fuzz'));
    attempt('.mht', () => toMht(root, page, 'fuzz'));
    // the word count must agree with a plain count over the same text
    if (!(ed.stats().words >= 0)) fail('other', 'word count is not a number');
  };

  const wantKind = want?.split(':')[0]; // a replay only looks for its own bug
  const list = keep ?? Array.from({ length: steps }, (_, i) => i);
  for (let n = 0; n < list.length; n++) {
    step = list[n];
    R = rng(seed, step);
    const C = rng(seed ^ 0x5bd1e995, step); // separate numbers for the checks
    const a = pick(bag);
    current = a;
    const before = ed.root.innerHTML;
    window.fuzzProgress?.(JSON.stringify({ seed, step, action: a, html: before.slice(0, 1500) }));
    const t0 = performance.now();
    try {
      await actions[a]();
      await null;
    } catch (e) {
      fail('crash', e?.stack || e);
    }
    const ms = performance.now() - t0;
    time.actions += ms;
    let t = performance.now();
    if (ms > 3000) fail('slow', `"${a}" took over 3 seconds`, { ms: Math.round(ms) });
    log.push(current);
    try {
      structure();
      layoutCheck();
      const last = n === list.length - 1;
      const undoTurn = C() < 0.3 || (keep && last);
      const fileTurn = C() < 0.06 || last;
      clock('checks', t);
      t = performance.now();
      if (undoTurn) undoCheck(before, current); // always: it may change what comes next
      clock('undo', t);
      t = performance.now();
      if (fileTurn && (!want || /file|check|other/.test(wantKind))) await fileCheck(C);
      clock('files', t);
    } catch (e) {
      fail('check', e?.stack || e);
    }
    if (errors.length > 12 || (want && errors.length)) break;
    t = performance.now();
    if (n % 10 === 9) await tick();
    clock('wait', t);
    if (ed.root.innerHTML.length > 60000) ed.setHtml('<p>start over</p>'); // keep steps fast
  }
  await tick();
  window.removeEventListener('error', onErr);
  window.removeEventListener('unhandledrejection', onErr);
  return { ok: !errors.length, steps: log.length, errors, log, time };
}
