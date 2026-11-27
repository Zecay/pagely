// In-page random tester for the dev build (http://localhost:1421).
// Load in the page console:  const m = await import('/tests/fuzz/monkey.js'); await m.run({ steps: 300, seed: 1 })
// It performs random edits, ribbon clicks, selections, undo/redo and checks invariants after every step.
// Returns { ok, errors: [{ step, action, message }], log } — the last 30 actions are kept for reproduction.

const SKIP = /Picture|Open|Save|Export|Print|Browse|Paste|Cut|Copy/i; // file dialogs and clipboard need a person

function rng(seed) {
  let s = seed >>> 0 || 1;
  return () => ((s = (s * 1664525 + 1013904223) >>> 0) / 4294967296);
}

export async function run({ steps = 200, seed = 1, delay = 0 } = {}) {
  const app = window.pagely;
  if (!app) throw new Error('window.pagely missing (open the dev build first)');
  const ed = app.ed;
  const R = rng(seed);
  const pick = (a) => a[Math.floor(R() * a.length)];
  const errors = [];
  const log = [];
  let current = '';
  const onErr = (e) => errors.push({ step: log.length, action: current, message: String(e.error?.stack || e.message || e.reason || e) });
  window.addEventListener('error', onErr);
  window.addEventListener('unhandledrejection', onErr);
  const words = ['hello', 'world', 'Pagely', 'test', 'ünïcödé', '😀', 'a', 'long-word-without-spaces-xxxxxxxxxxxxxxxxxxxxxxxx', '  ', '\t', '<b>not html</b>', '&amp;'];

  const randomCaret = (collapse) => {
    const texts = [];
    const w = document.createTreeWalker(ed.root, NodeFilter.SHOW_TEXT);
    for (let n = w.nextNode(); n; n = w.nextNode()) texts.push(n);
    ed.focus();
    const s = getSelection();
    if (!texts.length) {
      ed.caretIn(ed.root.firstElementChild || ed.root, true);
      return;
    }
    const a = pick(texts);
    const b = collapse ? a : pick(texts);
    const ao = Math.floor(R() * (a.data.length + 1));
    const bo = Math.floor(R() * (b.data.length + 1));
    try {
      s.setBaseAndExtent(a, ao, b, bo);
    } catch {}
  };

  const actions = {
    type: () => {
      randomCaret(true);
      document.execCommand('insertText', false, pick(words) + ' ');
      ed.root.dispatchEvent(new InputEvent('input'));
    },
    enter: () => {
      randomCaret(true);
      document.execCommand('insertParagraph');
      ed.root.dispatchEvent(new InputEvent('input'));
    },
    backspace: () => {
      randomCaret(R() < 0.6);
      document.execCommand('delete');
      ed.root.dispatchEvent(new InputEvent('input'));
    },
    select: () => randomCaret(false),
    ribbon: () => {
      // switch to a random tab and click a random enabled button
      const tabs = Array.from(document.querySelectorAll('#tabs .tab:not(.file)'));
      pick(tabs).click();
      const btns = Array.from(document.querySelectorAll('#ribbon button:not(:disabled)')).filter((b) => !SKIP.test(b.title + b.textContent));
      if (!btns.length) return;
      randomCaret(R() < 0.5);
      const b = pick(btns);
      current += ` [${b.title || b.textContent}]`;
      b.click();
      // close whatever menu or dialog opened by choosing a random item or pressing Escape
      const items = Array.from(document.querySelectorAll('.menu .menu-item:not(.disabled), .menu .swatch, .menu .tp-cell, .menu .sym')).filter((x) => !SKIP.test(x.textContent));
      if (items.length && R() < 0.8) {
        const it = pick(items);
        current += ` -> ${it.textContent || it.title || 'item'}`;
        it.click();
      }
      document.dispatchEvent(new KeyboardEvent('mousedown'));
      document.querySelectorAll('.menu').forEach((m) => m.remove());
      const dlg = document.querySelector('.dlg-backdrop');
      if (dlg) {
        const ok = R() < 0.5 ? dlg.querySelector('.btn.primary') : dlg.querySelector('.dlg-x');
        current += ok?.classList.contains('primary') ? ' -> dialog OK' : ' -> dialog close';
        ok?.click();
        document.querySelectorAll('.dlg-backdrop').forEach((d) => d.remove());
      }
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
      randomCaret(true);
      R() < 0.5 ? ed.indent() : ed.outdent();
    },
    table: () => {
      randomCaret(true);
      if (R() < 0.3) ed.insertTable(1 + Math.floor(R() * 4), 1 + Math.floor(R() * 4));
      else ed.tableOp(pick(['rowAbove', 'rowBelow', 'colLeft', 'colRight', 'delRow', 'delCol', 'headerRow', 'delTable']));
    },
    pageBreak: () => {
      randomCaret(true);
      ed.insertPageBreak();
    },
    paste: () => {
      randomCaret(R() < 0.7);
      ed.insertHtml(pick(['<p>pasted <b>bold</b></p>', '<h2>Head</h2><p>x</p>', '<ul><li>a</li><li>b</li></ul>', '<table><tr><td>1</td><td>2</td></tr></table>', 'plain', '<p><img src="data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==" width="300" height="1400"></p>']));
    },
    format: () => {
      randomCaret(false);
      const f = pick(['bold', 'italic', 'underline', 'size', 'font', 'color', 'clear', 'align']);
      if (f === 'size') ed.setFontSize(pick([8, 11, 14, 36, 72]));
      else if (f === 'font') ed.setFont(pick(['Arial', 'Times New Roman', 'Consolas']));
      else if (f === 'color') ed.setColor(pick(['#ff0000', null]));
      else if (f === 'clear') ed.clearFormatting();
      else if (f === 'align') ed.setAlign(pick(['left', 'center', 'right', 'justify']));
      else ed.exec(f);
    },
    undo: () => ed.undo(),
    redo: () => ed.redo(),
    find: () => {
      app.openFind(R() < 0.5);
      const q = document.getElementById('find-q');
      q.value = pick(words).trim() || 'a';
      q.dispatchEvent(new Event('input'));
      if (R() < 0.3) app.closeFind();
    },
  };
  const names = Object.keys(actions);
  const weights = { type: 5, enter: 3, backspace: 3, select: 1, ribbon: 4, style: 2, list: 2, indent: 1, table: 2, pageBreak: 1, paste: 2, format: 3, undo: 2, redo: 1, find: 1 };
  const bag = names.flatMap((n) => Array(weights[n] || 1).fill(n));

  const check = () => {
    const probs = [];
    for (const c of ed.root.childNodes) {
      if (c.nodeType === 3 && c.data.trim()) probs.push('top-level text node');
      if (c.nodeType === 1 && !/^(P|H[1-4]|BLOCKQUOTE|PRE|UL|OL|TABLE|HR)$/.test(c.tagName)) probs.push('top-level ' + c.tagName);
    }
    if (ed.root.querySelector('p p, p ul, p ol, p table, h1 p, li > p, td > p')) probs.push('block nested in paragraph-like element');
    if (!ed.root.firstElementChild) probs.push('document empty (no paragraph)');
    if (ed.pageCount < 1 || !Number.isFinite(ed.pageCount)) probs.push('bad page count');
    return probs;
  };

  for (let i = 0; i < steps; i++) {
    const a = pick(bag);
    current = a;
    // progress marker readable from another tab if this one hangs
    try {
      localStorage.setItem('monkey.progress', JSON.stringify({ seed, step: i, action: a, html: i % 10 === 0 || a === 'ribbon' || true ? ed.root.innerHTML.slice(0, 4000) : '' }));
    } catch {}
    try {
      actions[a]();
    } catch (e) {
      errors.push({ step: i, action: current, message: String(e?.stack || e) });
    }
    ed.layout();
    log.push(current);
    for (const p of check()) errors.push({ step: i, action: current, message: 'invariant: ' + p, html: ed.root.innerHTML.slice(0, 600) });
    if (delay) await new Promise((r) => setTimeout(r, delay));
    if (errors.length > 20) break;
  }
  window.removeEventListener('error', onErr);
  window.removeEventListener('unhandledrejection', onErr);
  // de-duplicate by message
  const seen = new Set();
  const uniq = errors.filter((e) => (seen.has(e.message.split('\n')[0]) ? false : (seen.add(e.message.split('\n')[0]), true)));
  return { ok: !uniq.length, steps: log.length, pages: ed.pageCount, errors: uniq, last: log.slice(-30) };
}
