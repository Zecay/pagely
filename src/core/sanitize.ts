// HTML sanitizer for everything that enters the editor (open, paste, recovery).
// Keeps a small whitelist of tags, attributes and CSS properties and returns clean,
// normalized HTML whose top level only holds block elements. Needs a DOM (browser or jsdom).

const BLOCK = new Set(['P', 'H1', 'H2', 'H3', 'H4', 'BLOCKQUOTE', 'PRE', 'UL', 'OL', 'TABLE', 'HR']);
const INLINE = new Set(['A', 'B', 'STRONG', 'I', 'EM', 'U', 'S', 'SUB', 'SUP', 'SPAN', 'BR', 'IMG', 'CODE']);
const RENAME: Record<string, string> = { STRIKE: 'S', DEL: 'S', INS: 'U', H5: 'H4', H6: 'H4', FONT: 'SPAN', MARK: 'SPAN', TT: 'CODE', KBD: 'CODE', SMALL: 'SPAN', BIG: 'SPAN', CITE: 'I', DFN: 'I', VAR: 'I', ADDRESS: 'P', CENTER: 'P', FIGCAPTION: 'P', CAPTION: 'P', DT: 'P', DD: 'P' };
/** Containers whose children are kept but the element itself is dropped. */
const UNWRAP = new Set(['DIV', 'SECTION', 'ARTICLE', 'MAIN', 'HEADER', 'FOOTER', 'NAV', 'ASIDE', 'FIGURE', 'BODY', 'HTML', 'DL', 'CENTER', 'LABEL', 'ABBR', 'ACRONYM', 'Q', 'TIME', 'DETAILS', 'SUMMARY', 'O:P', 'FORM', 'FIELDSET']);
/** Dropped together with their content. */
const DROP = new Set(['SCRIPT', 'STYLE', 'HEAD', 'TITLE', 'META', 'LINK', 'IFRAME', 'OBJECT', 'EMBED', 'NOSCRIPT', 'TEMPLATE', 'SVG', 'MATH', 'CANVAS', 'VIDEO', 'AUDIO', 'SELECT', 'TEXTAREA', 'BUTTON', 'INPUT', 'XML', 'COLGROUP', 'COL']);

const STYLE_PROPS = new Set(['color', 'background-color', 'font-family', 'font-size', 'font-weight', 'font-style', 'text-decoration-line', 'text-align', 'line-height', 'margin-left', 'margin-top', 'margin-bottom', 'text-indent', 'vertical-align', 'width', 'height', 'list-style-type']);
const BLOCK_PROPS = new Set(['text-align', 'line-height', 'margin-left', 'margin-top', 'margin-bottom', 'text-indent']);
const LIST_STYLES = new Set(['disc', 'circle', 'square', 'decimal', 'lower-alpha', 'upper-alpha', 'lower-roman', 'upper-roman', 'lower-latin', 'upper-latin']);

export const MAX_IMAGE_CHARS = 30_000_000;

function cleanStyle(el: HTMLElement, tag: string): string {
  const src = el.style;
  const out: string[] = [];
  for (let i = 0; i < src.length; i++) {
    const prop = src[i];
    let p = prop;
    if (p === 'background') p = 'background-color';
    if (!STYLE_PROPS.has(p)) continue;
    let v = src.getPropertyValue(prop).trim();
    if (!v || /url\(|expression|javascript:|var\(|calc\(|[<>]/i.test(v)) continue;
    if (p === 'width' || p === 'height') {
      if (tag !== 'IMG' && tag !== 'TD' && tag !== 'TH' && tag !== 'TABLE') continue;
      if (!/^\d+(\.\d+)?(px|%)$/.test(v)) continue;
    }
    if (p === 'list-style-type' && !LIST_STYLES.has(v)) continue;
    if (p === 'margin-left' || p === 'margin-top' || p === 'margin-bottom' || p === 'text-indent') {
      if (!/^-?\d+(\.\d+)?(px|pt|em|cm|in)$/.test(v)) continue;
      if (p === 'margin-left' && parseFloat(v) <= 0) continue;
    }
    if (p === 'font-size' && !/^\d+(\.\d+)?(px|pt|em|rem|%)$/.test(v)) continue;
    if (p === 'font-family') v = v.replace(/["\\;{}]/g, (c) => (c === '"' ? "'" : ''));
    if (p === 'background-color' && /^(transparent|rgba\(0, 0, 0, 0\)|initial|inherit)$/i.test(v)) continue;
    if ((p === 'color' || p === 'background-color') && /^(inherit|initial|currentcolor|windowtext)$/i.test(v)) continue;
    if (BLOCK_PROPS.has(p) && !BLOCK.has(tag) && tag !== 'LI' && tag !== 'TD' && tag !== 'TH') continue;
    if (p === 'line-height' && !/^(\d+(\.\d+)?)(px|pt|%)?$|^normal$/.test(v)) continue;
    out.push(`${p}: ${v}`);
  }
  // text-decoration shorthand from older sources
  const td = src.getPropertyValue('text-decoration');
  if (td && !out.some((s) => s.startsWith('text-decoration-line'))) {
    const parts = ['underline', 'line-through'].filter((k) => td.includes(k));
    if (parts.length) out.push(`text-decoration-line: ${parts.join(' ')}`);
  }
  return out.join('; ');
}

function safeHref(v: string): string | null {
  const s = v.trim();
  if (/^(https?:|mailto:|#)/i.test(s)) return s;
  if (/^www\./i.test(s)) return 'https://' + s;
  return null;
}

function safeImg(v: string): string | null {
  const s = v.trim();
  if (/^data:image\/(png|jpe?g|gif|webp|bmp);base64,[a-z0-9+/=\s]+$/i.test(s) && s.length <= MAX_IMAGE_CHARS) return s.replace(/\s+/g, '');
  return null;
}

/** Copies `src`'s allowed children into `dst`, cleaning each node. */
function cleanChildren(src: Node, dst: Node, doc: Document, depth: number): void {
  if (depth > 60) {
    dst.appendChild(doc.createTextNode(src.textContent ?? ''));
    return;
  }
  for (let n = src.firstChild; n; n = n.nextSibling) {
    if (n.nodeType === 3) {
      dst.appendChild(doc.createTextNode((n as Text).data));
      continue;
    }
    if (n.nodeType !== 1) continue;
    const el = n as HTMLElement;
    let tag = el.tagName.toUpperCase();
    if (DROP.has(tag)) continue;
    if (el.getAttribute('style')?.replace(/\s/g, '').includes('display:none')) continue;
    if (tag === 'DIV' && !hasBlockChild(el)) tag = 'P';
    tag = RENAME[tag] ?? tag;
    if (UNWRAP.has(tag) || (!BLOCK.has(tag) && !INLINE.has(tag) && !['LI', 'THEAD', 'TBODY', 'TFOOT', 'TR', 'TD', 'TH'].includes(tag))) {
      cleanChildren(el, dst, doc, depth + 1);
      continue;
    }
    const out = doc.createElement(tag === 'TFOOT' ? 'tbody' : tag.toLowerCase());
    const style = cleanStyle(el, tag);
    if (el.tagName === 'FONT') {
      const extra: string[] = [];
      const c = el.getAttribute('color');
      if (c && /^#?[0-9a-z]+$/i.test(c)) extra.push(`color: ${c}`);
      const f = el.getAttribute('face');
      if (f) extra.push(`font-family: ${f.replace(/["\\;{}]/g, '')}`);
      const sz = Number(el.getAttribute('size'));
      if (sz >= 1 && sz <= 7) extra.push(`font-size: ${[8, 10, 12, 14, 18, 24, 36][sz - 1]}pt`);
      const s = [style, ...extra].filter(Boolean).join('; ');
      if (s) out.setAttribute('style', s);
    } else if (el.tagName === 'MARK') out.setAttribute('style', [style, 'background-color: #ffff00'].filter(Boolean).join('; '));
    else if (el.tagName === 'CENTER') out.setAttribute('style', 'text-align: center');
    else if (style) out.setAttribute('style', style);
    const align = el.getAttribute('align');
    if (align && BLOCK.has(tag) && /^(left|right|center|justify)$/i.test(align) && !out.style.textAlign) out.style.textAlign = align.toLowerCase();
    if (tag === 'A') {
      const href = safeHref(el.getAttribute('href') ?? '');
      if (!href) {
        cleanChildren(el, dst, doc, depth + 1);
        continue;
      }
      out.setAttribute('href', href);
    } else if (tag === 'IMG') {
      const s = safeImg(el.getAttribute('src') ?? '');
      if (!s) continue;
      out.setAttribute('src', s);
      for (const a of ['width', 'height']) {
        const v = Number(el.getAttribute(a));
        if (v > 0 && v < 10000) out.setAttribute(a, String(Math.round(v)));
      }
      const alt = el.getAttribute('alt');
      if (alt) out.setAttribute('alt', alt.slice(0, 300));
    } else if (tag === 'TD' || tag === 'TH') {
      for (const a of ['colspan', 'rowspan']) {
        const v = Number(el.getAttribute(a));
        if (v > 1 && v < 1000) out.setAttribute(a, String(v));
      }
    } else if (tag === 'OL') {
      const st = Number(el.getAttribute('start'));
      if (Number.isInteger(st) && st !== 1 && st > -1e6 && st < 1e6) out.setAttribute('start', String(st));
      const t = el.getAttribute('type');
      const map: Record<string, string> = { a: 'lower-alpha', A: 'upper-alpha', i: 'lower-roman', I: 'upper-roman' };
      if (t && map[t] && !out.style.listStyleType) out.style.listStyleType = map[t];
    } else if (tag === 'HR' && el.classList.contains('pb')) out.className = 'pb';
    else if (el.tagName === 'P' && el.classList.contains('title')) out.className = 'title';
    else if (el.tagName === 'P' && el.classList.contains('subtitle')) out.className = 'subtitle';
    if (tag !== 'IMG' && tag !== 'BR' && tag !== 'HR') cleanChildren(el, out, doc, depth + 1);
    dst.appendChild(out);
  }
}

function hasBlockChild(el: Element): boolean {
  for (let c = el.firstElementChild; c; c = c.nextElementSibling) {
    const t = c.tagName.toUpperCase();
    if (BLOCK.has(t) || UNWRAP.has(t) || t === 'LI' || /^H[1-6]$/.test(t)) return true;
  }
  return false;
}

const isBlockEl = (n: Node): boolean => n.nodeType === 1 && BLOCK.has((n as Element).tagName);

/** Moves blocks out of paragraphs/headings and inline runs into paragraphs, so the top level is all blocks. */
function normalize(root: HTMLElement, doc: Document): void {
  // 1) lift blocks nested inside P/H*/inline elements
  const lift = (parent: HTMLElement) => {
    for (const el of Array.from(parent.querySelectorAll('p, h1, h2, h3, h4, a, b, strong, i, em, u, s, sub, sup, span, code'))) {
      const inner = Array.from(el.children).filter((c) => BLOCK.has(c.tagName));
      if (!inner.length || !el.parentNode) continue;
      // split el around each block child
      let cur = el.cloneNode(false) as HTMLElement;
      const parts: Node[] = [];
      for (const c of Array.from(el.childNodes)) {
        if (isBlockEl(c)) {
          if (cur.childNodes.length) parts.push(cur);
          parts.push(c);
          cur = el.cloneNode(false) as HTMLElement;
        } else cur.appendChild(c);
      }
      if (cur.childNodes.length) parts.push(cur);
      el.replaceWith(...parts);
    }
  };
  lift(root);
  // 2) wrap top-level inline runs in <p>
  let run: Node[] = [];
  const flush = (before: Node | null) => {
    if (!run.length) return;
    const meaningful = run.some((n) => (n.nodeType === 3 ? (n as Text).data.trim() !== '' : true));
    if (meaningful) {
      const p = doc.createElement('p');
      root.insertBefore(p, before);
      for (const n of run) p.appendChild(n);
    } else for (const n of run) n.parentNode?.removeChild(n);
    run = [];
  };
  for (const n of Array.from(root.childNodes)) {
    if (isBlockEl(n) || (n.nodeType === 1 && (n as Element).tagName === 'LI')) {
      flush(n);
      if ((n as Element).tagName === 'LI') {
        const ul = doc.createElement('ul');
        root.insertBefore(ul, n);
        ul.appendChild(n);
      }
    } else run.push(n);
  }
  flush(null);
  // 3) structural fixes
  for (const li of Array.from(root.querySelectorAll('li'))) {
    const p = li.parentElement;
    if (p && p.tagName !== 'UL' && p.tagName !== 'OL') {
      const ul = doc.createElement('ul');
      li.replaceWith(ul);
      ul.appendChild(li);
    }
  }
  for (const list of Array.from(root.querySelectorAll('ul, ol'))) {
    for (const c of Array.from(list.childNodes)) {
      if (c.nodeType === 1 && ((c as Element).tagName === 'UL' || (c as Element).tagName === 'OL')) {
        // a nested list directly inside a list: attach to previous li
        const prev = (c as Element).previousElementSibling;
        if (prev && prev.tagName === 'LI') prev.appendChild(c);
        else {
          const li = doc.createElement('li');
          list.insertBefore(li, c);
          li.appendChild(c);
        }
      } else if (c.nodeType !== 1 || (c as Element).tagName !== 'LI') {
        if (c.nodeType === 3 && !(c as Text).data.trim()) {
          c.remove();
          continue;
        }
        const li = doc.createElement('li');
        list.insertBefore(li, c);
        li.appendChild(c);
      }
    }
    if (!list.querySelector('li')) list.remove();
  }
  for (const t of Array.from(root.querySelectorAll('table'))) fixTable(t, doc);
  // paragraphs inside list items and cells are unwrapped into line breaks for a simpler structure
  for (const host of Array.from(root.querySelectorAll('li, td, th'))) {
    const ps = Array.from(host.children).filter((c) => c.tagName === 'P' || /^H[1-4]$/.test(c.tagName));
    ps.forEach((p, i) => {
      const frag = doc.createDocumentFragment();
      while (p.firstChild) frag.appendChild(p.firstChild);
      const style = p.getAttribute('style');
      if (style && host.tagName !== 'LI' && !host.getAttribute('style')) host.setAttribute('style', style);
      const next = p.nextSibling;
      p.replaceWith(frag);
      if (i < ps.length - 1 || (next && next.nodeType === 1 && !BLOCK.has((next as Element).tagName))) next?.parentNode?.insertBefore(doc.createElement('br'), next);
    });
  }
  // zero-height empty blocks (e.g. from `<p></p>` in pasted HTML) are dropped
  for (const el of Array.from(root.querySelectorAll('p, h1, h2, h3, h4, blockquote'))) if (!el.childNodes.length) el.remove();
  // drop empty inline wrappers
  for (const el of Array.from(root.querySelectorAll('span, b, strong, i, em, u, s, sub, sup, a, code')).reverse()) {
    if (!el.childNodes.length) el.remove();
    else if (el.tagName === 'SPAN' && !el.getAttribute('style')) el.replaceWith(...Array.from(el.childNodes));
  }
}

function fixTable(t: HTMLTableElement, doc: Document): void {
  // move stray rows into a tbody and stray content into cells
  for (const c of Array.from(t.childNodes)) {
    if (c.nodeType === 1) {
      const tg = (c as Element).tagName;
      if (tg === 'THEAD' || tg === 'TBODY') continue;
      if (tg === 'TR') {
        let tb = t.querySelector(':scope > tbody');
        if (!tb) {
          tb = doc.createElement('tbody');
          t.appendChild(tb);
        }
        tb.appendChild(c);
        continue;
      }
    } else if (c.nodeType === 3 && !(c as Text).data.trim()) {
      c.remove();
      continue;
    }
    c.remove();
  }
  for (const sec of Array.from(t.children)) {
    for (const c of Array.from(sec.childNodes)) if (c.nodeType !== 1 || (c as Element).tagName !== 'TR') c.remove();
    for (const tr of Array.from(sec.children)) {
      for (const c of Array.from(tr.childNodes)) if (c.nodeType !== 1 || !['TD', 'TH'].includes((c as Element).tagName)) c.remove();
      if (!tr.children.length) tr.remove();
    }
    if (!sec.children.length) sec.remove();
  }
  if (!t.querySelector('tr')) t.remove();
  // nested tables are flattened to text (simpler editing and docx export)
  for (const inner of Array.from(t.querySelectorAll('td table, th table'))) {
    const p = doc.createElement('span');
    p.textContent = Array.from(inner.querySelectorAll('tr'))
      .map((r) => Array.from(r.children).map((c) => c.textContent?.trim()).join('\t'))
      .join(' / ');
    inner.replaceWith(p);
  }
}

/** Cleans arbitrary HTML into editor-safe HTML. */
export function sanitizeHtml(html: string): string {
  const parsed = new DOMParser().parseFromString(html, 'text/html');
  const doc = document.implementation.createHTMLDocument('');
  const root = doc.createElement('div');
  cleanChildren(parsed.body, root, doc, 0);
  normalize(root, doc);
  return root.innerHTML;
}

/** Turns plain text into paragraphs. */
export function textToHtml(text: string): string {
  const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  return text
    .replace(/\r\n?/g, '\n')
    .split('\n')
    .map((l) => `<p>${l ? esc(l) : '<br>'}</p>`)
    .join('');
}
