// The one set of rules for how a document is built. The sanitizer (open, paste) and the live editor
// (after every edit) both use it, so a document never changes shape by being saved, reopened or undone.
//
//   top level   P H1-H4 BLOCKQUOTE PRE UL OL TABLE HR
//   P, H, ...   text and inline elements only
//   LI          text first, then nested lists; no tables or rules
//   TD, TH      text and lists, no tables or rules
//   TABLE       a full grid: every row covers every column

const BLOCK = new Set(['P', 'H1', 'H2', 'H3', 'H4', 'BLOCKQUOTE', 'PRE', 'UL', 'OL', 'TABLE', 'HR']);
const TEXT_BLOCK = 'p, h1, h2, h3, h4, blockquote, pre';
const isTextBlock = (n: Node) => /^(P|H[1-4]|BLOCKQUOTE|PRE)$/.test(n.nodeName);
const isList = (n: Node) => n.nodeName === 'UL' || n.nodeName === 'OL';
const isBlock = (n: Node) => n.nodeType === 1 && BLOCK.has(n.nodeName);
/** Nothing to see: no text and no picture. */
const blank = (n: Node) => !(n.textContent ?? '').replace(/\u200b/g, '').trim() && n.nodeName !== 'IMG' && !(n.nodeType === 1 && (n as Element).querySelector('img'));

const BROKEN = [
  'div',
  'a a',
  ':not(ul, ol) > li',
  ':is(ul, ol) > :not(li)',
  `:is(p, h1, h2, h3, h4, blockquote, pre, a, b, strong, i, em, u, s, strike, sub, sup, span, font, code) :is(${TEXT_BLOCK}, ul, ol, table, hr)`,
  `:is(li, td, th) :is(${TEXT_BLOCK}, table, hr)`,
  ':not(tr) > :is(td, th)',
].join(', ');

function retag(el: Element, tag: string): HTMLElement {
  const out = el.ownerDocument.createElement(tag);
  const style = el.getAttribute('style');
  if (style) out.setAttribute('style', style);
  while (el.firstChild) out.append(el.firstChild);
  el.replaceWith(out);
  return out;
}

/** True when `root` breaks a rule. Cheap: it runs after every key press. */
function isBroken(root: HTMLElement): boolean {
  if (root.querySelector(BROKEN)) return true;
  for (const n of Array.from(root.childNodes)) if (!isBlock(n)) return true;
  for (const l of Array.from(root.querySelectorAll('ul, ol'))) {
    if (!l.firstElementChild) return true;
    for (const n of Array.from(l.childNodes)) if (n.nodeType === 3) return true;
    // text after a nested list
    if (l.parentElement?.tagName === 'LI' && l.nextSibling && !isList(l.nextSibling)) return true;
  }
  for (const p of Array.from(root.querySelectorAll('pre'))) if (p.firstChild?.nodeType === 3 && (p.firstChild as Text).data.startsWith('\n')) return true;
  return false;
}

/** The text of a code block, with its line breaks. */
export function preText(el: Element): string {
  const c = el.cloneNode(true) as Element;
  for (const br of Array.from(c.querySelectorAll('br'))) br.replaceWith('\n');
  return (c.textContent ?? '').replace(/\n$/, '');
}

/** Repairs `root` in place, keeping text nodes (so the caret survives). Returns whether anything moved. */
export function fixStructure(root: HTMLElement): boolean {
  if (!isBroken(root)) return false;
  const doc = root.ownerDocument;
  const all = (sel: string) => Array.from(root.querySelectorAll<HTMLElement>(sel));

  for (const d of all('div')) retag(d, 'p');

  for (const a of all('a a').reverse()) a.replaceWith(...Array.from(a.childNodes)); // links cannot hold links

  // a cell inside a cell (a browser command gone wrong) is just its content
  for (const c of all(':not(tr) > :is(td, th)')) c.replaceWith(...Array.from(c.childNodes));

  // list items outside a list
  for (const li of all('li')) {
    if (!li.parentElement || isList(li.parentElement)) continue;
    const ul = doc.createElement('ul');
    li.before(ul);
    let n: Node | null = li;
    while (n && (n.nodeName === 'LI' || (n.nodeType === 3 && !(n as Text).data.trim()))) {
      const next: Node | null = n.nextSibling;
      if (n.nodeName === 'LI') ul.append(n);
      else (n as Text).remove();
      n = next;
    }
  }

  // anything else directly in a list goes into an item; a list in a list belongs to the item before it
  for (const list of all('ul, ol')) {
    let li: HTMLElement | null = null;
    for (const c of Array.from(list.childNodes)) {
      if (c.nodeName === 'LI') {
        li = null;
        continue;
      }
      if (c.nodeType === 3 && !(c as Text).data.trim() && !li) {
        c.remove();
        continue;
      }
      const prev = (c as ChildNode).previousSibling;
      if (isList(c) && prev?.nodeName === 'LI') {
        prev.appendChild(c);
        continue;
      }
      if (!li) {
        li = doc.createElement('li');
        list.insertBefore(li, c);
      }
      li.append(c);
    }
    if (!list.firstChild) list.remove();
  }

  // tables inside cells become text, a rule inside a cell a line break
  for (const t of all(':is(td, th) table').reverse()) {
    const text = Array.from((t as HTMLTableElement).rows)
      .map((r) => Array.from(r.cells).map((c) => c.textContent?.trim()).join('\t'))
      .join(' / ');
    t.replaceWith(doc.createTextNode(text));
  }
  for (const hr of all(':is(td, th) hr')) hr.replaceWith(doc.createElement('br'));

  // blocks inside text: split the text around them, innermost first
  for (const el of all(`${TEXT_BLOCK}, a, b, strong, i, em, u, s, strike, sub, sup, span, font, code`).reverse()) {
    if (!el.parentNode || !Array.from(el.childNodes).some(isBlock)) continue;
    const parts: Node[] = [];
    let cur: HTMLElement | null = null;
    const close = () => {
      if (cur && !blank(cur)) parts.push(cur);
      cur = null;
    };
    for (const c of Array.from(el.childNodes)) {
      if (isBlock(c)) {
        close();
        parts.push(c);
      } else {
        cur ??= el.cloneNode(false) as HTMLElement;
        cur.append(c);
      }
    }
    close();
    el.replaceWith(...parts);
    // a paragraph in a quote is quoted text
    if (el.tagName === 'BLOCKQUOTE') for (const p of parts) if (p.nodeName === 'P') retag(p as Element, 'blockquote');
  }

  // tables and rules inside a list move behind it, in order
  const behind = new Map<Element, Element>();
  for (const b of all(':is(ul, ol) :is(table, hr)')) {
    let top: Element = b;
    while (top.parentElement && top.parentElement !== root) top = top.parentElement;
    if (top === b) continue;
    (behind.get(top) ?? top).after(b);
    behind.set(top, b);
  }

  // loose text at the top level
  let p: HTMLElement | null = null;
  for (const n of Array.from(root.childNodes)) {
    if (isBlock(n)) p = null;
    else if (!p && n.nodeType === 3 && !(n as Text).data.trim()) n.remove();
    else {
      if (!p) {
        p = doc.createElement('p');
        n.before(p);
      }
      p.append(n);
    }
  }

  for (const host of all('li, td, th').reverse()) {
    if (Array.from(host.childNodes).some(isTextBlock)) linesOf(host, doc);
    if (host.tagName === 'LI') splitAfterList(host);
  }

  // the HTML parser swallows a line break right after <pre>
  for (const pre of all('pre')) {
    const t = pre.firstChild;
    if (t?.nodeType === 3 && (t as Text).data.startsWith('\n')) {
      (t as Text).deleteData(0, 1);
      pre.prepend(doc.createElement('br'));
    }
  }
  return true;
}

/** Paragraphs inside a list item or cell become lines of it. */
function linesOf(host: HTMLElement, doc: Document): void {
  type Part = { list: Node } | { line: Node[] };
  const parts: Part[] = [];
  let open: Node[] | null = null;
  for (const c of Array.from(host.childNodes)) {
    if (isList(c)) {
      parts.push({ list: c });
      open = null;
    } else if (isTextBlock(c)) {
      const line = Array.from(c.childNodes);
      if (line.length && line[line.length - 1].nodeName === 'BR') line.pop(); // only keeps an empty line open
      const style = (c as Element).getAttribute('style');
      if (style && host.tagName !== 'LI' && !host.getAttribute('style')) host.setAttribute('style', style);
      parts.push({ line });
      open = null;
    } else {
      if (!open) {
        if (c.nodeType === 3 && !(c as Text).data.trim()) continue; // spaces between paragraphs
        open = [];
        parts.push({ line: open });
      }
      open.push(c);
    }
  }
  const out: Node[] = [];
  parts.forEach((x, i) => {
    if ('list' in x) out.push(x.list);
    else {
      if (i > 0 && 'line' in parts[i - 1]) out.push(doc.createElement('br'));
      out.push(...x.line);
    }
  });
  host.replaceChildren(...out);
}

/** Text after a nested list starts a new item, so nothing sits where Word has no place for it. */
function splitAfterList(li: HTMLElement): void {
  let cur = li;
  let seenList = false;
  for (const c of Array.from(li.childNodes)) {
    if (isList(c)) seenList = true;
    else if (seenList) {
      if (blank(c)) {
        c.remove();
        continue;
      }
      const next = li.cloneNode(false) as HTMLElement;
      cur.after(next);
      cur = next;
      seenList = false;
    }
    if (cur !== li) cur.append(c);
  }
}

// ====================================================================== tables

const MAX_COLS = 63; // Word's limit

/** The cell at every row and column, following merged cells. Rows of the head and body are numbered together. */
export function tableGrid(t: HTMLTableElement): (HTMLTableCellElement | null)[][] {
  const grid: (HTMLTableCellElement | null)[][] = [];
  let base = 0;
  for (const sec of Array.from(t.children) as HTMLTableSectionElement[]) {
    const rows = sec.rows ? Array.from(sec.rows) : [];
    for (let i = 0; i < rows.length; i++) grid.push([]);
    rows.forEach((tr, y) => {
      let x = 0;
      for (const c of Array.from(tr.cells)) {
        while (grid[base + y][x]) x++;
        for (let k = 0; k < (c.colSpan || 1); k++) {
          if (grid[base + y][x + k]) break;
          for (let j = 0; j < (c.rowSpan || 1) && y + j < rows.length; j++) grid[base + y + j][x + k] = c;
        }
      }
    });
    base += rows.length;
  }
  const cols = Math.max(0, ...grid.map((r) => r.length));
  return grid.map((r) => Array.from({ length: cols }, (_, i) => r[i] ?? null));
}

const setSpan = (c: HTMLTableCellElement, a: 'colspan' | 'rowspan', v: number) => (v > 1 ? c.setAttribute(a, String(v)) : c.removeAttribute(a));

/** Makes a table a full grid: merges end inside it, no column exists only on paper, short rows get empty cells. */
export function squareTable(t: HTMLTableElement): void {
  for (const c of Array.from(t.querySelectorAll<HTMLTableCellElement>('td, th'))) if (c.colSpan > MAX_COLS) setSpan(c, 'colspan', MAX_COLS);
  // rows without a cell of their own are fully covered by merged cells: drop them and shorten the merges
  let rows = Array.from(t.rows);
  let grid = tableGrid(t);
  for (let y = rows.length - 1; y >= 0; y--) {
    if (rows[y].cells.length) continue;
    for (const c of new Set(grid[y])) if (c) setSpan(c, 'rowspan', c.rowSpan - 1);
    rows[y].remove();
  }
  for (const s of Array.from(t.children)) if (!s.children.length) s.remove();
  rows = Array.from(t.rows);
  grid = tableGrid(t);
  const cols = grid[0]?.length ?? 0;
  // columns where nothing starts
  const real: number[] = [];
  for (let x = 0; x < cols; x++) if (x === 0 || grid.some((r) => r[x] && r[x] !== r[x - 1])) real.push(x);
  for (const c of new Set(grid.flat())) {
    if (!c) continue;
    const y0 = grid.findIndex((r) => r.includes(c));
    setSpan(c, 'colspan', real.filter((x) => grid[y0][x] === c).length);
    setSpan(c, 'rowspan', grid.filter((r) => r.includes(c)).length);
  }
  rows.forEach((tr, y) => {
    let before: HTMLTableCellElement | null = null; // last own cell seen
    for (const x of real) {
      const c = grid[y][x];
      if (c) {
        if (c.parentElement === tr) before = c;
        continue;
      }
      const td = t.ownerDocument.createElement(tr.parentElement?.tagName === 'THEAD' ? 'th' : 'td');
      td.innerHTML = '<br>';
      if (before) before.after(td);
      else tr.prepend(td);
      before = td;
    }
  });
}

/** Inserts an empty cell into row `y` at grid column `x`. */
function cellInto(tr: HTMLTableRowElement, row: (HTMLTableCellElement | null)[], x: number, td: HTMLElement): void {
  for (let k = x; k < row.length; k++) {
    if (row[k]?.parentElement === tr) {
      row[k]!.before(td);
      return;
    }
  }
  tr.append(td);
}
const newCell = (tr: Element | null, doc: Document) => {
  const td = doc.createElement(tr?.parentElement?.tagName === 'THEAD' ? 'th' : 'td');
  td.innerHTML = '<br>';
  return td;
};

/** Adds an empty row above or below `row`; merged cells that cross it grow. */
export function insertRow(t: HTMLTableElement, row: HTMLTableRowElement, below: boolean): HTMLTableRowElement {
  const grid = tableGrid(t);
  const y = Array.from(t.rows).indexOf(row) + (below ? 1 : 0);
  const tr = t.ownerDocument.createElement('tr');
  if (below) row.after(tr);
  else row.before(tr);
  const grown = new Set<Element>();
  for (let x = 0; x < (grid[0]?.length ?? 0); x++) {
    const above = grid[y - 1]?.[x];
    if (above && above === grid[y]?.[x]) {
      if (!grown.has(above)) setSpan(above, 'rowspan', above.rowSpan + 1);
      grown.add(above);
    } else tr.append(newCell(tr, t.ownerDocument));
  }
  if (!tr.cells.length) squareTable(t);
  return tr;
}

/** Adds an empty column before grid column `x`; merged cells that cross it grow. */
export function insertColumn(t: HTMLTableElement, x: number): void {
  const grid = tableGrid(t);
  const grown = new Set<Element>();
  Array.from(t.rows).forEach((tr, y) => {
    const left = x > 0 ? grid[y][x - 1] : null;
    if (left && left === grid[y][x]) {
      if (!grown.has(left)) setSpan(left, 'colspan', left.colSpan + 1);
      grown.add(left);
    } else cellInto(tr, grid[y], x, newCell(tr, t.ownerDocument));
  });
}

export function deleteRow(t: HTMLTableElement, row: HTMLTableRowElement): void {
  const grid = tableGrid(t);
  const y = Array.from(t.rows).indexOf(row);
  const next = t.rows[y + 1];
  const done = new Set<Element>();
  grid[y]?.forEach((c, x) => {
    if (!c || done.has(c)) return;
    done.add(c);
    if (c.rowSpan <= 1) return;
    setSpan(c, 'rowspan', c.rowSpan - 1);
    // a merged cell that starts here lives on in the next row
    if (c.parentElement === row && next && grid[y + 1]?.[x] === c) {
      grid[y + 1] = grid[y + 1].map((k) => (k === c ? null : k));
      cellInto(next, grid[y + 1], x, c);
      grid[y + 1][x] = c;
    }
  });
  row.remove();
  squareTable(t);
}

export function deleteColumn(t: HTMLTableElement, x: number): void {
  const grid = tableGrid(t);
  for (const c of new Set(grid.map((r) => r[x]))) {
    if (!c) continue;
    if (c.colSpan > 1) setSpan(c, 'colspan', c.colSpan - 1);
    else c.remove();
  }
  squareTable(t);
}
