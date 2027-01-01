// Rich Text Format (.rtf) writer: editor DOM -> RTF 1.9 (Word, WordPad, LibreOffice, TextEdit).
// Lists are written as text markers with a hanging indent (not live Word lists); PNG and JPEG
// pictures are embedded, other picture types are left out.
import { preText } from './structure';
import { type PageSetup } from './page';
import { inheritRun, cssLenPx, cssColorToHex, headerFooterText, type RunProps } from './docx';

const TW = 15; // twips per CSS px
// \plain resets to 12 pt, so every paragraph sets 11 pt again
const PARA = '\\pard\\plain\\fs22';

interface Ctx {
  fonts: string[];
  colors: string[]; // hex without '#'
  textW: number;
}

const fontId = (f: string, ctx: Ctx) => {
  let i = ctx.fonts.indexOf(f);
  if (i < 0) i = ctx.fonts.push(f) - 1;
  return i;
};
const colorId = (c: string, ctx: Ctx) => {
  let i = ctx.colors.indexOf(c.toLowerCase());
  if (i < 0) i = ctx.colors.push(c.toLowerCase()) - 1;
  return i + 1; // index 0 is "auto"
};

/** Escapes text: \ { } and non-ASCII as \uN? (signed 16-bit, surrogate pairs as two). */
function rtfText(s: string): string {
  let out = '';
  for (let i = 0; i < s.length; i++) {
    const ch = s[i];
    const c = s.charCodeAt(i);
    if (ch === '\\' || ch === '{' || ch === '}') out += '\\' + ch;
    else if (ch === '\t') out += '\\tab ';
    else if (ch === '\n') out += '\\line ';
    else if (ch === '\u00a0') out += '\\~';
    else if (c < 0x20) continue;
    else if (c < 0x80) out += ch;
    else out += `\\u${c > 32767 ? c - 65536 : c}?`;
  }
  return out;
}

function runProps(p: RunProps, ctx: Ctx): string {
  let x = '';
  if (p.code) x += `\\f${fontId('Consolas', ctx)}`;
  else if (p.font) x += `\\f${fontId(p.font, ctx)}`;
  if (p.b) x += '\\b';
  if (p.i) x += '\\i';
  if (p.u) x += '\\ul';
  if (p.s) x += '\\strike';
  if (p.va === 'superscript') x += '\\super';
  if (p.va === 'subscript') x += '\\sub';
  if (p.color) x += `\\cf${colorId(p.color, ctx)}`;
  if (p.shd) x += `\\chcbpat${colorId(p.shd, ctx)}`;
  if (p.sz) x += `\\fs${Math.max(2, Math.round(p.sz * 2))}`;
  return x;
}

function hex(bytes: Uint8Array): string {
  let s = '';
  for (let i = 0; i < bytes.length; i++) {
    s += bytes[i].toString(16).padStart(2, '0');
    if (i % 64 === 63) s += '\n';
  }
  return s;
}

function imageRtf(img: HTMLImageElement, ctx: Ctx): string {
  const m = /^data:image\/(png|jpe?g);base64,(.*)$/i.exec(img.getAttribute('src') ?? '');
  if (!m) return '';
  let bytes: Uint8Array;
  try {
    const bin = atob(m[2]);
    bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  } catch {
    return '';
  }
  let w = Number(img.getAttribute('width')) || img.width || img.naturalWidth || 300;
  let h = Number(img.getAttribute('height')) || img.height || img.naturalHeight || 0;
  const sw = cssLenPx(img.style.width || '');
  if (sw) {
    if (h && w) h = (h * sw) / w;
    w = sw;
  }
  if (!h) h = w * 0.75;
  if (w > ctx.textW) {
    h = (h * ctx.textW) / w;
    w = ctx.textW;
  }
  const kind = m[1].toLowerCase() === 'png' ? '\\pngblip' : '\\jpegblip';
  return `{\\pict${kind}\\picw${Math.round(w)}\\pich${Math.round(h)}\\picwgoal${Math.round(w * TW)}\\pichgoal${Math.round(h * TW)}\n${hex(bytes)}}`;
}

function inlineRtf(node: Node, p: RunProps, ctx: Ctx): string {
  let out = '';
  for (let n = node.firstChild; n; n = n.nextSibling) {
    if (n.nodeType === 3) {
      const t = rtfText((n as Text).data.replace(/\r\n?/g, '\n'));
      if (!t) continue;
      const rp = runProps(p, ctx);
      out += rp ? `{${rp} ${t}}` : t;
      continue;
    }
    if (n.nodeType !== 1) continue;
    const el = n as HTMLElement;
    const tag = el.tagName;
    if (tag === 'UL' || tag === 'OL' || tag === 'TABLE') continue;
    if (tag === 'BR') {
      if (el.nextSibling) out += '\\line ';
      continue;
    }
    if (tag === 'IMG') {
      out += imageRtf(el as HTMLImageElement, ctx);
      continue;
    }
    const q = inheritRun(el, p);
    const href = tag === 'A' ? el.getAttribute('href') ?? '' : '';
    if (href && !href.startsWith('#')) out += `{\\field{\\*\\fldinst{HYPERLINK "${rtfText(href).replace(/"/g, '%22')}"}}{\\fldrslt{${inlineRtf(el, q, ctx)}}}}`;
    else out += inlineRtf(el, q, ctx);
  }
  return out;
}

function paraProps(el: HTMLElement | null): string {
  const st = el?.style;
  if (!st) return '';
  let x = '';
  const ta = st.textAlign;
  if (ta === 'center') x += '\\qc';
  else if (ta === 'right') x += '\\qr';
  else if (ta === 'justify') x += '\\qj';
  const mt = st.marginTop ? cssLenPx(st.marginTop) : null;
  const mb = st.marginBottom ? cssLenPx(st.marginBottom) : null;
  const ml = st.marginLeft ? cssLenPx(st.marginLeft) : null;
  const ti = st.textIndent ? cssLenPx(st.textIndent) : null;
  if (mt !== null) x += `\\sb${Math.round(mt * TW)}`;
  if (mb !== null) x += `\\sa${Math.round(mb * TW)}`;
  if (ml) x += `\\li${Math.round(ml * TW)}`;
  if (ti) x += `\\fi${Math.round(ti * TW)}`;
  const lh = st.lineHeight;
  if (lh) {
    if (/^\d+(\.\d+)?$/.test(lh)) x += `\\sl${Math.round(Number(lh) * 240)}\\slmult1`;
    else if (lh.endsWith('%')) x += `\\sl${Math.round((parseFloat(lh) / 100) * 240)}\\slmult1`;
    else {
      const px = cssLenPx(lh);
      if (px) x += `\\sl-${Math.round(px * TW)}\\slmult0`;
    }
  }
  return x;
}

// paragraph styles: [style number, style sheet entry props, run props]
const STYLES: Record<string, [number, string, string, string]> = {
  P: [0, '', '', 'Normal'],
  TITLE: [15, '\\sa80', '\\f1\\fs56\\cf1', 'Title'],
  SUBTITLE: [16, '\\sa200', '\\fs30\\cf2', 'Subtitle'],
  H1: [1, '\\keepn\\sb320\\sa120\\outlinelevel0', '\\f1\\fs40\\cf3', 'heading 1'],
  H2: [2, '\\keepn\\sb240\\sa100\\outlinelevel1', '\\f1\\fs32\\cf4', 'heading 2'],
  H3: [3, '\\keepn\\sb200\\sa80\\outlinelevel2', '\\b\\fs26\\cf5', 'heading 3'],
  H4: [4, '\\keepn\\sb160\\sa60\\outlinelevel3', '\\b\\i\\fs22\\cf5', 'heading 4'],
  BLOCKQUOTE: [17, '\\sb120\\sa120\\li720\\ri720', '\\i\\cf6', 'Quote'],
  PRE: [18, '\\sa0\\sl240\\slmult1', '\\f2\\fs20', 'Code'],
};

const OL_MARK: Record<string, (n: number) => string> = {
  'lower-alpha': (n) => alpha(n),
  'lower-latin': (n) => alpha(n),
  'upper-alpha': (n) => alpha(n).toUpperCase(),
  'upper-latin': (n) => alpha(n).toUpperCase(),
  'lower-roman': (n) => roman(n),
  'upper-roman': (n) => roman(n).toUpperCase(),
};
function alpha(n: number): string {
  let s = '';
  for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(97 + ((n - 1) % 26)) + s;
  return s;
}
function roman(n: number): string {
  const t: [number, string][] = [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']];
  let s = '';
  for (const [v, r] of t) while (n >= v) (s += r), (n -= v);
  return s;
}
const NEST = [(n: number) => String(n), alpha, roman];
const BULLETS = ['\\u8226?', '\\u9702?', '\\u9642?'];

function listRtf(list: HTMLElement, level: number, ctx: Ctx, pb: { v: boolean }, inTable: boolean): string {
  const ordered = list.tagName === 'OL';
  let n = Number(list.getAttribute('start')) || 1;
  const mark = ordered ? OL_MARK[list.style.listStyleType] ?? (level === 0 ? NEST[0] : NEST[level % 3]) : null;
  const ind = 720 * (level + 1);
  let out = '';
  for (const li of Array.from(list.children) as HTMLElement[]) {
    if (li.tagName === 'UL' || li.tagName === 'OL') {
      out += listRtf(li, level + 1, ctx, pb, inTable);
      continue;
    }
    if (li.tagName !== 'LI') continue;
    const m = mark ? rtfText(mark(n++) + '.') : BULLETS[level % 3];
    out += `${pb.v ? '\\page ' : ''}${PARA}${inTable ? '\\intbl' : ''}\\sa40\\li${ind}\\fi-360\\tx${ind}${paraProps(li)} ${m}\\tab ${inlineRtf(li, inheritRun(li, {}), ctx)}\\par\n`;
    pb.v = false;
    for (const sub of Array.from(li.children) as HTMLElement[]) if (sub.tagName === 'UL' || sub.tagName === 'OL') out += listRtf(sub, level + 1, ctx, pb, inTable);
  }
  return out;
}

function tableRtf(t: HTMLTableElement, ctx: Ctx): string {
  const rows = Array.from(t.rows);
  let cols = 0;
  for (const r of rows) cols = Math.max(cols, Array.from(r.cells).reduce((a, c) => a + (c.colSpan || 1), 0));
  if (!cols) return '';
  const colW = Math.floor((ctx.textW * TW) / cols);
  const border = '\\clbrdrt\\brdrs\\brdrw10\\brdrcf8\\clbrdrl\\brdrs\\brdrw10\\brdrcf8\\clbrdrb\\brdrs\\brdrw10\\brdrcf8\\clbrdrr\\brdrs\\brdrw10\\brdrcf8';
  const pending: { left: number; span: number }[] = Array.from({ length: cols }, () => ({ left: 0, span: 1 }));
  let out = '';
  for (const r of rows) {
    let def = `\\trowd\\trgaph100\\trleft0${r.parentElement?.tagName === 'THEAD' ? '\\trhdr' : ''}`;
    let body = '';
    const cells = Array.from(r.cells);
    let ci = 0;
    let g = 0;
    while (g < cols) {
      if (pending[g].left > 0) {
        const span = pending[g].span;
        pending[g].left--;
        g += span;
        def += `\\clvmrg${border}\\cellx${g * colW}`;
        body += `${PARA}\\intbl\\cell\n`;
        continue;
      }
      const c = cells[ci++];
      if (!c) {
        g++;
        def += `${border}\\cellx${g * colW}`;
        body += `${PARA}\\intbl\\cell\n`;
        continue;
      }
      const span = Math.min(c.colSpan || 1, cols - g);
      const rs = c.rowSpan || 1;
      if (rs > 1) pending[g] = { left: rs - 1, span };
      const bg = cssColorToHex(c.style.backgroundColor || '');
      g += span;
      def += `${rs > 1 ? '\\clvmgf' : ''}${border}${bg ? `\\clcbpat${colorId(bg, ctx)}` : ''}\\cellx${g * colW}`;
      let inner = `${PARA}\\intbl${paraProps(c)} ${inlineRtf(c, inheritRun(c, c.tagName === 'TH' ? { b: true } : {}), ctx)}`;
      const lists = Array.from(c.querySelectorAll(':scope > ul, :scope > ol')) as HTMLElement[];
      if (lists.length) {
        inner += '\\par\n';
        for (const l of lists) inner += listRtf(l, 0, ctx, { v: false }, true);
        inner = inner.replace(/\\par\n$/, '');
      }
      body += inner + '\\cell\n';
    }
    out += `${def}\n${body}\\row\n`;
  }
  return out + '\\pard\\plain\n';
}

function hfRtf(kind: 'header' | 'footer', text: string, align: string): string {
  let runs = '';
  for (const part of text.split(/(\{page\}|\{pages\})/)) {
    if (part === '{page}') runs += '{\\field{\\*\\fldinst PAGE}{\\fldrslt 1}}';
    else if (part === '{pages}') runs += '{\\field{\\*\\fldinst NUMPAGES}{\\fldrslt 1}}';
    else if (part) runs += rtfText(part);
  }
  return `{\\${kind}\\pard\\plain${align === 'right' ? '\\qr' : align === 'left' ? '\\ql' : '\\qc'}\\fs20 ${runs}\\par}\n`;
}

export function writeRtf(root: HTMLElement, page: PageSetup): Uint8Array {
  const pw = page.landscape ? page.height : page.width;
  const ph = page.landscape ? page.width : page.height;
  // fonts 0-2 and colours 1-8 are used by the fixed styles above
  const ctx: Ctx = { fonts: ['Calibri', 'Calibri Light', 'Consolas'], colors: ['1f2a44', '5a6378', '1f3d7a', '2b5fb4', '2b4a80', '555555', 'f3f4f6', '808080', 'a0a0a0'], textW: Math.max(96, pw - page.ml - page.mr) };
  let body = '';
  const pb = { v: false };
  const pbr = () => {
    const s = pb.v ? '\\page ' : '';
    pb.v = false;
    return s;
  };
  for (const el of Array.from(root.children) as HTMLElement[]) {
    const t = el.tagName;
    if (t === 'HR') {
      if (el.classList.contains('pb')) {
        if (pb.v) body += '\\page\n';
        pb.v = true;
      } else body += `${pbr()}${PARA}\\brdrb\\brdrs\\brdrw15\\brsp20\\brdrcf9\\sa120\\fs12\\par\n`;
      continue;
    }
    if (t === 'UL' || t === 'OL') {
      body += listRtf(el, 0, ctx, pb, false);
      continue;
    }
    if (t === 'TABLE') {
      body += pbr() + tableRtf(el as HTMLTableElement, ctx);
      continue;
    }
    let key = t in STYLES ? t : 'P';
    if (t === 'P' && el.classList.contains('title')) key = 'TITLE';
    if (t === 'P' && el.classList.contains('subtitle')) key = 'SUBTITLE';
    const [sn, pp, rp] = STYLES[key];
    const head = `${PARA}${sn ? `\\s${sn}` : ''}${'\\sa120\\sl276\\slmult1'}${pp}${paraProps(el)}${rp}`;
    if (t === 'PRE') {
      for (const line of preText(el).split('\n')) body += `${pbr()}${head} ${rtfText(line)}\\par\n`;
      continue;
    }
    body += `${pbr()}${head} ${inlineRtf(el, inheritRun(el, {}), ctx)}\\par\n`;
  }
  if (pb.v) body += '\\page\n';

  const hf = headerFooterText(page);
  const fonttbl = `{\\fonttbl${ctx.fonts.map((f, i) => `{\\f${i}\\fnil ${rtfText(f)};}`).join('')}}`;
  const colortbl = `{\\colortbl;${ctx.colors.map((c) => `\\red${parseInt(c.slice(0, 2), 16)}\\green${parseInt(c.slice(2, 4), 16)}\\blue${parseInt(c.slice(4, 6), 16)};`).join('')}}`;
  const stylesheet = `{\\stylesheet${Object.values(STYLES).map(([n, pp, rp, name]) => `{${n ? `\\s${n}` : ''}${pp}${rp} ${name};}`).join('')}}`;
  const sect =
    `\\paperw${Math.round(pw * TW)}\\paperh${Math.round(ph * TW)}\\margl${Math.round(page.ml * TW)}\\margr${Math.round(page.mr * TW)}\\margt${Math.round(page.mt * TW)}\\margb${Math.round(page.mb * TW)}\\headery708\\footery708${page.landscape ? '\\landscape' : ''}\n` +
    (hf.header ? hfRtf('header', hf.header, hf.headerAlign) : '') +
    (hf.footer ? hfRtf('footer', hf.footer, hf.footerAlign) : '');
  const rtf = `{\\rtf1\\ansi\\ansicpg1252\\deff0\\uc1\n${fonttbl}\n${colortbl}\n${stylesheet}\n{\\*\\generator Pagely;}\\viewkind4\\deftab720\n${sect}${body}}`;
  // all non-ASCII is escaped, so the file is pure ASCII
  const out = new Uint8Array(rtf.length);
  for (let i = 0; i < rtf.length; i++) out[i] = rtf.charCodeAt(i) & 0x7f;
  return out;
}
