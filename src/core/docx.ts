// .docx writer (editor DOM -> OOXML) and reader (OOXML -> HTML for the sanitizer).
// Covers the subset Pagely edits: paragraphs, headings, title/subtitle, quote, code, runs (bold,
// italic, underline, strike, sub/sup, colour, highlight, font, size), links, lists, tables,
// images, page breaks, alignment, indent, spacing, page size/margins, header/footer text.
import { zipSync, unzipSync, strToU8, strFromU8 } from 'fflate';
import { parseXml, child, kids, escText, esc, type XNode } from './xml';
import { findLosses } from './docxloss';
import { type PageSetup, defaultPage, normalizePage, SIZES } from './page';

const TW = 15; // twips per CSS px (1440 / 96)
const EMU = 9525; // EMUs per CSS px

// ====================================================================== shared helpers

export function cssColorToHex(c: string): string | null {
  c = c.trim().toLowerCase();
  let m = /^#([0-9a-f]{6})$/.exec(c);
  if (m) return m[1].toUpperCase();
  m = /^#([0-9a-f]{3})$/.exec(c);
  if (m) return m[1].split('').map((x) => x + x).join('').toUpperCase();
  m = /^rgba?\((\d+),\s*(\d+),\s*(\d+)(?:,\s*([\d.]+))?\)$/.exec(c);
  if (m) {
    if (m[4] !== undefined && Number(m[4]) === 0) return null;
    return [m[1], m[2], m[3]].map((v) => Math.min(255, Number(v)).toString(16).padStart(2, '0')).join('').toUpperCase();
  }
  const named: Record<string, string> = { black: '000000', white: 'FFFFFF', red: 'FF0000', green: '008000', blue: '0000FF', yellow: 'FFFF00', gray: '808080', grey: '808080', orange: 'FFA500', purple: '800080' };
  return named[c] ?? null;
}

/** CSS length to px (pt, px, cm, in, em relative to 16px). */
export function cssLenPx(v: string, emBase = 16): number | null {
  const m = /^(-?\d+(?:\.\d+)?)(px|pt|cm|mm|in|em|rem|%)?$/.exec(v.trim());
  if (!m) return null;
  const n = Number(m[1]);
  switch (m[2]) {
    case 'pt': return (n * 4) / 3;
    case 'cm': return (n * 96) / 2.54;
    case 'mm': return (n * 96) / 25.4;
    case 'in': return n * 96;
    case 'em':
    case 'rem': return n * emBase;
    case '%': return (n / 100) * emBase;
    default: return n;
  }
}

const KEYWORD_SIZES: Record<string, number> = { 'xx-small': 7, 'x-small': 7.5, small: 10, medium: 12, large: 13.5, 'x-large': 18, 'xx-large': 24, 'xxx-large': 36 };

/** font-size CSS value to points. */
export function fontSizePt(v: string, basePt = 11): number | null {
  v = v.trim();
  if (KEYWORD_SIZES[v]) return KEYWORD_SIZES[v];
  if (v.endsWith('%')) return (parseFloat(v) / 100) * basePt;
  if (v.endsWith('em')) return parseFloat(v) * basePt;
  const px = cssLenPx(v);
  return px === null ? null : (px * 3) / 4;
}

// ====================================================================== writer

export interface RunProps {
  b?: boolean;
  i?: boolean;
  u?: boolean;
  s?: boolean;
  va?: 'superscript' | 'subscript';
  color?: string;
  shd?: string;
  font?: string;
  sz?: number; // points
  code?: boolean;
}

interface WriteCtx {
  rels: string[]; // relationship xml entries (beyond fixed ones)
  media: Record<string, Uint8Array>;
  nextRel: number;
  imgCount: number;
  numDefs: string[]; // abstractNum xml
  nums: string[]; // num xml
  nextNum: number;
  bulletNum: number;
  links: Map<string, string>;
  maxImgW: number;
}

const STYLE_FOR: Record<string, string> = { H1: 'Heading1', H2: 'Heading2', H3: 'Heading3', H4: 'Heading4', BLOCKQUOTE: 'Quote', PRE: 'Code' };

function runPropsXml(p: RunProps): string {
  let x = '';
  if (p.code) x += '<w:rFonts w:ascii="Consolas" w:hAnsi="Consolas" w:cs="Consolas"/>';
  else if (p.font) {
    const f = esc(p.font);
    x += `<w:rFonts w:ascii="${f}" w:hAnsi="${f}" w:cs="${f}" w:eastAsia="${f}"/>`;
  }
  if (p.b) x += '<w:b/><w:bCs/>';
  if (p.i) x += '<w:i/><w:iCs/>';
  if (p.s) x += '<w:strike/>';
  if (p.color) x += `<w:color w:val="${p.color}"/>`;
  if (p.sz) {
    const hp = Math.max(2, Math.min(3276, Math.round(p.sz * 2)));
    x += `<w:sz w:val="${hp}"/><w:szCs w:val="${hp}"/>`;
  }
  if (p.u) x += '<w:u w:val="single"/>';
  if (p.shd) x += `<w:shd w:val="clear" w:color="auto" w:fill="${p.shd}"/>`;
  if (p.va) x += `<w:vertAlign w:val="${p.va}"/>`;
  return x ? `<w:rPr>${x}</w:rPr>` : '';
}

function textRun(text: string, p: RunProps): string {
  const rpr = runPropsXml(p);
  // split on tabs and newlines so they become real tab / break elements
  let out = '';
  const parts = text.split(/(\t|\n)/);
  for (const part of parts) {
    if (!part) continue;
    if (part === '\t') out += `<w:r>${rpr}<w:tab/></w:r>`;
    else if (part === '\n') out += `<w:r>${rpr}<w:br/></w:r>`;
    else out += `<w:r>${rpr}<w:t xml:space="preserve">${escText(part)}</w:t></w:r>`;
  }
  return out;
}

function styleOf(el: Element): CSSStyleDeclaration {
  return (el as HTMLElement).style;
}

export function inheritRun(el: Element, p: RunProps): RunProps {
  const q: RunProps = { ...p };
  const t = el.tagName;
  if (t === 'B' || t === 'STRONG') q.b = true;
  if (t === 'I' || t === 'EM') q.i = true;
  if (t === 'U') q.u = true;
  if (t === 'S' || t === 'STRIKE') q.s = true;
  if (t === 'SUB') q.va = 'subscript';
  if (t === 'SUP') q.va = 'superscript';
  if (t === 'CODE') q.code = true;
  if (t === 'A') {
    q.u = true;
    q.color ??= '0563C1';
  }
  const st = styleOf(el);
  if (st) {
    const fw = st.fontWeight;
    if (fw === 'bold' || Number(fw) >= 600) q.b = true;
    else if (fw === 'normal' || (fw && Number(fw) < 600)) q.b = false;
    if (st.fontStyle === 'italic') q.i = true;
    else if (st.fontStyle === 'normal') q.i = false;
    const tdl = st.textDecorationLine || st.textDecoration;
    if (tdl) {
      if (tdl.includes('underline')) q.u = true;
      if (tdl.includes('line-through')) q.s = true;
    }
    if (st.verticalAlign === 'super') q.va = 'superscript';
    if (st.verticalAlign === 'sub') q.va = 'subscript';
    if (st.color) q.color = cssColorToHex(st.color) ?? q.color;
    if (st.backgroundColor && !/^(P|LI|TD|TH|H[1-4]|BLOCKQUOTE|PRE)$/.test(t)) {
      const c = cssColorToHex(st.backgroundColor);
      if (c) q.shd = c;
    }
    if (st.fontFamily) q.font = st.fontFamily.split(',')[0].replace(/['"]/g, '').trim() || q.font;
    if (st.fontSize) q.sz = fontSizePt(st.fontSize, p.sz ?? 11) ?? q.sz;
  }
  return q;
}

function imageXml(img: HTMLImageElement, ctx: WriteCtx): string {
  const m = /^data:image\/(png|jpe?g|gif|webp|bmp);base64,(.*)$/i.exec(img.getAttribute('src') ?? '');
  if (!m) return '';
  let bytes: Uint8Array;
  try {
    const bin = atob(m[2]);
    bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  } catch {
    return '';
  }
  const extn = m[1].toLowerCase() === 'jpg' ? 'jpeg' : m[1].toLowerCase();
  const id = ++ctx.imgCount;
  const name = `image${id}.${extn}`;
  ctx.media[name] = bytes;
  const rid = `rId${ctx.nextRel++}`;
  ctx.rels.push(`<Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/${name}"/>`);
  let w = Number(img.getAttribute('width')) || img.width || img.naturalWidth || 300;
  let h = Number(img.getAttribute('height')) || img.height || img.naturalHeight || 0;
  const sw = cssLenPx(img.style.width || '');
  if (sw) {
    if (h && w) h = (h * sw) / w;
    w = sw;
  }
  if (!h) h = w * 0.75;
  if (w > ctx.maxImgW) {
    h = (h * ctx.maxImgW) / w;
    w = ctx.maxImgW;
  }
  const cx = Math.round(w * EMU);
  const cy = Math.round(h * EMU);
  return (
    `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${id}" name="Picture ${id}" descr="${esc(img.getAttribute('alt') ?? '')}"/>` +
    `<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
    `<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="${id}" name="${name}"/><pic:cNvPicPr/></pic:nvPicPr>` +
    `<pic:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
    `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
  );
}

/** Inline content of a block as w:r / w:hyperlink xml. Nested lists/tables are skipped (handled by caller). */
/** True when nothing follows `n` in its paragraph, item or cell (it may sit deep in inline elements). */
function endsBlock(n: Node): boolean {
  for (let e: Node | null = n; e; e = e.parentNode) {
    if (e.nextSibling) return /^(UL|OL)$/.test(e.nextSibling.nodeName);
    if (!e.parentNode || /^(P|H[1-4]|BLOCKQUOTE|PRE|LI|TD|TH|DIV)$/.test(e.parentNode.nodeName)) return true;
  }
  return true;
}

function inlineXml(node: Node, p: RunProps, ctx: WriteCtx): string {
  let out = '';
  for (let n = node.firstChild; n; n = n.nextSibling) {
    if (n.nodeType === 3) {
      out += textRun((n as Text).data.replace(/ /g, ' ').replace(/\r\n?/g, '\n'), p); // newlines show as line breaks in the editor (pre-wrap), so they are breaks in Word too
      continue;
    }
    if (n.nodeType !== 1) continue;
    const el = n as HTMLElement;
    const t = el.tagName;
    if (t === 'UL' || t === 'OL' || t === 'TABLE') continue;
    if (t === 'BR') {
      // a trailing <br> only keeps an empty line open in the editor
      if (!endsBlock(el)) out += '<w:r><w:br/></w:r>';
      continue;
    }
    if (t === 'IMG') {
      out += imageXml(el as HTMLImageElement, ctx);
      continue;
    }
    const q = inheritRun(el, p);
    if (t === 'A') {
      const href = el.getAttribute('href') ?? '';
      if (href.startsWith('#') || !href) {
        out += inlineXml(el, q, ctx);
        continue;
      }
      let rid = ctx.links.get(href);
      if (!rid) {
        rid = `rId${ctx.nextRel++}`;
        ctx.links.set(href, rid);
        ctx.rels.push(`<Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${esc(href)}" TargetMode="External"/>`);
      }
      out += `<w:hyperlink r:id="${rid}">${inlineXml(el, q, ctx)}</w:hyperlink>`;
      continue;
    }
    out += inlineXml(el, q, ctx);
  }
  return out;
}

function paraPropsXml(el: HTMLElement | null, extra: { style?: string; num?: [number, number]; pageBreakBefore?: boolean; inTable?: boolean }): string {
  let x = '';
  if (extra.style) x += `<w:pStyle w:val="${extra.style}"/>`;
  if (extra.pageBreakBefore) x += '<w:pageBreakBefore/>';
  if (extra.num) x += `<w:numPr><w:ilvl w:val="${extra.num[1]}"/><w:numId w:val="${extra.num[0]}"/></w:numPr>`;
  const st = el?.style;
  if (st) {
    const sp: string[] = [];
    const mt = st.marginTop ? cssLenPx(st.marginTop) : null;
    const mb = st.marginBottom ? cssLenPx(st.marginBottom) : null;
    if (mt !== null) sp.push(`w:before="${Math.round(mt * TW)}"`);
    if (mb !== null) sp.push(`w:after="${Math.round(mb * TW)}"`);
    const lh = st.lineHeight;
    if (lh) {
      if (/^\d+(\.\d+)?$/.test(lh)) sp.push(`w:line="${Math.round(Number(lh) * 240)}" w:lineRule="auto"`);
      else if (lh.endsWith('%')) sp.push(`w:line="${Math.round((parseFloat(lh) / 100) * 240)}" w:lineRule="auto"`);
      else {
        const px = cssLenPx(lh);
        if (px) sp.push(`w:line="${Math.round(px * TW)}" w:lineRule="exact"`);
      }
    }
    if (sp.length) x += `<w:spacing ${sp.join(' ')}/>`;
    const ml = st.marginLeft ? cssLenPx(st.marginLeft) : null;
    const ti = st.textIndent ? cssLenPx(st.textIndent) : null;
    if ((ml && !extra.num) || ti) {
      let ind = '';
      if (ml && !extra.num) ind += ` w:left="${Math.round(ml * TW)}"`;
      if (ti) ind += ti > 0 ? ` w:firstLine="${Math.round(ti * TW)}"` : ` w:hanging="${Math.round(-ti * TW)}"`;
      x += `<w:ind${ind}/>`;
    }
    if (extra.num && sp.some((s) => /before|after/.test(s))) x += '<w:contextualSpacing w:val="0"/>'; // the list style hides spacing between items
    const ta = st.textAlign;
    const jc = ta === 'center' ? 'center' : ta === 'right' ? 'right' : ta === 'justify' ? 'both' : ta === 'left' ? 'left' : '';
    if (jc) x += `<w:jc w:val="${jc}"/>`;
  }
  return x ? `<w:pPr>${x}</w:pPr>` : '';
}

const OL_FORMATS: Record<string, string> = { decimal: 'decimal', 'lower-alpha': 'lowerLetter', 'lower-latin': 'lowerLetter', 'upper-alpha': 'upperLetter', 'upper-latin': 'upperLetter', 'lower-roman': 'lowerRoman', 'upper-roman': 'upperRoman' };
const LEVEL_FMTS = ['decimal', 'lowerLetter', 'lowerRoman'];
const BULLETS = ['•', '◦', '▪'];

function abstractNumXml(id: number, ordered: boolean, firstFmt?: string, start = 1): string {
  let lv = '';
  for (let i = 0; i < 9; i++) {
    const ind = `<w:pPr><w:ind w:left="${720 * (i + 1)}" w:hanging="360"/></w:pPr>`;
    if (ordered) {
      const fmt = i === 0 && firstFmt ? firstFmt : LEVEL_FMTS[i % 3];
      lv += `<w:lvl w:ilvl="${i}"><w:start w:val="${i === 0 ? start : 1}"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="%${i + 1}."/><w:lvlJc w:val="left"/>${ind}</w:lvl>`;
    } else {
      lv += `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="${BULLETS[i % 3]}"/><w:lvlJc w:val="left"/>${ind}<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/></w:rPr></w:lvl>`;
    }
  }
  return `<w:abstractNum w:abstractNumId="${id}"><w:multiLevelType w:val="hybridMultilevel"/>${lv}</w:abstractNum>`;
}

function newNum(ctx: WriteCtx, ordered: boolean, fmt?: string, start = 1): number {
  const id = ctx.nextNum++;
  ctx.numDefs.push(abstractNumXml(id, ordered, fmt, start));
  ctx.nums.push(`<w:num w:numId="${id}"><w:abstractNumId w:val="${id}"/></w:num>`);
  return id;
}

function listXml(list: HTMLElement, level: number, ctx: WriteCtx, numId: number | null, pbBefore: { v: boolean }): string {
  const ordered = list.tagName === 'OL';
  let id = numId;
  if (id === null || ordered) {
    if (ordered) {
      const fmt = OL_FORMATS[list.style.listStyleType] ?? (level === 0 ? 'decimal' : undefined);
      const start = Number(list.getAttribute('start')) || 1;
      id = newNum(ctx, true, fmt, start);
    } else id = ctx.bulletNum || (ctx.bulletNum = newNum(ctx, false));
  }
  let out = '';
  for (const li of Array.from(list.children)) {
    if (li.tagName === 'UL' || li.tagName === 'OL') {
      // a list directly inside a list (browser indent) is one level deeper
      out += listXml(li as HTMLElement, level + 1, ctx, li.tagName === 'UL' ? ctx.bulletNum || null : null, pbBefore);
      continue;
    }
    if (li.tagName !== 'LI') continue;
    const runs = inlineXml(li, inheritRun(li, {}), ctx);
    out += `<w:p>${paraPropsXml(li as HTMLElement, { style: 'ListParagraph', num: [ordered ? id : ctx.bulletNum, Math.min(8, level)], pageBreakBefore: pbBefore.v })}${runs}</w:p>`;
    pbBefore.v = false;
    for (const sub of Array.from(li.children)) {
      if (sub.tagName === 'UL' || sub.tagName === 'OL') out += listXml(sub as HTMLElement, level + 1, ctx, sub.tagName === 'UL' ? ctx.bulletNum || null : null, pbBefore);
    }
  }
  return out;
}

/** The shading Pagely draws behind header cells. */
const HEAD_FILL = 'F2F4F7';

function tableXml(t: HTMLTableElement, ctx: WriteCtx, textW: number): string {
  const rows = Array.from(t.rows);
  // grid size from the widest row (sum of colspans)
  let cols = 0;
  for (const r of rows) cols = Math.max(cols, Array.from(r.cells).reduce((a, c) => a + (c.colSpan || 1), 0));
  if (!cols) return '';
  const colW = Math.floor((textW * TW) / cols);
  // rowspans: track remaining vertical merges per grid column
  const pending: { left: number; span: number }[] = Array.from({ length: cols }, () => ({ left: 0, span: 1 }));
  let x = `<w:tbl><w:tblPr><w:tblW w:w="${colW * cols}" w:type="dxa"/><w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((s) => `<w:${s} w:val="single" w:sz="4" w:space="0" w:color="808080"/>`).join('')}</w:tblBorders><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="100" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>`;
  for (let i = 0; i < cols; i++) x += `<w:gridCol w:w="${colW}"/>`;
  x += '</w:tblGrid>';
  for (const r of rows) {
    x += `<w:tr>${r.parentElement?.tagName === 'THEAD' ? '<w:trPr><w:tblHeader/></w:trPr>' : ''}`;
    const cells = Array.from(r.cells);
    let ci = 0;
    let g = 0;
    while (g < cols) {
      if (pending[g].left > 0) {
        const span = pending[g].span;
        x += `<w:tc><w:tcPr><w:tcW w:w="${colW * span}" w:type="dxa"/>${span > 1 ? `<w:gridSpan w:val="${span}"/>` : ''}<w:vMerge/></w:tcPr><w:p/></w:tc>`;
        pending[g].left--;
        g += span;
        continue;
      }
      const c = cells[ci++];
      if (!c) {
        x += `<w:tc><w:tcPr><w:tcW w:w="${colW}" w:type="dxa"/></w:tcPr><w:p/></w:tc>`;
        g++;
        continue;
      }
      const span = Math.min(c.colSpan || 1, cols - g);
      const rs = c.rowSpan || 1;
      if (rs > 1) pending[g] = { left: rs - 1, span };
      const head = c.tagName === 'TH';
      const bg = cssColorToHex(c.style.backgroundColor || '') ?? (head ? HEAD_FILL : null);
      // a cell is a sequence of text and lists; each text part is one paragraph
      let content = '';
      let part: HTMLElement | null = null;
      const closePart = () => {
        if (part) content += `<w:p>${paraPropsXml(c, {})}${inlineXml(part, inheritRun(c, head ? { b: true } : {}), ctx)}</w:p>`;
        part = null;
      };
      for (const n of Array.from(c.childNodes)) {
        if (n.nodeName === 'UL' || n.nodeName === 'OL') {
          closePart();
          // items look like their cell unless they say otherwise; Word needs that on each one
          const list = n.cloneNode(true) as HTMLElement;
          for (const li of Array.from(list.querySelectorAll('li'))) {
            li.style.textAlign ||= c.style.textAlign;
            li.style.lineHeight ||= c.style.lineHeight;
          }
          content += listXml(list, 0, ctx, null, { v: false });
        } else (part ??= c.cloneNode(false) as HTMLElement).append(n.cloneNode(true));
      }
      closePart();
      content ||= '<w:p/>';
      x += `<w:tc><w:tcPr><w:tcW w:w="${colW * span}" w:type="dxa"/>${span > 1 ? `<w:gridSpan w:val="${span}"/>` : ''}${rs > 1 ? '<w:vMerge w:val="restart"/>' : ''}${bg ? `<w:shd w:val="clear" w:color="auto" w:fill="${bg}"/>` : ''}</w:tcPr>${content}</w:tc>`;
      g += span;
    }
    x += '</w:tr>';
  }
  return x + '</w:tbl>';
}

function hfXml(kind: 'hdr' | 'ftr', text: string, align: 'center' | 'right' | 'left'): string {
  const tag = kind === 'hdr' ? 'w:hdr' : 'w:ftr';
  let runs = '';
  for (const part of text.split(/(\{page\}|\{pages\})/)) {
    if (!part) continue;
    if (part === '{page}' || part === '{pages}') runs += `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${part === '{page}' ? 'PAGE' : 'NUMPAGES'} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`;
    else runs += textRun(part, {});
  }
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><${tag} xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:p><w:pPr><w:jc w:val="${align}"/></w:pPr>${runs}</w:p></${tag}>`;
}

/** Header/footer text including the page-number option. */
export function headerFooterText(page: PageSetup): { header: string; headerAlign: 'left' | 'center' | 'right'; footer: string; footerAlign: 'left' | 'center' | 'right' } {
  let header = page.header;
  let footer = page.footer;
  let headerAlign: 'left' | 'center' | 'right' = 'center';
  let footerAlign: 'left' | 'center' | 'right' = 'center';
  if (/\{page\}/.test(header + footer)) {
    /* the text already contains the page number */
  } else if (page.pageNumbers === 'top-right') {
    header = header ? `${header}    {page}` : '{page}';
    headerAlign = header === '{page}' ? 'right' : 'center';
  } else if (page.pageNumbers === 'bottom-center') footer = footer ? `${footer}    {page}` : '{page}';
  else if (page.pageNumbers === 'bottom-right') {
    footer = footer ? `${footer}    {page}` : '{page}';
    footerAlign = footer === '{page}' ? 'right' : 'center';
  }
  return { header, headerAlign, footer, footerAlign };
}

const STYLES_XML = (() => {
  const st = (id: string, name: string, ppr: string, rpr: string, extra = '') =>
    `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${name}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>${extra}<w:pPr>${ppr}</w:pPr><w:rPr>${rpr}</w:rPr></w:style>`;
  const font = (f: string) => `<w:rFonts w:ascii="${f}" w:hAnsi="${f}" w:cs="${f}"/>`;
  const sz = (pt: number) => `<w:sz w:val="${pt * 2}"/><w:szCs w:val="${pt * 2}"/>`;
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">` +
    `<w:docDefaults><w:rPrDefault><w:rPr>${font('Calibri')}${sz(11)}<w:lang w:val="en-US"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>` +
    `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>` +
    st('Title', 'Title', '<w:spacing w:after="80"/>', `${font('Calibri Light')}<w:color w:val="1F2A44"/>${sz(28)}`) +
    st('Subtitle', 'Subtitle', '<w:spacing w:after="200"/>', `<w:color w:val="5A6378"/>${sz(15)}`) +
    st('Heading1', 'heading 1', '<w:keepNext/><w:spacing w:before="320" w:after="120"/><w:outlineLvl w:val="0"/>', `${font('Calibri Light')}<w:color w:val="1F3D7A"/>${sz(20)}`) +
    st('Heading2', 'heading 2', '<w:keepNext/><w:spacing w:before="240" w:after="100"/><w:outlineLvl w:val="1"/>', `${font('Calibri Light')}<w:color w:val="2B5FB4"/>${sz(16)}`) +
    st('Heading3', 'heading 3', '<w:keepNext/><w:spacing w:before="200" w:after="80"/><w:outlineLvl w:val="2"/>', `<w:b/><w:color w:val="2B4A80"/>${sz(13)}`) +
    st('Heading4', 'heading 4', '<w:keepNext/><w:spacing w:before="160" w:after="60"/><w:outlineLvl w:val="3"/>', `<w:b/><w:i/><w:color w:val="2B4A80"/>${sz(11)}`) +
    st('Quote', 'Quote', '<w:spacing w:before="120" w:after="120"/><w:ind w:left="720" w:right="720"/>', '<w:i/><w:color w:val="555555"/>') +
    st('Code', 'Code', '<w:shd w:val="clear" w:color="auto" w:fill="F3F4F6"/><w:spacing w:after="0" w:line="240" w:lineRule="auto"/>', `${font('Consolas')}${sz(10)}`) +
    st('ListParagraph', 'List Paragraph', '<w:spacing w:after="40"/><w:contextualSpacing/>', '') +
    `<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style>` +
    `<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>` +
    `</w:styles>`
  );
})();

/** Main-part content types: a normal document and a template differ only here. */
const MAIN_TYPE: Record<DocxKind, string> = {
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml',
  dotx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml',
};
export type DocxKind = 'docx' | 'dotx';

/** Builds a .docx (or .dotx template) from the editor root element (its children are blocks). */
export function writeDocx(root: HTMLElement, page: PageSetup, kind: DocxKind = 'docx'): Uint8Array {
  return zipSync(docxParts(root, page, kind), { level: 6 });
}

/** Word XML Document (.xml, "Flat OPC"): the same parts as a .docx in one XML file, no zip. */
export function writeFlatOpc(root: HTMLElement, page: PageSetup): Uint8Array {
  const files = docxParts(root, page, 'docx');
  const ct = strFromU8(files['[Content_Types].xml']);
  const defaults: Record<string, string> = {};
  const overrides: Record<string, string> = {};
  for (const m of ct.matchAll(/<Default Extension="([^"]+)" ContentType="([^"]+)"\/>/g)) defaults[m[1]] = m[2];
  for (const m of ct.matchAll(/<Override PartName="([^"]+)" ContentType="([^"]+)"\/>/g)) overrides[m[1]] = m[2];
  let out = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<?mso-application progid="Word.Document"?>\n<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">';
  for (const [name, bytes] of Object.entries(files)) {
    if (name === '[Content_Types].xml') continue;
    const type = overrides['/' + name] ?? defaults[name.split('.').pop() ?? ''] ?? 'application/octet-stream';
    if (/xml$/.test(type)) {
      const xml = strFromU8(bytes).replace(/^<\?xml[^>]*\?>/, '');
      out += `<pkg:part pkg:name="/${name}" pkg:contentType="${type}"${name.endsWith('.rels') ? ' pkg:padding="256"' : ''}><pkg:xmlData>${xml}</pkg:xmlData></pkg:part>`;
    } else {
      out += `<pkg:part pkg:name="/${name}" pkg:contentType="${type}" pkg:compression="store"><pkg:binaryData>${toBase64(bytes).replace(/.{76}/g, '$&\n')}</pkg:binaryData></pkg:part>`;
    }
  }
  return strToU8(out + '</pkg:package>');
}

export function toBase64(bytes: Uint8Array): string {
  let bin = '';
  for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  return btoa(bin);
}

function docxParts(root: HTMLElement, page: PageSetup, kind: DocxKind): Record<string, Uint8Array> {
  const pw = page.landscape ? page.height : page.width;
  const ph = page.landscape ? page.width : page.height;
  const textW = Math.max(96, pw - page.ml - page.mr);
  const ctx: WriteCtx = { rels: [], media: {}, nextRel: 10, imgCount: 0, numDefs: [], nums: [], nextNum: 1, bulletNum: 0, links: new Map(), maxImgW: textW };
  let body = '';
  const pb = { v: false };
  for (const el of Array.from(root.children) as HTMLElement[]) {
    const t = el.tagName;
    if (t === 'HR') {
      if (el.classList.contains('pb')) {
        // two breaks in a row (a blank page): the first one needs its own paragraph
        if (pb.v) body += '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
        pb.v = true;
      } else {
        body += `<w:p><w:pPr>${pb.v ? '<w:pageBreakBefore/>' : ''}<w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="A0A0A0"/></w:pBdr></w:pPr></w:p>`;
        pb.v = false;
      }
      continue;
    }
    if (t === 'UL' || t === 'OL') {
      body += listXml(el, 0, ctx, null, pb);
      continue;
    }
    if (t === 'TABLE') {
      if (pb.v) body += '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
      pb.v = false;
      body += tableXml(el as HTMLTableElement, ctx, textW);
      continue;
    }
    let style = STYLE_FOR[t];
    if (t === 'P' && el.classList.contains('title')) style = 'Title';
    if (t === 'P' && el.classList.contains('subtitle')) style = 'Subtitle';
    if (t === 'PRE') {
      // one paragraph with line breaks, so a code block stays one block when it is opened again
      body += `<w:p>${paraPropsXml(el, { style: 'Code', pageBreakBefore: pb.v })}${inlineXml(el, {}, ctx)}</w:p>`;
      pb.v = false;
      continue;
    }
    body += `<w:p>${paraPropsXml(el, { style, pageBreakBefore: pb.v })}${inlineXml(el, inheritRun(el, {}), ctx)}</w:p>`;
    pb.v = false;
  }
  if (pb.v) body += '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';

  const hf = headerFooterText(page);
  const files: Record<string, Uint8Array> = {};
  let sectRefs = '';
  if (hf.header) {
    files['word/header1.xml'] = strToU8(hfXml('hdr', hf.header, hf.headerAlign));
    ctx.rels.push(`<Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>`);
    sectRefs += '<w:headerReference w:type="default" r:id="rId5"/>';
  }
  if (hf.footer) {
    files['word/footer1.xml'] = strToU8(hfXml('ftr', hf.footer, hf.footerAlign));
    ctx.rels.push(`<Relationship Id="rId6" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>`);
    sectRefs += '<w:footerReference w:type="default" r:id="rId6"/>';
  }
  const sect = `<w:sectPr>${sectRefs}<w:pgSz w:w="${Math.round(pw * TW)}" w:h="${Math.round(ph * TW)}"${page.landscape ? ' w:orient="landscape"' : ''}/><w:pgMar w:top="${Math.round(page.mt * TW)}" w:right="${Math.round(page.mr * TW)}" w:bottom="${Math.round(page.mb * TW)}" w:left="${Math.round(page.ml * TW)}" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>`;
  const docXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
    `<w:body>${body || '<w:p/>'}${sect}</w:body></w:document>`;
  const numbering = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${ctx.numDefs.join('')}${ctx.nums.join('')}</w:numbering>`;
  const mediaTypes = new Set(Object.keys(ctx.media).map((n) => n.split('.').pop()!));
  const ct =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>` +
    Array.from(mediaTypes).map((e) => `<Default Extension="${e}" ContentType="image/${e}"/>`).join('') +
    `<Override PartName="/word/document.xml" ContentType="${MAIN_TYPE[kind]}"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/><Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>` +
    (hf.header ? '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>' : '') +
    (hf.footer ? '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>' : '') +
    `<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>`;
  const docRels =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>` +
    ctx.rels.join('') +
    `</Relationships>`;
  const now = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
  files['[Content_Types].xml'] = strToU8(ct);
  files['_rels/.rels'] = strToU8(
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>`,
  );
  files['docProps/core.xml'] = strToU8(
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:creator>Pagely</dc:creator><dcterms:created xsi:type="dcterms:W3CDTF">${now}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified></cp:coreProperties>`,
  );
  files['docProps/app.xml'] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Pagely</Application></Properties>`);
  files['word/document.xml'] = strToU8(docXml);
  files['word/styles.xml'] = strToU8(STYLES_XML);
  files['word/numbering.xml'] = strToU8(numbering);
  files['word/settings.xml'] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:defaultTabStop w:val="720"/><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`);
  files['word/_rels/document.xml.rels'] = strToU8(docRels);
  for (const [n, b] of Object.entries(ctx.media)) files['word/media/' + n] = b;
  return files;
}

// ====================================================================== reader

const MAX_UNZIPPED = 300 * 1024 * 1024;
const HIGHLIGHT: Record<string, string> = { yellow: '#ffff00', green: '#00ff00', cyan: '#00ffff', magenta: '#ff00ff', blue: '#0000ff', red: '#ff0000', darkBlue: '#000080', darkCyan: '#008080', darkGreen: '#008000', darkMagenta: '#800080', darkRed: '#800000', darkYellow: '#808000', darkGray: '#808080', lightGray: '#c0c0c0', black: '#000000', white: '#ffffff' };

const escHtml = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const attr = (n: XNode | undefined, a: string): string | undefined => n?.attrs['w:' + a] ?? n?.attrs[a];
const onOff = (n: XNode | undefined): boolean => !!n && !['0', 'false', 'off'].includes(attr(n, 'val') ?? 'true');

export interface DocxResult {
  html: string;
  page: PageSetup;
  lost: string[]; // what the file has that Pagely cannot keep, in words for the user
}

interface ReadCtx {
  files: Record<string, Uint8Array>;
  rels: Record<string, { target: string; external: boolean }>;
  numFmt: (numId: string, ilvl: number) => { ordered: boolean; fmt: string; start: number };
  styleKind: Record<string, string>; // styleId -> tag hint
  styleRun: Record<string, XNode | undefined>; // character-ish run props of paragraph styles (bold etc.)
  baseCss: string[]; // document default font/size when they differ from Pagely's (Calibri 11)
}

function runCss(rpr: XNode | undefined): { css: string[]; tags: string[] } {
  const css: string[] = [];
  const tags: string[] = [];
  if (!rpr) return { css, tags };
  if (onOff(child(rpr, 'b'))) tags.push('b');
  if (onOff(child(rpr, 'i'))) tags.push('i');
  const u = child(rpr, 'u');
  if (u && attr(u, 'val') !== 'none') tags.push('u');
  if (onOff(child(rpr, 'strike')) || onOff(child(rpr, 'dstrike'))) tags.push('s');
  const va = attr(child(rpr, 'vertAlign'), 'val');
  if (va === 'superscript') tags.push('sup');
  if (va === 'subscript') tags.push('sub');
  const color = attr(child(rpr, 'color'), 'val');
  if (color && /^[0-9a-f]{6}$/i.test(color)) css.push(`color: #${color.toLowerCase()}`);
  const hl = attr(child(rpr, 'highlight'), 'val');
  const fill = attr(child(rpr, 'shd'), 'fill');
  if (hl && HIGHLIGHT[hl]) css.push(`background-color: ${HIGHLIGHT[hl]}`);
  else if (fill && /^[0-9a-f]{6}$/i.test(fill)) css.push(`background-color: #${fill.toLowerCase()}`);
  const fonts = child(rpr, 'rFonts');
  const font = attr(fonts, 'ascii') ?? attr(fonts, 'hAnsi');
  if (font && !/[;{}<>"]/.test(font)) css.push(`font-family: '${font.replace(/'/g, '')}'`);
  const sz = Number(attr(child(rpr, 'sz'), 'val'));
  if (sz > 0) css.push(`font-size: ${sz / 2}pt`);
  return { css, tags };
}

function wrapRun(text: string, rpr: XNode | undefined): string {
  const { css, tags } = runCss(rpr);
  let s = text;
  for (const t of tags) s = `<${t}>${s}</${t}>`;
  if (css.length) s = `<span style="${escHtml(css.join('; '))}">${s}</span>`;
  return s;
}

/** The picture file a drawing shows, or null when there is none Pagely can read. */
function drawingPicture(d: XNode, ctx: Pick<ReadCtx, 'files' | 'rels'>): { bytes: Uint8Array; mime: string; cx: number; cy: number } | null {
  // find a:blip r:embed and wp:extent anywhere below
  let rid = '';
  let cx = 0;
  let cy = 0;
  const walk = (n: XNode) => {
    if (n.tag === 'blip') rid = n.attrs['r:embed'] ?? rid;
    if (n.tag === 'extent' && !cx) {
      cx = Number(n.attrs.cx) || 0;
      cy = Number(n.attrs.cy) || 0;
    }
    n.children.forEach(walk);
  };
  walk(d);
  const rel = ctx.rels[rid];
  if (!rel || rel.external) return null;
  const path = resolvePath('word/', rel.target);
  const bytes = ctx.files[path];
  if (!bytes) return null;
  const extn = (path.split('.').pop() ?? '').toLowerCase();
  const mime = extn === 'jpg' || extn === 'jpeg' ? 'jpeg' : ['png', 'gif', 'bmp', 'webp'].includes(extn) ? extn : '';
  return mime ? { bytes, mime, cx, cy } : null;
}

function imageFromDrawing(d: XNode, ctx: ReadCtx): string {
  const pic = drawingPicture(d, ctx);
  if (!pic) return '';
  const { bytes, mime, cx, cy } = pic;
  let bin = '';
  for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  const w = cx ? Math.round(cx / EMU) : 0;
  const h = cy ? Math.round(cy / EMU) : 0;
  return `<img src="data:image/${mime};base64,${btoa(bin)}"${w ? ` width="${w}"` : ''}${h ? ` height="${h}"` : ''}>`;
}

function resolvePath(base: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const parts = (base + target).split('/');
  const out: string[] = [];
  for (const p of parts) {
    if (p === '..') out.pop();
    else if (p && p !== '.') out.push(p);
  }
  return out.join('/');
}

interface ParaOut {
  html: string;
  pageBreakAfter: boolean;
  pageBreakBefore: boolean;
}

/** Inline content of a w:p (runs, hyperlinks, fields). */
function paraInline(p: XNode, ctx: ReadCtx, out: ParaOut, styleRpr?: XNode): string {
  let s = '';
  let inFieldInstr = 0; // complex field state: 1 = reading instruction, 2 = showing result
  const runs = (nodes: XNode[], linkHref?: string): string => {
    let r = '';
    for (const n of nodes) {
      if (n.tag === 'r') {
        const rpr = child(n, 'rPr');
        let text = '';
        for (const c of n.children) {
          if (c.tag === 'fldChar') {
            const t = attr(c, 'fldCharType');
            if (t === 'begin') inFieldInstr = 1;
            else if (t === 'separate') inFieldInstr = 2;
            else if (t === 'end') inFieldInstr = 0;
          } else if (c.tag === 't' && inFieldInstr !== 1) text += escHtml(c.text);
          else if (c.tag === 'tab') text += '\t';
          else if (c.tag === 'br' || c.tag === 'cr') {
            if (attr(c, 'type') === 'page') {
              if (text) r += wrapRun(text, rpr ?? styleRpr);
              text = '';
              out.pageBreakAfter = true;
            } else text += '<br>';
          } else if (c.tag === 'noBreakHyphen') text += '‑';
          else if (c.tag === 'sym') {
            const code = parseInt(attr(c, 'char') ?? '', 16);
            if (code) text += escHtml(String.fromCodePoint(code >= 0xf000 ? code - 0xf000 : code));
          } else if (c.tag === 'drawing' || c.tag === 'pict') {
            if (text) r += wrapRun(text, rpr);
            text = '';
            r += imageFromDrawing(c, ctx);
          } else if (c.tag === 'lastRenderedPageBreak') {
            /* layout hint only */
          }
        }
        if (text) r += wrapRun(text, rpr);
      } else if (n.tag === 'hyperlink') {
        const rel = ctx.rels[n.attrs['r:id'] ?? ''];
        const href = rel?.external ? rel.target : n.attrs['w:anchor'] ? '#' + n.attrs['w:anchor'] : '';
        const inner = runs(n.children, href);
        if (!inner) continue;
        r += href && /^(https?:|mailto:|#)/i.test(href) ? `<a href="${escHtml(href)}">${inner}</a>` : inner;
      } else if (['smartTag', 'sdt', 'sdtContent', 'ins', 'moveTo', 'customXml', 'fldSimple', 'bdo', 'dir'].includes(n.tag)) {
        r += runs(n.children, linkHref);
      }
      // w:del and w:moveFrom (deleted text and the old place of moved text), bookmarks, proofErr are skipped
    }
    return r;
  };
  s = runs(p.children);
  return s;
}

function paraStyleAttr(ppr: XNode | undefined): string[] {
  const css: string[] = [];
  if (!ppr) return css;
  const jc = attr(child(ppr, 'jc'), 'val');
  if (jc === 'center') css.push('text-align: center');
  else if (jc === 'right' || jc === 'end') css.push('text-align: right');
  else if (jc === 'both' || jc === 'distribute') css.push('text-align: justify');
  const ind = child(ppr, 'ind');
  if (ind && !child(ppr, 'numPr')) {
    const left = Number(attr(ind, 'left') ?? attr(ind, 'start'));
    if (left > 0) css.push(`margin-left: ${Math.round(left / TW)}px`);
  }
  if (ind) {
    const fl = Number(attr(ind, 'firstLine'));
    const hang = Number(attr(ind, 'hanging'));
    if (fl > 0) css.push(`text-indent: ${Math.round(fl / TW)}px`);
    else if (hang > 0 && !child(ppr, 'numPr')) css.push(`text-indent: -${Math.round(hang / TW)}px`);
  }
  const sp = child(ppr, 'spacing');
  if (sp) {
    const line = Number(attr(sp, 'line'));
    const rule = attr(sp, 'lineRule') ?? 'auto';
    if (line > 0) css.push(rule === 'auto' ? `line-height: ${Math.round((line / 240) * 100) / 100}` : `line-height: ${Math.round(line / TW)}px`);
    const b = attr(sp, 'before');
    const a = attr(sp, 'after');
    if (b !== undefined && Number(b) >= 0) css.push(`margin-top: ${Math.round(Number(b) / TW)}px`);
    if (a !== undefined && Number(a) >= 0) css.push(`margin-bottom: ${Math.round(Number(a) / TW)}px`);
  }
  return css;
}

function isHeadRow(tr: XNode): boolean {
  const mark = child(child(tr, 'trPr'), 'tblHeader');
  if (!mark || !onOff(mark)) return false;
  const bold = (n: XNode): boolean => {
    if (n.tag === 'r' && child(n, 't')) return onOff(child(child(n, 'rPr'), 'b'));
    return n.children.every(bold);
  };
  return kids(tr, 'tc').every((tc) => !!attr(child(child(tc, 'tcPr'), 'shd'), 'fill') && bold(tc));
}

function tableHtml(tbl: XNode, ctx: ReadCtx): string {
  const rows = kids(tbl, 'tr');
  // first pass: grid positions and vMerge spans
  type Cell = { node: XNode; col: number; span: number; vm: 'restart' | 'continue' | ''; rowspan: number };
  const grid: Cell[][] = rows.map((tr) => {
    let col = 0;
    const cells: Cell[] = [];
    for (const tc of kids(tr, 'tc')) {
      const pr = child(tc, 'tcPr');
      const span = Math.max(1, Number(attr(child(pr, 'gridSpan'), 'val')) || 1);
      const vmN = child(pr, 'vMerge');
      const vm = vmN ? (attr(vmN, 'val') === 'restart' ? 'restart' : 'continue') : '';
      cells.push({ node: tc, col, span, vm, rowspan: 1 });
      col += span;
    }
    return cells;
  });
  for (let r = 0; r < grid.length; r++) {
    for (const c of grid[r]) {
      if (c.vm !== 'restart') continue;
      for (let k = r + 1; k < grid.length; k++) {
        const below = grid[k].find((x) => x.col === c.col);
        if (below && below.vm === 'continue') c.rowspan++;
        else break;
      }
    }
  }
  // header rows: repeated on each page, bold and shaded, as Pagely writes them (others would change their look)
  let heads = 0;
  while (heads < rows.length - 1 && isHeadRow(rows[heads])) heads++;
  if (grid.slice(0, heads).some((cells, r) => cells.some((c) => r + c.rowspan > heads))) heads = 0;
  let h = heads ? '<table><thead>' : '<table><tbody>';
  for (const [r, cells] of grid.entries()) {
    const head = r < heads;
    if (heads && r === heads) h += '</thead><tbody>';
    h += '<tr>';
    for (const c of cells) {
      if (c.vm === 'continue') continue;
      const pr = child(c.node, 'tcPr');
      const fill = attr(child(pr, 'shd'), 'fill');
      // the cell takes the look of its first text line, or what all its list items share
      const paras = kids(c.node, 'p').map((p) => child(p, 'pPr'));
      const texts = paras.filter((p) => !child(p, 'numPr'));
      const looks = (texts.length ? texts.slice(0, 1) : paras).map((p) => paraStyleAttr(p).filter((d) => /^(text-align|line-height)/.test(d)));
      const shared = (looks[0] ?? []).filter((d) => looks.every((l) => l.includes(d)));
      const cellCss = [...shared];
      if (fill && /^[0-9a-f]{6}$/i.test(fill) && fill.toLowerCase() !== 'ffffff' && !(head && fill.toUpperCase() === HEAD_FILL)) cellCss.push(`background-color: #${fill.toLowerCase()}`);
      const style = cellCss.length ? ` style="${cellCss.join('; ')}"` : '';
      let inner = blocksHtml(c.node.children, ctx, true, shared);
      if (head) inner = inner.replace(/<\/?b>/g, ''); // header cells are bold by themselves
      const tag = head ? 'th' : 'td';
      h += `<${tag}${c.span > 1 ? ` colspan="${c.span}"` : ''}${c.rowspan > 1 ? ` rowspan="${c.rowspan}"` : ''}${style}>${inner}</${tag}>`;
    }
    h += '</tr>';
  }
  return h + '</tbody></table>';
}

/** Converts body-level nodes (w:p, w:tbl, w:sdt) to HTML, grouping numbered paragraphs into lists. */
function blocksHtml(nodes: XNode[], ctx: ReadCtx, inCell = false, cellLook: string[] = []): string {
  let html = '';
  // open list stack: [tag, ilvl]
  const stack: { tag: 'ul' | 'ol'; lvl: number; numId: string }[] = [];
  const closeTo = (lvl: number) => {
    while (stack.length && stack[stack.length - 1].lvl > lvl) html += `</li></${stack.pop()!.tag}>`;
  };
  const closeAll = () => {
    while (stack.length) html += `</li></${stack.pop()!.tag}>`;
  };
  // inside a cell, paragraphs are lines; after a list the next line starts by itself
  const lineBreak = () => (html && !/<\/[uo]l>$/.test(html) ? '<br>' : '');
  const flat: XNode[] = [];
  const flatten = (ns: XNode[]) => {
    for (const n of ns) {
      if (n.tag === 'sdt') flatten(kids(n, 'sdtContent').flatMap((c) => c.children));
      else if (n.tag === 'customXml' || n.tag === 'ins' || n.tag === 'moveTo') flatten(n.children);
      else flat.push(n);
    }
  };
  flatten(nodes);
  for (const n of flat) {
    if (n.tag === 'tbl') {
      closeAll();
      if (!inCell) html += tableHtml(n, ctx);
      else {
        // Pagely has no nested tables: keep the inner table's text as lines in this cell
        for (const tr of kids(n, 'tr')) {
          const line = kids(tr, 'tc')
            .map((tc) => blocksHtml(tc.children, ctx, true))
            .filter((s) => s)
            .join(' ');
          if (line) html += lineBreak() + line;
        }
      }
      continue;
    }
    if (n.tag !== 'p') continue;
    const ppr = child(n, 'pPr');
    const styleId = attr(child(ppr, 'pStyle'), 'val') ?? '';
    const kind = ctx.styleKind[styleId] ?? '';
    const out: ParaOut = { html: '', pageBreakAfter: false, pageBreakBefore: onOff(child(ppr, 'pageBreakBefore')) };
    const inner = paraInline(n, ctx, out, ctx.styleRun[styleId]);
    // a paragraph deleted or moved away with Track Changes leaves nothing behind
    const mark = child(ppr, 'rPr');
    if (!inner && !out.pageBreakAfter && !out.pageBreakBefore && (child(mark, 'del') || child(mark, 'moveFrom'))) continue;
    const css = paraStyleAttr(ppr);
    if (!kind || kind === 'quote') css.push(...ctx.baseCss);
    const styleAttr = css.length ? ` style="${escHtml(css.join('; '))}"` : '';
    if (out.pageBreakBefore && !inCell) {
      closeAll();
      html += '<hr class="pb">';
    }
    const numPr = child(ppr, 'numPr');
    const numId = attr(child(numPr, 'numId'), 'val');
    if (numId && numId !== '0') {
      const lvl = Math.min(8, Number(attr(child(numPr, 'ilvl'), 'val')) || 0);
      const f = ctx.numFmt(numId, lvl);
      const tag: 'ul' | 'ol' = f.ordered ? 'ol' : 'ul';
      const ctxSp = child(ppr, 'contextualSpacing');
      const tight = ctxSp ? onOff(ctxSp) : styleId === 'ListParagraph'; // Word ignores the spacing between such items
      const own = paraStyleAttr(ppr).filter((d) => !tight || !/^margin-(top|bottom)/.test(d));
      if (cellLook.some((d) => d.startsWith('text-align')) && !own.some((d) => d.startsWith('text-align'))) own.push('text-align: left'); // not the cell's alignment
      const liCss = [...ctx.baseCss, ...own.filter((d) => !cellLook.includes(d))];
      const liStyle = liCss.length ? ` style="${escHtml(liCss.join('; '))}"` : '';
      closeTo(lvl);
      const top = stack[stack.length - 1];
      if (top && top.lvl === lvl && (top.tag !== tag || (tag === 'ol' && top.numId !== numId && lvl === 0))) {
        html += `</li></${stack.pop()!.tag}>`;
      }
      const cur = stack[stack.length - 1];
      if (!cur || cur.lvl < lvl) {
        const ls = f.ordered && f.fmt !== 'decimal' ? ` style="list-style-type: ${f.fmt}"` : '';
        const st = f.ordered && f.start !== 1 ? ` start="${f.start}"` : '';
        // deeper levels open inside the current <li>
        html += `<${tag}${ls}${st}>`;
        stack.push({ tag, lvl, numId });
        html += `<li${liStyle}>${inner || '<br>'}`;
      } else html += `</li><li${liStyle}>${inner || '<br>'}`;
      if (out.pageBreakAfter && !inCell) {
        closeAll();
        html += '<hr class="pb">';
      }
      continue;
    }
    closeAll();
    if (!inCell && !inner && !kind) {
      // a page break alone in a paragraph is just the break
      if (out.pageBreakAfter) {
        html += '<hr class="pb">';
        continue;
      }
      // an empty paragraph with only a bottom border is a horizontal line
      const bdr = child(ppr, 'pBdr');
      if (bdr && child(bdr, 'bottom') && !child(bdr, 'top') && attr(child(bdr, 'bottom'), 'val') !== 'none' && attr(child(bdr, 'bottom'), 'val') !== 'nil') {
        html += '<hr>';
        continue;
      }
    }
    let tag = 'p';
    let cls = '';
    if (/^h[1-4]$/.test(kind)) tag = kind;
    else if (kind === 'title') cls = ' class="title"';
    else if (kind === 'subtitle') cls = ' class="subtitle"';
    else if (kind === 'quote') tag = 'blockquote';
    else if (kind === 'code') tag = 'pre';
    if (inCell) html += lineBreak() + inner;
    else html += `<${tag}${cls}${styleAttr}>${inner || '<br>'}</${tag}>`;
    if (out.pageBreakAfter && !inCell) html += '<hr class="pb">';
  }
  closeAll();
  return html;
}

function readRels(xml: string | undefined): ReadCtx['rels'] {
  const rels: ReadCtx['rels'] = {};
  if (!xml) return rels;
  for (const r of kids(parseXml(xml), 'Relationship')) rels[r.attrs.Id] = { target: r.attrs.Target ?? '', external: r.attrs.TargetMode === 'External' };
  return rels;
}

/** Plain text of a header/footer part, with PAGE / NUMPAGES fields as tokens. */
function hfText(xml: string): string {
  const root = parseXml(xml);
  let out = '';
  let instr = '';
  let state = 0;
  const walk = (n: XNode) => {
    if (n.tag === 'p' && out) out += ' ';
    if (n.tag === 'fldChar') {
      const t = attr(n, 'fldCharType');
      if (t === 'begin') {
        state = 1;
        instr = '';
      } else if (t === 'separate') {
        state = 2;
        if (/\bNUMPAGES\b/.test(instr)) out += '{pages}';
        else if (/\bPAGE\b/.test(instr)) out += '{page}';
      } else if (t === 'end') state = 0;
      return;
    }
    if (n.tag === 'instrText') instr += n.text;
    else if (n.tag === 'fldSimple') {
      const i = n.attrs['w:instr'] ?? '';
      out += /\bNUMPAGES\b/.test(i) ? '{pages}' : /\bPAGE\b/.test(i) ? '{page}' : '';
      return;
    } else if (n.tag === 't' && state !== 2) out += n.text;
    else if (n.tag === 'tab' && state !== 2) out += ' ';
    n.children.forEach(walk);
  };
  walk(root);
  return out.trim().slice(0, 500);
}

/** Reads a Word XML Document (Flat OPC): the parts of a .docx inside one XML file. */
export function readFlatOpc(src: string): DocxResult {
  if (!/<(\w+:)?package\b/.test(src) || !/<(\w+:)?part\b/.test(src)) throw new Error('This XML file is not a Word XML Document.');
  const files: Record<string, Uint8Array> = {};
  let total = 0;
  for (const m of src.matchAll(/<(\w+:)?part\b([^>]*)>([\s\S]*?)<\/\1part>/g)) {
    const name = /\bname="([^"]+)"/.exec(m[2])?.[1]?.replace(/^\//, '');
    if (!name) continue;
    const xml = /<(\w+:)?xmlData>([\s\S]*)<\/\1xmlData>/.exec(m[3]);
    const bin = /<(\w+:)?binaryData>([\s\S]*)<\/\1binaryData>/.exec(m[3]);
    let bytes: Uint8Array | null = null;
    if (xml) bytes = strToU8(xml[2]);
    else if (bin) {
      try {
        const b = atob(bin[2].replace(/\s+/g, ''));
        bytes = new Uint8Array(b.length);
        for (let i = 0; i < b.length; i++) bytes[i] = b.charCodeAt(i);
      } catch {
        bytes = null;
      }
    }
    if (!bytes) continue;
    total += bytes.length;
    if (total > MAX_UNZIPPED) throw new Error('This document is too large to open.');
    files[name] = bytes;
  }
  return readDocxFiles(files);
}

export function readDocx(bytes: Uint8Array): DocxResult {
  let total = 0;
  let files: Record<string, Uint8Array>;
  try {
    files = unzipSync(bytes, {
      filter: (f) => {
        total += f.originalSize;
        if (total > MAX_UNZIPPED) throw new Error('This document is too large to open.');
        return true;
      },
    });
  } catch (e) {
    throw new Error((e as Error).message?.includes('too large') ? (e as Error).message : 'This file is not a valid Word document (.docx).');
  }
  return readDocxFiles(files);
}

function readDocxFiles(files: Record<string, Uint8Array>): DocxResult {
  const text = (p: string) => (files[p] ? strFromU8(files[p]) : undefined);
  const rootRels = readRels(text('_rels/.rels'));
  const mainTarget = Object.values(rootRels).find((r) => /document(2)?\.xml$/.test(r.target))?.target ?? 'word/document.xml';
  const mainPath = resolvePath('', mainTarget);
  const docXml = text(mainPath);
  if (!docXml) throw new Error('This file is not a valid Word document (.docx).');
  const base = mainPath.slice(0, mainPath.lastIndexOf('/') + 1);
  const rels = readRels(text(base + '_rels/' + mainPath.slice(base.length) + '.rels'));

  // styles: map styleId -> kind via name / outline level, following basedOn
  const styleKind: Record<string, string> = {};
  const baseCss: string[] = [];
  const styleRun: Record<string, XNode | undefined> = {};
  const stylesXml = text(base + 'styles.xml');
  if (stylesXml) {
    const styles = kids(parseXml(stylesXml), 'style');
    const byId: Record<string, XNode> = {};
    for (const s of styles) byId[attr(s, 'styleId') ?? ''] = s;
    const kindOf = (s: XNode | undefined, depth = 0): string => {
      if (!s || depth > 10) return '';
      const name = (attr(child(s, 'name'), 'val') ?? '').toLowerCase();
      const m = /^heading ([1-9])$/.exec(name);
      if (m) return 'h' + Math.min(4, Number(m[1]));
      if (name === 'title') return 'title';
      if (name === 'subtitle') return 'subtitle';
      if (name === 'quote' || name === 'intense quote') return 'quote';
      if (name === 'code' || name === 'html preformatted' || name === 'source code') return 'code';
      const ol = attr(child(child(s, 'pPr'), 'outlineLvl'), 'val');
      if (ol !== undefined && Number(ol) < 9) return 'h' + Math.min(4, Number(ol) + 1);
      return kindOf(byId[attr(child(s, 'basedOn'), 'val') ?? ''], depth + 1);
    };
    for (const [id, s] of Object.entries(byId)) {
      styleKind[id] = kindOf(s);
      styleRun[id] = undefined;
    }
    // body text font: docDefaults, overridden by the default paragraph style (Google Docs uses Arial 11)
    const root = parseXml(stylesXml);
    const defR = child(child(child(root, 'docDefaults'), 'rPrDefault'), 'rPr');
    const normal = styles.find((s) => attr(s, 'type') === 'paragraph' && (s.attrs['w:default'] === '1' || s.attrs['w:default'] === 'true'));
    const normR = child(normal, 'rPr');
    const fontOf = (r: XNode | undefined) => attr(child(r, 'rFonts'), 'ascii') ?? attr(child(r, 'rFonts'), 'hAnsi');
    const font = fontOf(normR) ?? fontOf(defR);
    const sz = Number(attr(child(normR, 'sz'), 'val') ?? attr(child(defR, 'sz'), 'val')) / 2;
    if (font && !/^calibri$/i.test(font) && !/[;{}<>"']/.test(font)) baseCss.push(`font-family: '${font}'`);
    if (sz > 0 && sz !== 11) baseCss.push(`font-size: ${sz}pt`);
  }

  // numbering
  const numXml = text(base + 'numbering.xml');
  const abstracts: Record<string, XNode> = {};
  const numToAbs: Record<string, string> = {};
  if (numXml) {
    const root = parseXml(numXml);
    for (const a of kids(root, 'abstractNum')) abstracts[attr(a, 'abstractNumId') ?? ''] = a;
    for (const n of kids(root, 'num')) numToAbs[attr(n, 'numId') ?? ''] = attr(child(n, 'abstractNumId'), 'val') ?? '';
  }
  const FMT: Record<string, string> = { decimal: 'decimal', lowerLetter: 'lower-alpha', upperLetter: 'upper-alpha', lowerRoman: 'lower-roman', upperRoman: 'upper-roman', decimalZero: 'decimal' };
  const numFmt = (numId: string, ilvl: number) => {
    const a = abstracts[numToAbs[numId]];
    const lvl = kids(a, 'lvl').find((l) => Number(attr(l, 'ilvl')) === ilvl);
    const fmt = attr(child(lvl, 'numFmt'), 'val') ?? 'bullet';
    const start = Number(attr(child(lvl, 'start'), 'val'));
    return { ordered: fmt !== 'bullet' && fmt !== 'none', fmt: FMT[fmt] ?? 'decimal', start: Number.isFinite(start) && start > 0 ? start : 1 };
  };

  const ctx: ReadCtx = { files, rels, numFmt, styleKind, styleRun, baseCss };
  const docRoot = parseXml(docXml);
  const body = child(docRoot, 'body');
  const html = blocksHtml(body?.children ?? [], ctx);

  const hfParts: XNode[] = [];
  // page setup from the last section
  const page = defaultPage();
  const sect = child(body, 'sectPr');
  if (sect) {
    const sz = child(sect, 'pgSz');
    const w = Number(attr(sz, 'w')) / TW;
    const h = Number(attr(sz, 'h')) / TW;
    if (w > 0 && h > 0) {
      const land = attr(sz, 'orient') === 'landscape' || w > h;
      const pw = land ? h : w;
      const ph = land ? w : h;
      page.landscape = land;
      page.width = pw;
      page.height = ph;
      const match = (Object.keys(SIZES) as (keyof typeof SIZES)[]).find((k) => Math.abs(SIZES[k][0] - pw) < 4 && Math.abs(SIZES[k][1] - ph) < 4);
      page.size = match ?? 'Custom';
    }
    const mar = child(sect, 'pgMar');
    for (const [k, a] of [['mt', 'top'], ['mr', 'right'], ['mb', 'bottom'], ['ml', 'left']] as const) {
      const v = Number(attr(mar, a));
      if (Number.isFinite(v) && v >= 0) page[k] = Math.abs(v) / TW;
    }
    const href = (tag: string) => {
      const refs = kids(sect, tag);
      const ref = refs.find((r) => attr(r, 'type') === 'default') ?? refs[0];
      const rel = ref ? rels[ref.attrs['r:id'] ?? ''] : undefined;
      return rel ? text(resolvePath(base, rel.target)) : undefined;
    };
    const hx = href('headerReference');
    const fx = href('footerReference');
    for (const x of [hx, fx]) if (x) hfParts.push(parseXml(x));
    if (hx) page.header = hfText(hx);
    if (fx) page.footer = hfText(fx);
    // a footer that is only a page number maps to the page-number option
    if (page.footer === '{page}') {
      page.footer = '';
      page.pageNumbers = 'bottom-center';
    } else if (page.header === '{page}') {
      page.header = '';
      page.pageNumbers = 'top-right';
    }
  }
  const settingsXml = text(base + 'settings.xml');
  const lost = findLosses({
    doc: docRoot,
    styles: stylesXml ? parseXml(stylesXml) : undefined,
    settings: settingsXml ? parseXml(settingsXml) : undefined,
    styleKind,
    headersFooters: hfParts,
    canReadPicture: (d) => !!drawingPicture(d, { files, rels }),
  });
  return { html, page: normalizePage(page), lost };
}
