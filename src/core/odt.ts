// OpenDocument Text (.odt) writer: editor DOM -> ODF 1.2 package (LibreOffice, Word, Google Docs).
// Same subset as the docx writer: paragraphs, headings, title/subtitle, quote, code, runs, links,
// lists, tables (with spans), images, page breaks, rules, alignment/indent/spacing, page setup,
// header/footer text with page numbers.
import { preText } from './structure';
import { zipSync, strToU8 } from 'fflate';
import { escText, esc } from './xml';
import { type PageSetup } from './page';
import { inheritRun, cssLenPx, cssColorToHex, headerFooterText, type RunProps } from './docx';

const inch = (px: number) => `${(px / 96).toFixed(4)}in`;

const NS =
  'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" xmlns:dc="http://purl.org/dc/elements/1.1/" office:version="1.2"';

interface Ctx {
  textStyles: Map<string, string>; // props xml -> name
  paraStyles: Map<string, string>;
  listStyles: string[];
  pictures: Record<string, Uint8Array>;
  fonts: Set<string>;
  tables: number;
  images: number;
  textW: number;
}

/** Text with ODF whitespace elements: repeated spaces, tabs and line breaks. */
function odfText(s: string): string {
  let out = '';
  for (const part of s.replace(/ /g, ' ').replace(/\r\n?/g, '\n').split(/(\t|\n| {2,})/)) {
    if (!part) continue;
    if (part === '\t') out += '<text:tab/>';
    else if (part === '\n') out += '<text:line-break/>';
    else if (/^ {2,}$/.test(part)) out += ` <text:s text:c="${part.length - 1}"/>`;
    else out += escText(part);
  }
  return out;
}

function textStyle(p: RunProps, ctx: Ctx): string {
  let x = '';
  if (p.code) {
    x += ' style:font-name="Consolas" fo:font-family="Consolas"';
    ctx.fonts.add('Consolas');
  } else if (p.font) {
    x += ` style:font-name="${esc(p.font)}" fo:font-family="${esc(p.font)}"`;
    ctx.fonts.add(p.font);
  }
  if (p.b) x += ' fo:font-weight="bold" style:font-weight-asian="bold" style:font-weight-complex="bold"';
  if (p.i) x += ' fo:font-style="italic" style:font-style-asian="italic" style:font-style-complex="italic"';
  if (p.u) x += ' style:text-underline-style="solid" style:text-underline-width="auto" style:text-underline-color="font-color"';
  if (p.s) x += ' style:text-line-through-style="solid"';
  if (p.va) x += ` style:text-position="${p.va === 'superscript' ? 'super' : 'sub'} 58%"`;
  if (p.color) x += ` fo:color="#${p.color}"`;
  if (p.shd) x += ` fo:background-color="#${p.shd}"`;
  if (p.sz) x += ` fo:font-size="${p.sz}pt"`;
  if (!x) return '';
  let name = ctx.textStyles.get(x);
  if (!name) ctx.textStyles.set(x, (name = `T${ctx.textStyles.size + 1}`));
  return name;
}

function imageOdf(img: HTMLImageElement, ctx: Ctx): string {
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
  const n = ++ctx.images;
  const name = `Pictures/image${n}.${extn}`;
  ctx.pictures[name] = bytes;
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
  return `<draw:frame draw:name="Image${n}" text:anchor-type="as-char" svg:width="${inch(w)}" svg:height="${inch(h)}" draw:z-index="0"><draw:image xlink:href="${name}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/>${img.alt ? `<svg:desc>${escText(img.alt)}</svg:desc>` : ''}</draw:frame>`;
}

function inlineOdf(node: Node, p: RunProps, ctx: Ctx): string {
  let out = '';
  for (let n = node.firstChild; n; n = n.nextSibling) {
    if (n.nodeType === 3) {
      const t = odfText((n as Text).data);
      if (!t) continue;
      const st = textStyle(p, ctx);
      out += st ? `<text:span text:style-name="${st}">${t}</text:span>` : t;
      continue;
    }
    if (n.nodeType !== 1) continue;
    const el = n as HTMLElement;
    const tag = el.tagName;
    if (tag === 'UL' || tag === 'OL' || tag === 'TABLE') continue;
    if (tag === 'BR') {
      if (el.nextSibling) out += '<text:line-break/>';
      continue;
    }
    if (tag === 'IMG') {
      out += imageOdf(el as HTMLImageElement, ctx);
      continue;
    }
    const q = inheritRun(el, p);
    const href = tag === 'A' ? el.getAttribute('href') ?? '' : '';
    if (href && !href.startsWith('#')) out += `<text:a xlink:type="simple" xlink:href="${esc(href)}">${inlineOdf(el, q, ctx)}</text:a>`;
    else out += inlineOdf(el, q, ctx);
  }
  return out;
}

/** Automatic paragraph style for direct formatting (alignment, indent, spacing, page break). */
function paraStyle(el: HTMLElement | null, parent: string, ctx: Ctx, breakBefore = false, extra = ''): string {
  let x = extra;
  const st = el?.style;
  if (st) {
    const ta = st.textAlign;
    const al = ta === 'center' ? 'center' : ta === 'right' ? 'end' : ta === 'justify' ? 'justify' : ta === 'left' ? 'start' : '';
    if (al) x += ` fo:text-align="${al}"`;
    const mt = st.marginTop ? cssLenPx(st.marginTop) : null;
    const mb = st.marginBottom ? cssLenPx(st.marginBottom) : null;
    const ml = st.marginLeft ? cssLenPx(st.marginLeft) : null;
    const ti = st.textIndent ? cssLenPx(st.textIndent) : null;
    if (mt !== null) x += ` fo:margin-top="${inch(mt)}"`;
    if (mb !== null) x += ` fo:margin-bottom="${inch(mb)}"`;
    if (ml) x += ` fo:margin-left="${inch(ml)}"`;
    if (ti) x += ` fo:text-indent="${inch(ti)}"`;
    const lh = st.lineHeight;
    if (lh) {
      if (/^\d+(\.\d+)?$/.test(lh)) x += ` fo:line-height="${Math.round(Number(lh) * 100)}%"`;
      else if (lh.endsWith('%')) x += ` fo:line-height="${parseFloat(lh)}%"`;
      else {
        const px = cssLenPx(lh);
        if (px) x += ` fo:line-height="${inch(px)}"`;
      }
    }
  }
  if (breakBefore) x += ' fo:break-before="page"';
  if (!x) return parent;
  const key = parent + '|' + x;
  let name = ctx.paraStyles.get(key);
  if (!name) ctx.paraStyles.set(key, (name = `P${ctx.paraStyles.size + 1}`));
  return name;
}

const OL_FMT: Record<string, string> = { decimal: '1', 'lower-alpha': 'a', 'lower-latin': 'a', 'upper-alpha': 'A', 'upper-latin': 'A', 'lower-roman': 'i', 'upper-roman': 'I' };
const NEST_FMT = ['1', 'a', 'i'];
const BULLETS = ['•', '◦', '▪'];

function listStyle(ordered: boolean, ctx: Ctx, fmt?: string, start = 1): string {
  const name = `L${ctx.listStyles.length + 1}`;
  let lv = '';
  for (let i = 0; i < 10; i++) {
    const props = `<style:list-level-properties text:list-level-position-and-space-mode="label-alignment"><style:list-level-label-alignment text:label-followed-by="listtab" text:list-tab-stop-position="${inch(48 * (i + 1))}" fo:text-indent="-0.25in" fo:margin-left="${inch(48 * (i + 1))}"/></style:list-level-properties>`;
    if (ordered) lv += `<text:list-level-style-number text:level="${i + 1}" style:num-suffix="." style:num-format="${i === 0 && fmt ? fmt : NEST_FMT[i % 3]}"${i === 0 && start !== 1 ? ` text:start-value="${start}"` : ''}>${props}</text:list-level-style-number>`;
    else lv += `<text:list-level-style-bullet text:level="${i + 1}" text:bullet-char="${BULLETS[i % 3]}">${props}</text:list-level-style-bullet>`;
  }
  ctx.listStyles.push(`<text:list-style style:name="${name}">${lv}</text:list-style>`);
  return name;
}

function listOdf(list: HTMLElement, ctx: Ctx, pb: { v: boolean }, nested: boolean): string {
  const ordered = list.tagName === 'OL';
  // only the outer list names a style; nested lists follow its levels
  let attrs = '';
  if (!nested) {
    const start = Number(list.getAttribute('start')) || 1;
    attrs = ` text:style-name="${listStyle(ordered, ctx, ordered ? OL_FMT[list.style.listStyleType] : undefined, start)}"`;
  }
  let out = `<text:list${attrs}>`;
  for (const li of Array.from(list.children) as HTMLElement[]) {
    if (li.tagName === 'UL' || li.tagName === 'OL') {
      out += `<text:list-item>${listOdf(li, ctx, pb, true)}</text:list-item>`;
      continue;
    }
    if (li.tagName !== 'LI') continue;
    out += `<text:list-item><text:p text:style-name="${paraStyle(li, 'List_20_Paragraph', ctx, pb.v)}">${inlineOdf(li, inheritRun(li, {}), ctx)}</text:p>`;
    pb.v = false;
    for (const sub of Array.from(li.children) as HTMLElement[]) if (sub.tagName === 'UL' || sub.tagName === 'OL') out += listOdf(sub, ctx, pb, true);
    out += '</text:list-item>';
  }
  return out + '</text:list>';
}

function tableOdf(t: HTMLTableElement, ctx: Ctx, pb: { v: boolean }): string {
  const rows = Array.from(t.rows);
  let cols = 0;
  for (const r of rows) cols = Math.max(cols, Array.from(r.cells).reduce((a, c) => a + (c.colSpan || 1), 0));
  if (!cols) return '';
  const n = ++ctx.tables;
  const tStyle = `Table${n}`;
  ctx.paraStyles.set(`#table${n}`, `<style:style style:name="${tStyle}" style:family="table"><style:table-properties style:width="${inch(ctx.textW)}" table:align="margins"${pb.v ? ' fo:break-before="page"' : ''}/></style:style>`);
  pb.v = false;
  // grid cells covered by a row span: remaining rows per column
  const covered: number[] = Array(cols).fill(0);
  const spanW: number[] = Array(cols).fill(1);
  let x = `<table:table table:name="Table${n}" table:style-name="${tStyle}"><table:table-column table:style-name="${tStyle}.A" table:number-columns-repeated="${cols}"/>`;
  ctx.paraStyles.set(`#col${n}`, `<style:style style:name="${tStyle}.A" style:family="table-column"><style:table-column-properties style:column-width="${inch(ctx.textW / cols)}"/></style:style>`);
  let inHead = false;
  for (const r of rows) {
    const head = r.parentElement?.tagName === 'THEAD';
    if (head !== inHead) x += head ? '<table:table-header-rows>' : '</table:table-header-rows>';
    inHead = head;
    x += '<table:table-row>';
    const cells = Array.from(r.cells);
    let ci = 0;
    let g = 0;
    while (g < cols) {
      if (covered[g] > 0) {
        for (let k = 0; k < spanW[g]; k++) x += '<table:covered-table-cell/>';
        covered[g]--;
        g += spanW[g];
        continue;
      }
      const c = cells[ci++];
      if (!c) {
        x += `<table:table-cell table:style-name="CellBorder" office:value-type="string"><text:p/></table:table-cell>`;
        g++;
        continue;
      }
      const span = Math.min(c.colSpan || 1, cols - g);
      const rs = c.rowSpan || 1;
      if (rs > 1) {
        covered[g] = rs - 1;
        spanW[g] = span;
      }
      const bg = cssColorToHex(c.style.backgroundColor || '');
      let cs = 'CellBorder';
      if (bg) {
        cs = `CellBg${bg}`;
        ctx.paraStyles.set('#' + cs, `<style:style style:name="${cs}" style:family="table-cell"><style:table-cell-properties fo:padding="0.0417in" fo:border="0.5pt solid #808080" fo:background-color="#${bg}"/></style:style>`);
      }
      const th = c.tagName === 'TH';
      let inner = `<text:p text:style-name="${paraStyle(c, 'Table_20_Contents', ctx)}">${inlineOdf(c, inheritRun(c, th ? { b: true } : {}), ctx)}</text:p>`;
      for (const l of Array.from(c.querySelectorAll(':scope > ul, :scope > ol'))) inner += listOdf(l as HTMLElement, ctx, { v: false }, false);
      x += `<table:table-cell table:style-name="${cs}" office:value-type="string"${span > 1 ? ` table:number-columns-spanned="${span}"` : ''}${rs > 1 ? ` table:number-rows-spanned="${rs}"` : ''}>${inner}</table:table-cell>`;
      for (let k = 1; k < span; k++) x += '<table:covered-table-cell/>';
      g += span;
    }
    x += '</table:table-row>';
  }
  if (inHead) x += '</table:table-header-rows>';
  return x + '</table:table>';
}

const NAMED: Record<string, string> = { H1: 'Heading_20_1', H2: 'Heading_20_2', H3: 'Heading_20_3', H4: 'Heading_20_4', BLOCKQUOTE: 'Quotations' };

function hfOdf(text: string, style: string): string {
  let runs = '';
  for (const part of text.split(/(\{page\}|\{pages\})/)) {
    if (part === '{page}') runs += '<text:page-number text:select-page="current">1</text:page-number>';
    else if (part === '{pages}') runs += '<text:page-count>1</text:page-count>';
    else if (part) runs += odfText(part);
  }
  return `<text:p text:style-name="${style}">${runs}</text:p>`;
}

export function writeOdt(root: HTMLElement, page: PageSetup, title = ''): Uint8Array {
  const pw = page.landscape ? page.height : page.width;
  const ph = page.landscape ? page.width : page.height;
  const ctx: Ctx = { textStyles: new Map(), paraStyles: new Map(), listStyles: [], pictures: {}, fonts: new Set(['Calibri', 'Calibri Light']), tables: 0, images: 0, textW: Math.max(96, pw - page.ml - page.mr) };
  let body = '';
  const pb = { v: false };
  for (const el of Array.from(root.children) as HTMLElement[]) {
    const t = el.tagName;
    if (t === 'HR') {
      if (el.classList.contains('pb')) {
        if (pb.v) body += `<text:p text:style-name="${paraStyle(null, 'Standard', ctx, true)}"/>`;
        pb.v = true;
      } else {
        body += `<text:p text:style-name="${paraStyle(null, 'Horizontal_20_Line', ctx, pb.v)}"/>`;
        pb.v = false;
      }
      continue;
    }
    if (t === 'UL' || t === 'OL') {
      body += listOdf(el, ctx, pb, false);
      continue;
    }
    if (t === 'TABLE') {
      body += tableOdf(el as HTMLTableElement, ctx, pb);
      continue;
    }
    if (t === 'PRE') {
      for (const line of preText(el).split('\n')) {
        body += `<text:p text:style-name="${paraStyle(null, 'Preformatted_20_Text', ctx, pb.v)}">${odfText(line)}</text:p>`;
        pb.v = false;
      }
      continue;
    }
    let parent = NAMED[t] ?? 'Standard';
    if (t === 'P' && el.classList.contains('title')) parent = 'Title';
    if (t === 'P' && el.classList.contains('subtitle')) parent = 'Subtitle';
    const st = paraStyle(el, parent, ctx, pb.v);
    pb.v = false;
    const inner = inlineOdf(el, inheritRun(el, {}), ctx);
    const lvl = /^H([1-4])$/.exec(t);
    body += lvl ? `<text:h text:style-name="${st}" text:outline-level="${lvl[1]}">${inner}</text:h>` : `<text:p text:style-name="${st}">${inner}</text:p>`;
  }
  if (pb.v) body += `<text:p text:style-name="${paraStyle(null, 'Standard', ctx, true)}"/>`;
  if (!body) body = '<text:p text:style-name="Standard"/>';

  // automatic styles: paragraph styles (key "parent|props"), table styles (key "#..."), text styles, lists
  let auto = '';
  for (const [key, name] of ctx.paraStyles) {
    if (key.startsWith('#')) {
      auto += name;
      continue;
    }
    const i = key.indexOf('|');
    auto += `<style:style style:name="${name}" style:family="paragraph" style:parent-style-name="${key.slice(0, i)}"><style:paragraph-properties${key.slice(i + 1)}/></style:style>`;
  }
  for (const [props, name] of ctx.textStyles) auto += `<style:style style:name="${name}" style:family="text"><style:text-properties${props}/></style:style>`;
  auto += `<style:style style:name="CellBorder" style:family="table-cell"><style:table-cell-properties fo:padding="0.0417in" fo:border="0.5pt solid #808080"/></style:style>`;
  auto += ctx.listStyles.join('');

  const fontDecls = Array.from(ctx.fonts).map((f) => `<style:font-face style:name="${esc(f)}" svg:font-family="'${esc(f)}'"/>`).join('');
  const content = `<?xml version="1.0" encoding="UTF-8"?><office:document-content ${NS}><office:font-face-decls>${fontDecls}</office:font-face-decls><office:automatic-styles>${auto}</office:automatic-styles><office:body><office:text>${body}</office:text></office:body></office:document-content>`;

  const hf = headerFooterText(page);
  const align = (a: string) => (a === 'right' ? 'end' : a === 'left' ? 'start' : 'center');
  const ps = (name: string, parent: string, pp: string, tp: string, extra = '') =>
    `<style:style style:name="${name}" style:display-name="${name.replace(/_20_/g, ' ')}" style:family="paragraph" style:parent-style-name="${parent}" style:next-style-name="Standard"${extra}><style:paragraph-properties${pp}/><style:text-properties${tp}/></style:style>`;
  const font = (f: string) => ` style:font-name="${f}" fo:font-family="${f}"`;
  const styles =
    `<?xml version="1.0" encoding="UTF-8"?><office:document-styles ${NS}><office:font-face-decls>${fontDecls}</office:font-face-decls><office:styles>` +
    `<style:default-style style:family="paragraph"><style:paragraph-properties fo:margin-top="0in" fo:margin-bottom="0.0833in" fo:line-height="115%"/><style:text-properties${font('Calibri')} fo:font-size="11pt" fo:language="en" fo:country="US"/></style:default-style>` +
    `<style:style style:name="Standard" style:family="paragraph" style:class="text"/>` +
    ps('Title', 'Standard', ' fo:margin-bottom="0.0556in"', `${font('Calibri Light')} fo:font-size="28pt" fo:color="#1f2a44"`, ' style:class="chapter"') +
    ps('Subtitle', 'Standard', ' fo:margin-bottom="0.1389in"', ' fo:font-size="15pt" fo:color="#5a6378"', ' style:class="chapter"') +
    ps('Heading_20_1', 'Standard', ' fo:margin-top="0.2222in" fo:margin-bottom="0.0833in" fo:keep-with-next="always"', `${font('Calibri Light')} fo:font-size="20pt" fo:color="#1f3d7a"`, ' style:default-outline-level="1" style:class="text"') +
    ps('Heading_20_2', 'Standard', ' fo:margin-top="0.1667in" fo:margin-bottom="0.0694in" fo:keep-with-next="always"', `${font('Calibri Light')} fo:font-size="16pt" fo:color="#2b5fb4"`, ' style:default-outline-level="2" style:class="text"') +
    ps('Heading_20_3', 'Standard', ' fo:margin-top="0.1389in" fo:margin-bottom="0.0556in" fo:keep-with-next="always"', ' fo:font-size="13pt" fo:font-weight="bold" fo:color="#2b4a80"', ' style:default-outline-level="3" style:class="text"') +
    ps('Heading_20_4', 'Standard', ' fo:margin-top="0.1111in" fo:margin-bottom="0.0417in" fo:keep-with-next="always"', ' fo:font-size="11pt" fo:font-weight="bold" fo:font-style="italic" fo:color="#2b4a80"', ' style:default-outline-level="4" style:class="text"') +
    ps('Quotations', 'Standard', ' fo:margin-left="0.5in" fo:margin-right="0.5in" fo:margin-top="0.0833in" fo:margin-bottom="0.0833in"', ' fo:font-style="italic" fo:color="#555555"') +
    ps('Preformatted_20_Text', 'Standard', ' fo:margin-top="0in" fo:margin-bottom="0in" fo:line-height="100%" fo:background-color="#f3f4f6"', `${font('Consolas')} fo:font-size="10pt"`) +
    ps('List_20_Paragraph', 'Standard', ' fo:margin-bottom="0.0278in"', '') +
    ps('Table_20_Contents', 'Standard', ' fo:margin-bottom="0in"', '') +
    ps('Horizontal_20_Line', 'Standard', ' fo:border-bottom="0.75pt solid #a0a0a0" fo:padding="0in" fo:margin-bottom="0.0833in"', ' fo:font-size="6pt"') +
    ps('Header', 'Standard', ` fo:text-align="${align(hf.headerAlign)}"`, ' fo:font-size="10pt"') +
    ps('Footer', 'Standard', ` fo:text-align="${align(hf.footerAlign)}"`, ' fo:font-size="10pt"') +
    `</office:styles><office:automatic-styles><style:page-layout style:name="pm1"><style:page-layout-properties fo:page-width="${inch(pw)}" fo:page-height="${inch(ph)}" style:print-orientation="${page.landscape ? 'landscape' : 'portrait'}" fo:margin-top="${inch(hf.header ? Math.min(page.mt, Math.max(24, page.mt - 48)) : page.mt)}" fo:margin-bottom="${inch(hf.footer ? Math.min(page.mb, Math.max(24, page.mb - 48)) : page.mb)}" fo:margin-left="${inch(page.ml)}" fo:margin-right="${inch(page.mr)}"/>` +
    `<style:header-style><style:header-footer-properties fo:min-height="0in" fo:margin-bottom="${inch(hf.header ? Math.max(0, Math.min(48, page.mt - 24)) : 0)}"/></style:header-style><style:footer-style><style:header-footer-properties fo:min-height="0in" fo:margin-top="${inch(hf.footer ? Math.max(0, Math.min(48, page.mb - 24)) : 0)}"/></style:footer-style></style:page-layout></office:automatic-styles>` +
    `<office:master-styles><style:master-page style:name="Standard" style:page-layout-name="pm1">${hf.header ? `<style:header>${hfOdf(hf.header, 'Header')}</style:header>` : ''}${hf.footer ? `<style:footer>${hfOdf(hf.footer, 'Footer')}</style:footer>` : ''}</style:master-page></office:master-styles></office:document-styles>`;

  const now = new Date().toISOString().replace(/\.\d+Z$/, '');
  const meta = `<?xml version="1.0" encoding="UTF-8"?><office:document-meta ${NS}><office:meta><meta:generator>Pagely</meta:generator>${title ? `<dc:title>${escText(title)}</dc:title>` : ''}<meta:creation-date>${now}</meta:creation-date><dc:date>${now}</dc:date></office:meta></office:document-meta>`;
  const typeOf = (p: string) => 'image/' + p.split('.').pop();
  const manifest =
    `<?xml version="1.0" encoding="UTF-8"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.2">` +
    `<manifest:file-entry manifest:full-path="/" manifest:version="1.2" manifest:media-type="application/vnd.oasis.opendocument.text"/>` +
    ['content.xml', 'styles.xml', 'meta.xml'].map((f) => `<manifest:file-entry manifest:full-path="${f}" manifest:media-type="text/xml"/>`).join('') +
    Object.keys(ctx.pictures).map((p) => `<manifest:file-entry manifest:full-path="${p}" manifest:media-type="${typeOf(p)}"/>`).join('') +
    `</manifest:manifest>`;

  // "mimetype" must be the first entry and stored without compression
  const files: Record<string, Uint8Array | [Uint8Array, { level: 0 }]> = { mimetype: [strToU8('application/vnd.oasis.opendocument.text'), { level: 0 }] };
  files['content.xml'] = strToU8(content);
  files['styles.xml'] = strToU8(styles);
  files['meta.xml'] = strToU8(meta);
  for (const [p, b] of Object.entries(ctx.pictures)) files[p] = [b, { level: 0 }];
  files['META-INF/manifest.xml'] = strToU8(manifest);
  return zipSync(files as Parameters<typeof zipSync>[0], { level: 6 });
}
