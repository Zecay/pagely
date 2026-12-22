// Plain text, Markdown and standalone HTML conversions. Export works on the editor DOM;
// Markdown import produces HTML that still goes through the sanitizer.
import { type PageSetup, pageDims } from './page';

const escHtml = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

/** Text of an inline subtree, with <br> as newlines. */
function inlineText(n: Node): string {
  let s = '';
  for (let c = n.firstChild; c; c = c.nextSibling) {
    if (c.nodeType === 3) s += (c as Text).data;
    else if (c.nodeType === 1) {
      const t = (c as Element).tagName;
      if (t === 'BR') s += c.nextSibling ? '\n' : '';
      else if (t === 'UL' || t === 'OL' || t === 'TABLE') continue;
      else if (t === 'IMG') s += '[image]';
      else s += inlineText(c);
    }
  }
  return s.replace(/\u00a0/g, ' ');
}

function listText(list: Element, depth: number, md: boolean): string[] {
  const out: string[] = [];
  let n = Number(list.getAttribute('start')) || 1;
  for (const li of Array.from(list.children)) {
    if (li.tagName !== 'LI') continue;
    const marker = list.tagName === 'OL' ? `${n++}.` : md ? '-' : '•';
    const body = md ? inlineMd(li) : inlineText(li);
    out.push(`${'  '.repeat(depth * (md ? 2 : 1))}${marker} ${body.replace(/\n/g, '\n' + '  '.repeat(depth + 1))}`);
    for (const sub of Array.from(li.children)) if (sub.tagName === 'UL' || sub.tagName === 'OL') out.push(...listText(sub, depth + 1, md));
  }
  return out;
}

/** Text of a table cell on one line, including lists inside the cell. */
function cellText(cell: Element, md: boolean): string {
  let s = '';
  for (let c = cell.firstChild; c; c = c.nextSibling) {
    const t = c.nodeType === 1 ? (c as Element).tagName : '';
    if (t === 'UL' || t === 'OL') s += (s ? ' ' : '') + listText(c as Element, 0, md).join(' ').trim() + ' ';
    else if (t === 'BR') s += ' ';
    else {
      const wrap = cell.ownerDocument.createElement('span');
      wrap.appendChild(c.cloneNode(true));
      s += md ? inlineMd(wrap) : inlineText(wrap);
    }
  }
  return s.replace(/\s*\n\s*/g, ' ').trim();
}

export function toPlainText(root: HTMLElement): string {
  const out: string[] = [];
  for (const el of Array.from(root.children)) {
    const t = el.tagName;
    if (t === 'UL' || t === 'OL') out.push(listText(el, 0, false).join('\n'));
    else if (t === 'TABLE') out.push(Array.from((el as HTMLTableElement).rows).map((r) => Array.from(r.cells).map((c) => cellText(c, false)).join('\t')).join('\n'));
    else if (t === 'HR') out.push(el.classList.contains('pb') ? '\f' : '----------');
    else if (t === 'PRE') out.push((el.textContent ?? '').replace(/\n$/, ''));
    else out.push(inlineText(el));
  }
  return out.join('\n').replace(/\n?\f\n?/g, '\n\f\n');
}

// ---------------- Markdown ----------------

function mdEsc(s: string): string {
  return s.replace(/([\\`*_[\]])/g, '\\$1').replace(/^(#{1,6} |> |[-+] |\d+\. )/gm, '\\$1');
}

function inlineMd(n: Node): string {
  let s = '';
  for (let c = n.firstChild; c; c = c.nextSibling) {
    if (c.nodeType === 3) {
      s += mdEsc((c as Text).data.replace(/\u00a0/g, ' '));
      continue;
    }
    if (c.nodeType !== 1) continue;
    const el = c as HTMLElement;
    const t = el.tagName;
    if (t === 'UL' || t === 'OL' || t === 'TABLE') continue;
    if (t === 'BR') {
      s += el.nextSibling ? '  \n' : '';
      continue;
    }
    if (t === 'IMG') {
      s += `![${el.getAttribute('alt') ?? ''}](image)`;
      continue;
    }
    const inner = inlineMd(el);
    if (!inner.trim()) {
      s += inner;
      continue;
    }
    const wrap = (m: string) => {
      // keep surrounding spaces outside the markers
      const lead = /^\s*/.exec(inner)![0];
      const trail = /\s*$/.exec(inner)![0];
      return `${lead}${m}${inner.trim()}${m}${trail}`;
    };
    const st = el.style;
    const bold = t === 'B' || t === 'STRONG' || st.fontWeight === 'bold' || Number(st.fontWeight) >= 600;
    const ital = t === 'I' || t === 'EM' || st.fontStyle === 'italic';
    const strike = t === 'S' || (st.textDecorationLine ?? '').includes('line-through');
    if (t === 'A') s += `[${inner}](${el.getAttribute('href') ?? ''})`;
    else if (t === 'CODE') s += '`' + (el.textContent ?? '') + '`';
    else if (bold && ital) s += wrap('***');
    else if (bold) s += wrap('**');
    else if (ital) s += wrap('*');
    else if (strike) s += wrap('~~');
    else s += inner;
  }
  return s;
}

export function toMarkdown(root: HTMLElement): string {
  const out: string[] = [];
  for (const el of Array.from(root.children)) {
    const t = el.tagName;
    if (/^H[1-4]$/.test(t)) out.push('#'.repeat(Number(t[1])) + ' ' + inlineMd(el));
    else if (t === 'P' && el.classList.contains('title')) out.push('# ' + inlineMd(el));
    else if (t === 'P' && el.classList.contains('subtitle')) out.push('*' + inlineMd(el).trim() + '*');
    else if (t === 'UL' || t === 'OL') out.push(listText(el, 0, true).join('\n'));
    else if (t === 'BLOCKQUOTE') out.push(inlineMd(el).split('\n').map((l) => '> ' + l).join('\n'));
    else if (t === 'PRE') out.push('```\n' + (el.textContent ?? '').replace(/\n$/, '') + '\n```');
    else if (t === 'HR') out.push(el.classList.contains('pb') ? '<div style="page-break-after: always"></div>' : '---');
    else if (t === 'TABLE') {
      const rows = Array.from((el as HTMLTableElement).rows).map((r) => Array.from(r.cells).map((c) => cellText(c, true).replace(/\|/g, '\\|')));
      if (!rows.length) continue;
      const cols = Math.max(...rows.map((r) => r.length));
      const line = (r: string[]) => '| ' + Array.from({ length: cols }, (_, i) => r[i] ?? '').join(' | ') + ' |';
      out.push([line(rows[0]), '|' + ' --- |'.repeat(cols), ...rows.slice(1).map(line)].join('\n'));
    } else {
      const s = inlineMd(el);
      out.push(s.trim() ? s : '');
    }
  }
  return out.join('\n\n').replace(/\n{3,}/g, '\n\n') + '\n';
}

function mdInline(s: string): string {
  // protect code spans first
  const codes: string[] = [];
  s = s.replace(/`([^`]+)`/g, (_m, c: string) => {
    codes.push(c);
    return `\u0000${codes.length - 1}\u0000`;
  });
  const escapes: string[] = [];
  s = s.replace(/\\([\\`*_[\]#>+\-.!|~])/g, (_m, c: string) => {
    escapes.push(c);
    return `\u0001${escapes.length - 1}\u0001`;
  });
  s = escHtml(s);
  s = s.replace(/!\[([^\]]*)\]\(([^)\s]+)\)/g, (_m, alt: string) => escHtml(alt));
  s = s.replace(/\[([^\]]+)\]\(([^)\s]+)\)/g, (_m, txt: string, url: string) => (/^(https?:|mailto:|#)/i.test(url) ? `<a href="${url}">${txt}</a>` : txt));
  s = s.replace(/(^|[\s(])(https?:\/\/[^\s<)]+)/g, (_m, pre: string, url: string) => `${pre}<a href="${url}">${url}</a>`);
  s = s.replace(/\*\*\*(\S(?:.*?\S)?)\*\*\*/g, '<b><i>$1</i></b>');
  s = s.replace(/(\*\*|__)(\S(?:.*?\S)?)\1/g, '<b>$2</b>');
  s = s.replace(/(^|[^\w*])\*(\S(?:.*?\S)?)\*(?!\*)/g, '$1<i>$2</i>');
  s = s.replace(/(^|[^\w])_(\S(?:.*?\S)?)_(?!\w)/g, '$1<i>$2</i>');
  s = s.replace(/~~(\S(?:.*?\S)?)~~/g, '<s>$1</s>');
  s = s.replace(/\u0001(\d+)\u0001/g, (_m, i: string) => escHtml(escapes[Number(i)]));
  s = s.replace(/\u0000(\d+)\u0000/g, (_m, i: string) => `<code>${escHtml(codes[Number(i)])}</code>`);
  return s;
}

/** A small Markdown reader: headings, paragraphs, lists (nested by indent), quotes, code fences, rules, tables. */
export function markdownToHtml(md: string): string {
  const lines = md.replace(/\r\n?/g, '\n').split('\n');
  let html = '';
  let i = 0;
  let para: string[] = [];
  const flushPara = () => {
    if (para.length) html += `<p>${para.map(mdInline).join('<br>')}</p>`;
    para = [];
  };
  while (i < lines.length) {
    const line = lines[i];
    if (/^\s*```/.test(line)) {
      flushPara();
      const code: string[] = [];
      i++;
      while (i < lines.length && !/^\s*```/.test(lines[i])) code.push(lines[i++]);
      i++;
      html += `<pre>${escHtml(code.join('\n'))}</pre>`;
      continue;
    }
    if (!line.trim()) {
      flushPara();
      i++;
      continue;
    }
    let m = /^(#{1,6})\s+(.*?)\s*#*\s*$/.exec(line);
    if (m) {
      flushPara();
      const lvl = Math.min(4, m[1].length);
      html += `<h${lvl}>${mdInline(m[2])}</h${lvl}>`;
      i++;
      continue;
    }
    if (/^\s*([-*_])(\s*\1){2,}\s*$/.test(line)) {
      flushPara();
      html += '<hr>';
      i++;
      continue;
    }
    if (/page-break-after:\s*always/.test(line)) {
      flushPara();
      html += '<hr class="pb">';
      i++;
      continue;
    }
    if (/^\s*>/.test(line)) {
      flushPara();
      const q: string[] = [];
      while (i < lines.length && /^\s*>/.test(lines[i])) q.push(lines[i++].replace(/^\s*>\s?/, ''));
      html += `<blockquote>${q.map(mdInline).join('<br>')}</blockquote>`;
      continue;
    }
    if (/^\s*\|.*\|\s*$/.test(line) && i + 1 < lines.length && /^\s*\|?\s*:?-{3,}/.test(lines[i + 1])) {
      flushPara();
      const cells = (l: string) => l.trim().replace(/^\||\|$/g, '').split(/(?<!\\)\|/).map((c) => mdInline(c.trim().replace(/\\\|/g, '|')));
      const head = cells(line);
      i += 2;
      let t = `<table><thead><tr>${head.map((c) => `<th>${c}</th>`).join('')}</tr></thead><tbody>`;
      while (i < lines.length && /^\s*\|.*\|\s*$/.test(lines[i])) t += `<tr>${cells(lines[i++]).map((c) => `<td>${c}</td>`).join('')}</tr>`;
      html += t + '</tbody></table>';
      continue;
    }
    if (/^\s*([-*+]|\d+[.)])\s+/.test(line)) {
      flushPara();
      // collect list lines, nest by indentation (2+ spaces per level)
      type Item = { ind: number; ordered: boolean; text: string };
      const items: Item[] = [];
      while (i < lines.length && /^\s*([-*+]|\d+[.)])\s+/.test(lines[i])) {
        const mm = /^(\s*)([-*+]|\d+[.)])\s+(.*)$/.exec(lines[i])!;
        items.push({ ind: mm[1].replace(/\t/g, '    ').length, ordered: /\d/.test(mm[2]), text: mm[3] });
        i++;
      }
      const stack: { ind: number; tag: string }[] = [];
      for (const it of items) {
        while (stack.length && it.ind < stack[stack.length - 1].ind) html += `</li></${stack.pop()!.tag}>`;
        const top = stack[stack.length - 1];
        if (!top || it.ind > top.ind) {
          const tag = it.ordered ? 'ol' : 'ul';
          html += `<${tag}>`;
          stack.push({ ind: it.ind, tag });
        } else html += '</li>';
        const task = /^\[( |x)\]\s+(.*)$/i.exec(it.text);
        html += `<li>${task ? (task[1] === ' ' ? '☐ ' : '☑ ') + mdInline(task[2]) : mdInline(it.text)}`;
      }
      while (stack.length) html += `</li></${stack.pop()!.tag}>`;
      continue;
    }
    m = /^(.*?)\s{2,}$/.exec(line);
    para.push(m ? m[1] : line);
    i++;
  }
  flushPara();
  return html;
}

// ---------------- standalone HTML ----------------

export function toHtmlDocument(root: HTMLElement, page: PageSetup, title: string): string {
  const { w } = pageDims(page);
  return `<!doctype html>
<html><head><meta charset="utf-8"><title>${escHtml(title)}</title>
<style>
body{margin:0;background:#f3f4f6;font:11pt/1.4 Calibri,'Segoe UI',Arial,sans-serif;color:#1f1f1f}
main{background:#fff;max-width:${Math.round(w)}px;margin:24px auto;padding:${Math.round(page.mt)}px ${Math.round(page.mr)}px ${Math.round(page.mb)}px ${Math.round(page.ml)}px;box-sizing:border-box;box-shadow:0 1px 4px rgba(0,0,0,.15);white-space:pre-wrap;tab-size:4}
p{margin:0 0 8px}h1,h2,h3,h4{margin:18px 0 8px;font-weight:600}h1{font-size:20pt;color:#1f3d7a}h2{font-size:16pt;color:#2b5fb4}h3{font-size:13pt;color:#2b4a80}h4{font-size:11pt;font-style:italic;color:#2b4a80}
.title{font-size:28pt;margin-bottom:4px}.subtitle{font-size:15pt;color:#5a6378;margin-bottom:14px}
blockquote{margin:8px 40px;font-style:italic;color:#555}pre{background:#f3f4f6;padding:8px 10px;font:10pt Consolas,monospace;white-space:pre-wrap}
table{border-collapse:collapse;width:100%;margin:0 0 8px}td,th{border:1px solid #808080;padding:4px 7px;vertical-align:top}
img{max-width:100%;height:auto}hr.pb{border:0;break-after:page}ul,ol{margin:0 0 8px;padding-left:28px}
@media print{body{background:#fff}main{box-shadow:none;margin:0;max-width:none;padding:0}}
</style></head><body><main>${root.innerHTML}</main></body></html>`;
}

// ---------------- single file web page (.mht) ----------------

// absolute part locations (Chrome resolves picture links against the page part)
const BASE = 'file:///C:/Pagely/';

function b64Lines(bytes: Uint8Array): string {
  let bin = '';
  for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  return btoa(bin).replace(/.{76}/g, '$&\r\n');
}

/** MIME HTML archive: the standalone HTML page with its pictures as separate parts (Word, Edge, Chrome). */
export function toMht(root: HTMLElement, page: PageSetup, title: string): Uint8Array {
  const parts: { type: string; loc: string; data: string }[] = [];
  let html = toHtmlDocument(root, page, title);
  let n = 0;
  html = html.replace(/(<img\b[^>]*?\bsrc=")data:(image\/[a-z+.-]+);base64,([^"]*)"/gi, (_m, pre: string, type: string, data: string) => {
    const loc = `${title.replace(/[^\w.-]+/g, '_') || 'document'}_files/image${String(++n).padStart(3, '0')}.${type.split('/')[1].replace('jpeg', 'jpg').replace('svg+xml', 'svg')}`;
    parts.push({ type, loc, data: data.replace(/\s+/g, '').replace(/.{76}/g, '$&\r\n') });
    return `${pre}${loc}"`;
  });
  const boundary = '----=_NextPart_Pagely_' + Date.now().toString(16);
  let out = `MIME-Version: 1.0\r\nContent-Type: multipart/related; boundary="${boundary}"; type="text/html"\r\n\r\n`;
  out += `--${boundary}\r\nContent-Type: text/html; charset="utf-8"\r\nContent-Transfer-Encoding: base64\r\nContent-Location: ${BASE}document.htm\r\n\r\n${b64Lines(new TextEncoder().encode(html))}\r\n`;
  for (const p of parts) out += `--${boundary}\r\nContent-Type: ${p.type}\r\nContent-Transfer-Encoding: base64\r\nContent-Location: ${BASE}${p.loc}\r\n\r\n${p.data}\r\n`;
  out += `--${boundary}--\r\n`;
  return new TextEncoder().encode(out);
}
