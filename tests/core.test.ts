// @vitest-environment jsdom
import { describe, it, expect } from 'vitest';
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate';
import { sanitizeHtml, textToHtml } from '../src/core/sanitize';
import { writeDocx, readDocx, writeFlatOpc, readFlatOpc, fontSizePt } from '../src/core/docx';
import { deleteColumn, deleteRow, insertColumn, insertRow, tableGrid } from '../src/core/structure';
import { writeOdt } from '../src/core/odt';
import { writeRtf } from '../src/core/rtf';
import { toMarkdown, markdownToHtml, toPlainText, toMht } from '../src/core/textfmt';
import { defaultPage, normalizePage, parsePagely, serializePagely, fitMargins } from '../src/core/page';

const root = (html: string) => {
  const d = document.createElement('div');
  d.innerHTML = sanitizeHtml(html);
  return d;
};

describe('sanitizer', () => {
  it('drops scripts, handlers and unsafe links', () => {
    const out = sanitizeHtml('<p onclick="x()">Hi<script>alert(1)</script><a href="javascript:alert(1)">bad</a><a href="https://ok.com">ok</a></p><iframe src="x"></iframe>');
    expect(out).not.toMatch(/script|onclick|javascript|iframe/);
    expect(out).toContain('<a href="https://ok.com">ok</a>');
    expect(out).toContain('bad');
  });
  it('keeps only data-URL images', () => {
    expect(sanitizeHtml('<p><img src="https://x.com/a.png"><img src="data:image/png;base64,iVBORw0KGgo=" width="20"></p>')).toBe('<p><img src="data:image/png;base64,iVBORw0KGgo=" width="20"></p>');
    expect(sanitizeHtml('<p><img src="data:image/svg+xml;base64,AAAA"></p>')).not.toContain('img');
  });
  it('wraps stray inline content in paragraphs and unwraps divs', () => {
    expect(sanitizeHtml('hello <b>world</b><div>two</div><div><p>three</p></div>')).toBe('<p>hello <b>world</b></p><p>two</p><p>three</p>');
  });
  it('filters styles', () => {
    const out = sanitizeHtml('<p style="color: red; position: absolute; background: url(x); text-align: center">a</p>');
    expect(out).toContain('color: red');
    expect(out).toContain('text-align: center');
    expect(out).not.toMatch(/position|url/);
  });
  it('converts font tags and lifts blocks out of paragraphs', () => {
    expect(sanitizeHtml('<font color="#ff0000" size="5">x</font>')).toContain('font-size: 18pt');
    const out = sanitizeHtml('<p>a<ul><li>b</li></ul>c</p>');
    expect(out).toBe('<p>a</p><ul><li>b</li></ul><p>c</p>');
  });
  it('repairs list and table structure', () => {
    expect(sanitizeHtml('<ul>x<li>a</li><ul><li>b</li></ul></ul>')).toBe('<ul><li>x</li><li>a<ul><li>b</li></ul></li></ul>');
    expect(sanitizeHtml('<table><tr><td>1</td><td>2</td></tr></table>')).toBe('<table><tbody><tr><td>1</td><td>2</td></tr></tbody></table>');
    expect(sanitizeHtml('<li>loose</li>')).toBe('<ul><li>loose</li></ul>');
  });
  it('keeps page breaks and title classes', () => {
    expect(sanitizeHtml('<p class="title evil">T</p><hr class="pb x">')).toBe('<p class="title">T</p><hr class="pb">');
  });
  it('survives deep nesting', () => {
    const deep = '<span>'.repeat(200) + 'x' + '</span>'.repeat(200);
    expect(sanitizeHtml(deep)).toContain('x');
  });
  it('text to paragraphs escapes html', () => {
    expect(textToHtml('a<b>\n\nc')).toBe('<p>a&lt;b&gt;</p><p><br></p><p>c</p>');
  });
});

describe('docx', () => {
  const sample =
    '<p class="title">My Title</p><h1>Heading</h1><p style="text-align: center">Hello <b>bold</b> <i>it</i> <u>u</u> <s>s</s> H<sub>2</sub>O x<sup>2</sup> <span style="color: #ff0000; font-size: 14pt; font-family: Georgia">red</span> <a href="https://example.com">link</a></p>' +
    '<ul><li>one<ul><li>nested</li></ul></li><li>two</li></ul><ol style="list-style-type: upper-roman"><li>first</li><li>second</li></ol>' +
    '<hr class="pb"><table><tbody><tr><td colspan="2">wide</td></tr><tr><td>a</td><td style="background-color: #ffff00">b</td></tr></tbody></table><blockquote>quoted</blockquote><pre>code line 1\ncode line 2</pre>' +
    '<p><img src="data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==" width="120" height="60"></p>';

  it('writes a valid package', () => {
    const page = { ...defaultPage(), header: 'Report', pageNumbers: 'bottom-center' as const };
    const bytes = writeDocx(root(sample), page);
    const files = unzipSync(bytes);
    for (const f of ['[Content_Types].xml', '_rels/.rels', 'word/document.xml', 'word/styles.xml', 'word/numbering.xml', 'word/_rels/document.xml.rels', 'word/header1.xml', 'word/footer1.xml', 'word/media/image1.png']) expect(files[f], f).toBeTruthy();
    const doc = strFromU8(files['word/document.xml']);
    expect(doc).toContain('w:val="Title"');
    expect(doc).toContain('w:val="Heading1"');
    expect(doc).toContain('<w:b/>');
    expect(doc).toContain('w:val="FF0000"');
    expect(doc).toContain('<w:sz w:val="28"/>');
    expect(doc).toContain('<w:hyperlink');
    expect(doc).toContain('<w:br w:type="page"/>');
    expect(doc).toContain('<w:gridSpan w:val="2"/>');
    expect(doc).toContain('w:fill="FFFF00"');
    expect(doc).toContain('<w:jc w:val="center"/>');
    expect(strFromU8(files['word/numbering.xml'])).toContain('upperRoman');
  });

  it('round-trips through the reader', () => {
    const page = { ...defaultPage(), landscape: true, mt: 48, header: 'Head {page}' };
    const back = readDocx(writeDocx(root(sample), page));
    const d = root(back.html);
    expect(d.querySelector('.title')?.textContent).toBe('My Title');
    expect(d.querySelector('h1')?.textContent).toBe('Heading');
    expect(d.querySelector('b')?.textContent).toBe('bold');
    expect(d.querySelector('sub')?.textContent).toBe('2');
    expect(d.querySelector('a')?.getAttribute('href')).toBe('https://example.com');
    expect(d.querySelector('ul ul li')?.textContent).toBe('nested');
    expect(d.querySelectorAll('ol li').length).toBe(2);
    expect((d.querySelector('ol') as HTMLElement).style.listStyleType).toBe('upper-roman');
    expect(d.querySelector('hr.pb')).toBeTruthy();
    expect(d.querySelector('td[colspan="2"]')?.textContent).toBe('wide');
    expect(d.querySelector('blockquote')?.textContent).toBe('quoted');
    // a code block stays one block
    expect(d.querySelectorAll('pre').length).toBe(1);
    expect(d.querySelector('pre')?.innerHTML).toBe('code line 1<br>code line 2');
    expect(d.querySelector('img')?.getAttribute('width')).toBe('120');
    expect(back.page.landscape).toBe(true);
    expect(Math.round(back.page.mt)).toBe(48);
    expect(back.page.header).toBe('Head {page}');
    expect((d.querySelector('p[style*="center"]') as HTMLElement)?.textContent).toContain('Hello');
    expect(d.innerHTML).toContain('font-size: 14pt');
  });

  it('rejects junk', () => {
    expect(() => readDocx(new Uint8Array([1, 2, 3]))).toThrow(/not a valid Word/);
  });

  it('reads rowspans from vertical merges', () => {
    const d = root('<table><tbody><tr><td rowspan="2">tall</td><td>a</td></tr><tr><td>b</td></tr></tbody></table>');
    const back = root(readDocx(writeDocx(d, defaultPage())).html);
    expect(back.querySelector('td[rowspan="2"]')?.textContent).toBe('tall');
    expect(back.querySelectorAll('td').length).toBe(3);
  });

  it('font size parsing', () => {
    expect(fontSizePt('16px')).toBe(12);
    expect(fontSizePt('14pt')).toBe(14);
    expect(fontSizePt('xxx-large')).toBe(36);
  });
});

describe('markdown and text', () => {
  it('exports markdown', () => {
    const md = toMarkdown(root('<h2>Title</h2><p>a <b>b</b> <i>c</i> <a href="https://x.y">l</a></p><ul><li>one</li><li>two<ul><li>sub</li></ul></li></ul><ol><li>x</li></ol><table><tbody><tr><td>h1</td><td>h2</td></tr><tr><td>1</td><td>2</td></tr></tbody></table>'));
    expect(md).toContain('## Title');
    expect(md).toContain('a **b** *c* [l](https://x.y)');
    expect(md).toContain('- one\n- two\n    - sub');
    expect(md).toContain('1. x');
    expect(md).toContain('| h1 | h2 |');
  });
  it('imports markdown', () => {
    const d = root(markdownToHtml('# Hi\n\nSome **bold** and *it* and `code`.\n\n- a\n  - b\n- c\n\n1. one\n\n> quote\n\n```\nx < y\n```\n\n| A | B |\n| --- | --- |\n| 1 | 2 |\n'));
    expect(d.querySelector('h1')?.textContent).toBe('Hi');
    expect(d.querySelector('b')?.textContent).toBe('bold');
    expect(d.querySelector('code')?.textContent).toBe('code');
    expect(d.querySelector('ul ul li')?.textContent).toBe('b');
    expect(d.querySelector('ol li')?.textContent).toBe('one');
    expect(d.querySelector('blockquote')?.textContent).toBe('quote');
    expect(d.querySelector('pre')?.textContent).toBe('x < y');
    expect(d.querySelectorAll('td').length).toBe(2);
  });
  it('markdown round trip keeps escapes', () => {
    const d = root('<p>2 * 3 = 6 and [not a link]</p>');
    const back = root(markdownToHtml(toMarkdown(d)));
    expect(back.textContent).toBe('2 * 3 = 6 and [not a link]');
  });
  it('plain text', () => {
    expect(toPlainText(root('<p>a<br>b</p><ul><li>x</li></ul><table><tbody><tr><td>1</td><td>2</td></tr></tbody></table>'))).toBe('a\nb\n• x\n1\t2');
  });
});

describe('page setup and native format', () => {
  it('normalizes bad values', () => {
    const p = normalizePage({ size: 'Huge', mt: -5, ml: 'x', pageNumbers: 'everywhere', header: 7 });
    expect(p.size).toBe('A4');
    expect(p.mt).toBe(0);
    expect(p.ml).toBe(96);
    expect(p.pageNumbers).toBe('none');
    expect(p.header).toBe('');
  });
  it('keeps room for text when margins are too large', () => {
    const p = { ...defaultPage(), ml: 600, mr: 600 };
    fitMargins(p);
    expect(p.width - p.ml - p.mr).toBeGreaterThanOrEqual(95.9);
  });
  it('round-trips .pagely', () => {
    const f = { html: '<p>x</p>', page: { ...defaultPage(), footer: 'f' } };
    expect(parsePagely(serializePagely(f))).toEqual(f);
    expect(() => parsePagely('{"app":"other"}')).toThrow();
    expect(() => parsePagely('nope')).toThrow();
  });
});

describe('compatibility with Google Docs and Word', () => {
  it('Google Docs clipboard: wrapper <b> is not bold, styles kept', () => {
    const gd = '<meta charset="utf-8"><b style="font-weight:normal;" id="docs-internal-guid-1234"><p dir="ltr" style="line-height:1.38;margin-top:0pt;margin-bottom:0pt;"><span style="font-size:11pt;font-family:Arial,sans-serif;color:#000000;background-color:transparent;font-weight:700;font-style:normal;text-decoration:none;vertical-align:baseline;white-space:pre-wrap;">Bold</span><span style="font-size:11pt;font-family:Arial,sans-serif;font-weight:400;font-style:italic;">ital</span></p><ul style="margin-top:0;margin-bottom:0;"><li dir="ltr" style="list-style-type:disc;font-size:11pt;"><p dir="ltr" style="line-height:1.38;margin-top:0pt;margin-bottom:0pt;"><span>item</span></p></li></ul></b>';
    const d = root(gd);
    expect(d.querySelector('b')).toBeNull();
    expect(d.firstElementChild?.tagName).toBe('P');
    expect(d.innerHTML).toContain('font-weight: 700');
    expect(d.innerHTML).toContain('font-style: italic');
    expect(d.innerHTML).not.toContain('transparent');
    expect(d.querySelector('ul li')?.textContent).toBe('item');
    const x = unzipSync(writeDocx(d, defaultPage()));
    const xml = strFromU8(x['word/document.xml']);
    expect(xml).toMatch(/<w:b\/>[\s\S]*Bold/);
    expect(xml).toContain('w:ascii="Arial"');
  });
  it('Word clipboard: list paragraphs become nested lists, markers dropped', () => {
    const w = '<p class=MsoListParagraphCxSpFirst style="text-indent:-.25in;mso-list:l0 level1 lfo1"><![if !supportLists]><span style="font-family:Symbol;mso-fareast-font-family:Symbol"><span style="mso-list:Ignore">·<span style="font:7.0pt \'Times New Roman\'">&nbsp;&nbsp;</span></span></span><![endif]>One</p>' +
      '<p class=MsoListParagraphCxSpMiddle style="margin-left:1.0in;mso-list:l0 level2 lfo1"><span style="mso-list:Ignore">o<span>&nbsp;</span></span>Sub</p>' +
      '<p class=MsoNormal>Text<o:p></o:p></p>' +
      '<p class=MsoListParagraph style="mso-list:l1 level1 lfo2"><span style="mso-list:Ignore">1.<span>&nbsp;</span></span>Num</p>';
    const d = root(w);
    expect(d.querySelector('ul > li')?.firstChild?.textContent).toBe('One');
    expect(d.querySelector('ul li ul li')?.textContent).toBe('Sub');
    expect(d.querySelector('ol li')?.textContent).toBe('Num');
    expect(d.textContent).not.toContain('·');
    expect(d.querySelectorAll('p').length).toBe(1);
  });
  it('Google Docs .docx: default Arial font becomes the body font', () => {
    // build a minimal Google-style docx by patching our own output's styles
    const bytes = writeDocx(root('<p>Hello</p><ul><li>a</li></ul>'), defaultPage());
    const files = unzipSync(bytes);
    let st = strFromU8(files['word/styles.xml']);
    st = st.replace('<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/>', '<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:sz w:val="22"/><w:szCs w:val="22"/>');
    files['word/styles.xml'] = new TextEncoder().encode(st);
    const d = root(readDocx(zipSync(files)).html);
    expect((d.querySelector('p') as HTMLElement).style.fontFamily).toContain('Arial');
    expect((d.querySelector('li') as HTMLElement).style.fontFamily).toContain('Arial');
  });
});

describe('release 0.2.0 fixes', () => {
  it('keeps list numbering at 1 when no start is given', () => {
    expect(sanitizeHtml('<ol><li>a</li></ol>')).toBe('<ol><li>a</li></ol>');
    expect(sanitizeHtml('<ol start="3"><li>a</li></ol>')).toContain('start="3"');
  });
  it('round-trips horizontal lines and blank pages through docx', () => {
    const r = root('<p>a</p><hr><p>b</p><hr class="pb"><hr class="pb"><p>c</p>');
    const back = root(readDocx(writeDocx(r, defaultPage())).html);
    expect(Array.from(back.children).map((e) => e.tagName + (e.className ? '.' + e.className : '')).join(',')).toBe('P,HR,P,HR.pb,HR.pb,P');
  });
  it('exports lists inside table cells as text', () => {
    const r = root('<table><tbody><tr><td>x<ol><li>one</li><li>two</li></ol></td></tr></tbody></table>');
    expect(toPlainText(r)).toContain('1. one');
    expect(toMarkdown(r)).toContain('two');
  });
});

describe('Word content Pagely cannot keep', () => {
  const NS = 'xmlns:w="w" xmlns:m="m" xmlns:mc="mc" xmlns:wps="wps" xmlns:r="r"';
  const docx = (body: string, extra: Record<string, string> = {}) => {
    const files: Record<string, Uint8Array> = { 'word/document.xml': strToU8(`<w:document ${NS}><w:body>${body}</w:body></w:document>`) };
    for (const [k, v] of Object.entries(extra)) files[k] = strToU8(v);
    return readDocx(zipSync(files));
  };
  const run = (t: string) => `<w:r><w:t>${t}</w:t></w:r>`;

  it('keeps text moved with Track Changes, once, in its new place', () => {
    const r = docx(
      `<w:p><w:pPr><w:rPr><w:moveFrom w:id="1"/></w:rPr></w:pPr><w:moveFrom w:id="2">${run('moved')}</w:moveFrom></w:p>` +
        `<w:p>${run('stays')}</w:p><w:p><w:moveTo w:id="3">${run('moved')}</w:moveTo></w:p>`,
    );
    expect(Array.from(root(r.html).querySelectorAll('p')).map((p) => p.textContent)).toEqual(['stays', 'moved']);
    expect(r.lost.join()).toMatch(/Tracked changes/);
  });

  it('names what would be lost', () => {
    const r = docx(
      `<w:p><w:commentRangeStart w:id="0"/>${run('a')}<w:r><w:footnoteReference w:id="2"/></w:r><m:oMath/></w:p>` +
        '<w:p><w:r><mc:AlternateContent><mc:Choice><w:drawing><wps:wsp><wps:txbx><w:txbxContent/></wps:txbx></wps:wsp></w:drawing></mc:Choice></mc:AlternateContent></w:r></w:p>' +
        `<w:p><w:pPr><w:sectPr><w:cols w:num="2"/></w:sectPr></w:pPr></w:p><w:p>${run('b')}</w:p>`,
    );
    for (const label of [/^Comments/, /^Footnotes/, /^Equations/, /^Text boxes/, /^Section breaks/, /^Text columns/]) expect(r.lost.some((l) => label.test(l))).toBe(true);
    expect(r.lost).toHaveLength(6);
  });

  it('flags custom styles but not the everyday built-in ones', () => {
    const styles = (name: string) => ({ 'word/styles.xml': `<w:styles ${NS}><w:style w:type="paragraph" w:styleId="S"><w:name w:val="${name}"/><w:pPr><w:ind w:left="720"/></w:pPr></w:style></w:styles>` });
    const body = `<w:p><w:pPr><w:pStyle w:val="S"/></w:pPr>${run('a')}</w:p>`;
    expect(docx(body, styles('List Paragraph')).lost).toEqual([]);
    expect(docx(body, styles('Company Quote')).lost).toHaveLength(1);
  });

  it('never warns about files Pagely wrote, and keeps cell alignment', () => {
    const page = { ...defaultPage(), header: 'Report', pageNumbers: 'bottom-center' as const };
    const d = root(
      '<p class="title">T</p><h1>H</h1><p style="text-align: center">x <b>b</b> <a href="https://example.com">l</a></p><ul><li>one<ul><li>two</li></ul></li></ul><hr><hr class="pb"><blockquote>q</blockquote><pre>c</pre>' +
        '<table><tbody><tr><td style="text-align: center">a</td><td>b</td></tr></tbody></table>' +
        '<p><img src="data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==" width="20" height="20"></p>',
    );
    const r = readDocx(writeDocx(d, page));
    expect(r.lost).toEqual([]);
    expect(root(r.html).querySelector('td')?.style.textAlign).toBe('center');
  });
});

describe('bugs found by the random tester', () => {
  const back = (html: string) => root(readDocx(writeDocx(root(html), defaultPage())).html);

  it('keeps lists, line breaks and pictures where Word files lost them', () => {
    expect(back('<ul><li>a<ul><li>b</li></ul>after</li></ul>').innerHTML).toBe('<ul><li>a<ul><li>b</li></ul></li><li>after</li></ul>');
    expect(back('<table><tbody><tr><td>x<ul><li>one</li><li>two</li></ul>y</td></tr></tbody></table>').querySelector('td')?.innerHTML).toBe('x<ul><li>one</li><li>two</li></ul>y');
    expect(back('<p><b>one<br></b>two</p>').querySelector('p')?.innerHTML).toContain('<br>');
    const live = document.createElement('div');
    live.innerHTML = '<p><strike>gone</strike></p>'; // what the Strikethrough button makes
    expect(readDocx(writeDocx(live, defaultPage())).html).toContain('<s>gone</s>');
  });

  it('keeps alignment and spacing of list items and cells, and header rows', () => {
    const li = back('<ul><li style="text-align: center; line-height: 2; margin-top: 20px">a</li></ul>').querySelector('li')!;
    expect([li.style.textAlign, li.style.lineHeight, li.style.marginTop]).toEqual(['center', '2', '20px']);
    expect(back('<table><tbody><tr><td style="text-align: right; line-height: 2">a</td></tr></tbody></table>').querySelector('td')?.style.lineHeight).toBe('2');
    const cell = back('<table><tbody><tr><td style="text-align: center"><ul><li>a</li><li style="text-align: right">b</li></ul></td><td><ul><li style="text-align: center">c</li><li>d</li></ul></td></tr></tbody></table>');
    expect(Array.from(cell.querySelectorAll('li')).map((x) => x.style.textAlign || x.closest('td')!.style.textAlign || 'left')).toEqual(['center', 'right', 'center', 'left']);
    const t = back('<table><thead><tr><th>h</th></tr></thead><tbody><tr><td>x</td></tr></tbody></table>');
    expect(t.querySelector('thead th')?.outerHTML).toBe('<th>h</th>');
    expect(t.querySelector('tbody td')?.innerHTML).toBe('x');
  });

  it('makes uneven tables a full grid', () => {
    const t = root('<table><tr><td rowspan="5">a</td><td colspan="999">b</td></tr><tr><td>c</td></tr><tr></tr></table>').querySelector('table')!;
    expect(t.rows.length).toBe(2);
    expect(t.rows[0].cells[0].rowSpan).toBe(2);
    expect(t.rows[0].cells[1].colSpan).toBe(1);
    const short = root('<table><tr><td>a</td><td>b</td></tr><tr><td>c</td></tr></table>').querySelector('table')!;
    expect(short.rows[1].cells.length).toBe(2);
  });

  it('adds and deletes rows and columns across merged cells', () => {
    const make = () => root('<table><tr><td rowspan="2">a</td><td>b</td></tr><tr><td>c</td></tr></table>').querySelector('table')!;
    const text = (t: HTMLTableElement) => tableGrid(t).map((r) => r.map((c) => c?.textContent || '-').join('')).join('/');
    let t = make();
    insertRow(t, t.rows[0], true);
    expect(text(t)).toBe('ab/a-/ac');
    t = make();
    insertColumn(t, 1);
    expect(text(t)).toBe('a-b/a-c');
    t = make();
    deleteRow(t, t.rows[0]);
    expect(text(t)).toBe('ac');
    t = make();
    deleteColumn(t, 0);
    expect(text(t)).toBe('b/c');
  });

  it('cleans a document the same way twice', () => {
    for (const h of ['<p><a href="#x"><b><p>x</p></b></a></p>', '<b><li>x<table><tr><td>y</td></tr></table></li></b>', '<blockquote><p>a</p><p>b</p></blockquote>', '<pre>\n\nx</pre>', '<ul><p>a</p><ul><li>b</li></ul>c</ul>']) {
      const once = sanitizeHtml(h);
      expect(sanitizeHtml(once)).toBe(once);
    }
    expect(sanitizeHtml('<blockquote><p>a</p><p>b</p></blockquote>')).toBe('<blockquote>a</blockquote><blockquote>b</blockquote>');
  });

  it('gives a clear error or opens what it can from a damaged file', () => {
    const files = unzipSync(writeDocx(root('<p>hello</p>'), defaultPage()));
    files['word/document.xml'] = strToU8(strFromU8(files['word/document.xml']).replace('<w:t', '< <w:t'));
    expect(() => readDocx(zipSync(files))).not.toThrow();
  });
});

describe('more export formats', () => {
  const sample = () => root('<h1>Title</h1><p style="text-align: center">Hello <b>bold</b> <a href="https://ok.com">link</a> ünï</p><ol start="3"><li>three<ul><li>sub</li></ul></li></ol><table><tbody><tr><td colspan="2">wide</td></tr><tr><td>a</td><td>b</td></tr></tbody></table><hr class="pb"><p>after</p>');
  const wellFormed = (xml: string) => expect(new DOMParser().parseFromString(xml, 'application/xml').getElementsByTagName('parsererror').length).toBe(0);

  it('writes a .dotx with the template content type that still reads back', () => {
    const bytes = writeDocx(sample(), defaultPage(), 'dotx');
    expect(strFromU8(unzipSync(bytes)['[Content_Types].xml'])).toContain('wordprocessingml.template.main+xml');
    expect(readDocx(bytes).html).toContain('Title');
  });
  it('round-trips a Word XML (Flat OPC) document', () => {
    const xml = strFromU8(writeFlatOpc(sample(), defaultPage()));
    wellFormed(xml);
    expect(xml).toContain('progid="Word.Document"');
    const back = readFlatOpc(xml).html;
    expect(back).toContain('<h1>Title</h1>');
    expect(back).toContain('after');
  });
  it('writes a valid .odt package', () => {
    const files = unzipSync(writeOdt(sample(), defaultPage(), 'Doc'));
    expect(Object.keys(files)[0]).toBe('mimetype');
    expect(strFromU8(files.mimetype)).toBe('application/vnd.oasis.opendocument.text');
    for (const f of ['content.xml', 'styles.xml', 'meta.xml', 'META-INF/manifest.xml']) wellFormed(strFromU8(files[f]));
    const content = strFromU8(files['content.xml']);
    expect(content).toContain('text:outline-level="1"');
    expect(content).toContain('table:number-columns-spanned="2"');
    expect(content).toContain('fo:break-before="page"');
  });
  it('writes ASCII-only RTF with balanced braces', () => {
    const rtf = new TextDecoder().decode(writeRtf(sample(), defaultPage()));
    expect(rtf.startsWith('{\\rtf1')).toBe(true);
    expect(/[^\x00-\x7f]/.test(rtf)).toBe(false);
    expect(rtf).toContain('\\u252?');
    let depth = 0;
    for (let i = 0; i < rtf.length; i++) {
      if (rtf[i] === '\\') i++;
      else if (rtf[i] === '{') depth++;
      else if (rtf[i] === '}') depth--;
      expect(depth).toBeGreaterThanOrEqual(0);
    }
    expect(depth).toBe(0);
  });
  it('writes an MHT archive with pictures as parts', () => {
    const r = root('<p>x<img src="data:image/png;base64,iVBORw0KGgo=" width="20"></p>');
    const mht = new TextDecoder().decode(toMht(r, defaultPage(), 'My doc'));
    expect(mht).toContain('multipart/related');
    expect(mht).toContain('Content-Location: file:///C:/Pagely/My_doc_files/image001.png');
    expect(mht).not.toContain('data:image');
  });
});
