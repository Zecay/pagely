// @vitest-environment jsdom
import { describe, it, expect } from 'vitest';
import { unzipSync, zipSync, strFromU8 } from 'fflate';
import { sanitizeHtml, textToHtml } from '../src/core/sanitize';
import { writeDocx, readDocx, writeFlatOpc, readFlatOpc, fontSizePt } from '../src/core/docx';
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
    expect(d.querySelectorAll('pre').length).toBe(2);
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
