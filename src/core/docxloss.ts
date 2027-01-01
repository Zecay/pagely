// Lists what a Word document contains that Pagely cannot keep, so saving over the original can warn first.
// Everything Pagely writes itself must come back clean here, or its own files would trigger the warning.

import { child, kids, type XNode } from './xml';

/** Labels shown to the user, most important first. */
const LABELS = {
  tracked: 'Tracked changes (all of them become accepted)',
  comments: 'Comments',
  notes: 'Footnotes and endnotes',
  shapes: 'Text boxes and shapes, with the text inside them',
  charts: 'Charts and SmartArt',
  equations: 'Equations',
  pictures: 'Pictures in formats Pagely cannot read',
  embedded: 'Embedded objects and documents',
  hfContent: 'Pictures, tables and watermarks in headers or footers',
  hfVariants: 'Different headers or footers for the first page or odd and even pages',
  sections: 'Section breaks and their own page layouts',
  columns: 'Text columns',
  pictureLayout: 'Picture position, text wrapping, cropping and rotation',
  nestedTables: 'Tables inside tables (their text is kept)',
  tableWidths: 'Table column widths',
  tableBorders: 'Table borders and table styles',
  styles: 'Formatting that comes from custom styles',
  effects: 'Small caps, hidden text and other text effects',
  fields: 'Automatic fields, such as a table of contents (they become plain text)',
  forms: 'Form controls (they become plain text)',
  bookmarks: 'Bookmarks',
  frames: 'Drop caps and frames',
  tabs: 'Custom tab stops',
  pageLook: 'Page color and page borders',
} as const;
type Loss = keyof typeof LABELS;

const TRACKED = new Set(['ins', 'del', 'moveFrom', 'moveTo', 'rPrChange', 'pPrChange', 'sectPrChange', 'tblPrChange', 'trPrChange', 'tcPrChange', 'cellIns', 'cellDel', 'cellMerge']);
const EFFECTS = ['caps', 'smallCaps', 'vanish', 'outline', 'shadow', 'emboss', 'imprint', 'glow', 'reflection', 'textOutline', 'textFill', 'bdr'];
const FORM_CONTROLS = ['dropDownList', 'comboBox', 'date', 'checkbox', 'checkBox'];
const STYLE_RUN_LOOK = ['b', 'i', 'u', 'strike', 'dstrike', 'color', 'caps', 'smallCaps', 'rFonts', 'sz', 'highlight', 'shd', 'vertAlign'];
const STYLE_PARA_LOOK = ['jc', 'ind', 'pBdr', 'shd', 'numPr'];
/** Built-in styles that nearly every Word file uses and that lose nothing visible. */
const PLAIN_STYLE = /^(list paragraph|no spacing|header|footer|hyperlink|followedhyperlink|default paragraph font|placeholder text|normal \(web\)|(annotation|footnote|endnote) (reference|text)|toc \d)$/;
const PLAIN_COLORS = new Set(['auto', '000000', '808080']);

const attr = (n: XNode | undefined, a: string): string | undefined => n?.attrs['w:' + a] ?? n?.attrs[a];
const onOff = (n: XNode | undefined): boolean => !!n && !['0', 'false', 'off'].includes(attr(n, 'val') ?? 'true');
const has = (n: XNode, tags: string[]): boolean => n.children.some((c) => tags.includes(c.tag) || has(c, tags));

export interface LossInput {
  doc: XNode; // root of document.xml
  styles?: XNode;
  settings?: XNode;
  styleKind: Record<string, string>; // styleId -> Pagely block, '' when it has none
  headersFooters: XNode[]; // the parts the last section uses
  canReadPicture: (drawing: XNode) => boolean;
}

export function findLosses(input: LossInput): string[] {
  const found = new Set<Loss>();
  const usedStyles = new Set<string>();

  const drawing = (d: XNode, dropped: boolean) => {
    if (has(d, ['chart', 'relIds'])) found.add('charts');
    else if (has(d, ['wsp', 'wgp', 'wpc', 'txbxContent', 'textbox'])) found.add('shapes');
    else if (has(d, ['blip', 'imagedata'])) {
      if (dropped || !input.canReadPicture(d)) found.add('pictures');
      else if (has(d, ['anchor'])) found.add('pictureLayout');
    } else found.add('shapes');
    const look = (n: XNode): boolean => (n.tag === 'srcRect' && Object.values(n.attrs).some((v) => Number(v) !== 0)) || (n.tag === 'xfrm' && !!Number(n.attrs.rot)) || n.children.some(look);
    if (look(d)) found.add('pictureLayout');
  };

  const table = (t: XNode) => {
    const w = kids(child(t, 'tblGrid'), 'gridCol').map((c) => Number(attr(c, 'w')) || 0);
    if (w.length > 1 && Math.max(...w) - Math.min(...w) > Math.max(...w) * 0.05) found.add('tableWidths');
    const pr = child(t, 'tblPr');
    const styleId = attr(child(pr, 'tblStyle'), 'val');
    const borders = child(pr, 'tblBorders');
    const styleName = styleId ? nameOf(styleId) : '';
    if (borders) {
      const plain = ['top', 'bottom', 'insideH', 'insideV'].every((side) => {
        const b = child(borders, side);
        return attr(b, 'val') === 'single' && (Number(attr(b, 'sz')) || 4) <= 8 && PLAIN_COLORS.has((attr(b, 'color') ?? 'auto').toLowerCase());
      });
      if (!plain) found.add('tableBorders');
    } else if (styleName !== 'table grid') found.add('tableBorders'); // borderless or styled: Pagely draws a plain grid
    if (styleId && !['table grid', 'normal table'].includes(styleName)) found.add('tableBorders');
  };

  const byId: Record<string, XNode> = {};
  for (const s of kids(input.styles, 'style')) byId[attr(s, 'styleId') ?? ''] = s;
  const nameOf = (id: string) => (attr(child(byId[id], 'name'), 'val') ?? id).toLowerCase();

  const walk = (n: XNode, parent: string, inCell: boolean): void => {
    const t = n.tag;
    if (TRACKED.has(t)) found.add('tracked');
    switch (t) {
      case 'AlternateContent':
        drawing(child(n, 'Choice') ?? n, true); // the reader skips these completely
        return;
      case 'drawing':
      case 'pict':
        drawing(n, false);
        return;
      case 'oMath':
      case 'oMathPara':
        found.add('equations');
        return;
      case 'object':
      case 'altChunk':
        found.add('embedded');
        return;
      case 'commentRangeStart':
      case 'commentReference':
        found.add('comments');
        return;
      case 'footnoteReference':
      case 'endnoteReference':
        found.add('notes');
        return;
      case 'sectPr':
        if (parent === 'pPr') found.add('sections');
        if (Number(attr(child(n, 'cols'), 'num')) > 1) found.add('columns');
        if (child(n, 'pgBorders')) found.add('pageLook');
        break;
      case 'tbl':
        if (inCell) found.add('nestedTables');
        else table(n);
        break;
      case 'tc':
        inCell = true;
        break;
      case 'tcBorders':
        if (n.children.length) found.add('tableBorders');
        return;
      case 'pStyle':
      case 'rStyle':
        usedStyles.add(attr(n, 'val') ?? '');
        return;
      case 'rPr':
        if (parent === 'r' && EFFECTS.some((e) => onOff(child(n, e)))) found.add('effects');
        break;
      case 'instrText':
        if (n.text.trim()) found.add('fields');
        return;
      case 'fldSimple':
        found.add('fields');
        break;
      case 'ffData':
        found.add('forms');
        return;
      case 'sdtPr':
        if (FORM_CONTROLS.some((c) => child(n, c))) found.add('forms');
        return;
      case 'bookmarkStart':
        // names starting with _ are made by Word itself
        if (!(attr(n, 'name') ?? '_').startsWith('_')) found.add('bookmarks');
        return;
      case 'framePr':
        found.add('frames');
        return;
      case 'tabs':
        if (parent === 'pPr') found.add('tabs');
        return;
      case 'background':
        found.add('pageLook');
        return;
    }
    for (const c of n.children) walk(c, t, inCell);
  };
  walk(input.doc, '', false);

  // styles the text uses whose look the reader does not carry over
  const looks = (s: XNode | undefined, depth = 0): boolean => {
    if (!s || depth > 10 || PLAIN_STYLE.test((attr(child(s, 'name'), 'val') ?? '').toLowerCase())) return false;
    const isDefault = onOff(s.attrs['w:default'] !== undefined ? { ...s, attrs: { val: s.attrs['w:default'] } } : undefined);
    // the reader does take over the font and size of the default style
    const run = isDefault ? STYLE_RUN_LOOK.filter((x) => x !== 'rFonts' && x !== 'sz') : STYLE_RUN_LOOK;
    if (run.some((x) => child(child(s, 'rPr'), x)) || STYLE_PARA_LOOK.some((x) => child(child(s, 'pPr'), x))) return true;
    return !isDefault && looks(byId[attr(child(s, 'basedOn'), 'val') ?? ''], depth + 1);
  };
  for (const id of usedStyles) if (byId[id] && !input.styleKind[id] && looks(byId[id])) found.add('styles');
  const normal = Object.values(byId).find((s) => attr(s, 'type') === 'paragraph' && onOff(s.attrs['w:default'] !== undefined ? { ...s, attrs: { val: s.attrs['w:default'] } } : undefined));
  if (looks(normal)) found.add('styles');

  // headers and footers: Pagely keeps one line of text for every page
  const sect = child(child(input.doc, 'body'), 'sectPr');
  const refs = [...kids(sect, 'headerReference'), ...kids(sect, 'footerReference')];
  if (refs.length && (onOff(child(sect, 'titlePg')) || onOff(child(input.settings, 'evenAndOddHeaders')))) found.add('hfVariants');
  if (input.headersFooters.some((x) => has(x, ['drawing', 'pict', 'tbl', 'AlternateContent']))) found.add('hfContent');

  return (Object.keys(LABELS) as Loss[]).filter((k) => found.has(k)).map((k) => LABELS[k]);
}
