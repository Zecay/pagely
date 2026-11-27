// Page setup and the native .pagely file format. No DOM here.

export type PageSizeName = 'A4' | 'Letter' | 'Legal' | 'A5' | 'Custom';
export type PageNumPos = 'none' | 'bottom-center' | 'bottom-right' | 'top-right';

/** All lengths are CSS pixels at 96 dpi (1 in = 96 px, 1 pt = 4/3 px). */
export interface PageSetup {
  size: PageSizeName;
  width: number; // portrait width
  height: number; // portrait height
  landscape: boolean;
  mt: number;
  mr: number;
  mb: number;
  ml: number;
  header: string; // plain text, `{page}` and `{pages}` are replaced
  footer: string;
  pageNumbers: PageNumPos;
}

export const SIZES: Record<Exclude<PageSizeName, 'Custom'>, [number, number, string]> = {
  A4: [793.7, 1122.5, '21 × 29.7 cm'],
  Letter: [816, 1056, '8.5 × 11 in'],
  Legal: [816, 1344, '8.5 × 14 in'],
  A5: [559.4, 793.7, '14.8 × 21 cm'],
};

export const MARGIN_PRESETS: { name: string; desc: string; m: [number, number, number, number] }[] = [
  { name: 'Normal', desc: '2.54 cm all sides', m: [96, 96, 96, 96] },
  { name: 'Narrow', desc: '1.27 cm all sides', m: [48, 48, 48, 48] },
  { name: 'Moderate', desc: '2.54 cm top/bottom, 1.91 cm sides', m: [96, 72, 96, 72] },
  { name: 'Wide', desc: '2.54 cm top/bottom, 5.08 cm sides', m: [96, 192, 96, 192] },
];

export function defaultPage(): PageSetup {
  return { size: 'A4', width: SIZES.A4[0], height: SIZES.A4[1], landscape: false, mt: 96, mr: 96, mb: 96, ml: 96, header: '', footer: '', pageNumbers: 'none' };
}

/** Effective (oriented) page width and height. */
export function pageDims(p: PageSetup): { w: number; h: number } {
  return p.landscape ? { w: p.height, h: p.width } : { w: p.width, h: p.height };
}

const clampNum = (v: unknown, lo: number, hi: number, d: number): number => (typeof v === 'number' && Number.isFinite(v) ? Math.min(hi, Math.max(lo, v)) : d);

/** Validates page settings from a file, filling gaps with defaults and keeping margins sane. */
export function normalizePage(raw: unknown): PageSetup {
  const d = defaultPage();
  if (!raw || typeof raw !== 'object') return d;
  const r = raw as Record<string, unknown>;
  const size = (['A4', 'Letter', 'Legal', 'A5', 'Custom'] as const).find((s) => s === r.size) ?? 'A4';
  const p: PageSetup = {
    size,
    width: clampNum(r.width, 192, 4800, size !== 'Custom' ? SIZES[size][0] : d.width),
    height: clampNum(r.height, 192, 4800, size !== 'Custom' ? SIZES[size][1] : d.height),
    landscape: r.landscape === true,
    mt: clampNum(r.mt, 0, 960, 96),
    mr: clampNum(r.mr, 0, 960, 96),
    mb: clampNum(r.mb, 0, 960, 96),
    ml: clampNum(r.ml, 0, 960, 96),
    header: typeof r.header === 'string' ? r.header.slice(0, 500) : '',
    footer: typeof r.footer === 'string' ? r.footer.slice(0, 500) : '',
    pageNumbers: (['none', 'bottom-center', 'bottom-right', 'top-right'] as const).find((s) => s === r.pageNumbers) ?? 'none',
  };
  fitMargins(p);
  return p;
}

/** Shrinks margins so at least 1 inch of text area is left in each direction. */
export function fitMargins(p: PageSetup): void {
  const { w, h } = pageDims(p);
  const fit = (a: number, b: number, total: number): [number, number] => {
    const room = total - 96;
    if (a + b <= room) return [a, b];
    const k = Math.max(0, room) / (a + b || 1);
    return [a * k, b * k];
  };
  [p.ml, p.mr] = fit(p.ml, p.mr, w);
  [p.mt, p.mb] = fit(p.mt, p.mb, h);
}

export interface PagelyFile {
  html: string;
  page: PageSetup;
}

export function serializePagely(f: PagelyFile): string {
  return JSON.stringify({ app: 'pagely', version: 1, page: f.page, html: f.html });
}

/** Parses a .pagely file. The html still has to go through the sanitizer before use. */
export function parsePagely(text: string): PagelyFile {
  let v: unknown;
  try {
    v = JSON.parse(text);
  } catch {
    throw new Error('This file is not a valid Pagely document.');
  }
  if (!v || typeof v !== 'object' || (v as any).app !== 'pagely' || typeof (v as any).html !== 'string') throw new Error('This file is not a valid Pagely document.');
  return { html: (v as any).html, page: normalizePage((v as any).page) };
}

// ---- unit helpers ----
export const PX_PER_CM = 96 / 2.54;
export const pxToCm = (px: number): number => Math.round((px / PX_PER_CM) * 100) / 100;
export const cmToPx = (cm: number): number => cm * PX_PER_CM;
