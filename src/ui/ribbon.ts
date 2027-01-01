// Ribbon building blocks: tabs, groups and controls. Buttons keep focus in the document
// (mousedown is prevented) so the text selection survives a click.
import { h, clear } from './dom';
import { icon } from './icons';

export interface Ctl {
  el: HTMLElement;
  update?: () => void;
}

export interface Group {
  label: string;
  rows: 'big' | 'stack';
  ctls: (Ctl | Ctl[])[]; // arrays are laid out as a row
}

export interface Tab {
  id: string;
  label: string;
  groups: () => Group[];
}

const keepFocus = (el: HTMLElement) => el.addEventListener('mousedown', (e) => {
  if (!(e.target instanceof HTMLInputElement) && !(e.target instanceof HTMLSelectElement)) e.preventDefault();
});

export function bigBtn(ic: string, label: string, title: string, onClick: (el: HTMLElement) => void, opts: { menu?: boolean; active?: () => boolean; enabled?: () => boolean } = {}): Ctl {
  const el = h('button', { class: 'rb big', type: 'button', title }, h('span', { class: 'rb-ic', html: icon(ic, 30) }), h('span', { class: 'rb-lbl' }, label, opts.menu ? h('span', { class: 'caret', html: icon('down', 8) }) : null));
  keepFocus(el);
  el.addEventListener('click', () => onClick(el));
  return { el, update: () => {
    if (opts.active) el.classList.toggle('on', opts.active());
    if (opts.enabled) el.disabled = !opts.enabled();
  } };
}

export function btn(ic: string, title: string, onClick: (el: HTMLElement) => void, opts: { label?: string; active?: () => boolean; enabled?: () => boolean; menu?: boolean } = {}): Ctl {
  const el = h('button', { class: 'rb small' + (opts.label ? ' wide' : ''), type: 'button', title }, h('span', { class: 'rb-ic', html: icon(ic, 16) }), opts.label ? h('span', { class: 'rb-lbl' }, opts.label) : null, opts.menu ? h('span', { class: 'caret', html: icon('down', 8) }) : null);
  keepFocus(el);
  el.addEventListener('click', () => onClick(el));
  return {
    el,
    update: () => {
      if (opts.active) el.classList.toggle('on', opts.active());
      if (opts.enabled) el.disabled = !opts.enabled();
    },
  };
}

/** Button with a main action and a small dropdown arrow (colour pickers, lists). */
export function splitBtn(ic: string, title: string, onMain: () => void, onMenu: (anchor: HTMLElement) => void, opts: { active?: () => boolean; swatch?: () => string } = {}): Ctl {
  const main = h('button', { class: 'rb small sp-main', type: 'button', title }, h('span', { class: 'rb-ic', html: icon(ic, 16) }));
  const arrow = h('button', { class: 'rb small sp-arrow', type: 'button', title: title + ' options', html: icon('down', 8) });
  const el = h('div', { class: 'split' }, main, arrow);
  keepFocus(main);
  keepFocus(arrow);
  main.addEventListener('click', onMain);
  arrow.addEventListener('click', () => onMenu(el));
  return {
    el,
    update: () => {
      if (opts.active) main.classList.toggle('on', opts.active());
      if (opts.swatch) {
        const bar = main.querySelector<SVGElement>('.a');
        if (bar) bar.style.fill = bar.style.stroke = opts.swatch();
      }
    },
  };
}

/** Editable combo box (font name, font size). */
export function combo(width: number, title: string, list: () => string[], onPick: (v: string) => void, value: () => string, opts: { renderItem?: (v: string) => HTMLElement } = {}): Ctl {
  const input = h('input', { type: 'text', class: 'combo-in', spellcheck: 'false', title, style: { width: width + 'px' } });
  const arrow = h('button', { class: 'combo-arrow', type: 'button', tabindex: '-1', html: icon('down', 8) });
  const el = h('div', { class: 'combo' }, input, arrow);
  keepFocus(arrow);
  let menu: HTMLElement | null = null;
  const close = () => {
    menu?.remove();
    menu = null;
    document.removeEventListener('mousedown', outside, true);
    document.removeEventListener('keydown', onEsc, true);
  };
  // opened with the arrow, the focus stays in the document
  const onEsc = (e: KeyboardEvent) => {
    if (e.key !== 'Escape' || document.activeElement === input) return;
    e.preventDefault();
    e.stopPropagation();
    close();
  };
  const outside = (e: MouseEvent) => {
    if (menu && !menu.contains(e.target as Node) && !el.contains(e.target as Node)) close();
  };
  const commit = (v: string) => {
    close();
    onPick(v);
  };
  const open = () => {
    if (menu) return close();
    menu = h('div', { class: 'menu combo-menu' });
    const cur = value();
    for (const v of list()) {
      const row = h('div', { class: 'menu-item' + (v === cur ? ' sel' : '') }, opts.renderItem ? opts.renderItem(v) : h('span', { class: 'mi-label' }, v));
      row.addEventListener('mousedown', (e) => e.preventDefault());
      row.addEventListener('click', () => commit(v));
      menu.append(row);
    }
    document.body.append(menu);
    const r = el.getBoundingClientRect();
    menu.style.left = r.left + 'px';
    menu.style.top = r.bottom + 'px';
    menu.style.minWidth = r.width + 'px';
    const maxH = window.innerHeight - r.bottom - 8;
    menu.style.maxHeight = Math.max(160, maxH) + 'px';
    menu.querySelector('.sel')?.scrollIntoView({ block: 'center' });
    document.addEventListener('mousedown', outside, true);
    document.addEventListener('keydown', onEsc, true);
  };
  arrow.addEventListener('click', open);
  input.addEventListener('focus', () => input.select());
  input.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') {
      e.preventDefault();
      commit(input.value.trim());
    } else if (e.key === 'Escape') {
      close();
      input.value = value();
      input.blur();
    } else if (e.key === 'ArrowDown' && e.altKey) open();
  });
  input.addEventListener('blur', () => setTimeout(() => {
    if (!menu) input.value = value();
  }, 150));
  return {
    el,
    update: () => {
      if (document.activeElement !== input) input.value = value();
    },
  };
}

export function renderRibbon(container: HTMLElement, tab: Tab): Ctl[] {
  clear(container);
  const all: Ctl[] = [];
  for (const g of tab.groups()) {
    const body = h('div', { class: 'grp-body ' + g.rows });
    for (const c of g.ctls) {
      if (Array.isArray(c)) {
        body.append(h('div', { class: 'grp-row' }, ...c.map((x) => x.el)));
        all.push(...c);
      } else {
        body.append(c.el);
        all.push(c);
      }
    }
    container.append(h('div', { class: 'grp' }, body, h('div', { class: 'grp-lbl' }, g.label)));
  }
  return all;
}
