// Themes dialog: pre-built looks (same set as Sheetly) plus quick customization.
import { h, openDialog } from './dom';
import { type Look, PRESETS, clone, isDark, palette, mix, hasBackdrop, revealBackdrop, FONTS, storeImage, loadSaved, storeSaved } from './theme';
import { SCENES, TEXTURES, previewScene } from './wallpaper';

export interface LookHost {
  look: Look;
  setLook(l: Look): void;
}

function card(l: Look, active: boolean, onPick: () => void): HTMLElement {
  const c = l.c;
  const bar = l.barGrad.on ? `linear-gradient(${l.barGrad.angle}deg, ${c.bar}, ${l.barGrad.to})` : c.bar;
  const wall = l.wall.mode === 'gradient' ? (l.wall.radial ? `radial-gradient(circle at 50% 40%, ${l.wall.a}, ${l.wall.b})` : `linear-gradient(${l.wall.angle}deg, ${l.wall.a}, ${l.wall.b})`) : c.sheet;
  const prev = h('div', { class: 'th-prev', style: { background: wall } });
  if (l.anim.id !== 'none') {
    const cv = h('canvas', { width: '168', height: '96', class: 'th-cv' });
    prev.append(cv);
    requestAnimationFrame(() => {
      try {
        previewScene(cv, l.anim.id, l);
      } catch {
        /* preview only */
      }
    });
  }
  prev.append(
    h('div', { class: 'th-bar', style: { background: bar } }),
    h('div', { class: 'th-rib', style: { background: c.ribbon, borderColor: c.border } }, h('i', { style: { background: c.accent } }), h('i', { style: { background: c.muted } }), h('i', { style: { background: c.muted } })),
    h('div', { class: 'th-page' }, h('b', { style: { background: c.accent } }), h('i'), h('i'), h('i')),
  );
  const el = h('button', { type: 'button', class: 'th-card' + (active ? ' on' : ''), title: l.name }, prev, h('span', {}, l.name));
  el.addEventListener('click', onPick);
  return el;
}

export function openThemes(host: LookHost): void {
  const original = clone(host.look);
  const body = h('div', { class: 'themes' });
  const tabs = h('div', { class: 'dlg-tabs' });
  const galleryPane = h('div', { class: 'th-gallery' });
  const customPane = h('div', { class: 'th-custom' });
  let tab: 'gallery' | 'custom' = 'gallery';

  const renderGallery = () => {
    galleryPane.innerHTML = '';
    const saved = loadSaved();
    const groups = saved.length ? [{ title: 'My themes', items: saved }, ...PRESETS] : PRESETS;
    for (const g of groups) {
      const row = h('div', { class: 'th-row' });
      for (const l of g.items) row.append(card(l, host.look.id === l.id && host.look.name === l.name, () => {
        host.setLook(clone(l));
        renderGallery();
      }));
      galleryPane.append(h('div', { class: 'sec' }, g.title), row);
    }
  };

  const renderCustom = () => {
    customPane.innerHTML = '';
    const l = host.look;
    const update = (f: (x: Look) => void) => {
      const n = clone(host.look);
      n.id = 'custom';
      n.name = 'Custom';
      f(n);
      host.setLook(n);
    };
    const accent = h('input', { type: 'color', value: l.c.accent });
    accent.addEventListener('input', () => update((n) => {
      const c = palette(accent.value, isDark(n), 0.08);
      // keep a chosen backdrop; recolour the rest of the interface
      n.c = c;
      n.barGrad.to = mix(c.bar, '#000000', 0.25);
    }));
    const mode = h('select', { class: 'txt' }, h('option', { value: 'light', selected: !isDark(l) }, 'Light'), h('option', { value: 'dark', selected: isDark(l) }, 'Dark'));
    mode.addEventListener('change', () => update((n) => {
      n.c = palette(n.c.accent, mode.value === 'dark', 0.08);
      n.barGrad.to = mix(n.c.bar, '#000000', 0.25);
    }));
    const barGrad = h('input', { type: 'checkbox', checked: l.barGrad.on });
    const barTo = h('input', { type: 'color', value: l.barGrad.to });
    barGrad.addEventListener('change', () => update((n) => (n.barGrad.on = barGrad.checked)));
    barTo.addEventListener('input', () => update((n) => {
      n.barGrad.on = true;
      n.barGrad.to = barTo.value;
    }));
    const bg = h('select', { class: 'txt' }, ...[['none', 'Plain'], ['gradient', 'Gradient'], ['image', 'Picture…']].map(([v, t]) => h('option', { value: v, selected: l.wall.mode === v }, t)));
    const wa = h('input', { type: 'color', value: l.wall.a });
    const wb = h('input', { type: 'color', value: l.wall.b });
    bg.addEventListener('change', () => {
      if (bg.value === 'image') {
        const inp = h('input', { type: 'file', accept: 'image/png,image/jpeg,image/webp' });
        inp.addEventListener('change', () => {
          const f = inp.files?.[0];
          if (!f || f.size > 6 * 1024 * 1024) return;
          const fr = new FileReader();
          fr.onload = () => {
            if (!storeImage(String(fr.result))) return;
            update((n) => {
              n.wall.mode = 'image';
              revealBackdrop(n);
            });
          };
          fr.readAsDataURL(f);
        });
        inp.click();
        return;
      }
      update((n) => {
        n.wall.mode = bg.value as Look['wall']['mode'];
        if (hasBackdrop(n)) revealBackdrop(n);
      });
    });
    wa.addEventListener('input', () => update((n) => {
      n.wall.mode = 'gradient';
      n.wall.a = wa.value;
      revealBackdrop(n);
    }));
    wb.addEventListener('input', () => update((n) => {
      n.wall.mode = 'gradient';
      n.wall.b = wb.value;
      revealBackdrop(n);
    }));
    const tex = h('select', { class: 'txt' }, h('option', { value: 'none' }, 'None'), ...TEXTURES.map(([id, name]) => h('option', { value: id, selected: l.texture.id === id }, name)));
    tex.addEventListener('change', () => update((n) => {
      n.texture.id = tex.value;
      if (hasBackdrop(n)) revealBackdrop(n);
    }));
    const anim = h('select', { class: 'txt' }, h('option', { value: 'none' }, 'None'), ...SCENES.map(([id, name]) => h('option', { value: id, selected: l.anim.id === id }, name)));
    anim.addEventListener('change', () => update((n) => {
      n.anim.id = anim.value;
      if (hasBackdrop(n)) revealBackdrop(n);
    }));
    const speed = h('input', { type: 'range', min: '25', max: '250', value: String(l.anim.speed) });
    speed.addEventListener('input', () => update((n) => (n.anim.speed = Number(speed.value))));
    const see = h('input', { type: 'range', min: '30', max: '100', value: String(l.uiAlpha) });
    see.addEventListener('input', () => update((n) => {
      n.uiAlpha = Number(see.value);
      n.sheetAlpha = Math.max(15, Number(see.value) - 10);
    }));
    const font = h('select', { class: 'txt' }, ...FONTS.map(([id, name]) => h('option', { value: id, selected: l.font === id }, name)));
    font.addEventListener('change', () => update((n) => (n.font = font.value)));
    const radius = h('input', { type: 'range', min: '0', max: '12', value: String(l.radius) });
    radius.addEventListener('input', () => update((n) => (n.radius = Number(radius.value))));
    const motion = h('input', { type: 'checkbox', checked: l.motion });
    motion.addEventListener('change', () => update((n) => (n.motion = motion.checked)));
    const save = h('button', { type: 'button', class: 'btn' }, 'Save as my theme');
    save.addEventListener('click', () => {
      const name = `My theme ${loadSaved().length + 1}`;
      const n = clone(host.look);
      n.id = 'saved-' + Date.now();
      n.name = name;
      storeSaved([n, ...loadSaved()].slice(0, 40));
      host.setLook(n);
      save.textContent = 'Saved';
    });
    const row = (label: string, ...ctl: HTMLElement[]) => h('label', { class: 'th-line' }, h('span', {}, label), h('span', { class: 'th-ctl' }, ...ctl));
    customPane.append(
      h('div', { class: 'sec' }, 'Colors'),
      row('Accent color', accent),
      row('Mode', mode),
      row('Title bar gradient', barGrad, barTo),
      h('div', { class: 'sec' }, 'Background around the pages'),
      row('Background', bg, wa, wb),
      row('Texture', tex),
      row('Animation', anim),
      row('Animation speed', speed),
      row('See-through interface', see),
      h('div', { class: 'sec' }, 'Interface'),
      row('Font', font),
      row('Rounded corners', radius),
      row('Animations and transitions', motion),
      h('div', { class: 'th-save' }, save),
    );
  };

  const show = (t: typeof tab) => {
    tab = t;
    galleryPane.hidden = t !== 'gallery';
    customPane.hidden = t !== 'custom';
    tabs.querySelectorAll('button').forEach((b) => b.classList.toggle('on', b.dataset.k === t));
    if (t === 'gallery') renderGallery();
    else renderCustom();
  };
  for (const [k, l] of [['gallery', 'Themes'], ['custom', 'Customize']] as const) {
    const b = h('button', { type: 'button', 'data-k': k }, l);
    b.addEventListener('click', () => show(k));
    tabs.append(b);
  }
  body.append(tabs, galleryPane, customPane);
  show('gallery');
  openDialog({
    title: 'Themes',
    content: body,
    width: 760,
    className: 'themes-dlg',
    buttons: [{ label: 'Done', primary: true }, { label: 'Cancel', onClick: () => host.setLook(original) }],
  });
}
