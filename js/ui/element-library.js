// Element Library of the "Rendered" tab (Phase 3.2.7-C): a searchable, categorized panel of icons that can be inserted into the current slide. It is only the picker: it loads the icons (a dynamic import of
// js/data/icon-library.js, the first time the panel opens, so the app does not carry them), lets the person search and filter by category, and hands the chosen icon { id, label, vb, d } to `onInsert`.
// Making the element, drawing it, selecting it and every later edit (move, resize, recolour, remove) belong to the existing systems (edit-state addIcon, scene, renderer, selection controller, style bar).
// The panel floats under the add buttons (it does not push the slide or the controls down, so the dialog does not change size when it opens). Everything is built with DOM calls (no innerHTML, no inline
// style: the CSP forbids it); the rules are in css/styles.css. Keys typed in the panel stay in the panel: the dialog turns arrow keys into slide changes, and Escape closes the panel before the dialog.
import { h } from '../lib/dom.js';
import { searchIcons } from '../model/icons.js';

const SVG = 'http://www.w3.org/2000/svg';
let uid = 0;

/** Returns { button, panel, open(), close(), toggle(), isOpen(), setEnabled(on), dispose() }. `onInsert(icon)` is called with { id, label, vb, d } when an icon is chosen; the panel closes after it. */
export function elementLibrary({ onInsert = () => {} } = {}) {
  const n = ++uid; const panelId = `sf-lib-${n}`;
  let data = null; let loading = null; let opened = false; let enabled = true; let disposed = false;
  let query = ''; let category = 'all'; let shown = []; let rover = 0;
  const tiles = new Map(); // icon id -> its button (built once, reused by every filter)

  const button = h('button', { type: 'button', class: 'btn sf-lib-toggle', 'data-act': 'open-library', 'aria-expanded': 'false', 'aria-controls': panelId, 'aria-haspopup': 'true', disabled: true, onclick: () => toggle() }, 'Icons');
  const q = h('input', { type: 'search', class: 'sf-lib-q', 'data-lib': 'search', placeholder: 'Search icons', 'aria-label': 'Search icons', autocomplete: 'off', autocapitalize: 'off', spellcheck: 'false', maxlength: 60, enterkeyhint: 'search' });
  const closeBtn = h('button', { type: 'button', class: 'sf-lib-btn sf-lib-x', 'data-act': 'close-library', 'aria-label': 'Close the icon library', onclick: () => close(true) }, 'Close');
  const cats = h('div', { class: 'sf-lib-cats', role: 'group', 'aria-label': 'Icon categories' });
  const count = h('p', { class: 'muted sf-lib-count', role: 'status', 'aria-live': 'polite' });
  const grid = h('div', { class: 'sf-lib-grid', role: 'group', 'aria-label': 'Icons' });
  const empty = h('p', { class: 'muted sf-lib-empty', hidden: true });
  const msg = h('div', { class: 'sf-lib-msg muted', role: 'status' });
  const foot = h('p', { class: 'muted sf-lib-foot' });
  const panel = h('section', { class: 'sf-lib', id: panelId, role: 'region', 'aria-label': 'Element library', 'data-lib': 'panel', hidden: true },
    h('div', { class: 'sf-lib-head' }, q, closeBtn), cats, count, h('div', { class: 'sf-lib-body' }, msg, grid, empty), foot);

  const say = (t) => { count.textContent = t; };
  const svgOf = (ic) => {
    const s = document.createElementNS(SVG, 'svg'); s.setAttribute('viewBox', `0 0 ${ic.vb[0]} ${ic.vb[1]}`); s.setAttribute('class', 'sf-lib-ico'); s.setAttribute('aria-hidden', 'true'); s.setAttribute('focusable', 'false');
    for (const d of ic.d.split('|')) { const p = document.createElementNS(SVG, 'path'); p.setAttribute('d', d); s.append(p); } // (a part is one path: '|' is not path data)
    return s;
  };
  function build() {
    const { ICONS, ICON_CATEGORIES, ICON_SOURCE } = data;
    const have = new Set(ICONS.flatMap((i) => i.cats));
    const chip = (id, label) => h('button', { type: 'button', class: 'sf-lib-cat', 'data-cat': id, 'aria-pressed': String(id === category), onclick: () => pick(id) }, label);
    cats.replaceChildren(chip('all', 'All'), ...ICON_CATEGORIES.filter((c) => have.has(c.id)).map((c) => chip(c.id, c.label)));
    for (const ic of ICONS) tiles.set(ic.id, h('button', { type: 'button', class: 'sf-lib-tile', 'data-icon': ic.id, 'aria-label': ic.label, title: ic.label, tabindex: '-1', onclick: () => choose(ic) }, svgOf(ic)));
    foot.replaceChildren('Icons: ', h('a', { href: ICON_SOURCE.url, target: '_blank', rel: 'noopener noreferrer' }, ICON_SOURCE.name), ` ${ICON_SOURCE.version} (${ICON_SOURCE.style}), `, h('a', { href: ICON_SOURCE.licenseUrl, target: '_blank', rel: 'noopener noreferrer' }, ICON_SOURCE.license), '. An inserted icon is an ordinary shape: recolour it with Fill, resize it with its handles. Preview only: nothing is saved.');
  }
  function refresh() {
    if (!data) return;
    shown = searchIcons(data.ICONS, { query, category });
    grid.replaceChildren(...shown.map((ic) => tiles.get(ic.id)));
    rover = Math.min(rover, Math.max(0, shown.length - 1));
    shown.forEach((ic, k) => tiles.get(ic.id).setAttribute('tabindex', k === rover ? '0' : '-1'));
    const label = category === 'all' ? '' : ` in ${data.ICON_CATEGORIES.find((c) => c.id === category)?.label || category}`;
    say(shown.length ? `${shown.length} ${shown.length === 1 ? 'icon' : 'icons'}${label}${query.trim() ? ` for “${query.trim()}”` : ''}` : '');
    empty.hidden = shown.length > 0; empty.textContent = shown.length ? '' : `No icons match “${query.trim()}”${label}. Try another word, or choose All.`;
    grid.hidden = shown.length === 0;
    for (const b of cats.children) b.setAttribute('aria-pressed', String(b.dataset.cat === category));
  }
  function pick(id) { category = id; rover = 0; refresh(); grid.scrollTop = 0; }
  q.addEventListener('input', () => { query = q.value; rover = 0; refresh(); grid.scrollTop = 0; });

  async function ensure() {
    if (data || loading) return loading;
    msg.hidden = false; msg.replaceChildren('Loading icons…');
    loading = import('../data/icon-library.js').then((m) => {
      if (disposed) return;
      data = m; build(); msg.hidden = true; msg.replaceChildren(); refresh();
    }).catch((e) => {
      console.error(e);
      msg.hidden = false; msg.replaceChildren('The icons could not be loaded. ', h('button', { type: 'button', class: 'sf-lib-btn', onclick: () => { loading = null; ensure(); } }, 'Try again'));
    }).finally(() => { if (!data) loading = null; });
    return loading;
  }

  function choose(ic) {
    if (!enabled) return;
    const icon = { id: ic.id, label: ic.label, vb: [...ic.vb], d: ic.d };
    close(false); onInsert(icon);
  }
  // The panel floats, so it must not run past the bottom of the dialog (that would make the dialog scroll): its height is limited to the room under it (never below 260 px: then the dialog may scroll). Set through
  // the CSS object model (a custom property), which the CSP allows, unlike a style attribute.
  function fit() {
    const host = panel.closest('.modal, dialog'); if (!host) return;
    const room = Math.floor(Math.min(host.getBoundingClientRect().bottom, window.innerHeight) - panel.getBoundingClientRect().top - 8);
    panel.style.setProperty('--sf-lib-max', `${Math.max(260, room)}px`);
  }
  function open() {
    if (!enabled || opened || disposed) return;
    opened = true; panel.hidden = false; button.setAttribute('aria-expanded', 'true');
    fit(); ensure();
    if (typeof matchMedia === 'function' && matchMedia('(pointer: fine)').matches) q.focus({ preventScroll: true }); // (on a touch screen the keyboard is not raised until the person taps the box)
  }
  function close(toButton = false) {
    if (!opened) return;
    const had = panel.contains(document.activeElement);
    opened = false; panel.hidden = true; button.setAttribute('aria-expanded', 'false');
    if (toButton && had && !button.disabled) button.focus({ preventScroll: true });
  }
  function toggle() { if (opened) close(true); else open(); }
  function setEnabled(on) { enabled = !!on; button.disabled = !enabled; if (!enabled) close(false); }

  // keys: the panel's own (arrows move between icons, Enter in the search box inserts the first match, Escape clears the search, then closes the panel); nothing reaches the dialog
  const cols = () => { const t = grid.children; if (t.length < 2) return 1; const top = t[0].offsetTop; let c = 0; while (c < t.length && t[c].offsetTop === top) c++; return Math.max(1, c); };
  const focusTile = (k) => { if (!shown.length) return; rover = Math.max(0, Math.min(shown.length - 1, k)); shown.forEach((ic, i) => tiles.get(ic.id).setAttribute('tabindex', i === rover ? '0' : '-1')); const b = tiles.get(shown[rover].id); b.focus({ preventScroll: true }); b.scrollIntoView?.({ block: 'nearest' }); };
  panel.addEventListener('keydown', (e) => {
    e.stopPropagation();
    if (e.key === 'Escape') { e.preventDefault(); if (e.target === q && q.value) { q.value = ''; query = ''; rover = 0; refresh(); } else close(true); return; }
    if (e.target === q) {
      if (e.key === 'ArrowDown' && shown.length) { e.preventDefault(); focusTile(rover); }
      else if (e.key === 'Enter' && shown.length) { e.preventDefault(); choose(shown[0]); }
      return;
    }
    if (!(e.target instanceof Element) || !e.target.classList.contains('sf-lib-tile')) return;
    const k = shown.findIndex((ic) => tiles.get(ic.id) === e.target); if (k < 0) return;
    const C = cols(); const go = { ArrowRight: k + 1, ArrowLeft: k - 1, ArrowDown: k + C, ArrowUp: k - C, Home: 0, End: shown.length - 1 }[e.key];
    if (go === undefined) return;
    e.preventDefault();
    if (e.key === 'ArrowUp' && k < C) { q.focus({ preventScroll: true }); return; }
    focusTile(go);
  });

  return {
    button, panel, open, close, toggle, setEnabled,
    isOpen: () => opened,
    dispose() { disposed = true; opened = false; enabled = false; tiles.clear(); data = null; },
  };
}
