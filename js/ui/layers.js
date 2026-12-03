// Layers panel of the "Rendered" tab (Phase 3.2.7-E): the elements made in the preview (text boxes, shapes, icons) of the drawn slide, listed from the TOPMOST to the lowest, with four arrange buttons (Bring to front,
// Bring forward, Send backward, Send to back) and drag-and-drop reordering. It is only the control: it shows what the page hands it (`sync`) and reports what the person asked for (`onSelect`, `onOrder`, `onMove`). Where the
// order lives (the edit-state's record order, js/model/edit-state.js), how it is drawn (the scene walks the records in that order), selecting an element and drawing the slide again all belong to the existing systems
// (rendered.js calls them); nothing here knows about the scene, the renderer or the PPTX, and the elements of the file are never in the list.
//
// Native N3: the four buttons act on ANY selected element, one of the file or one made in the preview, among the elements that share its level (the page decides what they may do and tells the panel in `arrange`);
// the list still shows only the elements made in the preview, and a slide that has an element to arrange shows the panel even when it has none of its own.
//
// Built with DOM calls only (no innerHTML, no inline style: the CSP forbids both); the rules are in css/styles.css. It stays hidden while the slide has no element of its own.
//   - Mouse / touch / pen: press the grip (the dotted handle at the start of a row) and drag; a line shows where the row will land; releasing drops it. Escape, a cancelled pointer or a lost capture drops nothing.
//     The grip is the only part that drags (`touch-action: none` there), so the list still scrolls with a finger and the name still selects with a tap.
//   - Keyboard: Up / Down (and Home / End) move between rows, Alt+Up / Alt+Down bring the focused row's element forward / send it backward, Enter or Space selects it. The four buttons act on the selected element.
//   - Keys typed in the panel stay in it (the dialog turns arrow keys into slide changes, and Delete / Ctrl+D act on the slide's selection): all but Escape and Tab are kept from the rest of the page.
import { h } from '../lib/dom.js';

const OPS = [['front', 'Bring to front', 'layer-front'], ['forward', 'Bring forward', 'layer-forward'], ['backward', 'Send backward', 'layer-backward'], ['back', 'Send to back', 'layer-back']];
const TITLE = {
  front: 'Bring the selected element in front of all the others on its level (the slide, or its group)',
  forward: 'Bring the selected element one step forward (Alt+Up Arrow on a layer)',
  backward: 'Send the selected element one step backward (Alt+Down Arrow on a layer)',
  back: 'Send the selected element behind all the others on its level (the slide, or its group)',
};
const MOVE_PX = 4; // a press on the grip that travels less than this is not a drag

/**
 * Returns { el, sync({ items, selected, arrange }), clear(), setEnabled(on), focusRow(id), isDragging(), dispose() }.
 * `items` = [{ id, name, kind, hint }] from the LOWEST element to the topmost (the edit-state's order: the panel lists them the other way round); `selected` = the id of the selected element or null.
 * `arrange` (Native N3, optional) = { show, forward, backward }: whether the panel is shown although the list is empty (the slide has an element to arrange), and whether the selected element, WHEREVER it comes from, can go
 * forward / backward (Bring to front and Bring forward follow `forward`, Send backward and Send to back follow `backward`). Without it the buttons follow the position of the selected row in the list (as before N3).
 * Callbacks: `onSelect(id)` (a row was chosen), `onOrder(id, op)` (op = 'front' | 'forward' | 'backward' | 'back': the buttons act on the selected element, Alt+arrows on the focused row), `onMove(id, index)` (a drop: `index` is the
 * position the element should end at counted from the LOWEST, 0-based, as edit-state.reorderAdded takes it).
 */
export function layersPanel({ onSelect = () => {}, onOrder = () => {}, onMove = () => {} } = {}) {
  let items = []; let selected = null; let enabled = true; let drag = null; let want = null; let disposed = false; let arrange = null;

  const btns = new Map(OPS.map(([op, label, act]) => [op, h('button', { type: 'button', class: 'btn sf-layer-op', 'data-act': act, 'data-op': op, title: TITLE[op], disabled: true, onclick: () => ask(op) }, label)]));
  const bar = h('div', { class: 'sf-layers-bar', role: 'group', 'aria-label': 'Arrange the selected element' }, ...btns.values());
  const list = h('ol', { class: 'sf-layer-list', 'aria-label': 'Layers on this slide, top layer first' });
  const note = h('p', { class: 'muted fine sf-layers-note' }, 'Top of the list is in front. The list shows the elements you added; the four buttons also arrange a selected element of the file, among the elements on its level (the slide, or its group). Drag the dotted handle, or use Alt+Up / Alt+Down on a layer, to change the order. Preview only: the file is not changed and nothing is saved.');
  const el = h('section', { class: 'sf-layers', 'data-layers': 'panel', 'aria-label': 'Layers', hidden: true },
    h('div', { class: 'sf-layers-head' }, h('h4', { class: 'sf-layers-title' }, 'Layers'), h('span', { class: 'muted fine sf-layers-count', role: 'status', 'aria-live': 'polite' })),
    bar, list, note);
  const countEl = el.querySelector('.sf-layers-count');

  const idx = (id) => items.findIndex((x) => x.id === id); // position from the LOWEST
  const rows = () => [...list.children];
  const picks = () => rows().map((r) => r.querySelector('.sf-layer-pick'));

  function ask(op) { if (!enabled || disposed || selected == null || (!arrange && idx(selected) < 0)) return; want = { act: `layer-${op}` }; onOrder(selected, op); }
  function paintButtons() {
    const k = idx(selected); const top = items.length - 1;
    for (const [op, b] of btns) {
      const up = op === 'front' || op === 'forward';
      const on = enabled && selected != null && (arrange ? !!(up ? arrange.forward : arrange.backward) : k >= 0 && (up ? k < top : k > 0));
      b.disabled = !on;
    }
  }
  function paintRows() {
    list.replaceChildren(...items.slice().reverse().map((it, d) => {
      const pos = items.length - d; // 1 = the lowest (counted from the bottom), shown for the screen reader
      const on = it.id === selected;
      const pick = h('button', { type: 'button', class: 'sf-layer-pick', 'data-act': 'layer-select', 'aria-current': String(on), 'aria-label': `${it.name}${it.hint ? `, ${it.hint}` : ''}, layer ${d + 1} of ${items.length} from the top`, onclick: () => { if (enabled && !disposed) { want = { id: it.id }; onSelect(it.id); } } },
        h('span', { class: 'sf-layer-name' }, it.name), it.hint ? h('span', { class: 'sf-layer-hint muted' }, it.hint) : null);
      const grip = h('span', { class: 'sf-layer-grip', 'data-act': 'layer-grip', title: 'Drag to change the order', 'aria-hidden': 'true' }, '⋮⋮');
      grip.addEventListener('pointerdown', (e) => down(e, it.id));
      return h('li', { class: 'sf-layer', 'data-id': it.id, 'data-kind': it.kind, 'data-pos': String(pos), 'data-selected': String(on) }, grip, pick);
    }));
    countEl.textContent = items.length === 0 ? 'none added' : items.length === 1 ? '1 layer' : `${items.length} layers`;
  }
  function restoreFocus() {
    const w = want; want = null; if (!w) return;
    const target = w.act ? [...btns.values()].find((b) => b.dataset.act === w.act && !b.disabled) : null;
    const row = w.id ? picks().find((b) => b && b.parentElement.dataset.id === w.id) : null;
    const fallback = row || (selected != null ? picks().find((b) => b && b.parentElement.dataset.id === selected) : null);
    (target || fallback)?.focus({ preventScroll: true });
  }

  /** Show `state` = { items, selected } (see above). An empty list hides the panel. Keeps the focus on the same button / row when a press asked for the change. */
  function sync(state) {
    if (disposed) return;
    endDrag();
    items = state && Array.isArray(state.items) ? state.items.map((x) => ({ id: x.id, name: x.name || x.id, kind: x.kind || '', hint: x.hint || '' })) : [];
    selected = state && state.selected != null ? state.selected : null;
    arrange = state && state.arrange ? { show: !!state.arrange.show, forward: !!state.arrange.forward, backward: !!state.arrange.backward } : null;
    el.hidden = items.length === 0 && !(arrange && arrange.show);
    paintRows(); paintButtons(); if (enabled) restoreFocus(); // (while a slide is being drawn the request waits for the sync that follows it)
  }
  function clear() { sync(null); want = null; }
  function setEnabled(on) { enabled = !!on; el.dataset.busy = String(!enabled); if (!enabled) endDrag(); paintButtons(); }

  // ---- drag and drop (pointer events: the same code serves the mouse, a finger and a pen) ----
  const slotAt = (y) => { const r = rows(); let k = 0; for (const row of r) { const b = row.getBoundingClientRect(); if (y > b.top + b.height / 2) k++; else break; } return k; }; // 0..rows: the gap the pointer is nearest to, from the top
  function mark(slot) {
    const r = rows(); r.forEach((row) => { delete row.dataset.drop; });
    if (slot == null) return;
    if (slot < r.length) r[slot].dataset.drop = 'before'; else if (r.length) r[r.length - 1].dataset.drop = 'after';
  }
  function down(e, id) {
    if (!enabled || disposed || drag || !e.isPrimary || (e.pointerType === 'mouse' && e.button !== 0) || idx(id) < 0) return;
    const grip = e.currentTarget; const row = grip.parentElement;
    try { grip.setPointerCapture(e.pointerId); } catch { /* a pointer that is already gone: the drag simply never starts */ return; }
    drag = { id, pid: e.pointerId, grip, row, y0: e.clientY, moved: false, slot: null, from: rows().indexOf(row) };
    grip.addEventListener('pointermove', move); grip.addEventListener('pointerup', up); grip.addEventListener('pointercancel', lost); grip.addEventListener('lostpointercapture', lost);
    document.addEventListener('keydown', esc, true);
    e.preventDefault(); // (no text selection, no focus change from the press)
  }
  function move(e) {
    const d = drag; if (!d || e.pointerId !== d.pid) return;
    if (!d.moved && Math.abs(e.clientY - d.y0) < MOVE_PX) return;
    if (!d.moved) { d.moved = true; list.dataset.dragging = 'true'; d.row.dataset.dragging = 'true'; }
    d.slot = slotAt(e.clientY); mark(d.slot);
  }
  function up(e) {
    const d = drag; if (!d || e.pointerId !== d.pid) return;
    const slot = d.moved ? d.slot : null; const id = d.id; const from = d.from; const n = items.length;
    endDrag();
    if (slot == null) return;
    const to = slot > from ? slot - 1 : slot; // the row's place among the rows once it has been taken out
    if (to === from) return; // dropped where it was
    onMove(id, n - 1 - to); // (the list shows the topmost first; the edit-state counts from the lowest)
  }
  const lost = (e) => { if (drag && (e.pointerId === undefined || e.pointerId === drag.pid)) endDrag(); };
  const esc = (e) => { if (drag && e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); endDrag(); } }; // Escape drops the row where it was (and does not close the dialog)
  function endDrag() {
    const d = drag; if (!d) return; drag = null;
    d.grip.removeEventListener('pointermove', move); d.grip.removeEventListener('pointerup', up); d.grip.removeEventListener('pointercancel', lost); d.grip.removeEventListener('lostpointercapture', lost);
    document.removeEventListener('keydown', esc, true);
    try { if (d.grip.hasPointerCapture?.(d.pid)) d.grip.releasePointerCapture(d.pid); } catch { /* already released */ }
    delete list.dataset.dragging; delete d.row.dataset.dragging; mark(null);
  }

  // ---- keys ----
  el.addEventListener('keydown', (e) => {
    if (e.key !== 'Escape' && e.key !== 'Tab') e.stopPropagation(); // the dialog's arrow keys and the page's Delete / Ctrl+D are not for this panel
    if (e.defaultPrevented || e.isComposing || !enabled || drag) return;
    const t = e.target; if (!(t instanceof Element) || !t.classList.contains('sf-layer-pick')) return;
    const all = picks(); const k = all.indexOf(t); if (k < 0) return; const id = t.parentElement.dataset.id;
    if ((e.key === 'ArrowUp' || e.key === 'ArrowDown') && e.altKey && !e.ctrlKey && !e.metaKey && !e.shiftKey) {
      e.preventDefault(); want = { id }; onOrder(id, e.key === 'ArrowUp' ? 'forward' : 'backward'); return; // (up the list = towards the front)
    }
    if (e.altKey || e.ctrlKey || e.metaKey || e.shiftKey) return;
    const go = { ArrowUp: k - 1, ArrowDown: k + 1, Home: 0, End: all.length - 1 }[e.key];
    if (go === undefined) return;
    e.preventDefault(); all[Math.max(0, Math.min(all.length - 1, go))].focus({ preventScroll: false });
  });

  return {
    el, sync, clear, setEnabled,
    /** Remember that the focus should go to the row of `id` (or its button) when the list is next drawn. */
    focusRow(id) { want = { id }; },
    isDragging: () => !!drag,
    dispose() { disposed = true; endDrag(); items = []; selected = null; },
  };
}
