// Layers panel of the "Rendered" tab (Phase 3.2.7-E; Manual Layers): every element of the drawn slide (the elements of the file and the ones made in the preview, groups with what is inside them), listed from the TOPMOST to the
// lowest, with four arrange buttons (Bring to front, Bring forward, Send backward, Send to back) and drag-and-drop reordering among the SIBLINGS of a row (its slide level, or its group). It is only the control: it shows what the page hands it (`sync`) and reports what the person asked for (`onSelect`, `onOrder`, `onMove`). Where the
// order lives (the edit-state's record order, js/model/edit-state.js), how it is drawn (the scene walks the records in that order), selecting an element and drawing the slide again all belong to the existing systems
// (rendered.js calls them); nothing here knows about the scene, the renderer or the PPTX.
//
// Native N3: the four buttons act on ANY selected element, one of the file or one made in the preview, among the elements that share its level (the page decides what they may do and tells the panel in `arrange`);
// a slide that has an element to arrange shows the panel even when it has none of its own.
// Manual Layers: the list shows ALL of them. A group is a row followed by its children, indented one step per level (`data-depth`); hidden rows are shown dimmed and cannot be dragged (`movable: false`, with the reason in `why`).
// A row drops only among its own siblings: the line shows where it will land, the rows that are not among its siblings are dimmed (`data-no-drop`; the list says `data-drop-ok="false"` while the pointer is over them), and a release there drops nothing.
//
// Built with DOM calls only (no innerHTML, no inline style: the CSP forbids both); the rules are in css/styles.css. It stays hidden while the slide has no element of its own.
//   - Mouse / touch / pen: press the grip (the dotted handle at the start of a row) and drag; a line shows where the row will land; releasing drops it. Escape, a cancelled pointer or a lost capture drops nothing.
//     Held near the top or bottom edge of a long list, the drag scrolls it. The grip is the only part that drags (`touch-action: none` there), so the list still scrolls with a finger and the name still selects with a tap.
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
const MAX_INDENT = 5; // levels deeper than this are drawn at the same indent (the rules in css/styles.css)
const EDGE_PX = 28; const SCROLL_PX = 10; // a drag held this close to the top / bottom edge of the list scrolls it, this far every 30 ms

/**
 * Returns { el, sync({ items, selected, arrange }), clear(), setEnabled(on), focusRow(id), isDragging(), dispose() }.
 * `items` = [{ id, name, kind, hint, parentId, depth, container, movable, why }] from the LOWEST row to the topmost (the panel lists them the other way round; a group's children come right after it in the list that is shown,
 * so they come right BEFORE it here); `parentId` (null = the slide's own level), `depth`, `movable` (false = no drag starts on it) are optional (a flat list of movable rows is the 3.2.7-E list); `selected` = the id of the selected
 * element or null; `shown` (optional) = the id of the row to mark as selected when that is not `selected` itself (an element inside alternate content is shown on its wrapper's row).
 * `arrange` (Native N3, optional) = { show, forward, backward }: whether the panel is shown although the list is empty (the slide has an element to arrange), and whether the selected element, WHEREVER it comes from, can go
 * forward / backward (Bring to front and Bring forward follow `forward`, Send backward and Send to back follow `backward`). Without it the buttons follow the position of the selected row in the list (as before N3).
 * Callbacks: `onSelect(id)` (a row was chosen), `onOrder(id, op)` (op = 'front' | 'forward' | 'backward' | 'back': the buttons act on the selected element, Alt+arrows on the focused row), `onMove(id, { target, side })` (a drop:
 * the row `id` goes right ABOVE (`side` 'above') or right BELOW ('below') its sibling `target`, as edit-state.placeElement takes it; never called for a drop where the row already is, or one that is not among its siblings).
 */
export function layersPanel({ onSelect = () => {}, onOrder = () => {}, onMove = () => {} } = {}) {
  let items = []; let selected = null; let shown = null; let enabled = true; let drag = null; let want = null; let disposed = false; let arrange = null;

  const btns = new Map(OPS.map(([op, label, act]) => [op, h('button', { type: 'button', class: 'btn sf-layer-op', 'data-act': act, 'data-op': op, title: TITLE[op], disabled: true, onclick: () => ask(op) }, label)]));
  const bar = h('div', { class: 'sf-layers-bar', role: 'group', 'aria-label': 'Arrange the selected element' }, ...btns.values());
  const list = h('ol', { class: 'sf-layer-list', 'aria-label': 'Layers on this slide, top layer first' });
  const note = h('p', { class: 'muted fine sf-layers-note' }, 'Top of the list is in front. The list shows every element of the slide, groups with what is inside them. Drag the dotted handle, or use Alt+Up / Alt+Down on a layer, to change the order among the elements on the same level (the slide, or the group): a layer never leaves its group. Preview only: the file is not changed and nothing is saved.');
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
      const on = it.id === (shown ?? selected);
      const where = it.parentId != null ? ', inside a group' : '';
      const pick = h('button', { type: 'button', class: 'sf-layer-pick', 'data-act': 'layer-select', 'aria-current': String(on), 'aria-label': `${it.name}${it.hint ? `, ${it.hint}` : ''}${where}, layer ${d + 1} of ${items.length} from the top`, onclick: () => { if (enabled && !disposed) { want = { id: it.id }; onSelect(it.id); } } },
        h('span', { class: 'sf-layer-name' }, it.name), it.hint ? h('span', { class: 'sf-layer-hint muted' }, it.hint) : null);
      const grip = h('span', { class: 'sf-layer-grip', 'data-act': 'layer-grip', 'data-off': String(!it.movable), title: it.movable ? 'Drag to change the order' : 'This layer cannot be moved (it is not drawn)', 'aria-hidden': 'true' }, '⋮⋮');
      grip.addEventListener('pointerdown', (e) => down(e, it.id));
      return h('li', { class: 'sf-layer', 'data-id': it.id, 'data-kind': it.kind, 'data-pos': String(pos), 'data-depth': String(Math.min(it.depth, MAX_INDENT)), 'data-container': String(it.container), 'data-movable': String(it.movable), 'data-selected': String(on) }, grip, pick);
    }));
    countEl.textContent = items.length === 0 ? 'none added' : items.length === 1 ? '1 layer' : `${items.length} layers`;
  }
  /** Bring the row that is marked as selected into view inside the list (the list scrolls, the page does not). */
  function reveal() {
    const row = rows().find((r) => r.dataset.selected === 'true'); if (!row) return;
    const a = row.getBoundingClientRect(); const b = list.getBoundingClientRect();
    if (a.top < b.top) list.scrollTop -= b.top - a.top; else if (a.bottom > b.bottom) list.scrollTop += a.bottom - b.bottom;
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
    items = state && Array.isArray(state.items) ? state.items.map((x) => ({ id: x.id, name: x.name || x.id, kind: x.kind || '', hint: x.hint || '', parentId: x.parentId == null ? null : x.parentId, depth: Number.isInteger(x.depth) && x.depth > 0 ? x.depth : 0, container: !!x.container, movable: x.movable !== false, why: x.why || '' })) : [];
    selected = state && state.selected != null ? state.selected : null;
    shown = state && state.shown != null ? state.shown : null;
    arrange = state && state.arrange ? { show: !!state.arrange.show, forward: !!state.arrange.forward, backward: !!state.arrange.backward } : null;
    el.hidden = items.length === 0 && !(arrange && arrange.show);
    paintRows(); paintButtons(); reveal(); if (enabled) restoreFocus(); // (while a slide is being drawn the request waits for the sync that follows it)
  }
  function clear() { sync(null); want = null; }
  function setEnabled(on) { enabled = !!on; el.dataset.busy = String(!enabled); if (!enabled) endDrag(); paintButtons(); }

  // ---- drag and drop (pointer events: the same code serves the mouse, a finger and a pen) ----
  // A row can only be dropped among its SIBLINGS (the rows that share its parent): each sibling stands for its whole block (itself and what is inside it, the rows that follow it and are indented deeper).
  const blocksOf = (parentId) => { // [{ start, end (exclusive), id }] over the rows as shown, topmost first
    const shownItems = items.slice().reverse(); const out = [];
    for (let i = 0; i < shownItems.length; i++) {
      if (shownItems[i].parentId !== parentId) continue;
      let j = i + 1; while (j < shownItems.length && shownItems[j].depth > shownItems[i].depth) j++;
      out.push({ start: i, end: j, id: shownItems[i].id });
    }
    return out;
  };
  /** Where the pointer at height `y` would drop the dragged row: { slot: 0..siblings (the gap it is nearest to, from the top) } or { slot: null } over rows that are not among its siblings (a drop there drops nothing). */
  function slotAt(y) {
    const r = rows(); const d = drag; if (!d || !r.length) return { slot: null };
    let k = r.length - 1; for (let j = 0; j < r.length; j++) { if (y < r[j].getBoundingClientRect().bottom) { k = j; break; } } // (above the first row = the first, below the last = the last)
    const s = d.blocks.findIndex((b) => k >= b.start && k < b.end); if (s < 0) return { slot: null };
    const top = r[d.blocks[s].start].getBoundingClientRect().top; const bottom = r[d.blocks[s].end - 1].getBoundingClientRect().bottom;
    return { slot: y > (top + bottom) / 2 ? s + 1 : s };
  }
  function mark(slot) {
    const r = rows(); r.forEach((row) => { delete row.dataset.drop; });
    if (slot == null || !drag) return;
    const bl = drag.blocks; if (slot < bl.length) r[bl[slot].start].dataset.drop = 'before'; else if (bl.length) r[bl[bl.length - 1].end - 1].dataset.drop = 'after';
  }
  function over(y) { // follow the pointer: the line at the gap it is nearest to, or the list marked as "not here"
    const { slot } = slotAt(y); drag.slot = slot; mark(slot);
    list.dataset.dropOk = String(slot != null);
  }
  function down(e, id) {
    if (!enabled || disposed || drag || !e.isPrimary || (e.pointerType === 'mouse' && e.button !== 0) || idx(id) < 0 || !items[idx(id)].movable) return;
    const grip = e.currentTarget; const row = grip.parentElement;
    try { grip.setPointerCapture(e.pointerId); } catch { /* a pointer that is already gone: the drag simply never starts */ return; }
    const blocks = blocksOf(items[idx(id)].parentId); const at = rows().indexOf(row);
    drag = { id, pid: e.pointerId, grip, row, y0: e.clientY, y: e.clientY, moved: false, slot: null, blocks, from: blocks.findIndex((b) => b.start === at), at, timer: null };
    grip.addEventListener('pointermove', move); grip.addEventListener('pointerup', up); grip.addEventListener('pointercancel', lost); grip.addEventListener('lostpointercapture', lost);
    document.addEventListener('keydown', esc, true);
    e.preventDefault(); // (no text selection, no focus change from the press)
  }
  function move(e) {
    const d = drag; if (!d || e.pointerId !== d.pid) return;
    d.y = e.clientY;
    if (!d.moved && Math.abs(e.clientY - d.y0) < MOVE_PX) return;
    if (!d.moved) { d.moved = true; list.dataset.dragging = 'true'; const b = d.blocks[d.from]; const r = rows(); r.slice(b.start, b.end).forEach((row) => { row.dataset.dragging = 'true'; }); r.forEach((row, k) => { if (!d.blocks.some((x) => k >= x.start && k < x.end)) row.dataset.noDrop = 'true'; }); d.timer = setInterval(scroll, 30); } // (the row and what is inside it; the rows that are no place for it)
    over(e.clientY);
  }
  function scroll() { // a held drag near the edge of a long list scrolls it, and the line follows
    const d = drag; if (!d) return; const b = list.getBoundingClientRect(); const before = list.scrollTop;
    if (d.y < b.top + EDGE_PX) list.scrollTop -= SCROLL_PX; else if (d.y > b.bottom - EDGE_PX) list.scrollTop += SCROLL_PX;
    if (list.scrollTop !== before) over(d.y);
  }
  function up(e) {
    const d = drag; if (!d || e.pointerId !== d.pid) return;
    const slot = d.moved ? d.slot : null; const id = d.id; const from = d.from; const bl = d.blocks;
    endDrag();
    if (slot == null || slot === from || slot === from + 1) return; // not among its siblings, or dropped where it was
    onMove(id, slot < bl.length ? { target: bl[slot].id, side: 'above' } : { target: bl[bl.length - 1].id, side: 'below' }); // (the gap above a sibling = right in front of it; the gap under the last one = right behind it)
  }
  const lost = (e) => { if (drag && (e.pointerId === undefined || e.pointerId === drag.pid)) endDrag(); };
  const esc = (e) => { if (drag && e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); endDrag(); } }; // Escape drops the row where it was (and does not close the dialog)
  function endDrag() {
    const d = drag; if (!d) return; drag = null;
    if (d.timer) clearInterval(d.timer);
    d.grip.removeEventListener('pointermove', move); d.grip.removeEventListener('pointerup', up); d.grip.removeEventListener('pointercancel', lost); d.grip.removeEventListener('lostpointercapture', lost);
    document.removeEventListener('keydown', esc, true);
    try { if (d.grip.hasPointerCapture?.(d.pid)) d.grip.releasePointerCapture(d.pid); } catch { /* already released */ }
    delete list.dataset.dragging; delete list.dataset.dropOk; rows().forEach((row) => { delete row.dataset.dragging; delete row.dataset.drop; delete row.dataset.noDrop; });
  }

  // ---- touch: the browser must not take the gesture over ----
  // `touch-action: none` on the grip is not enough where the engine does not apply it to a grip inside a scrolling list (iOS Safari: the list and the dialog are scrollers): the browser claims the finger for scrolling, sends
  // pointercancel after the first move and the drag dies. As selection.js does for its handles, a NON-PASSIVE touchstart on a movable grip and a non-passive touchmove while a drag is active cancel that scroll / bounce. Registered once,
  // here, before any touch (a listener added after the touch began is not honoured on iOS). Everything else in the list (the name, a grip that is off) still scrolls with a finger.
  list.addEventListener('touchstart', (e) => { const g = e.target instanceof Element ? e.target.closest('.sf-layer-grip') : null; if (g && enabled && !disposed && g.dataset.off !== 'true' && e.cancelable) e.preventDefault(); }, { passive: false });
  list.addEventListener('touchmove', (e) => { if (drag && e.cancelable) e.preventDefault(); }, { passive: false });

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
