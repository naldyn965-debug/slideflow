// Align panel of the "Rendered" tab (Phase 3.2.7-F; Native N1): six buttons that align the selected element (an element of the file or one made in the preview: text box, shape, icon) to the slide (Align Left, Center Horizontally,
// Align Right, Align Top, Center Vertically, Align Bottom), two that give the elements made in the preview on the slide equal gaps (Distribute Horizontally / Vertically), and the Snap switch (snapping to the slide and to the other elements while dragging).
// It is only the control: it shows what the page hands it (`sync`) and reports what the person asked for (`onAlign(mode)`, `onDistribute(axis)`, `onSnap(on)`). The maths is js/model/align.js, the move itself is the selection
// controller's (the same offsets and the same edit-state commit as a drag), the status line is the page's; nothing here knows about the scene, the renderer, the selection or the PPTX.
//
// Built with DOM calls only (no innerHTML, no inline style: the CSP forbids both); the rules are in css/styles.css. It stays hidden while the slide has nothing to align (no element of the file that can be selected and none made in the preview).
// The Snap switch is a toggle BUTTON (aria-pressed), not a checkbox. Keys typed in the panel stay in it (the dialog turns arrow keys into slide changes, Delete / Ctrl+D act on the slide's selection).
import { h } from '../lib/dom.js';

const ALIGN = [
  ['left', 'Align Left', 'align-left', 'Align the selected element to the left edge of the slide'],
  ['hcenter', 'Center Horizontally', 'align-hcenter', 'Centre the selected element between the left and right edges of the slide'],
  ['right', 'Align Right', 'align-right', 'Align the selected element to the right edge of the slide'],
  ['top', 'Align Top', 'align-top', 'Align the selected element to the top edge of the slide'],
  ['vcenter', 'Center Vertically', 'align-vcenter', 'Centre the selected element between the top and bottom edges of the slide'],
  ['bottom', 'Align Bottom', 'align-bottom', 'Align the selected element to the bottom edge of the slide'],
];
const DIST = [
  ['horizontal', 'Distribute Horizontally', 'distribute-horizontal', 'Space the elements you added on this slide evenly from left to right'],
  ['vertical', 'Distribute Vertically', 'distribute-vertical', 'Space the elements you added on this slide evenly from top to bottom'],
];

/**
 * Returns { el, sync({ canAlign, count, total, snap }), clear(), setEnabled(on), dispose() }.
 * `canAlign` = an element is selected (the align buttons are on only then); `count` = how many elements the slide has made in the preview (the distribute buttons need 3); `total` = how many elements of the slide can be selected and
 * aligned, original or made (the panel is hidden when both `total` and `count` are 0); `snap` = whether snapping is on (the Snap button's pressed state). Callbacks: `onAlign(mode)`, `onDistribute(axis)`, `onSnap(on)`.
 */
export function alignPanel({ onAlign = () => {}, onDistribute = () => {}, onSnap = () => {} } = {}) {
  let canAlign = false; let count = 0; let total = 0; let snap = true; let enabled = true; let disposed = false;
  const aBtns = ALIGN.map(([mode, label, act, title]) => h('button', { type: 'button', class: 'btn sf-align-op', 'data-act': act, 'data-mode': mode, title, disabled: true, onclick: () => { if (enabled && canAlign && !disposed) onAlign(mode); } }, label));
  const dBtns = DIST.map(([axis, label, act, title]) => h('button', { type: 'button', class: 'btn sf-align-op', 'data-act': act, 'data-axis': axis, title: `${title} (needs three or more)`, disabled: true, onclick: () => { if (enabled && count >= 3 && !disposed) onDistribute(axis); } }, label));
  const snapBtn = h('button', { type: 'button', class: 'btn sf-align-snap', 'data-act': 'snap-toggle', 'aria-pressed': 'true', title: 'Snap to the slide and to the other elements while you drag (hold Alt to move freely)', onclick: () => { if (!disposed) onSnap(!snap); } }, 'Snap');
  const countEl = h('span', { class: 'muted fine sf-align-count', role: 'status', 'aria-live': 'polite' });
  const el = h('section', { class: 'sf-align', 'data-align': 'panel', 'aria-label': 'Align and snap', hidden: true },
    h('div', { class: 'sf-align-head' }, h('h4', { class: 'sf-align-title' }, 'Align'), countEl),
    h('div', { class: 'sf-align-row', role: 'group', 'aria-label': 'Align the selected element to the slide' }, ...aBtns),
    h('div', { class: 'sf-align-row', role: 'group', 'aria-label': 'Distribute the elements you added, and snapping' }, ...dBtns, snapBtn),
    h('p', { class: 'muted fine sf-align-note' }, 'Align acts on the element you selected, relative to the slide; Distribute spaces all the elements you added (three or more). Hold Alt while dragging to move without snapping. Preview only: the PPTX file is never changed and nothing is saved.'));

  function paint() {
    for (const b of aBtns) b.disabled = !(enabled && canAlign);
    for (const b of dBtns) b.disabled = !(enabled && count >= 3);
    snapBtn.disabled = !enabled; snapBtn.setAttribute('aria-pressed', String(snap)); snapBtn.dataset.on = String(snap);
    el.hidden = count === 0 && total === 0; el.dataset.busy = String(!enabled);
    countEl.textContent = count === 0 ? '' : `${count} added`;
  }
  /** Show `state` = { canAlign, count, total, snap } (see above). */
  function sync(state) {
    if (disposed) return;
    canAlign = !!(state && state.canAlign); count = state && Number.isInteger(state.count) && state.count > 0 ? state.count : 0; total = state && Number.isInteger(state.total) && state.total > 0 ? state.total : 0; if (state && typeof state.snap === 'boolean') snap = state.snap;
    paint();
  }
  function clear() { sync({ canAlign: false, count: 0, total: 0 }); }
  function setEnabled(on) { enabled = !!on; paint(); }
  el.addEventListener('keydown', (e) => { if (e.key !== 'Escape' && e.key !== 'Tab') e.stopPropagation(); });

  return { el, sync, clear, setEnabled, dispose() { disposed = true; canAlign = false; count = 0; total = 0; } };
}
