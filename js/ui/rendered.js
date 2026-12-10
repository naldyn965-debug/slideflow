// "Rendered" tab (Phase 3.1): a read-only, native rendering of the selected slide (real text, vector shapes, tables, pictures), plus an honest
// support report. It only reads the parsed deck: nothing is edited, saved or written to the template, and the other tabs are unaffected.
// The slide shown is always the one selected in the Slides tab: preview.js calls goto(i) from its own select().
import { h } from '../lib/dom.js';
import { plural } from '../lib/format.js';
import { buildScene } from '../model/scene.js';
import { renderSlide } from '../render/render.js';
import { attachSelection } from '../render/selection.js';
import { editStateOf } from '../model/edit-state.js';
import { isBlankText, CLONE_KIND } from '../model/textbox.js';
import { dupReasonText } from '../model/native-duplicate.js';
import { loadStyles } from '../render/fonts.js';
import { styleBar } from './style-bar.js';
import { elementLibrary } from './element-library.js';
import { layersPanel } from './layers.js';
import { alignPanel } from './align.js';
import { errorState, friendly, spinner } from './states.js';

const LEVEL = { native: 'Native', approximated: 'Approximated', opaque: 'Not drawn' };
const KIND = { shape: 'Shape', image: 'Picture', line: 'Line', group: 'Group', table: 'Table', chart: 'Chart', diagram: 'SmartArt', ole: 'Embedded object', frame: 'Content', content: 'Content', unknown: 'Unsupported', alt: 'Alternate content' };

/** Returns { el, goto(i), show(), hide(), dispose() }. `onPick(i)` asks the host to change the selected slide. */
export function renderedPanel(parsed, { onPick, current = () => 0 } = {}) {
  const scenes = new Map();
  const edits = editStateOf(parsed); // Phase 3.2.3-B / 3.2.4-B: completed moves and completed resizes, kept in memory for as long as this deck is open (temporary: nothing is written to the file or saved)
  let handle = null; let token = 0; let visible = false; let index = -1; let ro = null;
  let autoEdit = null; let pendingNote = null; // Phase 3.2.7-A: the id of a text box just made (text edit mode starts when the slide has been drawn with it), and a status line to show once the slide is drawn again
  let snapOn = true; // Phase 3.2.7-F: snapping while an element made in the preview is dragged (the Snap button; kept for as long as this panel lives, handed to every selection controller)
  let layersFor = -1; // Phase 3.2.7-E: the slide the layers panel lists (it is emptied when another slide is drawn)
  let layerPick = null; // Manual Layers: { slide, id } of a GROUP (or alternate-content wrapper) chosen on the Layers panel: it cannot be selected on the slide, so the panel keeps it as its own pick and the four buttons act on it as one unit
  let sel = null; let picked = null; // Phase 3.2.1: the selection controller of the drawn slide, and { slide, id } of the selected element (kept when the same slide is drawn again, dropped on any other slide)

  const film = h('ol', { class: 'film', 'aria-label': 'Slides (rendered)' }, parsed.slides.map((s, i) => h('li', {}, h('button', { type: 'button', class: 'film-item', 'data-i': i, onclick: () => onPick?.(i) },
    h('span', { class: 'film-n' }, i + 1), h('span', { class: 'film-t' }, s.title || 'No title'), s.hidden && h('span', { class: 'tag' }, 'Hidden')))));
  const frame = h('div', { class: 'sf-frame' });
  const note = h('p', { class: 'muted fine' });
  const selNote = h('p', { class: 'muted fine sf-sel-status', role: 'status', 'aria-live': 'polite' });
  const details = h('div', { class: 'details' });
  // Phase 3.2.7-A/B: what the preview can add to a slide (a text box and five shapes) and the button that removes an added element
  const ADD = [['textbox', 'Add text box'], ['rect', 'Rectangle'], ['roundRect', 'Rounded rectangle'], ['ellipse', 'Ellipse'], ['line', 'Line'], ['arrow', 'Arrow']];
  const addBtns = ADD.map(([kind, label]) => h('button', { type: 'button', class: `btn ${kind === 'textbox' ? 'sf-add-tb' : 'sf-add-sh'}`, 'data-act': kind === 'textbox' ? 'add-textbox' : 'add-shape', 'data-shape': kind, disabled: true, onclick: () => addElement(kind) }, label));
  const removeBtn = h('button', { type: 'button', class: 'btn sf-add-rm', 'data-act': 'remove-added', disabled: true, title: 'Remove the selected element (Delete). An element of the file is only removed in this preview: the file is not changed.', 'aria-keyshortcuts': 'Delete Backspace', onclick: () => removeSelected() }, 'Remove');
  const dupBtn = h('button', { type: 'button', class: 'btn sf-add-dup', 'data-act': 'duplicate-added', disabled: true, title: 'Duplicate the selected element (Ctrl+D, or Cmd+D on a Mac)', 'aria-keyshortcuts': 'Control+D Meta+D', onclick: () => duplicateSelected() }, 'Duplicate'); // Phase 3.2.7-D
  const flipHBtn = h('button', { type: 'button', class: 'btn sf-flip-h', 'data-act': 'flip-h', disabled: true, title: 'Flip the selected element left to right about its centre (Native N6-A: any element of the file, a copy or an added one; the file is not changed)', onclick: () => flipSelected('h') }, 'Flip horizontal');
  const flipVBtn = h('button', { type: 'button', class: 'btn sf-flip-v', 'data-act': 'flip-v', disabled: true, title: 'Flip the selected element top to bottom about its centre (Native N6-A)', onclick: () => flipSelected('v') }, 'Flip vertical');
  const setXf = (scene, id) => { const ok = !!id && !!sel && edits.canRotate(scene, id); flipHBtn.disabled = !ok; flipVBtn.disabled = !ok; }; // Native N6-A: Flip works on what can be turned (not a group, a table or a chart)
  // Native N5: Undo / Redo of every change made in this preview (the edit-state's history: moves, resizes, text, style, add, duplicate, delete, order, align; the file's own elements and the added ones alike)
  const undoBtn = h('button', { type: 'button', class: 'btn sf-hist-undo', 'data-act': 'undo', disabled: true, title: 'Nothing to undo', 'aria-keyshortcuts': 'Control+Z Meta+Z', onclick: () => stepHistory('undo') }, 'Undo');
  const redoBtn = h('button', { type: 'button', class: 'btn sf-hist-redo', 'data-act': 'redo', disabled: true, title: 'Nothing to redo', 'aria-keyshortcuts': 'Control+Shift+Z Meta+Shift+Z Control+Y', onclick: () => stepHistory('redo') }, 'Redo');
  const lib = elementLibrary({ onInsert: (icon) => addIcon(icon) }); // Phase 3.2.7-C: the Element Library (a searchable panel of icons); its button sits in the row of the add buttons, its panel floats under that row
  const layers = layersPanel({ onSelect: (id) => selectLayer(id), onOrder: (id, op) => reorderLayer(id, op), onMove: (id, to) => reorderLayer(id, to), onInvalid: (id, why) => layerRefused(id, why) }); // Phase 3.2.7-E: the layers panel (the elements made in the preview, top layer first) and the arrange buttons; the order itself is the edit-state's
  const align = alignPanel({ onAlign: (mode) => alignSelected(mode), onDistribute: (axis) => distributeSlide(axis), onSnap: (on) => setSnap(on) }); // Phase 3.2.7-F: align the selected element made in the preview to the slide, distribute the elements made on it, the Snap switch; the move itself is the selection controller's
  const addOff = (off) => { for (const b of addBtns) b.disabled = off; lib.setEnabled(!off); layers.setEnabled(!off); align.setEnabled(!off); if (off) { removeBtn.disabled = true; dupBtn.disabled = true; } syncHistory(); };
  const setActs = (id) => { removeBtn.disabled = !id; dupBtn.disabled = !id; }; // Remove and Duplicate work on any selected element (Native N2 / N4: also the file's own, in the preview only; syncLayers also enables Duplicate for a group chosen on the Layers panel)
  const bar = styleBar({ edits }); // Phase 3.2.6-D: the style controls of the selected element (they call the controller's style(); the slide's notes are refreshed after every change)
  const el = h('div', { class: 'preview rendered', 'data-rendered': 'true' },
    film,
    h('div', { class: 'stage-wrap' }, frame, h('div', { class: 'sf-add' }, ...addBtns, lib.button, lib.panel), h('div', { class: 'sf-add sf-add-sub' }, undoBtn, redoBtn, dupBtn, removeBtn, h('span', { class: 'sf-add-hint muted' }, 'Undo / Redo (Ctrl/Cmd+Z, Ctrl/Cmd+Shift+Z, Ctrl+Y) step back and forward through every change made in this preview. Adds a text box, a shape or an icon to this slide. Duplicate (Ctrl/Cmd+D) copies the selected element, one of the file too (a picture in a wrapper group is copied with its wrapper). Remove (Delete) deletes any selected element, also one of the file (in this preview only: the file is not changed). Nothing is saved.')), h('div', { class: 'sf-xform' }, flipHBtn, flipVBtn, h('span', { class: 'sf-add-hint muted' }, 'Rotate: drag the round handle above the selected element (Shift = 15° steps). Flip mirrors it about its centre. Preview only: nothing is saved.')), bar.el, note, selNote, layers.el, align.el),
    details);

  /** What a scene was built from besides the file (Native N2): the elements made on the slide and the ids of its original elements deleted in the preview. A scene whose signature is not this one is built again. */
  const sigOf = (part) => JSON.stringify([edits.addedFor(part), edits.deletedFor(part).map((r) => r.id), edits.rotationsFor(part)]); // (Native N6-A: a scene built before an element was turned or flipped is built again)
  const mark = (i, still = false) => [...film.children].forEach((li, k) => { const b = li.firstChild; b.setAttribute('aria-current', String(k === i)); if (k === i && visible && !still) b.scrollIntoView?.({ block: 'nearest', inline: 'nearest' }); });

  function describe(rep, fonts, scene) {
    const total = rep.total || 0;
    const badge = (lv) => h('span', { class: 'sf-badge', 'data-support': lv }, LEVEL[lv]);
    const hidden = scene.all.filter((e) => e.hidden && !e.deleted).length;
    const issues = rep.issues;
    return [
      h('h3', {}, `Slide ${index + 1}, rendered`),
      h('p', { class: 'muted' }, 'Drawn from the file as live text and vector shapes. Read-only: nothing here is saved.'),
      h('h4', {}, 'Support on this slide'),
      h('ul', { class: 'file-list' },
        ['native', 'approximated', 'opaque'].map((lv) => h('li', {}, badge(lv), ` ${plural(rep.counts[lv], 'element')}`))),
      total === 0 ? h('p', { class: 'muted' }, 'This slide has no elements.') : null,
      rep.background !== 'native' ? h('p', { class: 'muted' }, 'The background fill is approximated.') : null,
      hidden ? h('p', { class: 'muted' }, `${plural(hidden, 'hidden element')} in the file ${hidden === 1 ? 'is' : 'are'} kept but not shown, as in PowerPoint.`) : null,
      rep.unplaced.length ? h('p', { class: 'muted' }, `${plural(rep.unplaced.length, 'element')} ${rep.unplaced.length === 1 ? 'has' : 'have'} no position that can be resolved and ${rep.unplaced.length === 1 ? 'is' : 'are'} not drawn. Kept in the file and in the model.`) : null,
      issues.length ? h('details', { class: 'notice' }, h('summary', {}, `${plural(issues.length, 'element')} not drawn exactly`),
        h('ul', { class: 'file-list' }, issues.map((i) => h('li', {}, badge(i.support), ' ', `${KIND[i.kind] || i.kind}${i.name ? ` “${i.name}”` : ''}`, h('ul', {}, i.reasons.map((r) => h('li', {}, r))))))) : null,
      fonts.length ? h('h4', {}, 'Fonts') : null,
      fonts.length ? h('ul', { class: 'file-list' }, fonts.map((f) => h('li', {}, f.name, ': ', f.original ? 'available on this device' : f.substitute ? `shown with the equivalent ${f.substitute.replace(/^SF /, '')}` : 'not installed here, shown with a generic font', f.arabic ? ' (Arabic text)' : ''))) : null,
    ].filter(Boolean);
  }

  const kindOf = (e) => (e && e.added === 'textbox' ? 'Text box' : e && e.added === 'icon' ? 'Icon' : e ? KIND[e.kind] || e.kind : 'the element'); // Phase 3.2.7-A (3.2.7-C: icons)
  const IDLE = 'Nothing selected. Click or tap an element to select it, then drag it to move it (preview only: nothing is edited or saved).';
  const pt = (n) => `${Math.round(n * 10) / 10}`;
  /** Status line. `mv` = the selected element's temporary preview offset in slide points (Phase 3.2.3-A), shown only while it is not zero; `rs` = its temporary resize preview (Phase 3.2.4-A), shown only while its size differs from the file's. */
  function say(scene, id, mv, rs) {
    const e = id && scene?.byId.get(id);
    const moved = e && mv && (mv.dx || mv.dy) ? `. Moved in the preview by ${pt(mv.dx)} pt, ${pt(mv.dy)} pt (not saved)` : '';
    const sized = e && rs && (rs.dw || rs.dh) ? `. Resized in the preview to ${pt(rs.w)} × ${pt(rs.h)} pt (not saved)` : '';
    selNote.textContent = e ? `Selected: ${kindOf(e)}${e.name ? ` “${e.name}”` : ''} (${e.id})${moved}${sized}` : scene ? IDLE : '';
  }

  async function draw(i) {
    const my = ++token;
    mark(i, true); addOff(true); if (layersFor !== i) { layers.clear(); align.clear(); layersFor = -1; layerPick = null; }
    sel?.dispose(); sel = null; bar.bind(null); selNote.textContent = ''; // the old slide's selection ends with the old slide
    if (picked && picked.slide !== i) picked = null;
    const held = frame.querySelector('.sf-slide') ? frame.offsetHeight : 0; // Phase 3.2.7-E: the slide keeps its height while it is drawn again, so the layers panel under it does not jump up and down (and the page does not scroll) on every reorder
    if (held) frame.style.setProperty('min-height', `${held}px`);
    frame.replaceChildren(h('p', { class: 'status' }, spinner(), 'Rendering slide…'));
    try {
      await loadStyles();
      const part = parsed.slides[i].part; const sg = sigOf(part); // Phase 3.2.7-A: a scene built before the slide's text boxes changed is built again (Native N2: or before one of its original elements was deleted)
      let scene = scenes.get(i); if (scene && scene.addedSig !== sg) scene = null;
      if (!scene) { scene = await buildScene(parsed, i, { added: edits.addedFor(part), deleted: edits.deletedFor(part), rotations: edits.rotationsFor(part) }); scene.addedSig = sg; scenes.set(i, scene); }
      if (my !== token) return;
      handle?.dispose(); ro?.disconnect();
      const holder = h('div', { class: 'sf-holder' });
      frame.replaceChildren(holder);
      handle = await renderSlide(scene, holder, { z: edits.layerZ(scene) }); // Native N3: the stacking order the edit-state keeps for the slide (empty = the file's own order)
      if (my !== token) { handle.dispose(); return; }
      handle.root.setAttribute('role', 'group'); handle.root.setAttribute('aria-label', `Slide ${i + 1}, rendered from the file (read-only)`);
      // The count line and the details of the slide, from the scene as it is NOW: text fitting adds notes (and, since 3.2.5-C, takes them off again), so this runs after the first drawing and after every committed text edit.
      const refresh = () => {
        handle.fitText();
        const rep = handle.report();
        const made = scene.elements.filter((e) => e.added).length;
        const gone = scene.elements.filter((e) => e.deleted && e.kind !== 'group' && e.kind !== 'alt').length; // Native N2: original elements deleted in the preview (the file still has them)
        note.textContent = `${plural(rep.counts.native + rep.counts.approximated + rep.counts.opaque, 'element')} drawn from the file${made ? ` (${plural(made, 'new element')} included)` : ''}: ${rep.counts.native} native, ${rep.counts.approximated} approximated, ${rep.counts.opaque} not drawn.${gone ? ` ${plural(gone, 'element')} of the file ${gone === 1 ? 'is' : 'are'} deleted in the preview (the file is not changed).` : ''}`;
        details.replaceChildren(...describe(rep, rep.fonts, scene));
      };
      let pendingFit = false; // a resize of the frame while text is being edited is applied when the mode ends (re-fitting text under the caret would make it jump)
      const fit = () => { if (sel && sel.editing != null) { pendingFit = true; return; } handle.setWidth(frame.clientWidth); };
      fit(); frame.style.removeProperty('min-height');
      if (typeof ResizeObserver !== 'undefined') { ro = new ResizeObserver(() => fit()); ro.observe(frame); }
      sel = attachSelection(handle, scene, {
        onChange: (id) => { if (id) layerPick = null; const prev = picked && picked.slide === i ? picked.id : null; if (prev && prev !== id) emptyLeft(i, prev); picked = id ? { slide: i, id } : null; setActs(id); setXf(scene, id); syncLayers(i, id); syncAlign(i, id); say(scene, id, id && sel ? sel.offset(id) : null, id && sel ? sel.size(id) : null); bar.sync(); },
        onMove: (m) => { if (m.phase !== 'start') say(scene, m.id, m, sel ? sel.size(m.id) : null); }, // a completed move is committed to the temporary edit-state, which draws it again on every redraw of this slide
        onResize: (r) => { if (r.phase !== 'start') say(scene, r.id, sel ? sel.offset(r.id) : null, r); }, // a completed resize is committed to the temporary edit-state (3.2.4-B), which draws it again on every redraw of this slide
        onRotate: (r) => { // Native N6-A: a rotation in progress is shown in the status line; a kept rotation (or a flip) is in the temporary edit-state, and the slide is drawn again from it (the scene is built with the record)
          const deg = `${Math.round(r.rot * 10) / 10}°`;
          if (r.phase === 'move') { selNote.textContent = `Rotating: ${deg}. Hold Shift for 15° steps; Esc cancels.`; return; }
          if (r.phase === 'end' && r.changed) { pendingNote = r.flip ? `Flipped ${r.flip === 'v' ? 'vertically' : 'horizontally'} in the preview (kept while this deck is open; nothing is saved).` : `Rotated to ${deg} in the preview (kept while this deck is open; nothing is saved).`; draw(i); return; }
          say(scene, r.id, sel ? sel.offset(r.id) : null, sel ? sel.size(r.id) : null);
        },
        onEdit: (m) => { // Phase 3.2.5-A / B: text edit mode (a draft kept in the temporary edit-state on every exit but Escape; nothing is saved)
          const now = () => say(scene, sel ? sel.id : null, sel && sel.id ? sel.offset(sel.id) : null, sel && sel.id ? sel.size(sel.id) : null);
          if (m.phase === 'start') selNote.textContent = `Editing the text of ${kindOf(scene.byId.get(m.id))}${scene.byId.get(m.id)?.name ? ` “${scene.byId.get(m.id).name}”` : ''} in the preview. Esc cancels; a click outside keeps the change in memory (nothing is saved).${m.locked ? ` ${m.locked === 1 ? 'A paragraph that holds only a line break cannot' : 'Paragraphs that hold only line breaks cannot'} be typed into yet.` : ''}`;
          else if (m.phase === 'refused') { now(); selNote.textContent += `. ${m.message}`; }
          else { now(); if (m.added) afterBox(i, m); if (m.committed && m.changed) selNote.textContent += '. Text changed in the preview (kept while this deck is open; nothing is saved).'; if (m.skipped) selNote.textContent += ' Some typed text had no place to go and was not kept.'; if (pendingFit) { pendingFit = false; fit(); } if (m.committed && m.changed) refresh(); }
        },
        edits, snap: snapOn,
      });
      bar.bind({ sel, scene, onApplied: () => { if (my === token) refresh(); } });
      if (!(picked && sel.select(picked.id))) { picked = null; say(scene, null); } // drawn again (tab shown again): the same element stays selected
      refresh(); addOff(false); setActs(sel.id); setXf(scene, sel.id); syncLayers(i, sel.id); syncAlign(i, sel.id);
      if (pendingNote) { selNote.textContent = pendingNote; pendingNote = null; }
      if (autoEdit && sel.id === autoEdit) { const id = autoEdit; autoEdit = null; startEdit(my, sel, id, 0); } // a text box just made: its text is edited at once
    } catch (e) {
      console.error(e);
      if (my !== token) return;
      frame.style.removeProperty('min-height');
      frame.replaceChildren(errorState(new Error(`This slide could not be rendered. ${friendly(e)}`), () => draw(i)));
      note.textContent = ''; selNote.textContent = ''; layers.clear(); align.clear(); layersFor = -1;
      details.replaceChildren();
    }
  }

  // ---- Native N5: Undo / Redo ----
  /** What is selected now, in the form the history keeps it: an element selected on the slide, or a group chosen on the Layers panel (`layer`). */
  const selNow = () => (sel && sel.id ? { id: sel.id } : layerPick && layerPick.slide === index ? { id: layerPick.id, layer: true } : null);
  /** Run an operation of the page as ONE step of the history, with the slide and the selection it began with (`meta.selAfter` is completed by the caller once the operation knows what ends up selected). */
  function step(label, fn, extra) { const meta = { slide: index, selBefore: selNow(), selAfter: null, ...(extra || {}) }; return { meta, result: edits.history.run(label, fn, { meta }) }; }
  function syncHistory() {
    const hs = edits.history; const off = addBtns[0].disabled;
    undoBtn.disabled = off || !hs.canUndo; redoBtn.disabled = off || !hs.canRedo;
    undoBtn.title = hs.canUndo ? `Undo: ${hs.undoLabel} (Ctrl+Z, or Cmd+Z on a Mac)` : 'Nothing to undo';
    redoBtn.title = hs.canRedo ? `Redo: ${hs.redoLabel} (Ctrl+Shift+Z, Ctrl+Y, or Cmd+Shift+Z on a Mac)` : 'Nothing to redo';
  }
  const unsubHistory = edits.history.subscribe(syncHistory);
  /**
   * Undo or redo ONE step. A text edit in progress is kept as its own step first (so Undo takes the typing back); then the edit-state's history restores the content from before / after the step (the records only: the file, the parsed
   * documents and the scene are never written), the slide of the step is shown (it may be another one) and drawn again from the restored records (the same road as Duplicate: the scene is built again when the elements changed, the controller
   * is attached again from the moves, resizes, texts and styles), and what was selected before / after the step is selected again when it still can be.
   */
  function stepHistory(dir) {
    const hs = edits.history;
    if (!visible || !handle || addBtns[0].disabled || hs.busy) return;
    sel?.endEdit('api');
    const r = dir === 'undo' ? hs.undo() : hs.redo();
    if (!r.ok) { selNote.textContent = dir === 'undo' ? 'Nothing to undo.' : 'Nothing to redo.'; return; }
    const m = r.entry.meta || {}; const to = dir === 'undo' ? m.selBefore : m.selAfter;
    const slide = Number.isInteger(m.slide) && parsed.slides[m.slide] ? m.slide : index;
    autoEdit = null; picked = null; layerPick = null;
    pendingNote = `${dir === 'undo' ? 'Undid' : 'Redid'} “${r.entry.label}” (preview only: not saved).`;
    if (slide !== index) { if (onPick) onPick(slide); else { index = slide; mark(slide); draw(slide); } } else draw(slide);
    if (to && to.id) { if (to.layer) layerPick = { slide, id: to.id }; else picked = { slide, id: to.id }; } // (set after draw began: it reads them only once the slide is built, and drops a group pick of another slide when it starts)
  }
  /** Which history key an event is: 'undo' (Ctrl/Cmd+Z), 'redo' (Ctrl/Cmd+Shift+Z, Ctrl+Y) or null. The letter is what the key types; only a layout without Latin letters (Arabic, ...) falls back to the key's place (QWERTZ swaps Y and Z). Cmd+Y is the browser's History on a Mac: not a redo. */
  function historyKeyOf(e) {
    if (e.ctrlKey === e.metaKey || e.altKey) return null;
    const k = (e.key || '').toLowerCase(); const latin = /^[a-z]$/.test(k);
    const z = latin ? k === 'z' : e.code === 'KeyZ'; const y = latin ? k === 'y' : e.code === 'KeyY';
    if (z) return e.shiftKey ? 'redo' : 'undo';
    if (y && e.ctrlKey && !e.shiftKey) return 'redo';
    return null;
  }
  const TEXT_TYPES = /^(text|search|number|email|url|tel|password|date|datetime-local|month|time|week)$/;
  /** A place where Ctrl+Z belongs to the browser's own text undo: a text area, editable text, or a text field (the style bar's size / font box only while it holds typing that is not committed yet: `data-dirty`). */
  function nativeUndo(t) {
    if (!(t instanceof Element)) return false;
    if (t.closest('textarea, [contenteditable]:not([contenteditable="false"])')) return true;
    const f = t.closest('input'); if (!f || !TEXT_TYPES.test((f.getAttribute('type') || 'text').toLowerCase())) return false;
    return !f.closest('.sf-style-bar') || f.getAttribute('data-dirty') === 'true';
  }
  /** Ctrl/Cmd+Z, Ctrl/Cmd+Shift+Z, Ctrl+Y. Listens in the capture phase (the Layers, Align and style panels keep their other keys to themselves). Never while text is being edited, while a pointer is down or an element is being dragged, in a text field, for a key already handled, or while the slide is being drawn. */
  function onHistoryKey(e) {
    if (e.defaultPrevented || e.isComposing || !visible || !handle || pressing || !sel || sel.editing != null || sel.dragging) return;
    const which = historyKeyOf(e); if (!which) return;
    const host = el.closest('dialog, .modal'); if (!host || !el.isConnected || el.hidden) return;
    const t = e.target;
    if (t instanceof Element) { if (t !== document.body && !host.contains(t)) return; if (nativeUndo(t)) return; }
    e.preventDefault(); e.stopPropagation(); // (the browser's own undo, and the dialog)
    if (!e.repeat && !addBtns[0].disabled) stepHistory(which);
  }
  document.addEventListener('keydown', onHistoryKey, true);

  /** Phase 3.2.7-A/B: make a new text box (its text is edited at once) or shape ('rect', 'roundRect', 'ellipse', 'line', 'arrow') on the drawn slide and select it. */
  function addElement(kind) {
    const i = index; const scene = scenes.get(i);
    if (!visible || !handle || !scene || addBtns[0].disabled) return;
    sel?.endEdit('api'); // a box being edited keeps its draft
    const label = `Add ${(ADD.find(([k]) => k === kind) || [0, 'element'])[1].replace(/^Add /, '').toLowerCase()}`;
    const st = step(label, () => edits.addElement(scene, kind)); const r = st.result; if (!r.ok) return;
    st.meta.selAfter = { id: r.id };
    picked = { slide: i, id: r.id }; autoEdit = kind === 'textbox' ? r.id : null;
    draw(i); // the scene is built again with the new box in it
  }
  /** Phase 3.2.7-C: make the chosen icon of the Element Library on the drawn slide and select it (it is an ordinary shape: the style bar recolours it, the handles resize it). */
  function addIcon(icon) {
    const i = index; const scene = scenes.get(i);
    if (!visible || !handle || !scene || addBtns[0].disabled) return;
    sel?.endEdit('api'); // a box being edited keeps its draft
    const st = step('Add icon', () => edits.addIcon(scene, icon)); const r = st.result; if (!r.ok) return;
    st.meta.selAfter = { id: r.id };
    picked = { slide: i, id: r.id }; autoEdit = null;
    draw(i); // the scene is built again with the new icon in it
  }
  /**
   * Phase 3.2.7-D / Native N4: duplicate the selected element, one the preview added or an ORIGINAL element of the file (a picture that sits alone in a wrapper group is copied with its wrapper; a group chosen on the Layers panel is copied as a
   * whole): the copy is made by edit-state (duplicateElement), drawn at once and selected; the original, the file and the scene stay as they are. A refusal changes nothing and the status line says why.
   */
  /** Native N6-A: Flip horizontal / vertical on the selected element (one history step; the slide is drawn again by the controller's onRotate). */
  function flipSelected(axis) {
    if (!sel || !sel.id || !visible || !handle) return;
    const r = sel.flip(axis);
    if (!r.ok) refuse(`This element cannot be flipped: ${r.reason === 'not-rotatable' ? 'only shapes, pictures and lines can be turned or flipped' : r.reason}`);
  }
  function duplicateSelected() {
    const scene = scenes.get(index);
    const id = (sel && sel.id) || (layerPick && layerPick.slide === index ? layerPick.id : null);
    if (!id || !visible || !handle || !scene || addBtns[0].disabled) return;
    const e = scene.byId.get(id); const name = e?.name; sel?.endEdit('api');
    const st = step('Duplicate', () => edits.duplicateElement(scene, id)); const r = st.result;
    if (!r.ok) {
      const why = r.reason === 'empty-text-box' ? 'An empty text box cannot be duplicated' : `This element cannot be duplicated: ${dupReasonText(r.reason, r.detail)}`;
      if (sel && sel.id) return refuse(why); selNote.textContent = `${why}.`; return;
    }
    const container = !!e && (e.kind === 'group' || e.kind === 'alt'); // (a group cannot be selected on the slide: the copy of a group stays chosen on the Layers panel)
    st.meta.selAfter = container ? { id: r.id, layer: true } : { id: r.selectId || r.id };
    if (container) { picked = null; layerPick = { slide: index, id: r.id }; } else { picked = { slide: index, id: r.selectId || r.id }; layerPick = null; }
    autoEdit = null;
    const cut = r.dropped && r.dropped.connections ? ` ${plural(r.dropped.connections, 'connection')} to elements outside the copy ${r.dropped.connections === 1 ? 'was' : 'were'} not kept.` : '';
    pendingNote = `Duplicated ${name ? `“${name}”` : 'the element'} as “${r.box.name}”${r.unit && r.unit !== id && r.from === id && r.box.kind === CLONE_KIND ? ' (with its group)' : ''} (preview only: not saved).${cut}`;
    draw(index); // the scene is built again with the copy in it; the copy is selected
  }
  /** A refused Duplicate / Remove: nothing changes, the status line says why. */
  function refuse(why) {
    const id = sel && sel.id; const scene = scenes.get(index); if (!id || !scene) return;
    say(scene, id, sel.offset(id), sel.size(id)); selNote.textContent += `. ${why}.`;
  }
  /**
   * Phase 3.2.7-E: what the layers panel shows for slide i, and (Native N3) what the four buttons may do for the selected element, whichever it is (the edit-state's layerInfo: forward / backward), and whether the panel shows although
   * the slide has no element of its own (any element that can be selected can be arranged). Manual Layers: the list is every element of the slide that is still there, topmost first, groups with what is inside them (the edit-state's
   * layerTree), and the selected row is the selected element, or the group chosen on the panel while nothing is selected on the slide (an element inside alternate content is shown on its wrapper's row).
   */
  function syncLayers(i, selected) {
    const part = parsed.slides[i].part; const scene = scenes.get(i);
    const hint = (r) => { if (r.kind !== 'textbox' || !r.paras) return ''; const t = r.paras.map((p) => p.text).join(' ').replace(/\s+/g, ' ').trim(); return t.length > 28 ? `${t.slice(0, 28)}…` : t; };
    const tree = scene ? edits.layerTree(scene) : { ok: false }; const rows = tree.ok ? tree.rows : [];
    const group = !selected && layerPick && layerPick.slide === i && rows.some((r) => r.id === layerPick.id) ? layerPick.id : null; // (a group chosen on the panel; it is dropped when it is gone)
    if (!group && layerPick && layerPick.slide === i) layerPick = null;
    const cur = selected || group || null;
    const info = cur && scene ? edits.layerInfo(scene, cur) : null;
    const unit = cur && scene ? edits.arrangeUnit(scene, cur) : cur; const uinfo = unit && unit !== cur && info && info.ok ? edits.layerInfo(scene, unit) : info; // (an element that is the only child of a group is arranged through the group: the buttons follow the group)
    let shown = null; if (cur && !rows.some((r) => r.id === cur)) for (let e = scene && scene.byId.get(cur); e && e.parentId != null;) { e = scene.byId.get(e.parentId); if (e && rows.some((r) => r.id === e.id)) { shown = e.id; break; } } // (not a row of its own: shown on the nearest row above it)
    const why = (r) => (r.hidden ? ' · hidden' : r.why === 'unplaced' ? ' · no position' : r.why === 'not-drawn' ? ' · not drawn' : '');
    const item = (r) => { const m = r.added ? edits.getAdded(r.id) : null; return { id: r.id, name: m ? m.name : r.kind === 'alt' ? 'Alternate content' : r.name || KIND[r.kind] || r.kind, kind: m && m.kind !== CLONE_KIND ? m.kind : r.kind, hint: m && m.kind !== CLONE_KIND ? hint(m) : `${KIND[r.kind] || r.kind}${why(r)}`, parentId: r.parentId, depth: r.depth, container: r.container, movable: r.movable, why: r.why, unit: r.parentId != null && scene ? edits.arrangeUnit(scene, r.id) : r.id }; }; // (unit: what a drag of this row really moves, the same element the four buttons move: a picture alone in a wrapper moves its wrapper)
    dupBtn.disabled = !cur || addBtns[0].disabled; // Native N4: Duplicate is on for any selected element and for a group chosen on the panel
    layers.sync({ items: rows.slice().reverse().map(item), selected: cur, shown, arrange: { show: !!sel && sel.selectableCount > 0, forward: !!(uinfo && uinfo.ok && uinfo.canForward), backward: !!(uinfo && uinfo.ok && uinfo.canBackward) } });
    layersFor = i;
  }
  /**
   * Phase 3.2.7-E: a row of the layers panel was chosen: that element is selected on the slide (the slide's own selection is what the panel follows). Manual Layers: any element that can be selected, one of the file too; a group
   * cannot be selected on the slide, so it becomes the panel's own pick (the slide's selection is cleared, the four buttons act on the group); a row that is stale, deleted or not drawn selects nothing and says so.
   */
  function selectLayer(id) {
    const scene = scenes.get(index); const e = scene && scene.byId.get(id);
    if (!sel || !visible || !handle || addBtns[0].disabled || !e || e.origin !== 'slide' || e.deleted) return;
    if (e.kind === 'group' || e.kind === 'alt') { sel.endEdit('api'); layerPick = { slide: index, id }; picked = null; sel.clear(); syncLayers(index, null); selNote.textContent = `${e.kind === 'alt' ? 'Alternate content' : 'Group'}${e.name && e.kind !== 'alt' ? ` “${e.name}”` : ''} chosen on the Layers panel: it is arranged as one unit (click a layer inside it to select that element).`; return; }
    if (!sel.select(id)) { selNote.textContent = `${e.name ? `“${e.name}”` : 'This element'} is not drawn, so it cannot be selected.`; syncLayers(index, sel.id); }
    // (a selection that succeeded: onChange updates the panel, the buttons and the status line)
  }
  /** A drag of a layer released where nothing can be dropped ('level'), or a press on a layer that cannot be moved ('fixed'): nothing changes, the status line says why. */
  function layerRefused(id, why) {
    const scene = scenes.get(index); const e = scene && scene.byId.get(id); const q = e && e.name ? `“${e.name}”` : 'This layer';
    const text = why === 'fixed' ? `${q} cannot be moved (it is hidden or not drawn)` : `${q} can only be moved among the layers on its own level (it cannot leave its group or enter another one)`;
    if (sel && sel.id) refuse(text); else selNote.textContent = `${text}.`;
  }
  /**
   * Phase 3.2.7-E: change the stacking order of an element: `to` = 'front' | 'forward' | 'backward' | 'back' (the buttons, Alt+arrows) or an index from the lowest among the elements the preview added (the old drop on the list). Only the
   * edit-state's order changes; the slide is drawn again from it (the same road as Duplicate), so the drawing, the scene and the panel can never disagree. The element ends up selected.
   * Native N3: the four words work for ANY selected element, one of the file too (reorderElement: among the elements that share its level, see js/model/native-layers.js; the file is never changed).
   * Manual Layers: a drop on the Layers panel is `to` = { target, side }: the element goes right above / below one of its siblings (placeElement), any element, a group too (a group is arranged as one unit and stays chosen on the panel).
   */
  function reorderLayer(id, to) {
    const i = index; const scene = scenes.get(i);
    if (!visible || !handle || !scene || addBtns[0].disabled || !sel) return;
    const word = typeof to === 'string'; const drop = !!to && typeof to === 'object';
    if (!word && !drop && !edits.isAdded(id)) return;
    const name = scene.byId.get(id)?.name; const q = name ? `“${name}”` : 'the element';
    const unit = ['group', 'alt'].includes(scene.byId.get(id)?.kind); // (not selectable on the slide: the panel keeps it chosen)
    const note = (text) => { if (sel.id) refuse(text); else selNote.textContent = `${text}.`; };
    const target = word || drop ? edits.arrangeUnit(scene, id) : id; // (an element that is the only child of a group is arranged through the group, which moves with it: for the buttons and for a drop on the panel alike)
    sel.endEdit('api'); // a text box being edited keeps its draft first
    const label = word ? ({ front: 'Bring to front', back: 'Send to back', forward: 'Bring forward', backward: 'Send backward' }[to] || 'Change layer order') : drop ? 'Move layer' : 'Change layer order';
    const st = step(label, () => (word ? edits.reorderElement(scene, target, to) : drop ? edits.placeElement(scene, target, to.target, to.side) : edits.reorderAdded(id, to)), { selAfter: unit ? { id, layer: true } : { id } }); const r = st.result;
    if (!r.ok) {
      if (!unit && sel.id !== id) sel.select(id);
      const why = { unsupported: `${q} is inside alternate content, so its order cannot be changed here`, 'other-level': `${q} can only be moved among the layers on its own level (it cannot leave its group or enter another one)`, 'unknown-target': 'The layers changed while you were dragging, so nothing was moved', 'target-deleted': 'The layers changed while you were dragging, so nothing was moved', 'stale-scene': 'The layers changed while you were dragging, so nothing was moved', hidden: `${q} is hidden, so its order cannot be changed here` }[r.reason] || 'This element could not be moved in the stacking order';
      return note(why);
    }
    picked = { slide: i, id }; autoEdit = null; layerPick = unit ? { slide: i, id } : null;
    if (!r.changed) { // already there (a step past the front or the back, or a drop where it was): nothing to draw again
      if (!unit) sel.select(id);
      const lvl = r.parentId != null ? ' in its group' : '';
      return note(`${q} is already ${to === 'front' || to === 'forward' ? `in front of the others${lvl}` : to === 'back' || to === 'backward' ? `behind the others${lvl}` : 'in that place'}`);
    }
    let said = { front: `Brought ${q} to the front`, back: `Sent ${q} to the back`, forward: `Brought ${q} forward`, backward: `Sent ${q} backward` }[to] || `Moved ${q} to layer ${r.count - r.to} of ${r.count} from the top`;
    if (target !== id) said += ' together with its group'; // (the element itself did not move: its wrapper group did)
    pendingNote = `${said} (preview only: not saved).`;
    draw(i); // the slide is drawn again in the new order; the element stays selected
  }
  /** Phase 3.2.7-F / Native N1: what the align panel shows for slide i: how many elements the preview made on it, how many elements (original or made) it can align, whether one is selected (any selected element can be aligned), and whether snapping is on. */
  function syncAlign(i, selected) {
    align.sync({ canAlign: !!selected, count: edits.layerOrder(parsed.slides[i].part).length, total: sel ? sel.selectableCount : 0, snap: snapOn });
  }
  /** Status line after an align / distribute / snap action: the line of the selected element (or the idle line's place) and what happened. */
  function tell(scene, text) {
    const id = sel && sel.id;
    if (id) { say(scene, id, sel.offset(id), sel.size(id)); selNote.textContent += `. ${text}`; } else selNote.textContent = text;
  }
  const ALIGN_SAY = { left: ['Aligned', 'to the left edge of the slide', 'aligned to the left edge of the slide'], hcenter: ['Centered', 'horizontally on the slide', 'centered horizontally on the slide'], right: ['Aligned', 'to the right edge of the slide', 'aligned to the right edge of the slide'], top: ['Aligned', 'to the top edge of the slide', 'aligned to the top edge of the slide'], vcenter: ['Centered', 'vertically on the slide', 'centered vertically on the slide'], bottom: ['Aligned', 'to the bottom edge of the slide', 'aligned to the bottom edge of the slide'] };
  /**
   * Phase 3.2.7-F: align the selected element to the slide ('left' | 'hcenter' | 'right' | 'top' | 'vcenter' | 'bottom'). The selection controller measures the frame, asks js/model/align.js and moves it through its own offsets and the
   * edit-state's move commit (no redraw: the element, its outline and the layers panel are as they were; the move survives a redraw like any other). Native N1: an element of the file is aligned the same way (a preview move: the PPTX is never changed).
   */
  function alignSelected(mode) {
    const id = sel && sel.id; const scene = scenes.get(index);
    if (!id || !visible || !handle || !scene || addBtns[0].disabled) return;
    const name = scene.byId.get(id)?.name; const q = name ? `“${name}”` : 'the element'; const w = ALIGN_SAY[mode];
    const r = sel.align(mode);
    if (!r.ok) { if (r.reason === 'gone') return; return tell(scene, 'This element could not be aligned.'); }
    tell(scene, r.changed ? `${w[0]} ${q} ${w[1]} (preview only: not saved).` : `${name ? q : 'The element'} is already ${w[2]}.`);
  }
  /** Phase 3.2.7-F: give the elements made in the preview on the drawn slide equal gaps ('horizontal' | 'vertical'); needs three. */
  function distributeSlide(axis) {
    const scene = scenes.get(index);
    if (!sel || !visible || !handle || !scene || addBtns[0].disabled) return;
    const r = sel.distribute(axis); const word = axis === 'vertical' ? 'vertically' : 'horizontally';
    if (!r.ok) return tell(scene, r.reason === 'few' ? 'Distributing needs three or more elements you added on this slide.' : r.reason === 'no-room' ? `These elements are wider together than the space they cover, so they cannot be spaced evenly ${word} without overlapping.` : 'The elements could not be distributed.');
    tell(scene, r.changed ? `Distributed ${r.count} elements ${word} with equal gaps of ${pt(r.gap)} pt (preview only: not saved).` : `The ${r.count} elements are already evenly spaced ${word}.`);
  }
  /** Phase 3.2.7-F: the Snap button. Only a switch for dragging: it moves nothing. */
  function setSnap(on) {
    snapOn = !!on; sel?.setSnap(snapOn); if (index >= 0 && parsed.slides[index]) syncAlign(index, sel ? sel.id : null);
    const scene = scenes.get(index); if (scene && sel) tell(scene, snapOn ? 'Snapping is on: a dragged element snaps to the slide’s edges and centre and to the other elements on the slide (hold Alt to move freely).' : 'Snapping is off.');
  }
  /**
   * Keyboard (Phase 3.2.7-D): Ctrl/Cmd+D duplicates and Delete / Backspace removes the selected element. It never acts while text is being edited, while the focus is in a field, the style bar or the library's panel (typing, the text editor), while a pointer is down (a drag), with other modifier keys, or for a key already handled; with nothing selected it does nothing and does not stop the browser's own use of the key.
   */
  function onKey(e) {
    if (e.defaultPrevented || e.isComposing || !visible || !handle || pressing || !sel || !sel.id || sel.editing != null) return;
    const host = el.closest('dialog, .modal'); if (!host || !el.isConnected || el.hidden) return;
    const t = e.target;
    if (t instanceof Element) {
      if (t !== document.body && !host.contains(t)) return; // (another dialog or page area is in front)
      if (t.closest('input, textarea, select, [contenteditable], .sf-lib, .sf-style-bar')) return; // fields keep their keys (the style bar and the library panel also stop keys themselves)
    }
    const dup = (e.ctrlKey || e.metaKey) && !e.altKey && !e.shiftKey && ((e.key || '').toLowerCase() === 'd' || e.code === 'KeyD'); // (the code: a keyboard layout without a Latin D, such as Arabic, still duplicates)
    const del = (e.key === 'Delete' || e.key === 'Backspace') && !e.ctrlKey && !e.metaKey && !e.altKey && !e.shiftKey;
    if (!dup && !del) return;
    e.preventDefault(); // (Ctrl+D would add a bookmark, Backspace could go back)
    if (dup) { if (!e.repeat) duplicateSelected(); return; } // (a key held down makes one copy)
    removeSelected(); // (an element made in the preview, or, Native N2, an element of the file: the same function as the button)
  }
  document.addEventListener('keydown', onKey);
  // A press in the panel (the slide, the style bar, the button) is finished before a redraw caused by a new box's edit begins: that redraw would disable and unbind the controls under the pointer.
  let pressing = false; const afterPress = [];
  const onDown = () => { pressing = true; };
  const onUp = () => { setTimeout(() => { pressing = false; for (const f of afterPress.splice(0)) f(); }, 0); };
  el.addEventListener('pointerdown', onDown, true); document.addEventListener('pointerup', onUp, true); document.addEventListener('pointercancel', onUp, true);
  /**
   * Remove the selected element. An element the preview added is removed with everything kept for it (removeAdded, as before). An ORIGINAL element of the file (Native N2) is deleted in the edit-state only (deleteNative): the file, the
   * parsed XML and the scene are untouched, the slide is drawn again without it (and without any group it leaves empty), nothing is selected, and the status line says what went with it and which connectors were left unattached.
   */
  function removeSelected() {
    const id = sel && sel.id; if (!id) return;
    const scene = scenes.get(index); const name = scene?.byId.get(id)?.name;
    if (edits.isAdded(id)) {
      sel.endEdit('api');
      if (!step('Delete', () => edits.removeAdded(id)).result) return;
      picked = null; autoEdit = null; pendingNote = `Removed ${name ? `“${name}”` : 'the element'}.`;
      draw(index);
      return;
    }
    if (!scene || !visible || !handle || addBtns[0].disabled) return;
    sel.endEdit('api'); // a text edit in progress keeps its draft first (the deletion then drops it with the other records of the element)
    const r = step('Delete', () => edits.deleteNative(scene, id)).result;
    if (!r.ok) return refuse('This element could not be removed');
    if (r.removedCopy) { picked = null; autoEdit = null; pendingNote = `Removed ${name ? `“${name}” ` : 'the element '}and the copy it was the last shape of.`; draw(index); return; } // Native N4: it was the last shape inside a copy, which went with it
    const emptied = r.records.filter((x) => x.role === 'emptied').length;
    const loose = new Set(edits.deletionReport(scene).connectors.filter((c) => r.ids.includes(c.target)).map((c) => c.connector)).size; // connectors of the file that were attached to what was deleted
    picked = null; autoEdit = null;
    pendingNote = `Removed ${name ? `“${name}” ` : 'the element '}from the preview (the file is not changed; nothing is saved).${emptied ? ` The ${plural(emptied, 'group')} it left empty ${emptied === 1 ? 'was' : 'were'} removed too.` : ''}${loose ? ` ${plural(loose, 'connector')} that ${loose === 1 ? 'was' : 'were'} attached to it stay${loose === 1 ? 's' : ''} in place, no longer attached.` : ''}`;
    draw(index);
  }
  /** Text edit mode of a box just made: the styles of the slide are still being drawn for a moment after it is attached (the controller refuses edit mode meanwhile), so it is tried again shortly. */
  function startEdit(my, ctl, id, n) {
    if (my !== token || sel !== ctl || ctl.id !== id) return;
    const r = ctl.beginEdit(id);
    if (!r.ok && r.reason === 'style-pending' && n < 40) setTimeout(() => startEdit(my, ctl, id, n + 1), 50);
  }
  /** The selection left a new text box (slide i): one that never got any text is removed. */
  function emptyLeft(i, id) { const r = edits.getAdded(id); if (r && r.paras && isBlankText(r.paras.map((p) => p.text))) afterBox(i, { id, empty: true }); }
  /** A new text box's text edit ended (slide i): an empty box is removed, a box whose text changed is drawn again from its record. Runs after the press that ended the edit is over (that press may select another element). */
  function afterBox(i, m) {
    const run = () => {
      if (m.empty && !edits.history.run('Remove empty text box', () => edits.removeAdded(m.id), { annul: true, meta: { slide: i, selBefore: { id: m.id }, selAfter: null } })) return; // (already removed by an earlier call: nothing more to do; Native N5: the add and this clean-up cancel in the history, they are not two steps)
      if (m.empty) { if (picked && picked.id === m.id) picked = null; if (autoEdit === m.id) autoEdit = null; if (visible && index === i) pendingNote = 'Empty text box removed.'; }
      if (visible && index === i && scenes.get(i)?.addedSig !== sigOf(parsed.slides[i].part)) draw(i);
      else if (pendingNote && visible && index === i) { selNote.textContent = pendingNote; pendingNote = null; }
    };
    setTimeout(() => (pressing ? afterPress.push(run) : run()), 0);
  }

  return {
    el,
    /** The host selected slide i. Draws it when the tab is visible, otherwise on the next show(). */
    goto(i) { index = i; mark(i); if (visible) draw(i); },
    show() { visible = true; el.hidden = false; if (index < 0) index = current(); mark(index); draw(index); },
    hide() { sel?.endEdit('hide'); lib.close(false); visible = false; token++; },
    dispose() { token++; afterPress.length = 0; unsubHistory(); document.removeEventListener('keydown', onHistoryKey, true); document.removeEventListener('keydown', onKey); el.removeEventListener('pointerdown', onDown, true); document.removeEventListener('pointerup', onUp, true); document.removeEventListener('pointercancel', onUp, true); ro?.disconnect(); bar.dispose(); lib.dispose(); layers.dispose(); align.dispose(); sel?.dispose(); sel = null; handle?.dispose(); handle = null; scenes.clear(); edits.clear(); },
  };
}
