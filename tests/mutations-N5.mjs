// Mutation checks of Native N5 (unified Undo / Redo). Run: node tests/mutations-N5.mjs [--check] [--nostatic] [--only id,id] [--out file] [--resume] [--noescalate]
// Each mutation changes ONE thing in a copy of the project (a production file: a wrong constant, a flipped condition, a removed call), runs tests/undo-redo.mjs on the copy and expects it to FAIL ("killed").
// A mutation marked `ui` can only be seen through the real UI, so it runs the real-UI parts of the suite (SF_ONLYUI=1: about 135 s when it survives; a killed one stops at its first failing check); the others run with SF_FAST=1 (engine, static guards and in-page model: about 25 s) and, unless --noescalate, a
// mutation that survives the fast run is run again on the whole suite before it counts as a survivor. With --nostatic the static source guards of tests/undo-redo.mjs are switched off in the copy: a mutation must then be
// killed by a behavioural check. A survivor is a test gap, or an equivalent mutation (one that changes nothing observable): the reason is written in `why` with the word EQUIVALENT and the check that guards it instead.
// --out appends one JSON line per finished mutation (a run that was cut can be continued with --resume). The real project is never touched; the copies are in the system temp directory and are removed afterwards.
import { cpSync, mkdtempSync, readFileSync, writeFileSync, rmSync, symlinkSync, existsSync, appendFileSync } from 'node:fs';
import { spawn } from 'node:child_process';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const arg = (n) => (process.argv.indexOf(n) > 0 ? process.argv[process.argv.indexOf(n) + 1] : null);
const noStatic = process.argv.includes('--nostatic'); const noEscalate = process.argv.includes('--noescalate'); const resume = process.argv.includes('--resume');
const onlyArg = arg('--only') ? arg('--only').split(',') : null; const outFile = arg('--out');

const M = (id, file, from, to, why, ui = false) => ({ id, file, from, to, why, ui });
const H = 'js/model/history.js'; const E = 'js/model/edit-state.js'; const S = 'js/render/selection.js'; const SB = 'js/ui/style-bar.js'; const R = 'js/ui/rendered.js';
const MUTATIONS = [
  // --- history.js: the engine
  M('h-noop', H, 'if (same(before, after)) return; // nothing changed', 'if (false) return; // nothing changed', 'a run that changes nothing leaves an entry'),
  M('h-nest', H, 'if (applying || depth > 0) return fn(); // part of', 'if (applying) return fn(); // part of', 'a run inside a run is its own entry (a gesture of several calls is several steps)'),
  M('h-redo-clear', H, 'undos.push(entry); redos = []; touched = entry;', 'undos.push(entry); touched = entry;', 'a new action does not clear the redo list'),
  M('h-limit', H, 'while (undos.length > max) { undos.shift(); dropped++; }', 'while (undos.length > max + 1) { undos.shift(); dropped++; }', 'the list keeps one step more than its limit'),
  M('h-dropped', H, 'while (undos.length > max) { undos.shift(); dropped++; }', 'while (undos.length > max) { undos.shift(); }', 'the steps that fall off the far end are not counted'),
  M('h-undo-target', H, 'applying = true; try { restore(e.before); }', 'applying = true; try { restore(e.after); }', 'undo restores the content from AFTER the step'),
  M('h-redo-target', H, 'applying = true; try { restore(e.after); }', 'applying = true; try { restore(e.before); }', 'redo restores the content from BEFORE the step'),
  M('h-undo-keeps-redo', H, 'undos.pop(); redos.push(e); touched = null; tell();', 'undos.pop(); touched = null; tell();', 'an undone step is lost (nothing to redo)'),
  M('h-redo-keeps-undo', H, 'redos.pop(); undos.push(e); touched = null; tell();', 'redos.pop(); touched = null; tell();', 'a redone step cannot be undone again'),
  M('h-busy-undo', H, "undo() {\n      if (applying || depth > 0) return { ok: false, reason: 'busy' };", "undo() {\n      if (false) return { ok: false, reason: 'busy' };", 'undo is accepted while an action is open'),
  M('h-busy-redo', H, "redo() {\n      if (applying || depth > 0) return { ok: false, reason: 'busy' };", "redo() {\n      if (false) return { ok: false, reason: 'busy' };", 'redo is accepted while an action is open'),
  M('h-window', H, 't - top.t <= coalesceMs', 't - top.t < coalesceMs', 'a run exactly at the window no longer merges'),
  M('h-window-wide', H, 't - top.t <= coalesceMs', 't - top.t <= coalesceMs * 1000', 'a pause of any length still merges'),
  M('h-merge-key', H, 'top.key === key && t - top.t', 'true && t - top.t', 'any two keyed runs merge'),
  M('h-merge-touched', H, 'if (key && top && touched === top && top.key', 'if (key && top && top.key', 'a merge goes through an undo, a redo or a break'),
  M('h-merge-content', H, 't - top.t <= coalesceMs && same(top.after, before)) {', 't - top.t <= coalesceMs) {', 'a change made outside the history is merged into the step'),
  M('h-merge-undo-noop', H, 'if (same(top.before, after)) { undos.pop(); touched = null; tell(); return; } // back where it began', 'if (false) { undos.pop(); touched = null; tell(); return; } // back where it began', 'a merged step that ends where it began stays as an empty step'),
  M('h-merge-meta', H, 'if (opts.meta && opts.meta.selAfter !== undefined) top.meta =', 'if (false) top.meta =', 'a merged step keeps the first selAfter'),
  M('h-merge-after', H, 'top.after = after; top.t = t;', 'top.t = t;', 'a merged step keeps the first colour only (redo restores the first, not the last)'),
  M('h-annul', H, 'if (opts.annul && top && same(top.after, before) && same(top.before, after)) {', 'if (false) {', 'an add and its clean-up are two steps'),
  M('h-annul-content', H, 'same(top.after, before) && same(top.before, after)) { undos.pop(); redos = [];', 'same(top.after, before)) { undos.pop(); redos = [];', 'a clean-up removes the previous step even when it does not return to its start'),
  M('h-annul-redo', H, 'undos.pop(); redos = []; touched = null; tell(); return; }', 'undos.pop(); touched = null; tell(); return; }', 'the redo list of the cancelled add survives'),
  M('h-meta-copy', H, 'meta: e.meta ? { ...e.meta } : {} });', 'meta: e.meta || {} });', 'the entries handed out are the stored ones (a caller can change a step)'),
  M('h-canundo', H, 'get canUndo() { return undos.length > 0 && !applying && depth === 0; },', 'get canUndo() { return undos.length > 0; },', 'canUndo is true while an action is open'),
  M('h-canredo', H, 'get canRedo() { return redos.length > 0 && !applying && depth === 0; },', 'get canRedo() { return redos.length > 0; },', 'canRedo is true while an action is open'),
  M('h-clear-dropped', H, 'touched = null; dropped = 0; if (had) tell(); },', 'touched = null; if (had) tell(); },', 'clear() keeps the count of dropped steps'),
  M('h-listener', H, 'try { f(); } catch { /* a listener must not break the history */ }', 'f();', 'a throwing listener breaks the history'),
  M('h-redolabels', H, 'redoLabels() { return redos.slice().reverse().map((e) => e.label); },', 'redoLabels() { return redos.slice().map((e) => e.label); },', 'the redo labels are in the wrong order'),
  M('h-record-after-throw', H, 'try { return fn(); } finally { depth--; record(label, before, capture(), opts || {}, t); }', 'try { return fn(); } finally { depth--; }', 'nothing is ever recorded'),
  // --- edit-state.js: snapshots and tracking
  M('e-restore-version', E, 'for (const [id, r] of snap[k]) m.set(id, r); } version++; };', 'for (const [id, r] of snap[k]) m.set(id, r); } };', 'undo / redo do not move the content version (a scene built before is not built again)'),
  M('e-restore-clear', E, 'const m = maps[k]; m.clear(); for (const [id, r] of snap[k]) m.set(id, r); }', 'const m = maps[k]; for (const [id, r] of snap[k]) m.set(id, r); }', 'restore merges into the content instead of replacing it'),
  M('e-slot-moves', E, "const SLOTS = ['moves', 'resizes', 'texts', 'styles', 'added', 'deleted', 'stacks', 'rotations'];", "const SLOTS = ['resizes', 'texts', 'styles', 'added', 'deleted', 'stacks', 'rotations'];", 'moves are not part of a snapshot'),
  M('e-slot-resizes', E, "const SLOTS = ['moves', 'resizes', 'texts', 'styles', 'added', 'deleted', 'stacks', 'rotations'];", "const SLOTS = ['moves', 'texts', 'styles', 'added', 'deleted', 'stacks', 'rotations'];", 'resizes are not part of a snapshot'),
  M('e-slot-texts', E, "const SLOTS = ['moves', 'resizes', 'texts', 'styles', 'added', 'deleted', 'stacks', 'rotations'];", "const SLOTS = ['moves', 'resizes', 'styles', 'added', 'deleted', 'stacks', 'rotations'];", 'text edits are not part of a snapshot'),
  M('e-slot-styles', E, "const SLOTS = ['moves', 'resizes', 'texts', 'styles', 'added', 'deleted', 'stacks', 'rotations'];", "const SLOTS = ['moves', 'resizes', 'texts', 'added', 'deleted', 'stacks', 'rotations'];", 'style edits are not part of a snapshot'),
  M('e-slot-added', E, "const SLOTS = ['moves', 'resizes', 'texts', 'styles', 'added', 'deleted', 'stacks', 'rotations'];", "const SLOTS = ['moves', 'resizes', 'texts', 'styles', 'deleted', 'stacks', 'rotations'];", 'added elements and copies are not part of a snapshot'),
  M('e-slot-deleted', E, "const SLOTS = ['moves', 'resizes', 'texts', 'styles', 'added', 'deleted', 'stacks', 'rotations'];", "const SLOTS = ['moves', 'resizes', 'texts', 'styles', 'added', 'stacks', 'rotations'];", 'deletions are not part of a snapshot'),
  M('e-slot-stacks', E, "const SLOTS = ['moves', 'resizes', 'texts', 'styles', 'added', 'deleted', 'stacks', 'rotations'];", "const SLOTS = ['moves', 'resizes', 'texts', 'styles', 'added', 'deleted', 'rotations'];", 'the stacking order is not part of a snapshot'),
  M('e-same-order', E, 'if (kx !== ky) return false; if (vx !== vy', 'if (vx !== vy', 'EQUIVALENT: every record carries its own id, so two snapshots that hold the same records in another ORDER already differ at the first position where the order differs; the key comparison is only the cheap way out'),
  M('e-same-json', E, 'if (vx !== vy && JSON.stringify(vx) !== JSON.stringify(vy)) return false;', 'if (vx !== vy) return false;', 'a record replaced by an equal one counts as a change'),
  M('e-same-size', E, 'const x = a[k]; const y = b[k]; if (x.size !== y.size) return false;', 'const x = a[k]; const y = b[k]; if (x.size > y.size) return false;', 'a snapshot with MORE records than the other counts as the same when its first records are equal'),
  M('e-seal-freeze', E, 'frozen.add(o); Object.freeze(o);', 'frozen.add(o);', 'kept records are not frozen'),
  M('e-seal-deep', E, 'for (const k of Object.keys(o)) seal(o[k]); return o; };', 'return o; };', 'kept records are frozen only on the surface'),
  M('e-text-inplace', E, 'added.set(id, { ...r, paras }); version++;', 'r.paras = paras; version++;', 'the text of an added box is changed inside the record an old step holds'),
  M('e-wrap-this', E, 'return history.run(typeof label === \'function\' ? label(...args) : label, () => raw.apply(this, args));', 'return history.run(typeof label === \'function\' ? label(...args) : label, () => raw(...args));', 'the tracked wrapper loses `this` (addTextBox, duplicateElement ... break)'),
  M('e-clear-history', E, 'stacks.clear(); rotations.clear(); history.clear(); },', 'stacks.clear(); rotations.clear(); },', 'closing the deck leaves its history behind'),
  M('e-untrack-commit', E, "commit: 'Move', commitResize:", "commitResize:", 'a move is not a step'),
  M('e-untrack-resize', E, "commitResize: 'Resize', commitRotation:", "commitRotation:", 'a resize is not a step'),
  M('e-untrack-text', E, "commitText: 'Edit text', commitStyle:", "commitStyle:", 'a text edit of an original element is not a step'),
  M('e-untrack-style', E, "commitStyle: (scene, id, patch) => styleLabel(patch),", "", 'a style change is not a step'),
  M('e-untrack-discard-text', E, "discardText: 'Reset text', ", "", 'discardText is not a step'),
  M('e-untrack-discard-style', E, "discardStyle: 'Reset style', ", "", 'discardStyle is not a step'),
  M('e-untrack-discard-resize', E, "discardResize: 'Reset size', ", "", 'discardResize is not a step'),
  M('e-untrack-discard', E, "discard: 'Reset element',", "", 'discard is not a step'),
  M('e-untrack-add', E, "addElement: (scene, kind) => (kind === 'textbox' ? 'Add text box' : 'Add shape'), ", "", 'addElement is not a step (addTextBox and addIcon are tracked on their own)'),
  M('e-untrack-addicon', E, "addIcon: 'Add icon',", "", 'addIcon is not a step'),
  M('e-untrack-dup-added', E, "duplicateAdded: 'Duplicate', ", "", 'duplicateAdded is not a step'),
  M('e-untrack-dup-native', E, "duplicateNative: 'Duplicate',", "", 'duplicateNative is not a step'),
  M('e-untrack-reorder-added', E, "reorderAdded: (id, to) => WORDS[to] || 'Change layer order', ", "", 'reorderAdded is not a step'),
  M('e-untrack-reorder', E, "reorderElement: (scene, id, to) => WORDS[to] || 'Change layer order', ", "", 'reorderElement is not a step'),
  M('e-untrack-place', E, "placeElement: 'Move layer',", "", 'a Layers drop is not a step'),
  M('e-untrack-settext', E, "setAddedText: 'Edit text', ", "", 'the text of an added box is not a step'),
  M('e-untrack-remove', E, "removeAdded: 'Delete', ", "", 'removing an added element is not a step'),
  M('e-untrack-delete', E, "deleteNative: 'Delete',\n  };", "\n  };", 'deleting an original element is not a step'),
  M('e-untrack-addtextbox', E, "addTextBox: 'Add text box', ", "", 'addTextBox is not a step on its own (the steps are the same, because it calls the tracked addElement; the check that all 20 methods are the tracked wrappers sees it)'),
  M('e-untrack-dup-element', E, "duplicateElement: 'Duplicate', ", "", 'duplicateElement is not a step on its own (the steps are the same, because it calls the tracked duplicateAdded / duplicateNative; the check that all 20 methods are the tracked wrappers sees it)'),
  M('e-label-word', E, "const WORDS = { front: 'Bring to front', back: 'Send to back', forward: 'Bring forward', backward: 'Send backward' };", "const WORDS = { front: 'Bring to front', back: 'Send to back', forward: 'Send backward', backward: 'Bring forward' };", 'the arrange steps are named the wrong way round'),
  M('e-style-label', E, "return !set ? 'Reset style' : names.length === 1 ? `Change ${names[0]}` : 'Change style';", "return !set ? 'Change style' : names.length === 1 ? `Change ${names[0]}` : 'Change style';", 'a reset of the style is called "Change style"'),
  // --- selection.js: the controller's runs
  M('s-hist-off', S, 'if (!edits || !edits.history) return fn();\n    const sid', 'return fn();\n    const sid', 'the controller opens no runs (align / distribute are several steps, no slide / selection is kept)', true),
  M('s-meta-sel', S, 'selBefore: sel, selAfter: sel }, ...(extra || {}) });', 'selBefore: null, selAfter: null }, ...(extra || {}) });', 'a step remembers no selection', true),
  M('s-meta-slide', S, 'meta: { slide: scene.index, selBefore: sel,', 'meta: { slide: 0, selBefore: sel,', 'a step always says slide 1', true),
  M('s-align-hist', S, 'const r = hist(ALIGN_LABEL[mode], id, () => applyOffsets([{ id, dx: o.dx + sh.dx, dy: o.dy + sh.dy }]));', 'const r = applyOffsets([{ id, dx: o.dx + sh.dx, dy: o.dy + sh.dy }]);', 'Align is not named (it is a plain "Move")', true),
  M('s-distribute-hist', S, "const r = hist(hz ? 'Distribute horizontally' : 'Distribute vertically', undefined, () => applyOffsets(", "const r = (() => applyOffsets(", 'Distribute is several steps (one per moved element)', true),
  M('s-move-hist', S, "!hist('Move', dr.id, () => edits.commit(scene, dr.id, o.dx, o.dy)).ok) keep = false;", "!edits.commit(scene, dr.id, o.dx, o.dy).ok) keep = false;", 'a drag is committed without the controller\'s run (no selection kept for Undo)', true),
  M('s-resize-hist', S, "!hist('Resize', dr.id, () => edits.commitResize(scene, dr.id, sizes.get(dr.id) || null)).ok) keep = false;", "!edits.commitResize(scene, dr.id, sizes.get(dr.id) || null).ok) keep = false;", 'a resize is committed without the controller\'s run (no selection kept for Undo)', true),
  M('s-text-hist', S, "const r = hist('Edit text', id, () => edits.commitText(scene, id, draft)); committed", "const r = edits.commitText(scene, id, draft); committed", 'the text edit of an original element keeps no selection for Undo', true),
  M('s-style-coalesce', S, "opts && opts.coalesce && /^Change (?!style$)/.test(name) ? { coalesce: `style:${id}:${name}` } : undefined);", "undefined);", 'a colour dragged in a picker is dozens of steps', true),
  M('s-style-key', S, "{ coalesce: `style:${id}:${name}` }", "{ coalesce: 'style' }", 'colour drags of different elements / boxes merge into one step', true),
  M('s-break-select', S, "edits?.history?.breakCoalesce(); // (Native N5: another element: a colour change does not merge across it)", "", 'a colour change merges across a selection change', true),
  M('s-break-clear', S, "if (selected == null) return;\n    edits?.history?.breakCoalesce();\n    endEdit('clear');", "if (selected == null) return;\n    endEdit('clear');", 'EQUIVALENT: after a deselect the next change needs a new selection, which goes through select(), and select() ends the merge too; the select-path test (a click on another element and back) covers the same break', true),
  M('s-reset-hist', S, "hist('Reset slide edits', null, () => { if (edits) {", "(() => { if (edits) {", 'reset() discards a move and a style in two steps instead of one (not reachable from the page; tested through the real controller in the in-page part)'),
  // --- style-bar.js
  M('sb-coalesce-fill', SB, "c.fill.addEventListener('input', () => apply({ fill: { hex: hex(c.fill) } }, false, { coalesce: true }));", "c.fill.addEventListener('input', () => apply({ fill: { hex: hex(c.fill) } }, false));", 'the fill colour box makes a step per input event', true),
  M('sb-coalesce-line', SB, "c.line.addEventListener('input', () => apply({ line: { hex: hex(c.line) } }, false, { coalesce: true }));", "c.line.addEventListener('input', () => apply({ line: { hex: hex(c.line) } }, false));", 'the outline colour box makes a step per input event', true),
  M('sb-coalesce-text', SB, "c.textColor.addEventListener('input', () => apply({ text: { color: hex(c.textColor) } }, false, { coalesce: true }));", "c.textColor.addEventListener('input', () => apply({ text: { color: hex(c.textColor) } }, false));", 'the text colour box makes a step per input event', true),
  M('sb-pass-opts', SB, 'try { r = await sel.style(id, patch, opts); }', 'try { r = await sel.style(id, patch); }', 'the bar does not hand the merge option to the controller', true),
  M('sb-dirty-set', SB, "box.addEventListener('input', () => box.setAttribute('data-dirty', 'true'));", "", 'uncommitted typing in the size box is not marked (Ctrl+Z there undoes the history)', true),
  M('sb-dirty-clear', SB, "box.addEventListener('change', () => box.removeAttribute('data-dirty'));", "", 'EQUIVALENT: a committed size / font goes through apply() -> update(true), whose `put` clears the mark itself (the change listener is a second, redundant clearing); the tests that commit with Enter then press Ctrl+Z pass either way', true),
  // --- rendered.js: the page
  M('r-key-swap', R, "if (z) return e.shiftKey ? 'redo' : 'undo';", "if (z) return e.shiftKey ? 'undo' : 'redo';", 'Ctrl+Z redoes and Ctrl+Shift+Z undoes', true),
  M('r-key-cmdy', R, "if (y && e.ctrlKey && !e.shiftKey) return 'redo';", "if (y && !e.shiftKey) return 'redo';", 'Cmd+Y is a redo (it is the browser\'s History on a Mac)', true),
  M('r-key-ctrly', R, "if (y && e.ctrlKey && !e.shiftKey) return 'redo';", "if (false) return 'redo';", 'Ctrl+Y does nothing', true),
  M('r-key-plain', R, 'if (e.ctrlKey === e.metaKey || e.altKey) return null;', 'if (e.altKey) return null;', 'a bare Z (no Ctrl / Cmd) undoes', true),
  M('r-key-alt', R, 'if (e.ctrlKey === e.metaKey || e.altKey) return null;', 'if (e.ctrlKey === e.metaKey) return null;', 'Ctrl+Alt+Z undoes', true),
  M('r-key-latin', R, "const z = latin ? k === 'z' : e.code === 'KeyZ'; const y = latin ? k === 'y' : e.code === 'KeyY';", "const z = k === 'z' || e.code === 'KeyZ'; const y = k === 'y' || e.code === 'KeyY';", 'on QWERTZ the key that types Y (at the Z place) undoes', true),
  M('r-key-fallback', R, "const z = latin ? k === 'z' : e.code === 'KeyZ';", "const z = latin ? k === 'z' : false;", 'a layout without Latin letters (Cyrillic, Arabic) has no Undo key', true),
  M('r-key-fallback-y', R, "const y = latin ? k === 'y' : e.code === 'KeyY';", "const y = latin ? k === 'y' : false;", 'a layout without Latin letters has no Ctrl+Y', true),
  M('r-capture', R, "document.addEventListener('keydown', onHistoryKey, true);", "document.addEventListener('keydown', onHistoryKey);", 'the keys are heard in the bubble phase (a panel that keeps its keys, like Layers, hides them)', true),
  M('r-native-fields', R, "if (!f || !TEXT_TYPES.test((f.getAttribute('type') || 'text').toLowerCase())) return false;", "return false;", 'Ctrl+Z in a text field undoes the history instead of the text', true),
  M('r-native-editable', R, "if (t.closest('textarea, [contenteditable]:not([contenteditable=\"false\"])')) return true;", "if (false) return true;", 'EQUIVALENT while text is edited: `sel.editing != null` returns first in onHistoryKey (two guards for the same case); the editing test keeps both honest'),
  M('r-sel-editing', R, '|| !sel || sel.editing != null || sel.dragging) return;', '|| !sel || sel.dragging) return;', 'EQUIVALENT: while text is edited the editable element itself is a native-undo target (the second guard)'),
  M('r-endedit', R, "    sel?.endEdit('api');\n    const r = dir === 'undo' ? hs.undo() : hs.redo();", "    const r = dir === 'undo' ? hs.undo() : hs.redo();", 'the Undo button during a text edit does not keep the draft first', true),
  M('r-slide', R, 'const slide = Number.isInteger(m.slide) && parsed.slides[m.slide] ? m.slide : index;', 'const slide = index;', 'Undo never shows the slide of the step', true),
  M('r-reselect', R, "if (to && to.id) { if (to.layer) layerPick = { slide, id: to.id }; else picked = { slide, id: to.id }; }", "", 'nothing is selected after Undo / Redo', true),
  M('r-reselect-layer', R, "if (to.layer) layerPick = { slide, id: to.id }; else picked = { slide, id: to.id };", "picked = { slide, id: to.id };", 'a group chosen on the Layers panel is not chosen again after Undo / Redo', true),
  M('r-no-auto-edit', R, 'autoEdit = null; picked = null; layerPick = null;\n    pendingNote', 'picked = null; layerPick = null;\n    pendingNote', 'EQUIVALENT in the tests: an undone add leaves no box to edit and autoEdit is cleared again by the draw; guarded by the static reading of stepHistory'),
  M('r-annul', R, "{ annul: true, meta: { slide: i, selBefore: { id: m.id }, selAfter: null } })) return;", "{ meta: { slide: i, selBefore: { id: m.id }, selAfter: null } })) return;", 'an empty text box that is left leaves an add and a remove step', true),
  M('r-dup-meta', R, "const st = step('Duplicate', () => edits.duplicateElement(scene, id)); const r = st.result;", "const st = { meta: {}, result: edits.duplicateElement(scene, id) }; const r = st.result;", 'Duplicate keeps no selection for Undo / Redo', true),
  M('r-dup-selafter', R, "st.meta.selAfter = container ? { id: r.id, layer: true } : { id: r.selectId || r.id };", "", 'Redo of a Duplicate selects nothing', true),
  M('r-delete-meta', R, "const r = step('Delete', () => edits.deleteNative(scene, id)).result;", "const r = edits.deleteNative(scene, id);", 'Delete of an original element keeps no selection for Undo', true),
  M('r-add-selafter', R, "st.meta.selAfter = { id: r.id };\n    picked = { slide: i, id: r.id }; autoEdit = kind === 'textbox'", "picked = { slide: i, id: r.id }; autoEdit = kind === 'textbox'", 'Redo of an add selects nothing', true),
  M('r-reorder-meta', R, "{ selAfter: unit ? { id, layer: true } : { id } }); const r = st.result;", "{}); const r = st.result;", 'Redo of an arrange step selects nothing', true),
  M('r-sync-undo', R, 'undoBtn.disabled = off || !hs.canUndo;', 'undoBtn.disabled = off;', 'the Undo button is on with an empty history', true),
  M('r-sync-redo', R, 'redoBtn.disabled = off || !hs.canRedo;', 'redoBtn.disabled = off;', 'the Redo button is on with nothing to redo', true),
  M('r-sync-title', R, "undoBtn.title = hs.canUndo ? `Undo: ${hs.undoLabel} (Ctrl+Z, or Cmd+Z on a Mac)` : 'Nothing to undo';", "undoBtn.title = 'Nothing to undo';", 'the Undo button does not say what it would undo', true),
  M('r-unsub', R, 'unsubHistory(); document.removeEventListener', 'document.removeEventListener', 'EQUIVALENT for behaviour: a disposed panel would hear one more notice and change only buttons that are no longer on the page; only the static guard on `unsubHistory()` in tests/undo-redo.mjs sees it (killed with the guards on, survives --nostatic)'),
];

if (process.argv.includes('--check')) { // only verify that every mutation applies exactly once
  let bad = 0; for (const m of MUTATIONS) { const n = readFileSync(path.join(ROOT, m.file), 'utf8').split(m.from).length - 1; if (n !== 1) { bad++; console.log(`BAD ${m.id}: the text occurs ${n} times`); } }
  const ids = MUTATIONS.map((m) => m.id); const dupe = ids.filter((x, n) => ids.indexOf(x) !== n); if (dupe.length) { bad++; console.log('DUPLICATE ids', dupe); }
  console.log(`${MUTATIONS.length} mutations, ${bad} that do not apply exactly once`); process.exit(bad ? 1 : 0);
}
let list = MUTATIONS.slice();
if (onlyArg) list = list.filter((m) => onlyArg.includes(m.id));
const done = new Map(); if (resume && outFile && existsSync(outFile)) for (const line of readFileSync(outFile, 'utf8').split('\n')) { if (line.trim()) { const r = JSON.parse(line); done.set(r.id, r); } }
const run = (cwd, script, env) => new Promise((resolve) => {
  const p = spawn(process.execPath, [script], { cwd, stdio: ['ignore', 'pipe', 'pipe'], env: { ...process.env, ...env } }); let out = '';
  let settled = false; const end = (code) => { if (settled) return; settled = true; clearTimeout(t); resolve({ code, out }); };
  const t = setTimeout(() => { p.kill('SIGKILL'); end(124); }, 290000);
  // the first failing check is enough to call a mutation killed: the run is stopped there (a survivor runs to the end)
  p.stdout.on('data', (d) => { out += d; if (/^FAIL/m.test(out)) { p.kill('SIGKILL'); end(1); } }); p.stderr.on('data', (d) => { out += d; });
  p.on('close', (code) => end(code));
});
const copy = () => {
  const dir = mkdtempSync(path.join(os.tmpdir(), 'sf-mut-'));
  cpSync(ROOT, dir, { recursive: true, filter: (s) => !/(^|\/)(node_modules|\.git)(\/|$)/.test(path.relative(ROOT, s)) });
  if (existsSync(path.join(ROOT, 'node_modules'))) symlinkSync(path.join(ROOT, 'node_modules'), path.join(dir, 'node_modules'));
  return dir;
};
const first = (o) => { const m = /^FAIL\s+(.*)$/m.exec(o); return m ? m[1].slice(0, 110) : 'crash / timeout'; };
const results = [];
for (const m of list) {
  if (done.has(m.id)) { results.push(done.get(m.id)); console.log(`${m.id.padEnd(24)} (resumed) ${done.get(m.id).status}`); continue; }
  const dir = copy();
  try {
    const f = path.join(dir, m.file); const src = readFileSync(f, 'utf8'); const n = src.split(m.from).length - 1;
    if (n !== 1) { const r = { id: m.id, why: m.why, status: `BAD MUTATION (the text occurs ${n} times)` }; results.push(r); console.log(`${m.id.padEnd(24)} ${r.status}`); continue; }
    writeFileSync(f, src.replace(m.from, () => m.to));
    const base = noStatic ? { SF_NOSTATIC: '1' } : {};
    let status;
    if (!m.ui) { const r = await run(dir, 'tests/undo-redo.mjs', { ...base, SF_FAST: '1' }); status = r.code !== 0 ? `killed by the fast run: ${first(r.out)}` : null; }
    if (m.ui || (status === null && !noEscalate)) { const r = await run(dir, 'tests/undo-redo.mjs', m.ui ? { ...base, SF_ONLYUI: '1' } : base); status = r.code !== 0 ? `killed by the full run: ${first(r.out)}` : (m.ui ? 'SURVIVED the full run' : 'SURVIVED the fast and the full run'); }
    else if (status === null) status = 'SURVIVED the fast run';
    const r = { id: m.id, why: m.why, status }; results.push(r); console.log(`${m.id.padEnd(24)} ${status}`);
    if (outFile) appendFileSync(outFile, JSON.stringify(r) + '\n');
  } finally { rmSync(dir, { recursive: true, force: true }); }
}
const killed = results.filter((r) => /^killed/.test(r.status)).length; const equiv = results.filter((r) => !/^killed/.test(r.status) && /EQUIVALENT/.test(r.why)).length;
console.log(`\n${killed} of ${results.length} mutations killed; ${equiv} survive as documented EQUIVALENT mutations (no observable change), ${results.length - killed - equiv} real survivors`);
for (const r of results) console.log(`${/^killed/.test(r.status) ? '  killed  ' : /EQUIVALENT/.test(r.why) ? '  equiv   ' : '  !!      '}${r.id.padEnd(24)} ${r.why} -> ${r.status}`);
process.exit(killed + equiv === results.length ? 0 : 1);
