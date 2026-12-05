// Mutation checks of Phase 3.2.7-F (Alignment & Snap) and Native N1 (the same for the original elements; ids n1-*, and the ones marked "Native N1"). Run: node tests/mutations-3.2.7F.mjs [--jobs N] [--only id,id]
// Each mutation changes ONE thing in a copy of the project (a production file: a wrong constant, a flipped condition, a removed call), runs tests/align.mjs on the copy (with SF_BAIL=1: it stops at the first failing check) and
// expects it to FAIL ("killed"). A mutation that survives is a test gap or an equivalent mutation (one that changes nothing observable; the reason is written in the list, marked EQUIVALENT).
// The real project is never touched; the copies are in the system temp directory and are removed afterwards.
import { cpSync, mkdtempSync, readFileSync, writeFileSync, rmSync, symlinkSync, existsSync } from 'node:fs';
import { spawn } from 'node:child_process';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const onlyArg = process.argv.indexOf('--only') > 0 ? process.argv[process.argv.indexOf('--only') + 1].split(',') : null;
// --nostatic: also switches OFF the static source-pattern guards of tests/align.mjs in the copy, so a mutation has to be killed by a BEHAVIOURAL test (drawn boxes, edit-state, real UI), not by a text check.
const noStatic = process.argv.includes('--nostatic');
const jobs = Number(process.argv[process.argv.indexOf('--jobs') + 1]) || 3;

const M = (id, file, from, to, why) => ({ id, file, from, to, why });
const A = 'js/model/align.js'; const S = 'js/render/selection.js'; const R = 'js/ui/rendered.js'; const P = 'js/ui/align.js'; const C = 'css/styles.css'; const RC = 'css/render.css';
const MUTATIONS = [
  // --- js/model/align.js: align
  M('a-left', A, "case 'left': return { dx: -box.l, dy: 0 };", "case 'left': return { dx: box.l, dy: 0 };", 'Align Left moves the wrong way'),
  M('a-hcenter', A, 'dx: slideW / 2 - box.cx, dy: 0', 'dx: slideW - box.cx, dy: 0', 'Center Horizontally aims at the right edge'),
  M('a-right', A, 'dx: slideW - box.r, dy: 0', 'dx: slideW - box.l, dy: 0', 'Align Right uses the left edge'),
  M('a-top', A, 'dx: 0, dy: -box.t', 'dx: 0, dy: box.t', 'Align Top moves the wrong way'),
  M('a-vcenter', A, 'dx: 0, dy: slideH / 2 - box.cy', 'dx: 0, dy: slideH / 2 - box.cx', 'Center Vertically uses the horizontal centre'),
  M('a-bottom', A, 'dy: slideH - box.b }; // \'bottom\'', 'dy: slideH - box.t }; // \'bottom\'', 'Align Bottom uses the top edge'),
  M('a-mode-guard', A, ' || !ALIGN_MODES.includes(mode)) return null;', ') return null;', 'an unknown mode aligns to the bottom'),
  M('a-slide-guard', A, '|| !(slideW > 0) || !(slideH > 0) ||', '||', 'a slide without size is not refused'),
  M('aabb-rotation', A, 'const bw = w * c + h * s; const bh = w * s + h * c;', 'const bw = w * c; const bh = h * c;', 'the enclosing box ignores the other side of a turned frame'),
  M('aabb-abs', A, 'Math.abs(Math.cos(t))', 'Math.cos(t)', 'the enclosing box of a frame turned past 90 degrees shrinks'),
  // --- distribute
  M('d-sort', A, 'lo(p.x.box) - lo(q.x.box) || mid(p.x.box) - mid(q.x.box) || p.k - q.k', 'p.k - q.k', 'the boxes are not put in order by position'),
  M('d-tie', A, 'lo(p.x.box) - lo(q.x.box) || mid(p.x.box) - mid(q.x.box) || p.k - q.k', 'lo(p.x.box) - lo(q.x.box) || q.k - p.k', 'equal left edges are put in reverse order'),
  M('d-gap', A, 'const gap = (end - start - sum) / (n - 1);', 'const gap = (end - start - sum) / n;', 'the free space is shared between n parts, not n - 1 gaps'),
  M('d-end', A, 'Math.max(...items.map((x) => hi(x.box)))', 'hi(order[order.length - 1].x.box)', 'the span ends at the last box by position, not at the furthest edge'),
  M('d-start', A, 'const start = lo(order[0].x.box);', 'const start = Math.min(...items.map((x) => lo(x.box)));', 'the span starts at the smallest edge (EQUIVALENT: the first box in order has it)'),
  M('d-noroom', A, "if (gap < -SNAP_EPS) return { ok: false, reason: 'no-room' };", '', 'boxes too wide for the span are spread anyway (overlapping)'),
  M('d-noroom-eps', A, 'if (gap < -SNAP_EPS)', 'if (gap < -50)', 'no-room is only reported for an overlap of 50 pt'),
  M('d-clamp', A, 'const g = gap < 0 ? 0 : gap;', 'const g = gap;', 'a gap of -1e-12 from float noise is used as it is (EQUIVALENT: it moves nothing visible)'),
  M('d-few', A, "if (items.length < 3) return { ok: false, reason: 'few' };", "if (items.length < 2) return { ok: false, reason: 'few' };", 'two boxes are "distributed" (and one divides by n - 1)'),
  M('d-changed', A, 'changed: d.some((v) => Math.abs(v) > SNAP_EPS)', 'changed: true', 'an even spacing reports a change'),
  M('d-sign', A, 'd[k] = pos - lo(x.box);', 'd[k] = lo(x.box) - pos;', 'every box moves the wrong way'),
  M('d-axis', A, "const hz = axis === 'horizontal';", "const hz = axis === 'vertical';", 'horizontal and vertical are swapped'),
  M('d-axis-guard', A, "if (!DISTRIBUTE_AXES.includes(axis)) return { ok: false, reason: 'bad-axis' };", '', 'an unknown axis is treated as vertical'),
  M('d-items-guard', A, "if (!Array.isArray(items) || !items.every((x) => x && okBox(x.box))) return { ok: false, reason: 'bad-items' };", '', 'a bad box list is not refused'),
  // --- snap
  M('s-incl', A, 'Math.abs(d) <= thr &&', 'Math.abs(d) < thr &&', 'a line exactly at the threshold is out of reach'),
  M('s-nearest', A, '|| Math.abs(d) < Math.abs(best)', '|| Math.abs(d) > Math.abs(best)', 'the FARTHEST line in reach wins'),
  M('s-centre-feature', A, 'const xs = (b) => [b.l, b.cx, b.r];', 'const xs = (b) => [b.l, b.r];', 'the box\'s own centre line does not snap (x)'),
  M('s-centre-feature-y', A, 'const ys = (b) => [b.t, b.cy, b.b];', 'const ys = (b) => [b.t, b.b];', 'the box\'s own middle line does not snap (y)'),
  M('s-slide-centre', A, 'const slideX = (s) => [0, s.w / 2, s.w];', 'const slideX = (s) => [0, s.w];', 'the slide\'s horizontal centre is not a snap line'),
  M('s-slide-centre-y', A, 'const slideY = (s) => [0, s.h / 2, s.h];', 'const slideY = (s) => [0, s.h / 2];', 'the slide\'s bottom edge is not a snap line'),
  M('s-targets-x', A, '[...slideX(slide), ...list.flatMap((t) => xs(t.box))]', '[...slideX(slide)]', 'other elements are not snap targets (x)'),
  M('s-targets-y', A, '[...slideY(slide), ...list.flatMap((t) => ys(t.box))]', '[...slideY(slide)]', 'other elements are not snap targets (y)'),
  M('s-thr-guard', A, ' || !(threshold > 0)) return { dx: 0, dy: 0 };', ') return { dx: 0, dy: 0 };', 'a threshold of 0 or less snaps (EQUIVALENT: with no positive reach no line is within it, and a line exactly on the box shifts it by 0)'),
  M('s-axes', A, 'return { dx: dx === null ? 0 : dx, dy: dy === null ? 0 : dy };', 'return { dx: dy === null ? 0 : dy, dy: dx === null ? 0 : dx };', 'the x and y snaps are swapped'),
  M('s-filter', A, 'const list = (Array.isArray(targets) ? targets : []).filter((t) => t && okBox(t.box));', 'const list = Array.isArray(targets) ? targets : [];', 'a bad target throws'),
  // --- guides
  M('g-eps', A, 'const hit = (features, v) => features.some((f) => Math.abs(f - v) <= SNAP_EPS);', 'const hit = (features, v) => features.some((f) => Math.abs(f - v) <= 1);', 'a guide is drawn for lines 1 pt apart'),
  M('g-eps-const', A, 'export const SNAP_EPS = 0.01;', 'export const SNAP_EPS = 0.00000001;', 'float noise defeats the guides'),
  M('g-merge', A, 'if (g) { g.from = Math.min(g.from, from); g.to = Math.max(g.to, to); }', 'if (g) { /* keep the first span */ }', 'guides on the same line do not merge their extents'),
  M('g-merge-tol', A, 'Math.abs(q.at - at) <= SNAP_EPS);\n    if (g)', 'Math.abs(q.at - at) < 0);\n    if (g)', 'guides on the same line are listed twice'),
  M('g-slide-span', A, "add('x', v, 0, slide.h);", "add('x', v, 0, slide.w);", 'a vertical slide guide runs the slide\'s width'),
  M('g-slide-y', A, "add('y', v, 0, slide.w);", "add('y', v, 0, slide.h);", 'a horizontal slide guide runs the slide\'s height'),
  M('g-target-span', A, 'add(\'x\', v, Math.min(box.t, t.box.t), Math.max(box.b, t.box.b));', 'add(\'x\', v, t.box.t, t.box.b);', 'a guide between two elements runs only along the other one'),
  M('g-sort', A, 'p.at - q.at', 'q.at - p.at', 'guides are listed in reverse order of position'),
  // --- the controller: snapping a drag
  M('sel-px-mouse', S, '{ mouse: 6, pen: 8, touch: 10 }', '{ mouse: 12, pen: 8, touch: 10 }', 'the mouse reach is 12 px'),
  M('sel-px-pen', S, '{ mouse: 6, pen: 8, touch: 10 }', '{ mouse: 6, pen: 6, touch: 10 }', 'the pen reach is 6 px'),
  M('sel-px-touch', S, '{ mouse: 6, pen: 8, touch: 10 }', '{ mouse: 6, pen: 8, touch: 4 }', 'the finger reach is 4 px'),
  M('sel-zoom', S, 'const u = r.width / (scene.width / E); if (!(u > 0)) return raw;', 'const u = 1; if (!(u > 0)) return raw;', 'the reach is in points, not screen pixels'),
  M('sel-alt', S, 'const free = final && drag.free !== undefined ? drag.free : !!e.altKey;', 'const free = false;', 'Alt does not switch snapping off'),
  M('sel-alt-release', S, 'const free = final && drag.free !== undefined ? drag.free : !!e.altKey;', 'const free = !!e.altKey;', 'the release uses the Alt state of the release event (the element jumps)'),
  M('sel-switch', S, 'if (free || !snapOn || !edits', 'if (free || !edits', 'the snap switch is ignored while dragging'),
  M('sel-file-snap', S, 'if (free || !snapOn || !edits) return raw;', 'if (free || !snapOn || !edits || !edits.isAdded || !edits.isAdded(drag.id)) return raw;', 'Native N1 reverted: elements of the file do not snap (only elements made in the preview)'),
  M('sel-self-target', S, 'snapIds().filter((id) => id !== drag.id)', 'snapIds()', 'an element snaps to its own lines (and so never moves off them)'),
  M('sel-sign', S, '{ dx: raw.dx + s.dx, dy: raw.dy + s.dy }, drag.from) : raw;', '{ dx: raw.dx - s.dx, dy: raw.dy - s.dy }, drag.from) : raw;', 'the snap is applied the wrong way'),
  M('sel-nosnap', S, 'const out = s.dx || s.dy ? clampOffset(', 'const out = false ? clampOffset(', 'the snap is computed but never applied'),
  M('sel-guides-raw', S, 'drawGuides(guidesFor(boxAt(drag.id, out), targets, slideBox()));', 'drawGuides(guidesFor(boxAt(drag.id, raw), targets, slideBox()));', 'the guides are those of the unsnapped position'),
  M('sel-guides-reset', S, 'function snapped(raw, free, type) {\n    guidesOff();', 'function snapped(raw, free, type) {', 'old guides stay when snapping is switched off mid-drag'),
  M('sel-guides-finish', S, "setCursor(''); guidesOff();\n    try { root.releasePointerCapture", "setCursor('');\n    try { root.releasePointerCapture", 'the guides stay after a drag ends'),
  M('sel-guides-dispose', S, 'finishDrag(false); guidesOff(); setCursor(\'\');', 'finishDrag(false); setCursor(\'\');', 'dispose leaves the guides (EQUIVALENT while finishDrag removes them too)'),
  M('sel-alt-listener', S, "document.removeEventListener('keydown', onAlt, true); document.removeEventListener('keyup', onAlt, true);", '', 'the Alt listeners stay after the drag (EQUIVALENT in effect: they act only during a drag; a static guard still notices)'),
  M('sel-alt-prevent', S, 'e.preventDefault(); follow({ clientX: drag.last.x', 'follow({ clientX: drag.last.x', 'Alt during a drag also wakes the browser menu'),
  M('sel-alt-live', S, "document.addEventListener('keydown', onAlt, true); document.addEventListener('keyup', onAlt, true);", '', 'Alt pressed mid-drag changes nothing until the pointer moves'),
  M('sel-alt-keyup', S, "document.addEventListener('keydown', onAlt, true); document.addEventListener('keyup', onAlt, true);", "document.addEventListener('keydown', onAlt, true);", 'letting go of Alt mid-drag does not snap again'),
  M('sel-snap-opt', S, 'let snapOn = snap !== false;', 'let snapOn = true;', 'the snap option is ignored'),
  M('sel-setsnap', S, 'setSnap(on) { snapOn = !!on; if (!snapOn) guidesOff(); },', 'setSnap(on) { },', 'setSnap does nothing'),
  M('sel-setsnap-guides', S, 'setSnap(on) { snapOn = !!on; if (!snapOn) guidesOff(); },', 'setSnap(on) { snapOn = !!on; },', 'switching snap off leaves guides (EQUIVALENT: a switch cannot happen mid-drag)'),
  M('sel-guide-axis', S, "if (g.axis === 'x') { n.style.setProperty('left'", "if (g.axis === 'y') { n.style.setProperty('left'", 'vertical and horizontal guides are drawn swapped'),
  M('sel-guide-len', S, "n.style.setProperty('height', L(g.to - g.from));", "n.style.setProperty('height', L(g.to));", 'a vertical guide has the wrong length'),
  M('sel-guide-hidden', S, "guideEl.setAttribute('aria-hidden', 'true');", '', 'the guides are announced by assistive technology'),
  // --- the controller: boxes, align, distribute
  M('box-size', S, 'r ? r.w : W.w / E, r ? r.h : W.h / E, W.rot || 0);', 'W.w / E, W.h / E, W.rot || 0);', 'a resized element is measured at its file size'),
  M('box-shift', S, 'W.cx / E + (r ? r.tx : 0) + off.dx', 'W.cx / E + off.dx', 'a resized element is measured without its resize shift'),
  M('box-offset', S, 'W.cy / E + (r ? r.ty : 0) + off.dy', 'W.cy / E + (r ? r.ty : 0)', 'an element is measured without its move'),
  M('box-rot', S, 'W.w / E, r ? r.h : W.h / E, W.rot || 0);', 'W.w / E, r ? r.h : W.h / E, 0);', 'rotation is ignored: an original rotated element is aligned by its unturned frame'),
  M('al-added', S, "if (selected == null) return { ok: false, reason: 'nothing-selected' };", "if (selected == null) return { ok: false, reason: 'nothing-selected' };\n    if (!edits.isAdded(selected)) return { ok: false, reason: 'not-added' };", 'Native N1 reverted: an element of the file cannot be aligned'),
  M('al-busy', S, "if (drag) return { ok: false, reason: 'busy' };\n    const id = selected;", 'const id = selected;', 'align works during a drag'),
  M('al-nothing', S, "if (selected == null) return { ok: false, reason: 'nothing-selected' };", '', 'align with nothing selected throws'),
  M('al-mode', S, "if (!ALIGN_MODES.includes(mode)) return { ok: false, reason: 'bad-mode' };", '', 'an unknown mode is not refused by the controller'),
  M('al-offset', S, 'dx: o.dx + sh.dx, dy: o.dy + sh.dy }]);', 'dx: sh.dx, dy: sh.dy }]);', 'the shift is applied to a fresh offset, losing the earlier move'),
  M('al-unchanged', S, 'if (Math.abs(sh.dx) <= SNAP_EPS && Math.abs(sh.dy) <= SNAP_EPS) return', 'if (false) return', 'an already aligned element is committed again'),
  M('al-end-edit', S, "const id = selected; const made = edits.isAdded(id); endEdit('align');", 'const id = selected; const made = edits.isAdded(id);', 'a text box being edited is not taken out of edit mode (EQUIVALENT while the edit survives a move)'),
  M('dist-busy', S, "if (drag) return { ok: false, reason: 'busy' };\n    if (axis !== 'horizontal'", "if (axis !== 'horizontal'", 'distribute works during a drag'),
  M('dist-axis', S, "if (axis !== 'horizontal' && axis !== 'vertical') return { ok: false, reason: 'bad-axis' };", '', 'an unknown axis is not refused by the controller (EQUIVALENT: the model refuses it with the same result)'),
  M('dist-few', S, "if (madeHere().length < 3) return { ok: false, reason: 'few' };", "if (madeHere().length < 2) return { ok: false, reason: 'few' };", 'two elements pass the controller\'s check (EQUIVALENT: the model refuses them as well)'),
  M('dist-hz', S, 'dx: o.dx + (hz ? x.d : 0), dy: o.dy + (hz ? 0 : x.d)', 'dx: o.dx + (hz ? 0 : x.d), dy: o.dy + (hz ? x.d : 0)', 'the distribute shifts go along the other axis'),
  M('dist-unchanged', S, 'if (!res.changed) return { ok: true, changed: false', 'if (false) return { ok: true, changed: false', 'an even spacing is committed again'),
  M('ap-commit', S, 'const r = edits.commit(scene, x.id, x.dx, x.dy);', 'const r = { ok: true };', 'an align never reaches the edit-state'),
  M('ap-draw', S, 'done.push({ id: x.id, was }); setOffset(x.id, { dx: x.dx, dy: x.dy });', 'done.push({ id: x.id, was });', 'an align is committed but not drawn'),
  M('ap-rollback', S, 'for (const d of done.reverse()) { edits.commit(scene, d.id, d.was.dx, d.was.dy); setOffset(d.id, d.was); }', '', 'a refused move leaves the earlier ones in place'),
  M('ap-rollback-draw', S, 'edits.commit(scene, d.id, d.was.dx, d.was.dy); setOffset(d.id, d.was); }', 'edits.commit(scene, d.id, d.was.dx, d.was.dy); }', 'a rolled-back move stays drawn'),
  M('ap-rollback-state', S, 'edits.commit(scene, d.id, d.was.dx, d.was.dy); setOffset(d.id, d.was); }', 'setOffset(d.id, d.was); }', 'a rolled-back move stays in the edit-state'),
  M('ap-refused', S, "if (!r.ok) { for (const d of done.reverse())", "if (false) { for (const d of done.reverse())", 'a refusal by the edit-state is not noticed'),
  // --- Native N1: original elements
  M('n1-targets-made', S, 'const snapIds = () => [...handle.nodes.keys()].filter((id) => selectable(scene, handle, id));', 'const snapIds = () => [...handle.nodes.keys()].filter((id) => selectable(scene, handle, id) && edits && edits.isAdded && edits.isAdded(id));', 'only elements made in the preview are snap targets'),
  M('n1-targets-native', S, 'const snapIds = () => [...handle.nodes.keys()].filter((id) => selectable(scene, handle, id));', 'const snapIds = () => [...handle.nodes.keys()].filter((id) => selectable(scene, handle, id) && !(edits && edits.isAdded && edits.isAdded(id)));', 'only original elements are snap targets'),
  M('n1-targets-inert', S, 'const snapIds = () => [...handle.nodes.keys()].filter((id) => selectable(scene, handle, id));', 'const snapIds = () => [...handle.nodes.keys()];', 'master / layout shapes, groups and hidden elements are snap targets too'),
  M('n1-subject-native-only', S, 'if (free || !snapOn || !edits) return raw;', 'if (free || !snapOn || !edits || (edits.isAdded && edits.isAdded(drag.id))) return raw;', 'elements made in the preview do not snap (only original ones)'),
  M('n1-gone-native', S, '(made && !edits.isAdded(id))', '!edits.isAdded(id)', 'aligning an original element reports it as gone and does nothing'),
  M('n1-gone-scene', S, '!scene.byId.has(id) || (made', '(made', 'a selected element missing from the scene is not noticed (EQUIVALENT: the selection always holds an element of the scene)'),
  M('n1-count', S, 'get selectableCount() { return snapIds().length; },', 'get selectableCount() { return 0; },', 'the controller reports no original element to align'),
  M('n1-count-all', S, 'get selectableCount() { return snapIds().length; },', 'get selectableCount() { return handle.nodes.size; },', 'the count includes master / layout shapes and hidden elements'),
  M('n1-distribute-all', S, "const madeHere = () => (edits && edits.layerOrder && edits.isAdded ? edits.layerOrder(scene.part).filter((id) => s", "const madeHere = () => (edits && edits.layerOrder && edits.isAdded ? [...handle.nodes.keys()].filter((id) => selectable(scene, handle, id)).filter((id) => s", 'Distribute also moves the original elements (not part of N1)'),
  M('p-hidden-total', P, 'el.hidden = count === 0 && total === 0;', 'el.hidden = count === 0;', 'Native N1 reverted: the panel is hidden on a slide with only original elements'),
  M('p-total-parse', P, 'total = state && Number.isInteger(state.total) && state.total > 0 ? state.total : 0;', 'total = 0;', 'the panel ignores the number of original elements'),
  // --- the page
  M('r-handoff', R, 'edits, snap: snapOn,', 'edits,', 'a redraw forgets the Snap switch'),
  M('r-sync-snap', R, 'total: sel ? sel.selectableCount : 0, snap: snapOn });', 'total: sel ? sel.selectableCount : 0, snap: true });', 'the Snap button does not show the switch'),
  M('r-canalign', R, 'canAlign: !!selected,', 'canAlign: !!(selected && edits.isAdded(selected)),', 'Native N1 reverted: the align buttons are off for an element of the file'),
  M('r-count', R, 'count: edits.layerOrder(parsed.slides[i].part).length, total:', 'count: edits.layerOrder(parsed.slides[i].part).length + 1, total:', 'the panel counts one element too many'),
  M('r-note', R, '`${w[0]} ${q} ${w[1]} (preview only: not saved).`', '`${w[0]} ${q} ${w[1]}.`', 'the status line loses "preview only: not saved"'),
  M('r-already', R, '`${name ? q : \'The element\'} is already ${w[2]}.`', '`${w[0]} ${q} ${w[1]} (preview only: not saved).`', 'an element already in place is reported as moved'),
  M('r-nomsg', R, "r.reason === 'no-room' ?", "r.reason === 'no-room-x' ?", 'the no-room refusal is reported with the generic message'),
  M('r-total', R, 'total: sel ? sel.selectableCount : 0,', 'total: 0,', 'Native N1: the page does not tell the panel about the original elements (the panel stays hidden on a slide with only those)'),
  M('r-setenabled', R, 'layers.setEnabled(!off); align.setEnabled(!off);', 'layers.setEnabled(!off);', 'the panel stays on while a slide is being drawn'),
  M('r-clear', R, 'layers.clear(); align.clear(); layersFor = -1; layerPick = null; }', 'layers.clear(); layersFor = -1; layerPick = null; }', 'the panel keeps the old slide\'s state while another is drawn'),
  M('r-snap-toggle', R, 'snapOn = !!on; sel?.setSnap(snapOn);', 'snapOn = !!on;', 'the Snap button does not reach the running controller'),
  // --- the panel
  M('p-align-off', P, 'for (const b of aBtns) b.disabled = !(enabled && canAlign);', 'for (const b of aBtns) b.disabled = !enabled;', 'the align buttons are on with no (or a file) element selected'),
  M('p-dist-three', P, 'for (const b of dBtns) b.disabled = !(enabled && count >= 3);', 'for (const b of dBtns) b.disabled = !(enabled && count >= 2);', 'distribute is on with two elements'),
  M('p-hidden', P, 'el.hidden = count === 0 && total === 0;', 'el.hidden = false;', 'the panel shows on a slide with nothing to align'),
  M('p-snap-click', P, 'onclick: () => { if (!disposed) onSnap(!snap); }', 'onclick: () => { if (!disposed) onSnap(snap); }', 'the Snap button does not toggle'),
  M('p-pressed', P, "snapBtn.setAttribute('aria-pressed', String(snap));", '', 'the Snap button does not announce its state'),
  M('p-stop-keys', P, "if (e.key !== 'Escape' && e.key !== 'Tab') e.stopPropagation();", '', 'keys typed in the panel reach the dialog'),
  M('p-mode-map', P, "['hcenter', 'Center Horizontally', 'align-hcenter'", "['vcenter', 'Center Horizontally', 'align-hcenter'", 'Center Horizontally asks for a vertical centre'),
  M('p-label', P, "['right', 'Align Right', 'align-right'", "['right', 'Right', 'align-right'", 'a button loses its name'),
  M('p-disabled-click', P, 'onclick: () => { if (enabled && canAlign && !disposed) onAlign(mode); }', 'onclick: () => { onAlign(mode); }', 'a click on an off align button is forwarded (EQUIVALENT: a disabled button gets no click)'),
  M('p-count-text', P, "count === 0 ? '' : `${count} added`", "count === 0 ? '' : `${count + 1} added`", 'the label counts one element too many'),
  // --- the stylesheets
  M('c-hidden', C, '.sf-align[hidden] { display: none; }', '', 'a hidden panel is still shown'),
  M('c-touch', C, '@media (pointer: coarse) { .sf-align .btn { min-height: 40px; } }', '@media (pointer: coarse) { .sf-align .btn { min-height: 20px; } }', 'touch buttons are small'),
  M('c-guide-inert', RC, '.sf-guide { position: absolute; pointer-events: none;', '.sf-guide { position: absolute; pointer-events: auto;', 'a guide line catches the pointer'),
  M('c-guides-inert', RC, '.sf-guides { position: absolute; inset: 0; pointer-events: none;', '.sf-guides { position: absolute; inset: 0; pointer-events: auto;', 'the guides layer catches the pointer'),
];

const run = (cwd, script) => new Promise((resolve) => {
  const p = spawn(process.execPath, [script], { cwd, stdio: ['ignore', 'pipe', 'pipe'], env: { ...process.env, SF_BAIL: '1' } }); let out = '';
  const t = setTimeout(() => { p.kill('SIGKILL'); resolve({ code: 124, out }); }, 600000);
  p.stdout.on('data', (d) => { out += d; }); p.stderr.on('data', (d) => { out += d; });
  p.on('close', (code) => { clearTimeout(t); resolve({ code, out }); });
});
const copy = () => {
  const dir = mkdtempSync(path.join(os.tmpdir(), 'sf-mut-'));
  cpSync(ROOT, dir, { recursive: true, filter: (s) => !/(^|\/)(node_modules|\.git)(\/|$)/.test(path.relative(ROOT, s)) });
  if (existsSync(path.join(ROOT, 'node_modules'))) symlinkSync(path.join(ROOT, 'node_modules'), path.join(dir, 'node_modules'));
  return dir;
};

if (onlyArg) { for (let i = MUTATIONS.length - 1; i >= 0; i--) if (!onlyArg.includes(MUTATIONS[i].id)) MUTATIONS.splice(i, 1); }
const results = []; let next = 0;
async function worker() {
  while (next < MUTATIONS.length) {
    const m = MUTATIONS[next++]; const dir = copy();
    try {
      const f = path.join(dir, m.file); const src = readFileSync(f, 'utf8'); const n = src.split(m.from).length - 1;
      if (n !== 1) { results.push({ ...m, status: `BAD MUTATION (the text occurs ${n} times)` }); console.log(`${m.id.padEnd(20)} BAD MUTATION (${n} times)`); continue; }
      writeFileSync(f, src.replace(m.from, () => m.to));
      if (noStatic) { const t = path.join(dir, 'tests/align.mjs'); const a = readFileSync(t, 'utf8'); const i = a.indexOf("section('static guards"); const j = a.indexOf("section('the real controller in the page"); writeFileSync(t, a.slice(0, i) + a.slice(i, j).replace(/\n  ok\(/g, '\n  void(') + a.slice(j)); }
      const r = await run(dir, 'tests/align.mjs'); const first = (r.out.match(/^FAIL\s+(.*)$/m) || [])[1];
      const status = r.code !== 0 ? `killed by align (${first ? first.slice(0, 90) : 'crash / timeout'})` : 'SURVIVED';
      results.push({ ...m, status }); console.log(`${m.id.padEnd(20)} ${status}`);
    } finally { rmSync(dir, { recursive: true, force: true }); }
  }
}
await Promise.all(Array.from({ length: jobs }, worker));
results.sort((a, b) => MUTATIONS.findIndex((m) => m.id === a.id) - MUTATIONS.findIndex((m) => m.id === b.id));
const killed = results.filter((r) => /^killed/.test(r.status)).length; const equiv = results.filter((r) => !/^killed/.test(r.status) && /EQUIVALENT/.test(r.why)).length;
console.log(`\n${killed} of ${results.length} mutations killed; ${equiv} survive as documented EQUIVALENT mutations (no observable change), ${results.length - killed - equiv} real survivors`);
for (const r of results) console.log(`${/^killed/.test(r.status) ? '  killed  ' : /EQUIVALENT/.test(r.why) ? '  equiv   ' : '  !!      '}${r.id.padEnd(20)} ${r.why} -> ${r.status}`);
process.exit(killed + equiv === results.length ? 0 : 1);
