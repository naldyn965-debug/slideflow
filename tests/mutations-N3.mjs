// Mutation checks of Native N3 (layers & ordering of original PPTX elements). Run: node tests/mutations-N3.mjs [--check] [--selection] [--nostatic] [--jobs N] [--only id,id]
// Each mutation changes ONE thing in a copy of the project (a production file: a wrong constant, a flipped condition, a removed call), runs tests/native-layers.mjs on the copy and expects it to FAIL ("killed").
// A mutation that survives is a test gap (or an equivalent mutation: one that changes nothing observable; the reason is written in the list). With --selection the survivors are also run against tests/selection.mjs and tests/layers.mjs.
// The real project is never touched; the copies are in the system temp directory and are removed afterwards.
import { cpSync, mkdtempSync, readFileSync, writeFileSync, rmSync, symlinkSync, existsSync } from 'node:fs';
import { spawn } from 'node:child_process';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const withSel = process.argv.includes('--selection');
const noStatic = process.argv.includes('--nostatic'); // switch the static source guards of tests/native-layers.mjs off in the copy: a mutation must then be killed by a behavioural check
const onlyArg = process.argv.indexOf('--only') > 0 ? process.argv[process.argv.indexOf('--only') + 1].split(',') : null; // --only id,id: run just these mutations
const jobs = Number(process.argv[process.argv.indexOf('--jobs') + 1]) || 3;

const M = (id, file, from, to, why) => ({ id, file, from, to, why });
const NL = 'js/model/native-layers.js'; const E = 'js/model/edit-state.js'; const RN = 'js/render/render.js'; const SL = 'js/render/selection.js'; const R = 'js/ui/rendered.js'; const LY = 'js/ui/layers.js';
const MUTATIONS = [
  // --- native-layers.js: what a step covers and what is refused
  M('nl-not-slide', NL, "if (e.origin !== 'slide') return { ok: false, reason: 'not-slide' };", 'if (false) return { ok: false, reason: "not-slide" };', 'a master / layout shape can be reordered'),
  M('nl-deleted-flag', NL, "if (e.deleted || gone.has(id)) return", 'if (gone.has(id)) return', 'a scene element flagged deleted is not refused'),
  M('nl-deleted-set', NL, "if (e.deleted || gone.has(id)) return", 'if (e.deleted) return', 'an id in the edit-state\'s deleted set is not refused'),
  M('nl-alt-ancestor', NL, "if (p.kind === 'alt') return { ok: false, reason: 'unsupported' };", 'if (false) return { ok: false, reason: "unsupported" };', 'what is inside alternate content can be reordered'),
  M('nl-alt-depth', NL, "    pid = p.parentId;\n  }", "    pid = null;\n  }", 'only the direct parent is checked for alternate content (a group inside a wrapper is reordered)'),
  M('nl-cycle-guard', NL, "if (!p || seenUp.has(pid) || seenUp.size > MAX_DEPTH) return { ok: false, reason: 'unsafe-structure' };", 'if (!p) return { ok: false, reason: "unsafe-structure" };', 'a cycle of parents loops forever (the run hangs or crashes)'),
  M('nl-missing-parent', NL, "if (!p || seenUp.has(pid) || seenUp.size > MAX_DEPTH) return { ok: false, reason: 'unsafe-structure' };", 'if (seenUp.has(pid) || seenUp.size > MAX_DEPTH) return { ok: false, reason: "unsafe-structure" };', 'a parent that is not in the scene crashes instead of being refused'),
  M('nl-notdrawn-leaf', NL, "if (!e.rendered) return { ok: false, reason: 'not-drawn' };", 'if (false) return { ok: false, reason: "not-drawn" };', 'the undrawn branch of alternate content can be reordered'),
  M('nl-unplaced', NL, "if (!e.world) return { ok: false, reason: 'unplaced' };", 'if (false) return { ok: false, reason: "unplaced" };', 'an element with no position can be reordered'),
  M('nl-hidden', NL, "if (e.hidden) return { ok: false, reason: 'hidden' };", 'if (false) return { ok: false, reason: "hidden" };', 'a hidden element can be reordered'),
  M('nl-notdrawn-group', NL, "} else if (!participates(scene, id, gone)) return { ok: false, reason: 'not-drawn' };", '}', 'a group with nothing drawn in it can be reordered'),
  M('nl-bad-position', NL, "if (!MOVES.includes(to)) return { ok: false, reason: 'bad-position' };", 'if (false) return { ok: false, reason: "bad-position" };', 'any word is accepted (and does nothing)'),
  M('nl-unsafe-base', NL, "if (!base || !base.includes(id)) return { ok: false, reason: 'unsafe-structure' };", 'if (false) return { ok: false, reason: "unsafe-structure" };', 'an inconsistent tree is not refused'),
  M('nl-stale', NL, "if (inScene.length !== inState.length || !inScene.every((k, i) => k === inState[i])) return { ok: false, reason: 'stale-scene' };", 'if (false) return { ok: false, reason: "stale-scene" };', 'a scene older than the added elements is accepted'),
  M('nl-stale-size', NL, "if (inScene.length !== inState.length || !inScene.every((k, i) => k === inState[i]))", 'if (!inScene.every((k, i) => k === inState[i]))', 'an added element the scene does not know is not noticed'),
  M('nl-stale-ids', NL, "if (inScene.length !== inState.length || !inScene.every((k, i) => k === inState[i]))", 'if (inScene.length !== inState.length)', 'another added element with the same count is not noticed'),
  M('nl-stale-order', NL, "!inScene.every((k, i) => k === inState[i])", "!inScene.every((k) => inState.includes(k))", 'a scene built before the added elements changed places is accepted (the step is then planned from the old order)'),
  M('nl-root-level', NL, "if (pid == null) return ids;", "if (pid == null) return ids.slice().reverse();", 'the slide\'s own level is listed backwards'),
  M('nl-sib-count', NL, "if (new Set(list).size !== list.length || list.length !== ids.length) return null;", 'if (new Set(list).size !== list.length) return null;', 'a child list that lacks a child is accepted'),
  M('nl-sib-dup', NL, "if (new Set(list).size !== list.length || list.length !== ids.length) return null;", 'if (list.length !== ids.length) return null;', 'a child list that names a child twice is accepted'),
  M('nl-sib-unique', NL, "if (new Set(ids).size !== ids.length) return null;", '', 'two elements with one id at one level are accepted'),
  M('nl-sib-parent', NL, "if (!c || c.parentId !== pid || !have.has(k)) return null;", 'if (!c || !have.has(k)) return null;', 'a child that names another parent is accepted - EQUIVALENT: the count check above already refuses every list that differs from the elements whose parent it is (the sets are equal when the counts are)'),
  M('nl-sib-have', NL, "if (!c || c.parentId !== pid || !have.has(k)) return null;", 'if (!c || c.parentId !== pid) return null;', 'a listed child that is not among the elements of that parent is accepted - EQUIVALENT: c.parentId === pid already means it is'),
  M('nl-forward-takes', NL, "if (to === 'forward') { for (let j = from + 1; j < n; j++) if (takes[j]) {", "if (to === 'forward') { for (let j = from + 1; j < n; j++) if (true) {", 'forward passes a hidden / deleted / undrawn sibling as its step'),
  M('nl-backward-takes', NL, "else if (to === 'backward') { for (let j = from - 1; j >= 0; j--) if (takes[j]) {", "else if (to === 'backward') { for (let j = from - 1; j >= 0; j--) if (true) {", 'backward passes a hidden / deleted / undrawn sibling as its step'),
  M('nl-forward-first', NL, "passed.push(current[j]); break; } }\n  else if (to === 'backward')", "passed.push(current[j]); } }\n  else if (to === 'backward')", 'forward does not stop at the first unit that takes part (goes to the top)'),
  M('nl-backward-first', NL, "passed.push(current[j]); break; } }\n  else if (to === 'front')", "passed.push(current[j]); } }\n  else if (to === 'front')", 'backward does not stop at the first unit that takes part (goes to the bottom)'),
  M('nl-front-noop', NL, "if (passed.length) at = n - 1; }", "at = n - 1; }", 'front moves even when nothing visible is above (the version moves for nothing)'),
  M('nl-back-noop', NL, "if (passed.length) at = 0; }", "at = 0; }", 'back moves even when nothing visible is below'),
  M('nl-front-takes', NL, "else if (to === 'front') { for (let j = from + 1; j < n; j++) if (takes[j]) passed.push(current[j]);", "else if (to === 'front') { for (let j = from + 1; j < n; j++) passed.push(current[j]);", 'front counts hidden / deleted siblings as something passed'),
  M('nl-back-takes', NL, "else { for (let j = from - 1; j >= 0; j--) if (takes[j]) passed.push(current[j]);", "else { for (let j = from - 1; j >= 0; j--) passed.push(current[j]);", 'back counts hidden / deleted siblings as something passed'),
  M('nl-insert-after', NL, "next.splice(at, 0, id);", "next.splice(at + 1, 0, id);", 'the element lands one place too high'),
  M('nl-changed', NL, "changed: at !== from,", "changed: true,", 'a step that did nothing reports a change'),
  M('nl-resolve-unknown', NL, "if (have.has(id) && !seen.has(id)) { seen.add(id); out.push(id); }", "if (!seen.has(id)) { seen.add(id); out.push(id); }", 'a record keeps ids that no longer exist'),
  M('nl-resolve-repeat', NL, "if (have.has(id) && !seen.has(id)) { seen.add(id); out.push(id); }", "if (have.has(id)) { seen.add(id); out.push(id); }", 'a record that repeats an id repeats it in the result'),
  M('nl-resolve-new', NL, "for (const id of base) if (!seen.has(id)) out.push(id);", "for (const id of base) if (!seen.has(id)) seen.add(id);", 'an element a record does not know is lost'),
  M('nl-resolve-new-top', NL, "for (const id of base) if (!seen.has(id)) out.push(id);\n  return out;", "for (const id of base) if (!seen.has(id)) out.unshift(id);\n  return out;", 'a new element goes to the bottom, not on top'),
  M('nl-vis-hidden', NL, "&& !!e.world && !e.hidden && !e.deleted && !gone.has(e.id);", "&& !!e.world && !e.deleted && !gone.has(e.id);", 'a hidden leaf counts as taking part'),
  M('nl-vis-world', NL, "&& !!e.rendered && !!e.world && !e.hidden", "&& !!e.rendered && !e.hidden", 'an unplaced leaf counts as taking part'),
  M('nl-vis-rendered', NL, "&& !!e.rendered && !!e.world", "&& !!e.world", 'an undrawn leaf counts as taking part'),
  M('nl-vis-deleted', NL, "!e.hidden && !e.deleted && !gone.has(e.id);", "!e.hidden && !gone.has(e.id);", 'a leaf flagged deleted in the scene counts as taking part'),
  M('nl-vis-gone', NL, "!e.hidden && !e.deleted && !gone.has(e.id);", "!e.hidden && !e.deleted;", 'a leaf deleted in the edit-state counts as taking part'),
  M('nl-part-container', NL, "if (isContainer(e)) { for (const k of e.childIds || []) { const c = scene.byId.get(k); if (c) todo.push(c); } } else if (visibleLeaf(e, gone)) return true;", "if (isContainer(e)) { return true; } else if (visibleLeaf(e, gone)) return true;", 'a group with nothing visible takes part'),
  M('nl-part-seen', NL, "if (seen.has(e.id)) continue; seen.add(e.id);", "seen.add(e.id);", 'a cycle in the children is followed forever - EQUIVALENT for every scene the parser makes (children lists form a tree); the guard is a safety net'),
  M('nl-info-forward', NL, "canForward: f.changed,", "canForward: true,", 'the forward buttons are always on'),
  M('nl-info-backward', NL, "canBackward: b.changed,", "canBackward: true,", 'the backward buttons are always on'),
  M('nl-info-index', NL, "index: live.indexOf(id),", "index: 0,", 'the place among the visible units is not reported'),
  M('nl-info-live', NL, "const live = f.current.filter((k) => participates(scene, k, gone));", "const live = f.current.slice();", 'hidden / deleted units are counted in the position'),
  M('nl-z-length', NL, "if (!walk(null, 0) || flat.length !== slide.length) return out;", "if (!walk(null, 0)) return out;", 'a partial order is drawn'),
  M('nl-z-ids', NL, "if (!flat.every((k) => ids.has(k))) return out;", "", 'an order that names an element the slide does not have is drawn'),
  M('nl-z-slots', NL, "flat.forEach((id, k) => out.set(id, slots[k]));", "flat.forEach((id, k) => out.set(id, k));", 'the z values are the positions, not the scene\'s own values (they would fall below the template shapes)'),
  M('nl-z-sort', NL, "slots.sort((a, b) => a - b);", "", 'the z slots are not sorted - EQUIVALENT: the scene numbers its elements in ascending order already'),
  M('nl-z-children', NL, "if (e && e.childIds && e.childIds.length && !walk(id, depth + 1)) return false;", "if (false) return false;", 'the children of a group are not placed after it'),
  M('nl-z-seen', NL, "if (seen.has(id)) return false;\n      seen.add(id); flat.push(id);", "seen.add(id); flat.push(id);", 'an element met twice is placed twice - EQUIVALENT: siblingsOf already refuses a tree that names an element twice, and the length check catches the rest'),
  // --- edit-state.js: the records
  M('es-keep-normalize', E, "if (sameList(order, fileOrder)) stacks.delete(key); else stacks.set(", "if (false) stacks.delete(key); else stacks.set(", 'a record that equals the file\'s order is kept'),
  M('es-keep-fileorder', E, "const fileOrder = parentId == null ? orig.concat(addedIdsOf(part)) : orig;", "const fileOrder = orig;", 'the added elements are left out of the order a level has without a record'),
  M('es-orig-filter', E, "parentId: plan.parentId });\n      if (!plan.changed) return out(plan.current);\n      const orig = plan.parentId == null ? plan.base.filter((k) => !added.has(k)) : plan.base;", "parentId: plan.parentId });\n      if (!plan.changed) return out(plan.current);\n      const orig = plan.base;", 'the added elements are listed among the file\'s elements in a record (reorderElement; placeElement has its own: pl-orig-filter)'),
  M('es-sync-added', E, "if (!sameList(now, addedIdsOf(part))) orderAdded(part, now);\n      }", "\n      }", 'the order of the added records does not follow when they pass each other (reorderElement; placeElement has its own: pl-sync-added)'),
  M('es-orderAdded-part', E, "const rebuilt = all.map((r) => (r.part === part ? added.get(ids[k++]) : r));", "const rebuilt = all.map((r) => (true ? added.get(ids[k++]) : r));", 'reordering one slide\'s added elements takes the others\' places'),
  M('es-addedIds-part', E, "const addedIdsOf = (part) => [...added.values()].filter((r) => r.part === part).map((r) => r.id);", "const addedIdsOf = (part) => [...added.values()].map((r) => r.id);", 'the added elements of every slide count for this slide'),
  M('es-goneOf', E, "const goneOf = (part) => new Set([...deleted.values()].filter((r) => r.part === part).map((r) => r.id));", "const goneOf = (part) => new Set();", 'deleted elements are not skipped'),
  M('es-goneOf-part', E, "const goneOf = (part) => new Set([...deleted.values()].filter((r) => r.part === part).map((r) => r.id));", "const goneOf = (part) => new Set([...deleted.values()].map((r) => r.id));", 'elements deleted on other slides count - EQUIVALENT: ids carry their slide\'s part name, so another slide\'s ids never occur on this one'),
  M('es-savedOf', E, "return r ? r.order : null; };", "return null; };", 'a record is never applied to the next step'),
  M('es-key', E, "const sk = (part, parentId) => `${part}::${parentId == null ? '' : parentId}`;", "const sk = (part, parentId) => `${part}`;", 'every level of a slide shares one record'),
  M('es-version', E, "keepStack(part, scene.index, plan.parentId, orig, plan.next);\n      version++;\n      return out(plan.next);\n    },\n    /**\n     * Manual Layers: put", "keepStack(part, scene.index, plan.parentId, orig, plan.next);\n      return out(plan.next);\n    },\n    /**\n     * Manual Layers: put", 'a reorder does not count as a change (reorderElement; placeElement has its own: pl-version)'),
  M('es-noop-return', E, "parentId: plan.parentId });\n      if (!plan.changed) return out(plan.current);", "parentId: plan.parentId });", 'a step that changes nothing still writes and counts (reorderElement; placeElement has its own: pl-noop-return)'),
  M('es-removed-scrub', E, "if (sr) keepStack(rec.part, sr.slideIndex, null, sr.orig, sr.order.filter((k) => k !== id));", "", 'a removed element stays in the record (an element made later with its id takes its place)'),
  M('es-legacy-keep', E, "order.splice(at > from ? at2 + 1 : at2, 0, id); keepStack(rec.part, sr.slideIndex, null, sr.orig, order);", "order.splice(at > from ? at2 + 1 : at2, 0, id);", 'a drop on the list does not update the slide\'s record'),
  M('es-legacy-dir', E, "order.splice(at > from ? at2 + 1 : at2, 0, id);", "order.splice(at2, 0, id);", 'moving up among the added puts the element below its neighbour instead of above'),
  M('es-legacy-neighbour', E, "const at2 = order.indexOf(mine[at].id);", "const at2 = order.indexOf(mine[from].id);", 'the neighbour is taken from the wrong place'),
  M('es-clear', E, "added.clear(); deleted.clear(); stacks.clear(); },", "added.clear(); deleted.clear(); },", 'clear() keeps the orders'),
  M('es-clear-version', E, "|| deleted.size || stacks.size) version++;", "|| deleted.size) version++;", 'clear() with only an order does not count as a change'),
  M('es-layerZ-empty', E, "if (!part || ![...stacks.values()].some((r) => r.part === part)) return new Map();", "if (!part) return new Map();", 'a slide with no record gets a z map (and is redrawn from it)'),
  M('es-layerZ-part', E, "if (!part || ![...stacks.values()].some((r) => r.part === part)) return new Map();", "if (!part || !stacks.size) return new Map();", 'a record of another slide makes this slide use a z map - EQUIVALENT for the drawing: with no record of its own the map is the scene\'s own z'),
  M('es-info-gone', E, "return arrangeInfo(scene, id, { gone: goneOf(part),", "return arrangeInfo(scene, id, { gone: new Set(),", 'the buttons do not know about deleted elements'),
  M('es-plan-gone', E, "const plan = planMove(scene, id, to, { gone: goneOf(part),", "const plan = planMove(scene, id, to, { gone: new Set(),", 'a step passes deleted elements'),
  M('es-plan-added', E, "const plan = planMove(scene, id, to, { gone: goneOf(part), addedIds: new Set(addedIdsOf(part)),", "const plan = planMove(scene, id, to, { gone: goneOf(part), addedIds: new Set(),", 'the stale-scene check cannot succeed with added elements'),
  M('es-copy', E, "const copyStack = (r) => ({ ...r, orig: [...r.orig], order: [...r.order] });", "const copyStack = (r) => r;", 'the records are handed out, not copies'),
  M('es-index', E, "keepStack(part, scene.index, plan.parentId, orig, plan.next);\n      version++;\n      return out(plan.next);\n    },\n    /**\n     * Manual Layers: put", "keepStack(part, 0, plan.parentId, orig, plan.next);\n      version++;\n      return out(plan.next);\n    },\n    /**\n     * Manual Layers: put", 'the record forgets which slide it is on - EQUIVALENT today: nothing reads slideIndex of a record (it is kept for an export)'),
  // --- renderer and selection
  M('rn-ctx-z', RN, "ctx.z = opts.z instanceof Map && opts.z.size ? opts.z : null;", "ctx.z = null;", 'the renderer ignores the order'),
  M('rn-sort', RN, ".sort((a, b) => zOf(a.e) - zOf(b.e) || a.k - b.k)", ".sort((a, b) => a.k - b.k)", 'the elements are drawn in the scene\'s order'),
  M('rn-sort-reverse', RN, ".sort((a, b) => zOf(a.e) - zOf(b.e) || a.k - b.k)", ".sort((a, b) => zOf(b.e) - zOf(a.e) || a.k - b.k)", 'the elements are drawn top first'),
  M('rn-tie', RN, ".sort((a, b) => zOf(a.e) - zOf(b.e) || a.k - b.k)", ".sort((a, b) => zOf(a.e) - zOf(b.e))", 'ties are not broken by the scene\'s order - EQUIVALENT: z values are distinct, and Array.sort is stable'),
  M('rn-data-z', RN, "box.dataset.z = String(ctx.z && ctx.z.has(e.id) ? ctx.z.get(e.id) : e.z);", "box.dataset.z = String(e.z);", 'data-z keeps the scene\'s z (the hit test would compare the wrong z)'),
  M('rn-zof', RN, "const zOf = (e) => (ctx.z && ctx.z.has(e.id) ? ctx.z.get(e.id) : e.z);", "const zOf = (e) => e.z;", 'the order is sorted by the scene\'s z'),
  M('sl-z', SL, "const z = Number(node.dataset.z);", "const z = e.z;", 'the hit test compares the scene\'s z, not the drawn one'),
  // --- the page and the panel
  M('r-draw-z', R, "renderSlide(scene, holder, { z: edits.layerZ(scene) });", "renderSlide(scene, holder);", 'the page draws the scene\'s order'),
  M('r-word', R, "const word = typeof to === 'string';", "const word = false;", 'the buttons use the added-only order'),
  M('r-word-guard', R, "if (!word && !drop && !edits.isAdded(id)) return;", "", 'the old index drop of a row that is not an added element reaches the model - EQUIVALENT: the panel no longer sends an index (it sends { target, side }), so only a caller outside the page could; the model would refuse it with not-added'),
  M('r-info', R, "const info = cur && scene ? edits.layerInfo(scene, cur) : null;", "const info = null;", 'the buttons are never on'),
  M('r-forward', R, "forward: !!(uinfo && uinfo.ok && uinfo.canForward)", "forward: true", 'the forward buttons are always on'),
  M('r-backward', R, "backward: !!(uinfo && uinfo.ok && uinfo.canBackward)", "backward: true", 'the backward buttons are always on'),
  M('r-show', R, "show: !!sel && sel.selectableCount > 0,", "show: false,", 'the panel is hidden unless something was added'),
  M('r-unsupported', R, "{ unsupported: `", "{ unsupported_: `", 'alternate content gets the generic message'),
  M('r-changed', R, "if (!r.changed) { // already there", "if (false) { // already there", 'a step that does nothing redraws the slide and claims a move'),
  M('r-group-note', R, "const lvl = r.parentId != null ? ' in its group' : '';", "const lvl = '';", 'the message does not say the element is at the edge of its group'),
  M('ly-ask', LY, "(!arrange && idx(selected) < 0)", "idx(selected) < 0", 'a button does nothing for an element that has no row'),
  M('ly-show', LY, "el.hidden = items.length === 0 && !(arrange && arrange.show);", "el.hidden = items.length === 0;", 'the panel is hidden when nothing was added'),
  M('ly-paint', LY, "(arrange ? !!(up ? arrange.forward : arrange.backward) :", "(arrange ? true :", 'the buttons ignore what the page says'),
  M('ly-up', LY, "const up = op === 'front' || op === 'forward';", "const up = op === 'front';", 'Bring forward follows the backward state'),
  M('ly-count', LY, "items.length === 0 ? 'none added' :", "items.length === 0 ? '0 layers' :", 'the empty list is labelled "0 layers"'),
];
if (process.argv.includes('--check')) { // only verify that every mutation applies exactly once
  let bad = 0; for (const m of MUTATIONS) { const n = readFileSync(path.join(ROOT, m.file), 'utf8').split(m.from).length - 1; if (n !== 1) { bad++; console.log(`BAD ${m.id}: the text occurs ${n} times`); } }
  console.log(`${MUTATIONS.length} mutations, ${bad} that do not apply exactly once`); process.exit(bad ? 1 : 0);
}
if (onlyArg) { for (let i = MUTATIONS.length - 1; i >= 0; i--) if (!onlyArg.includes(MUTATIONS[i].id)) MUTATIONS.splice(i, 1); }
const run = (cwd, script) => new Promise((resolve) => {
  const p = spawn(process.execPath, [script], { cwd, stdio: ['ignore', 'pipe', 'pipe'], env: { ...process.env, ...(noStatic ? { SF_NOSTATIC: '1' } : {}) } }); let out = '';
  const t = setTimeout(() => { p.kill('SIGKILL'); resolve({ code: 124, out }); }, 300000);
  p.stdout.on('data', (d) => { out += d; }); p.stderr.on('data', (d) => { out += d; });
  p.on('close', (code) => { clearTimeout(t); resolve({ code, out }); });
});
const copy = () => {
  const dir = mkdtempSync(path.join(os.tmpdir(), 'sf-mut-'));
  cpSync(ROOT, dir, { recursive: true, filter: (s) => !/(^|\/)(node_modules|\.git)(\/|$)/.test(path.relative(ROOT, s)) });
  if (existsSync(path.join(ROOT, 'node_modules'))) symlinkSync(path.join(ROOT, 'node_modules'), path.join(dir, 'node_modules'));
  return dir;
};

const results = []; let next = 0;
async function worker() {
  while (next < MUTATIONS.length) {
    const m = MUTATIONS[next++]; const dir = copy();
    try {
      const f = path.join(dir, m.file); const src = readFileSync(f, 'utf8'); const n = src.split(m.from).length - 1;
      if (n !== 1) { results.push({ ...m, status: `BAD MUTATION (the text occurs ${n} times)` }); continue; }
      writeFileSync(f, src.replace(m.from, () => m.to));
      const r = await run(dir, 'tests/native-layers.mjs'); const fails = (r.out.match(/^FAIL/gm) || []).length;
      let status = r.code !== 0 ? `killed by native-layers (${fails ? fails + ' failing checks' : 'crash / timeout'})` : 'SURVIVED native-layers';
      if (r.code === 0 && withSel) { const s = await run(dir, 'tests/selection.mjs'); status = s.code !== 0 ? `killed by selection (${(s.out.match(/^FAIL/gm) || []).length} failing checks)` : 'SURVIVED native-layers and selection'; }
      results.push({ ...m, status }); console.log(`${m.id.padEnd(18)} ${status}`);
    } finally { rmSync(dir, { recursive: true, force: true }); }
  }
}
await Promise.all(Array.from({ length: jobs }, worker));
results.sort((a, b) => MUTATIONS.findIndex((m) => m.id === a.id) - MUTATIONS.findIndex((m) => m.id === b.id));
const killed = results.filter((r) => /^killed/.test(r.status)).length; const equiv = results.filter((r) => !/^killed/.test(r.status) && /EQUIVALENT/.test(r.why)).length;
console.log(`\n${killed} of ${results.length} mutations killed; ${equiv} survive as documented EQUIVALENT mutations (no observable change), ${results.length - killed - equiv} real survivors`);
for (const r of results) console.log(`${/^killed/.test(r.status) ? '  killed  ' : /EQUIVALENT/.test(r.why) ? '  equiv   ' : '  !!      '}${r.id.padEnd(18)} ${r.why} -> ${r.status}`);
process.exit(killed + equiv === results.length ? 0 : 1);
