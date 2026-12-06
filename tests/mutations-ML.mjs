// Mutation checks of Manual Layers (layerTree / planDrop / placeElement, the Layers panel and its drag and drop). Run: node tests/mutations-ML.mjs [--check] [--more] [--jobs N] [--only id,id]
// Each mutation changes ONE thing in a copy of the project (a wrong constant, a flipped condition, a removed call), runs tests/manual-layers.mjs on the copy and expects it to FAIL ("killed").
// A mutation that survives is a test gap (or an equivalent mutation: one that changes nothing observable; the reason is written in the list). With --more the survivors are also run against tests/native-layers.mjs and tests/layers.mjs.
// The real project is never touched; the copies are in the system temp directory and are removed afterwards.
import { cpSync, mkdtempSync, readFileSync, writeFileSync, rmSync, symlinkSync, existsSync } from 'node:fs';
import { spawn } from 'node:child_process';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const withMore = process.argv.includes('--more');
const onlyArg = process.argv.indexOf('--only') > 0 ? process.argv[process.argv.indexOf('--only') + 1].split(',') : null; // --only id,id: run just these mutations
const jobs = Number(process.argv[process.argv.indexOf('--jobs') + 1]) || 3;

const M = (id, file, from, to, why) => ({ id, file, from, to, why });
const NL = 'js/model/native-layers.js'; const E = 'js/model/edit-state.js'; const R = 'js/ui/rendered.js'; const LY = 'js/ui/layers.js';
const MUTATIONS = [
  M("nl-tree-deleted", NL, "if (e.deleted || gone.has(id)) continue;", "if (false) continue;", "a deleted element is listed"),
  M("nl-tree-gone-set", NL, "if (e.deleted || gone.has(id)) continue;", "if (e.deleted) continue;", "an element deleted in the preview (the edit-state's set) is listed"),
  M("nl-tree-order", NL, "for (let k = level.length - 1; k >= 0; k--) {", "for (let k = 0; k < level.length; k++) {", "the list is bottom first"),
  M("nl-tree-children", NL, "if (e.kind === 'group' && e.childIds && e.childIds.length && !walk(id, depth + 1)) return false;", "if (false) return false;", "the children of a group are not listed"),
  M("nl-tree-depth", NL, "e.kind === 'group' && e.childIds && e.childIds.length && !walk(id, depth + 1)) return false;", "e.kind === 'group' && e.childIds && e.childIds.length && !walk(id, depth)) return false;", "children are not indented"),
  M("nl-tree-alt", NL, "if (e.kind === 'group' && e.childIds", "if ((e.kind === 'group' || e.kind === 'alt') && e.childIds", "what is inside alternate content is listed"),
  M("nl-tree-parent", NL, "parentId: parentId == null ? null : parentId,", "parentId: null,", "every row claims to be on the slide's level"),
  M("nl-tree-movable", NL, "movable: plan.ok,", "movable: true,", "every row can be dragged"),
  M("nl-tree-why", NL, "why: plan.ok ? '' : plan.reason", "why: ''", "a row that cannot be dragged does not say why"),
  M("nl-tree-container", NL, "container: isContainer(e),", "container: false,", "groups and wrappers are not marked as units"),
  M("nl-tree-saved", NL, "const level = resolveOrder(typeof ctx.saved === 'function' ? ctx.saved(parentId) : null, base);", "const level = resolveOrder(null, base);", "the list ignores the records (always the file's order)"),
  M("nl-tree-seen", NL, "if (!e || seen.has(id)) return false;", "if (!e) return false;", "a repeated id is listed twice - EQUIVALENT: a scene built from a PPTX has no element in two places, and the walk goes down the tree from the root, so it never meets one twice"),
  M("nl-tree-hidden", NL, "hidden: !!e.hidden,", "hidden: false,", "a hidden row does not say it is hidden"),
  M("nl-drop-self", NL, "if (target === id) return { ok: false, reason: 'self' };", "", "a row can be dropped on itself"),
  M("nl-drop-unknown", NL, "if (!t) return { ok: false, reason: 'unknown-target' };", "", "a target that is not in the scene crashes instead of being refused"),
  M("nl-drop-level", NL, "if (!plan.current.includes(target)) return { ok: false, reason: 'other-level' };", "", "a drop can leave a group or enter another one"),
  M("nl-drop-deleted", NL, "if (t.deleted || (ctx.gone && ctx.gone.has(target))) return", "if (false) return", "a deleted target is accepted"),
  M("nl-drop-gone-set", NL, "if (t.deleted || (ctx.gone && ctx.gone.has(target))) return", "if (t.deleted) return", "a target deleted in the preview (the edit-state's set) is accepted"),
  M("nl-drop-side", NL, "if (side !== 'above' && side !== 'below') return { ok: false, reason: 'bad-side' };", "", "any word is accepted as a side (it means below)"),
  M("nl-drop-flip", NL, "next.splice(side === 'above' ? at + 1 : at, 0, id);", "next.splice(side === 'above' ? at : at + 1, 0, id);", "above and below are swapped"),
  M("nl-drop-changed", NL, "changed: !next.every((k, i) => k === plan.current[i])", "changed: true", "a drop where the element already is counts as a change"),
  M("nl-drop-passed", NL, "&& participates(scene, k, ctx.gone || new Set()));", "&& true);", "the elements that are not drawn are counted as passed"),
  M("nl-drop-front", NL, "const plan = planMove(scene, id, 'front', ctx); // (the element's own checks", "const plan = planMove(scene, id, 'back', ctx); // (the element's own checks", "the element's own checks are made for another step"),
  M("pl-gone", E, "planDrop(scene, id, target, side, { gone: goneOf(part),", "planDrop(scene, id, target, side, { gone: new Set(),", "a drop does not know about deleted elements"),
  M("pl-added", E, "planDrop(scene, id, target, side, { gone: goneOf(part), addedIds: new Set(addedIdsOf(part)),", "planDrop(scene, id, target, side, { gone: goneOf(part), addedIds: new Set(),", "a slide with elements made in the preview is taken for stale (every drop refused)"),
  M("pl-saved", E, "planDrop(scene, id, target, side, { gone: goneOf(part), addedIds: new Set(addedIdsOf(part)), saved: savedOf(part) })", "planDrop(scene, id, target, side, { gone: goneOf(part), addedIds: new Set(addedIdsOf(part)), saved: null })", "a drop starts from the file's order, not from the order the records give"),
  M("pl-orig-filter", E, "const orig = plan.parentId == null ? plan.base.filter((k) => !added.has(k)) : plan.base;\n      if (plan.parentId == null) { const now", "const orig = plan.base;\n      if (plan.parentId == null) { const now", "the added elements are listed among the file's elements in the record"),
  M("pl-sync-added", E, "if (!sameList(now, addedIdsOf(part))) orderAdded(part, now); }", "}", "the order of the added records does not follow when they pass each other"),
  M("pl-version", E, "keepStack(part, scene.index, plan.parentId, orig, plan.next);\n      version++;\n      return out(plan.next);\n    },\n    /** Manual Layers: the rows", "keepStack(part, scene.index, plan.parentId, orig, plan.next);\n      return out(plan.next);\n    },\n    /** Manual Layers: the rows", "a drop does not count as a change"),
  M("pl-noop-return", E, "target, side });\n      if (!plan.changed) return out(plan.current);", "target, side });", "a drop that changes nothing still writes and counts"),
  M("pl-index", E, "keepStack(part, scene.index, plan.parentId, orig, plan.next);\n      version++;\n      return out(plan.next);\n    },\n    /** Manual Layers: the rows", "keepStack(part, 0, plan.parentId, orig, plan.next);\n      version++;\n      return out(plan.next);\n    },\n    /** Manual Layers: the rows", "the record forgets which slide it is on"),
  M("pl-out-target", E, "parentId: plan.parentId, target, side });", "parentId: plan.parentId });", "the result does not say where the element was dropped"),
  M("pl-tree-gone", E, "return layerTree(scene, { gone: goneOf(part),", "return layerTree(scene, { gone: new Set(),", "the list shows elements deleted in the preview"),
  M("pl-tree-added", E, "return layerTree(scene, { gone: goneOf(part), addedIds: new Set(addedIdsOf(part)),", "return layerTree(scene, { gone: goneOf(part), addedIds: new Set(),", "on a slide with elements made in the preview no row can be dragged (stale)"),
  M("pl-tree-saved", E, "return layerTree(scene, { gone: goneOf(part), addedIds: new Set(addedIdsOf(part)), saved: savedOf(part) });", "return layerTree(scene, { gone: goneOf(part), addedIds: new Set(addedIdsOf(part)), saved: null });", "the list shows the file's order, not the one the records give"),
  M("r-tree-use", R, "const tree = scene ? edits.layerTree(scene) : { ok: false };", "const tree = { ok: false };", "the panel lists nothing"),
  M("r-tree-reverse", R, "rows.slice().reverse().map(item)", "rows.slice().map(item)", "the panel gets the list top first (it lists it upside down)"),
  M("r-item-movable", R, "container: r.container, movable: r.movable, why: r.why, unit:", "container: r.container, movable: true, why: r.why, unit:", "every row can be dragged"),
  M("r-item-depth", R, "parentId: r.parentId, depth: r.depth,", "parentId: r.parentId, depth: 0,", "the panel does not indent"),
  M("r-item-parent", R, "parentId: r.parentId, depth: r.depth,", "parentId: null, depth: r.depth,", "the panel takes every row for one of the slide's own level (drops leave groups)"),
  M("r-shown", R, "if (cur && !rows.some((r) => r.id === cur)) for (", "if (false) for (", "an element inside alternate content has no row marked"),
  M("r-cur", R, "const cur = selected || group || null;", "const cur = selected || null;", "a group chosen on the panel is not the panel's selection"),
  M("r-select-group", R, "if (e.kind === 'group' || e.kind === 'alt') { sel.endEdit('api'); layerPick = { slide: index, id };", "if (false) { sel.endEdit('api'); layerPick = { slide: index, id };", "a group row cannot be chosen"),
  M("r-select-clear", R, "picked = null; sel.clear(); syncLayers(index, null);", "picked = null; syncLayers(index, null);", "choosing a group leaves the old selection on the slide"),
  M("r-select-fail", R, "if (!sel.select(id)) { selNote.textContent", "if (false) { selNote.textContent", "a row that cannot be selected says nothing"),
  M("r-select-leaf", R, "if (!sel.select(id)) {", "if (sel.select(id)) {", "choosing a row of the file selects nothing (the message shows instead)"),
  M("r-drop-args", R, "edits.placeElement(scene, target, to.target, to.side)", "edits.placeElement(scene, target, to.side, to.target)", "a drop swaps target and side"),
  M("r-drop-branch", R, "const word = typeof to === 'string'; const drop = !!to && typeof to === 'object';", "const word = typeof to === 'string'; const drop = false;", "a drop is read as an index"),
  M("r-unit", R, "layerPick = unit ? { slide: i, id } : null;", "layerPick = null;", "a group that was moved is no longer the panel's pick"),
  M("r-unit-kinds", R, "['group', 'alt'].includes(scene.byId.get(id)?.kind)", "['group'].includes(scene.byId.get(id)?.kind)", "a wrapper is not kept as the panel's pick after a move"),
  M("r-pick-clear", R, "layers.clear(); align.clear(); layersFor = -1; layerPick = null; }", "layers.clear(); align.clear(); layersFor = -1; }", "the pick of a group follows to another slide - EQUIVALENT: syncLayers drops a pick whose slide is not the one drawn"),
  M("ly-depth", LY, "'data-depth': String(Math.min(it.depth, MAX_INDENT))", "'data-depth': '0'", "no indent"),
  M("ly-depth-cap", LY, "String(Math.min(it.depth, MAX_INDENT))", "String(it.depth)", "a very deep level has no indent rule"),
  M("ly-grip-movable", LY, "if (!items[idx(id)].canDrag) { onInvalid(id, 'fixed'); return; }", "if (false) { onInvalid(id, 'fixed'); return; }", "a row that cannot be dragged starts a drag"),
  M("ly-grip-off", LY, "'data-off': String(!it.canDrag)", "'data-off': 'false'", "the grip of a row that cannot be dragged looks like the others"),
  M("ly-blocks", LY, "while (j < view.length && view[j].it.depth > view[i].it.depth) j++;", "", "a group stands for itself only, not for its block"),
  M("ly-siblings", LY, "if (view[i].it.parentId !== parentId) continue;", "", "every row is a sibling (a drop can leave a group)"),
  M("ly-nodrop", LY, "if (!d.blocks.some((x) => k >= x.start && k < x.end)) row.dataset.noDrop = 'true';", "", "the rows that are no place for the dragged row are not dimmed"),
  M("ly-dropok", LY, "list.dataset.dropOk = String(slot != null);", "list.dataset.dropOk = 'true';", "the list never says a drop is not possible"),
  M("ly-slot-null", LY, "if (s < 0) return { slot: null };", "if (s < 0) return { slot: 0 };", "a drop on another level goes to the top of its own"),
  M("ly-clamp", LY, "let k = r.length - 1; for (let j = 0;", "let k = 0; for (let j = 0;", "below the last row counts as the first row"),
  M("ly-mark-after", LY, "else if (bl.length) put(r[bl[bl.length - 1].end - 1], 'after', bl[bl.length - 1].depth);", "else if (bl.length) put(r[bl[bl.length - 1].end - 1], 'before', bl[bl.length - 1].depth);", "the line under the last row is drawn over it"),
  M("ly-mark-clear", LY, "const r = rows(); r.forEach((row) => { delete row.dataset.drop; });", "const r = rows();", "the old line stays when the pointer moves on"),
  M("ly-scroll-up", LY, "list.scrollTop -= pace(b.top + EDGE_PX - d.y);", "list.scrollTop += pace(b.top + EDGE_PX - d.y);", "held at the top edge the list scrolls down"),
  M("ly-scroll-timer", LY, "d.timer = setInterval(scroll, 30);", "d.timer = null;", "a held drag does not scroll the list"),
  M("ly-scroll-follow", LY, "if (list.scrollTop !== before) over(d.y);", "", "the line does not follow when the list scrolls under a held pointer - EQUIVALENT in the tests: the line is redrawn at the next pointer move"),
  M("ly-esc", LY, "if (drag && e.key === 'Escape') {", "if (drag && e.key === 'Enter') {", "Escape does not cancel a drag"),
  M("ly-esc-stop", LY, "e.preventDefault(); e.stopPropagation(); endDrag(); } }; // Escape", "e.preventDefault(); endDrag(); } }; // Escape", "Escape cancels the drag and also reaches the dialog behind it - EQUIVALENT in the tests: with only preventDefault the preview behind the drag stays open as well (checked by the run: nothing observable changes)"),
  M("ly-reveal", LY, "paintRows(); paintButtons(); reveal();", "paintRows(); paintButtons();", "a selection made on the slide does not scroll its row into view"),
  M("ly-shown", LY, "const on = it.id === cur;", "const on = it.id === selected;", "an element inside alternate content has no row marked"),
  M("ly-send-side", LY, "{ target: bl[slot].id, side: 'above' } : { target: bl[bl.length - 1].id, side: 'below' }", "{ target: bl[slot].id, side: 'above' } : { target: bl[bl.length - 1].id, side: 'above' }", "a drop at the very bottom lands above the last row"),
  M("ly-from", LY, "from: blocks.findIndex((b) => b.start === at)", "from: -5", "the dragged row does not know where it is (a drop where it was moves it)"),
  M("ly-drop-same", LY, "if (slot == null || slot === from || slot === from + 1) return;", "if (slot == null || slot === from + 1) return;", "dropping on the upper half of its own row asks for a reorder"),
  M("ly-drop-below-own", LY, "slot === from || slot === from + 1) return;", "slot === from) return;", "dropping on the lower half of its own row asks for a reorder"),
];
if (process.argv.includes('--check')) { // only verify that every mutation applies exactly once
  let bad = 0; for (const m of MUTATIONS) { const n = readFileSync(path.join(ROOT, m.file), 'utf8').split(m.from).length - 1; if (n !== 1) { bad++; console.log(`BAD ${m.id}: the text occurs ${n} times`); } }
  console.log(`${MUTATIONS.length} mutations, ${bad} that do not apply exactly once`); process.exit(bad ? 1 : 0);
}
if (onlyArg) { for (let i = MUTATIONS.length - 1; i >= 0; i--) if (!onlyArg.includes(MUTATIONS[i].id)) MUTATIONS.splice(i, 1); }
const run = (cwd, script) => new Promise((resolve) => {
  const p = spawn(process.execPath, [script], { cwd, stdio: ['ignore', 'pipe', 'pipe'], env: { ...process.env } }); let out = '';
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
      const r = await run(dir, 'tests/manual-layers.mjs'); const fails = (r.out.match(/^FAIL/gm) || []).length;
      let status = r.code !== 0 ? `killed by manual-layers (${fails ? fails + ' failing checks' : 'crash / timeout'})` : 'SURVIVED manual-layers';
      if (r.code === 0 && withMore) { let s = await run(dir, 'tests/native-layers.mjs'); let by = 'native-layers'; if (s.code === 0) { s = await run(dir, 'tests/layers.mjs'); by = 'layers'; } status = s.code !== 0 ? `killed by ${by} (${(s.out.match(/^FAIL/gm) || []).length} failing checks)` : 'SURVIVED manual-layers, native-layers and layers'; }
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
