// Mutation checks of Native N2 (deleting original PPTX elements). Run: node tests/mutations-N2.mjs [--selection] [--nostatic] [--jobs N] [--only id,id]
// Each mutation changes ONE thing in a copy of the project (a production file: a wrong constant, a flipped condition, a removed call), runs tests/native-delete.mjs on the copy and expects it to FAIL ("killed").
// A mutation that survives is a test gap (or an equivalent mutation: one that changes nothing observable; the reason is written in the list). With --selection the survivors are also run against tests/selection.mjs.
// The real project is never touched; the copies are in the system temp directory and are removed afterwards.
import { cpSync, mkdtempSync, readFileSync, writeFileSync, rmSync, symlinkSync, existsSync } from 'node:fs';
import { spawn } from 'node:child_process';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const withSel = process.argv.includes('--selection');
const noStatic = process.argv.includes('--nostatic'); // switch the static source guards of tests/native-delete.mjs off in the copy: a mutation must then be killed by a behavioural check
const onlyArg = process.argv.indexOf('--only') > 0 ? process.argv[process.argv.indexOf('--only') + 1].split(',') : null; // --only id,id: run just these mutations
const jobs = Number(process.argv[process.argv.indexOf('--jobs') + 1]) || 3;

const M = (id, file, from, to, why) => ({ id, file, from, to, why });
const E = 'js/model/edit-state.js'; const R = 'js/ui/rendered.js'; const ND = 'js/model/native-delete.js'; const SC = 'js/model/scene.js'; const RN = 'js/render/render.js'; const FO = 'js/render/fonts.js'; const SL = 'js/render/selection.js';
const MUTATIONS = [
  // --- native-delete.js: what a deletion covers
  M('nd-not-slide', ND, "if (e.origin !== 'slide') return { ok: false, reason: 'not-slide' };", 'if (false) return { ok: false, reason: "not-slide" };', 'a master / layout shape can be deleted'),
  M('nd-already', ND, "if (gone.has(id)) return { ok: false, reason: 'already' };", 'if (false) return { ok: false, reason: "already" };', 'an element can be deleted twice'),
  M('nd-not-drawn', ND, "if (!e.rendered) return { ok: false, reason: 'not-drawn' };", 'if (false) return { ok: false, reason: "not-drawn" };', 'the undrawn alternate branch can be deleted on its own'),
  M('nd-unplaced', ND, "if (!e.world) return { ok: false, reason: 'unplaced' };", 'if (false) return { ok: false, reason: "unplaced" };', 'an element with no position can be deleted'),
  M('nd-cascade-down', ND, "for (const c of x.childIds || []) { const k = scene.byId.get(c); if (k) cover(k, 'descendant'); }", "for (const c of []) { const k = scene.byId.get(c); if (k) cover(k, 'descendant'); }", 'deleting a group leaves its children'),
  M('nd-never-empty', ND, 'if (live.length) break;', 'if (true) break;', 'a group whose last child was deleted stays behind, empty'),
  M('nd-always-empty', ND, 'if (live.length) break;', 'if (false) break;', 'a group that still has children is deleted with the first child'),
  M('nd-live-rendered', ND, 'filter((k) => k && k.rendered && !seen.has(k.id) && !gone.has(k.id))', 'filter((k) => k && !seen.has(k.id) && !gone.has(k.id))', 'the undrawn other branch keeps an emptied alternate-content wrapper alive'),
  M('nd-live-gone', ND, 'filter((k) => k && k.rendered && !seen.has(k.id) && !gone.has(k.id))', 'filter((k) => k && k.rendered && !seen.has(k.id))', 'children deleted by an earlier call keep their group alive'),
  M('nd-live-seen', ND, 'filter((k) => k && k.rendered && !seen.has(k.id) && !gone.has(k.id))', 'filter((k) => k && k.rendered && !gone.has(k.id))', 'the element being deleted keeps its own group alive'),
  M('nd-one-level', ND, "cover(p, 'emptied');\n    cur = p;", "cover(p, 'emptied');\n    break;", 'emptiness is followed one level up only (a group in a group stays)'),
  M('nd-container-origin', ND, "if (!p || !isContainer(p) || p.origin !== 'slide') break;", 'if (!p) break;', 'a non-container parent is treated as a container (a shape that holds children?) - EQUIVALENT: only groups and wrappers have children in the scene'),
  M('nd-role-target', ND, "cover(e, 'target');", "cover(e, 'descendant');", 'the element the person deleted is not marked as the target'),
  M('nd-role-emptied', ND, "cover(p, 'emptied');", "cover(p, 'descendant');", 'an emptied group is not marked as emptied'),
  // --- native-delete.js: what stays dangling
  M('nd-cxn-start', ND, "[['start', 'stCxn'], ['end', 'endCxn']]", "[['start', 'endCxn'], ['end', 'endCxn']]", 'the start of a connector is read from its end'),
  M('nd-cxn-end', ND, "[['start', 'stCxn'], ['end', 'endCxn']]", "[['start', 'stCxn'], ['end', 'stCxn']]", 'the end of a connector is read from its start'),
  M('nd-cxn-idx', ND, "idx: Number(n.getAttribute('idx')) || 0,", 'idx: 0,', 'the connection site is lost'),
  M('nd-cxn-gone', ND, "if (c.tag !== 'cxnSp' || goneIds.has(c.id) || !c.el) continue;", "if (c.tag !== 'cxnSp' || !c.el) continue;", 'a deleted connector is still reported as left unattached'),
  M('nd-cxn-shared', ND, 'target: b.gone[0].id, xmlId: x, shared: b.kept.length > 0 }', 'target: b.gone[0].id, xmlId: x, shared: false }', 'a connector end that names a duplicated id is not marked shared'),
  M('nd-anim-shared', ND, 'target: b.gone[0].id, shared: b.kept.length > 0 });', 'target: b.gone[0].id, shared: false });', 'an animation target that names a duplicated id is not marked shared'),
  M('nd-anim-list', ND, "const ANIM = ['spTgt', 'bldP', 'bldGraphic', 'bldOleChart', 'bldDgm'];", "const ANIM = ['spTgt', 'bldGraphic', 'bldOleChart', 'bldDgm'];", 'the build list of the animations is not read'),
  M('nd-anim-sptgt', ND, "const ANIM = ['spTgt', 'bldP', 'bldGraphic', 'bldOleChart', 'bldDgm'];", "const ANIM = ['bldP', 'bldGraphic', 'bldOleChart', 'bldDgm'];", 'the animation effects are not read'),
  M('nd-anim-doc', ND, 'if (scene.doc) {', 'if (false) {', 'the animations are not looked at'),
  M('nd-rels-ns', ND, 'a.namespaceURI === NS_R && a.value', "a.localName === 'id' && a.value", 'only r:id is read as a relationship (r:embed, r:link are missed)'),
  M('nd-rels-shared', ND, 'shared: keptRids.has(rid) }', 'shared: false }', 'a relationship used by a kept element too is not marked shared'),
  M('nd-rels-kept', ND, 'if (!goneIds.has(e.id)) for (const r of ownRids(e)) keptRids.add(r);', 'for (const r of ownRids(e)) keptRids.add(r);', 'every relationship counts as used by a kept element (always shared)'),
  M('nd-rels-owners', ND, 'r.owners.push(e.id);', '', 'the owners of a relationship are not listed'),
  M('nd-rels-missing', ND, 'missing: !rel,', 'missing: false,', 'a relationship the file does not have is not flagged missing'),
  M('nd-rels-external', ND, 'external: rel ? !!rel.external : false,', 'external: false,', 'an external (hyperlink) relationship is not flagged external'),
  M('nd-empty-report', ND, 'if (!scene || !scene.all || !goneIds || !goneIds.size) return out;', 'if (!scene || !scene.all || !goneIds) return out;', 'the report scans everything when nothing is deleted - EQUIVALENT: with no deleted id nothing can match'),
  // --- edit-state.js
  M('es-cause', E, 'role: x.role, cause: id };', 'role: x.role, cause: x.id };', 'the cause of a record is the element itself, not the one the person deleted'),
  M('es-guard-added', E, "if (added.has(id)) return { ok: false, reason: 'added' };", '', 'an element made in the preview goes through the native deletion'),
  M('es-skip-recorded', E, 'if (deleted.has(x.id)) continue;', '', 'an element deleted earlier is recorded again (its role and cause overwritten)'),
  M('es-drop-moves', E, 'moves.delete(x.id); resizes.delete(x.id);', 'resizes.delete(x.id);', 'the move record of a deleted element stays'),
  M('es-drop-resizes', E, 'moves.delete(x.id); resizes.delete(x.id);', 'moves.delete(x.id);', 'the resize record of a deleted element stays'),
  M('es-drop-texts', E, 'resizes.delete(x.id); texts.delete(x.id); styles.delete(x.id);', 'resizes.delete(x.id); styles.delete(x.id);', 'the text edit of a deleted element stays'),
  M('es-drop-styles', E, 'resizes.delete(x.id); texts.delete(x.id); styles.delete(x.id);', 'resizes.delete(x.id); texts.delete(x.id);', 'the style edit of a deleted element stays'),
  M('es-version', E, 'version++;\n      return { ok: true, id, ids: made', 'return { ok: true, id, ids: made', 'a deletion does not count as a change'),
  M('es-slide-index', E, 'slideIndex: scene.index, xmlId: e.xmlId, tag: e.tag,', 'slideIndex: 0, xmlId: e.xmlId, tag: e.tag,', 'the record keeps the wrong slide number'),
  M('es-parent', E, 'name: e.name, parentId: e.parentId || null, role: x.role,', 'name: e.name, parentId: null, role: x.role,', 'the record loses the parent id'),
  M('es-guard-move', E, "e.kind === 'alt') return { ok: false, reason: 'not-movable' };\n      if (deleted.has(id)) return { ok: false, reason: 'deleted' };", "e.kind === 'alt') return { ok: false, reason: 'not-movable' };", 'a deleted element can be moved (a record that points at it)'),
  M('es-guard-resize', E, "e.kind === 'alt') return { ok: false, reason: 'not-resizable' };\n      if (deleted.has(id)) return { ok: false, reason: 'deleted' };", "e.kind === 'alt') return { ok: false, reason: 'not-resizable' };", 'a deleted element can be resized'),
  M('es-guard-text', E, "return { ok: false, reason: 'not-editable' };\n      if (deleted.has(id)) return { ok: false, reason: 'deleted' };", "return { ok: false, reason: 'not-editable' };", 'the text of a deleted element can be edited'),
  M('es-guard-style', E, "return { ok: false, reason: 'not-styleable' };\n      if (deleted.has(id)) return { ok: false, reason: 'deleted' };", "return { ok: false, reason: 'not-styleable' };", 'a deleted element can be styled'),
  M('es-has', E, 'styles.has(id) || deleted.has(id); },', 'styles.has(id); },', 'has() does not know a deleted element'),
  M('es-size', E, '...styles.keys(), ...deleted.keys()]).size', '...styles.keys()]).size', 'size does not count deletions'),
  M('es-clear', E, 'added.clear(); deleted.clear(); stacks.clear(); },', 'added.clear(); stacks.clear(); },', 'closing the dialog keeps the deletions'),
  M('es-clear-version', E, '|| added.size || deleted.size || stacks.size) version++;', '|| added.size || stacks.size) version++;', 'clearing only deletions is not a change'),
  M('es-copy', E, 'getDeleted(id) { const r = deleted.get(id); return r ? { ...r } : null; },', 'getDeleted(id) { const r = deleted.get(id); return r || null; },', 'getDeleted hands out the live record'),
  M('es-for-part', E, 'deletedFor(part) { return [...deleted.values()].filter((r) => r.part === part).map((r) => ({ ...r })); },', 'deletedFor(part) { return [...deleted.values()].map((r) => ({ ...r })); },', 'deletedFor(part) returns the deletions of every slide'),
  M('es-report-slide', E, 'deletionReport(scene) { return referenceReport(scene, new Set([...deleted.values()].filter((r) => scene && r.part === scene.part)', 'deletionReport(scene) { return referenceReport(scene, new Set([...deleted.values()].filter((r) => scene)', 'the report of one slide is made from every slide\'s deletions - EQUIVALENT: ids carry their slide part, so foreign ids match nothing'),
  // --- scene.js
  M('sc-origin', SC, "e && e.origin === 'slide') e.deleted = true;", 'e) e.deleted = true;', 'a master / layout element can be flagged deleted'),
  M('sc-strings', SC, "typeof d === 'string' ? d : d && d.id", 'd && d.id', 'plain ids are not accepted by buildScene'),
  M('sc-records', SC, "typeof d === 'string' ? d : d && d.id", 'd', 'records are not accepted by buildScene'),
  M('sc-stats', SC, 'if (e.deleted) continue; s.total++;', 's.total++;', 'sceneStats counts deleted elements'),
  // --- renderer, fonts, selection
  M('rn-skip', RN, 'if (e.deleted || !e.rendered', 'if (!e.rendered', 'a deleted element is drawn'),
  M('rn-report', RN, 'if (e.deleted) continue; // (Native N2) a deleted element is not on the slide any more', '// (Native N2) a deleted element is not on the slide any more', 'the support report counts deleted elements'),
  M('rn-unplaced', RN, 'scene.unplaced.filter((e) => !e.deleted).map', 'scene.unplaced.map', 'the report lists a deleted element with no position'),
  M('fo-skip', FO, 'if (e.deleted) continue; // (Native N2) a deleted element draws no text', '// (Native N2) a deleted element draws no text', 'the fonts of a deleted element are still asked for'),
  M('sl-guard', SL, '!node.hidden && !e.deleted && e.origin', '!node.hidden && e.origin', 'selection does not look at the flag (second line of defence)'),
  // --- the page
  M('ui-sig', R, 'edits.deletedFor(part).map((r) => r.id)]);', '[]]);', 'a deletion does not rebuild the scene'),
  M('ui-build', R, '{ added: edits.addedFor(part), deleted: edits.deletedFor(part) }', '{ added: edits.addedFor(part) }', 'the scene is built without the deletions'),
  M('ui-acts', R, 'removeBtn.disabled = !id;', 'removeBtn.disabled = !(id && edits.isAdded(id));', 'Remove stays off for an element of the file'),
  M('ui-native', R, 'const r = edits.deleteNative(scene, id);', 'const r = { ok: false };', 'Remove does nothing for an element of the file'),
  M('ui-picked', R, 'picked = null; autoEdit = null;\n    pendingNote = `Removed ${name ? `“${name}” ` : \'the element \'}from', 'autoEdit = null;\n    pendingNote = `Removed ${name ? `“${name}” ` : \'the element \'}from', 'the deleted element stays selected - EQUIVALENT: the redraw only re-selects an element selectable() lets through, and a deleted one is not'),
  M('ui-note-file', R, 'from the preview (the file is not changed; nothing is saved).', 'from the preview.', 'the status line does not say the file is not changed'),
  M('ui-note-emptied', R, '${emptied ? ` The ${plural(emptied', '${false ? ` The ${plural(emptied', 'the status line does not mention the group that went too'),
  M('ui-note-loose', R, "const loose = new Set(edits.deletionReport(scene).connectors.filter((c) => r.ids.includes(c.target)).map((c) => c.connector)).size;", 'const loose = 0;', 'the status line does not mention the connectors left unattached'),
  M('ui-note-loose-target', R, 'filter((c) => r.ids.includes(c.target)).map((c) => c.connector)).size;', 'filter((c) => true).map((c) => c.connector)).size;', 'the status line counts connectors left unattached by earlier deletions too'),
  M('ui-note-loose-set', R, 'const loose = new Set(edits.deletionReport(scene).connectors.filter((c) => r.ids.includes(c.target)).map((c) => c.connector)).size;', 'const loose = edits.deletionReport(scene).connectors.filter((c) => r.ids.includes(c.target)).length;', 'a connector attached at both ends is counted twice'),
  M('ui-count', R, "${gone ? ` ${plural(gone, 'element')} of the file", "${false ? ` ${plural(gone, 'element')} of the file", 'the count line does not mention deleted elements'),
  M('ui-count-groups', R, "const gone = scene.elements.filter((e) => e.deleted && e.kind !== 'group' && e.kind !== 'alt').length;", 'const gone = scene.elements.filter((e) => e.deleted).length;', 'the count line counts the emptied group as an element'),
  M('ui-key', R, '    removeSelected(); // (an element made in the preview, or, Native N2', "    if (edits.isAdded(sel.id)) removeSelected(); // (an element made in the preview, or, Native N2", 'Delete does nothing on an element of the file'),
  M('ui-added-first', R, "if (!scene || !visible || !handle || addBtns[0].disabled) return;\n    sel.endEdit('api');", "if (!scene || !visible || !handle) return;\n    sel.endEdit('api');", 'Remove runs while the slide is not ready - EQUIVALENT: the button and keys are off then'),
];
if (onlyArg) { for (let i = MUTATIONS.length - 1; i >= 0; i--) if (!onlyArg.includes(MUTATIONS[i].id)) MUTATIONS.splice(i, 1); }
const run = (cwd, script) => new Promise((resolve) => {
  const p = spawn(process.execPath, [script], { cwd, stdio: ['ignore', 'pipe', 'pipe'], env: { ...process.env, ...(noStatic ? { SF_NOSTATIC: '1' } : {}) } }); let out = '';
  const t = setTimeout(() => { p.kill('SIGKILL'); resolve({ code: 124, out }); }, 900000);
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
      const r = await run(dir, 'tests/native-delete.mjs'); const fails = (r.out.match(/^FAIL/gm) || []).length;
      let status = r.code !== 0 ? `killed by native-delete (${fails ? fails + ' failing checks' : 'crash / timeout'})` : 'SURVIVED native-delete';
      if (r.code === 0 && withSel) { const s = await run(dir, 'tests/selection.mjs'); status = s.code !== 0 ? `killed by selection (${(s.out.match(/^FAIL/gm) || []).length} failing checks)` : 'SURVIVED native-delete and selection'; }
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
