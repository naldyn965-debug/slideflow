// Mutation checks of Native N4 (duplicating ORIGINAL PPTX elements). Run: node tests/mutations-N4.mjs [--check] [--selection] [--nostatic] [--jobs N] [--only id,id]
// Each mutation changes ONE thing in a copy of the project (a production file: a wrong constant, a flipped condition, a removed call), runs tests/native-duplicate.mjs on the copy and expects it to FAIL ("killed").
// A mutation that survives is a test gap (or an equivalent mutation: one that changes nothing observable; the reason is written in the list). With --selection the survivors are also run against tests/duplicate-delete.mjs (the N4 suite does not
// re-test the copies of the elements made in the preview, which duplicateElement still routes to the old code).
// The real project is never touched; the copies are in the system temp directory and are removed afterwards.
import { cpSync, mkdtempSync, readFileSync, writeFileSync, rmSync, symlinkSync, existsSync } from 'node:fs';
import { spawn } from 'node:child_process';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const withSel = process.argv.includes('--selection');
const noStatic = process.argv.includes('--nostatic'); // switch the static source guards of tests/native-duplicate.mjs off in the copy: a mutation must then be killed by a behavioural check
const onlyArg = process.argv.indexOf('--only') > 0 ? process.argv[process.argv.indexOf('--only') + 1].split(',') : null; // --only id,id: run just these mutations
const jobs = Number(process.argv[process.argv.indexOf('--jobs') + 1]) || 3;

const M = (id, file, from, to, why) => ({ id, file, from, to, why });
const ND = 'js/model/native-duplicate.js'; const E = 'js/model/edit-state.js'; const TB = 'js/model/textbox.js'; const SC = 'js/model/scene.js'; const R = 'js/ui/rendered.js';
const MUTATIONS = [
  // --- native-duplicate.js: what is refused
  M('nd-not-slide', ND, "if (e.origin !== 'slide') return no('not-slide');", 'if (false) return no("not-slide");', 'a layout / master shape can be copied'),
  M('nd-hidden', ND, "if (e.hidden || u.hidden) return no('hidden');", 'if (false) return no("hidden");', 'a hidden element can be copied'),
  M('nd-deleted', ND, "if (isGone(e) || isGone(u)) return no('deleted');", 'if (false) return no("deleted");', 'an element deleted in the preview can be copied'),
  M('nd-prune-plan', ND, 'if (isGone(x)) { pruned.push(x); return; }', 'if (false) { pruned.push(x); return; }', 'what was deleted in the preview is copied back with its group'),
  M('nd-prune-dom', ND, 'for (const x of plan.pruned) { const n = mirror.get(x.el); if (n && n.parentNode) n.parentNode.removeChild(n); }', 'for (const x of plan.pruned) { }', 'the deleted shapes stay in the copied XML (with their old ids)'),
  M('nd-alt-ancestor', ND, "if (p.kind === 'alt') return no('alternate-content');", 'if (false) return no("alternate-content");', 'something inside alternate content can be copied'),
  M('nd-kinds', ND, "if (!CLONABLE.has(x.kind)) return no('unsupported-kind', x.kind);", 'if (false) return no("unsupported-kind");', 'tables, charts ... are "copied"'),
  M('nd-no-transform', ND, "if (x.kind === 'group') { if (!x.xfrm) return no('no-transform'); }", "if (x.kind === 'group') { if (false) return no('no-transform'); }", 'a group with no transform is copied'),
  M('nd-missing-rel', ND, "if (!rel) return no('missing-rel', rid);", "if (!rel) rid.x.y;", 'a picture with a missing relationship is copied (here: crashes instead of refusing)'),
  M('nd-rel-kind', ND, "if (!REL_OK.has(rel.kind)) return no('unsupported-rel', rel.kind);", 'if (false) return no("unsupported-rel");', 'a video / media relationship is copied'),
  M('nd-shear', ND, "if (u.world.shear) return no('sheared');", 'if (false) return no("sheared");', 'a skewed element is copied out of its group'),
  M('nd-group-fill', ND, "if (props && kid(props, 'grpFill')) return no('group-fill');", 'if (false) return no("group-fill");', 'an element that takes its fill from its group is copied out of it'),
  M('nd-nested', ND, 'const nested = u.parentId != null;', 'const nested = false;', 'an element inside a group is not given its world frame'),
  M('nd-unit', ND, 'const u = scene.byId.get(arrangeUnit(scene, id)) || e;', 'const u = e;', 'a wrapped picture is copied without its wrapper group'),
  // --- native-duplicate.js: the copy
  M('nd-renumber', ND, "c.setAttribute('id', String(nid)); ids.push(nid);", 'ids.push(nid);', 'the copy keeps the original\'s shape ids (duplicate ids)'),
  M('nd-cxn-drop', ND, 'else { c.parentNode.removeChild(c); connections++; }', 'else { connections++; }', 'a connection to a shape outside the copy is kept (the copy attaches to the original)'),
  M('nd-cxn-map', ND, "if (k != null) c.setAttribute('id', String(k));", 'if (k != null) { }', 'a connection inside the copy still names the original\'s shape'),
  M('nd-creation-id', ND, 'let p = n.parentNode; p.removeChild(n);', 'let p = n.parentNode;', 'the GUID that identifies one shape is copied'),
  M('nd-creation-ext', ND, "(p.localName === 'ext' || p.localName === 'extLst')", 'false', 'an empty extension list is left behind'),
  M('nd-rid', ND, 'a.value = nr;', 'a.value = a.value;', 'the copy keeps the original\'s relationship ids (shared references)'),
  M('nd-rid-reuse', ND, "let nr = ridMap.get(a.value);\n      if (!nr) {", "let nr = null;\n      if (!nr) {", 'one relationship per use instead of per relationship (equivalent in count? no: a picture used twice in a copy gets two)'),
  M('nd-off-x', ND, "off.setAttribute('x', String(Math.round(f.x)));", "off.setAttribute('x', String(Math.round(f.x) + 12700));", 'the copy is one point off in x'),
  M('nd-ext', ND, "ext.setAttribute('cx', String(Math.max(0, Math.round(f.w))));", "ext.setAttribute('cx', String(Math.max(0, Math.round(f.w)) + 12700));", 'the copy is one point too wide'),
  M('nd-flip', ND, "if (f.flipH) xf.setAttribute('flipH', '1'); if (f.flipV) xf.setAttribute('flipV', '1');", "if (f.flipV) xf.setAttribute('flipV', '1');", 'a flip of the world frame is lost'),
  M('nd-rot', ND, "const rot = Math.round((((f.rot || 0) % 360) + 360) % 360 * 60000) % 21600000;", 'const rot = 0;', 'the rotation of the world frame is lost'),
  M('nd-name', ND, "if (o.name != null) rootC.setAttribute('name', o.name);", '', 'the copy has the original\'s name'),
  M('nd-ids-doc', ND, "if (scene.doc) for (const c of scene.doc.getElementsByTagNameNS('*', 'cNvPr'))", 'if (false) for (const c of []);', 'the ids the scene does not walk (every cNvPr of the XML) are not considered'),
  // --- edit-state.js
  M('es-offset-sign', E, 'const dx = f.x + f.w / 2 + bw / 2 + d <= scene.width ? d : -d;', 'const dx = d;', 'the copy always goes right (off the slide at the right edge)'),
  M('es-offset-bounds', E, 'const bw = Math.abs(f.w * Math.cos(t)) + Math.abs(f.h * Math.sin(t));', 'const bw = f.w;', 'the offset direction uses the unrotated width'),
  M('es-frame-move', E, 'f = { x: fr ? fr.x : xf.x, y: fr ? fr.y : xf.y,', 'f = { x: xf.x, y: xf.y,', 'the committed move of the original is not in the copy\'s frame'),
  M('es-nested-size', E, 'const w = r ? r.slideFrame.w * E : W.w; const h = r ? r.slideFrame.h * E : W.h;', 'const w = W.w; const h = W.h;', 'a resized element inside a group is copied at its file size'),
  M('es-frame-size', E, 'w: fr && fr.w != null ? fr.w : xf.w, h: fr && fr.h != null ? fr.h : xf.h,', 'w: xf.w, h: xf.h,', 'the committed resize of the original is not in the copy\'s frame'),
  M('es-nested-move', E, 'const cx = W.cx + E * ((m ? m.slideDelta.dx : 0) + (r ? r.slideFrame.tx : 0));', 'const cx = W.cx;', 'a moved element inside a group is copied at its file position'),
  M('es-text', E, 'const tx = texts.get(old); if (tx) texts.set(nid, { ...copyTx(tx), id: nid });', 'const tx = texts.get(old);', 'the edited text is not copied'),
  M('es-style', E, 'const st = styles.get(old); if (st) styles.set(nid, { ...copySt(st), id: nid });', 'const st = styles.get(old);', 'the edited style is not copied'),
  M('es-child-move', E, 'const mv = moves.get(old); if (mv) moves.set(nid,', 'const mv = moves.get(old); if (false) moves.set(nid,', 'the moves of the children of a copied group are not copied'),
  M('es-parent-map', E, 'parentId: built.map.get(mv.parentId) || mv.parentId });', 'parentId: mv.parentId });', 'a copied move names the original\'s group'),
  M('es-stack-copy', E, 'keepStack(scene.part, scene.index, built.map.get(sr.parentId), to(sr.orig), to(sr.order));', 'void to;', 'the order inside a copied group is not copied'),
  M('es-first-id', E, 'const firstId = Math.max(1, ...used) + 1;', 'const firstId = Math.max(1, ...used);', 'the first new id is an id of the slide'),
  M('es-rid-base', E, 'let top = 0; for (const k of taken)', 'let top = 0; for (const k of [])', 'a new relationship id starts at rId1 (collides with the slide\'s)'),
  M('es-route', E, 'if (r.kind === CLONE_KIND) return this.duplicateNative(scene, id);', '', 'a copy of a copy goes through the text box code'),
  M('es-dispatch', E, 'duplicateElement(scene, id) { return added.has(id) ? this.duplicateAdded(scene, id) : this.duplicateNative(scene, id); },', 'duplicateElement(scene, id) { return this.duplicateNative(scene, id); },', 'an element made in the preview is no longer copied the old way (killed by duplicate-delete, not by the N4 suite)'),
  M('es-remove-purge', E, 'for (const k of inner) { moves.delete(k); resizes.delete(k); texts.delete(k); styles.delete(k); deleted.delete(k); }', 'for (const k of inner) { }', 'removing a copy leaves the records of its shapes behind'),
  M('es-remove-stacks', E, 'keepStack(r.part, r.slideIndex, r.parentId, r.orig, r.orig);', 'void r;', 'removing a copy leaves the orders of its groups behind'),
  M('es-delete-last', E, 'if (roots.length) { for (const x of roots) this.removeAdded(x.id);', 'if (false) { for (const x of roots) this.removeAdded(x.id);', 'deleting the last shape of a copy leaves an empty copy and a deletion record'),
  // --- textbox.js, scene.js
  M('tb-kind', TB, 'rec.kind === CLONE_KIND ? cloneElement(doc, rec)', 'false ? cloneElement(doc, rec)', 'a copy record is built like a text box'),
  M('sc-overlay', SC, 'const rels = copyRels.length ?', 'const rels = false ?', 'the copies\' relationships are not in the scene (their pictures are missing)'),
  M('sc-cache', SC, "const rels = copyRels.length ? new Map([...fileRels, ...copyRels.map((x) => [x.rid, { kind: x.kind, target: x.target, external: !!x.external }])]) : fileRels;", "for (const x of copyRels) fileRels.set(x.rid, { kind: x.kind, target: x.target, external: !!x.external }); const rels = fileRels;", 'the copies\' relationships are written into the cached file relationships'),
  // --- rendered.js
  M('r-select', R, 'picked = { slide: index, id: r.selectId || r.id };', 'picked = { slide: index, id: r.id };', 'the copied wrapper is selected instead of its picture'),
  M('r-group-btn', R, 'dupBtn.disabled = !cur || addBtns[0].disabled;', 'dupBtn.disabled = !(sel && sel.id);', 'Duplicate is off for a group chosen on the Layers panel'),
  M('r-setacts', R, 'dupBtn.disabled = !id; }', 'dupBtn.disabled = !(id && edits.isAdded(id)); }', 'EQUIVALENT: setActs is always followed by syncLayers, which sets the same button again from the current element (the value is overwritten)'),
  M('r-row-kind', R, 'kind: m && m.kind !== CLONE_KIND ? m.kind : r.kind,', 'kind: m ? m.kind : r.kind,', 'the Layers row of a copy has the kind "clone"'),
  M('r-reason', R, 'This element cannot be duplicated: ${dupReasonText(r.reason, r.detail)}', 'This element could not be duplicated', 'a refusal does not say why'),
  M('nd-reason-table', ND, "table: 'a table',", "table: 'a chart',", 'the reason names the wrong kind'),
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
      const r = await run(dir, 'tests/native-duplicate.mjs'); const fails = (r.out.match(/^FAIL/gm) || []).length;
      let status = r.code !== 0 ? `killed by native-duplicate (${fails ? fails + ' failing checks' : 'crash / timeout'})` : 'SURVIVED native-duplicate';
      if (r.code === 0 && withSel) { const s = await run(dir, 'tests/duplicate-delete.mjs'); status = s.code !== 0 ? `killed by duplicate-delete (${(s.out.match(/^FAIL/gm) || []).length} failing checks)` : 'SURVIVED native-duplicate and duplicate-delete'; }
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
