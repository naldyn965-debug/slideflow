// E1 differential check: the same seeded sequences of edits (add, copy, remove, delete, move, resize, text, style, reorder, undo, redo) are run on two project trees, normally the E0 tree and the
// E1 tree, and compared step by step. The two must agree on everything (result, id made, content) until the E0 tree makes an id the ledger of the E1 tree refuses to reissue (an id made before, or one below the highest it made before): that is the one
// intended difference. After it the run is not compared any further (ids differ from there on). Any other difference, and any id the E1 tree makes twice, fails the check.
//
//   node tools/e1-differential.mjs <E0 root> <E1 root> [runs=40] [steps=60]
//
// Needs a DOM for parsing and XML building (jsdom after `npm i`, or any DOM preloaded as globals: DOMParser, XMLSerializer, Node, JSZip). Reads fixtures from the E1 root. Writes nothing.
import { readFileSync, readdirSync } from 'node:fs';
import { createRequire } from 'node:module';
import path from 'node:path';
import { pathToFileURL } from 'node:url';

const [A, B, runsArg, stepsArg] = process.argv.slice(2);
if (!A || !B) { console.error('usage: node tools/e1-differential.mjs <E0 root> <E1 root> [runs] [steps]'); process.exit(2); }
const RUNS = Number(runsArg || 40); const STEPS = Number(stepsArg || 60);

if (!(globalThis.DOMParser && globalThis.XMLSerializer && globalThis.JSZip)) {
  const { JSDOM } = createRequire(import.meta.url)('jsdom'); const w = new JSDOM('').window;
  globalThis.DOMParser ||= w.DOMParser; globalThis.XMLSerializer ||= w.XMLSerializer; globalThis.Node ||= w.Node;
  const mod = { exports: {} }; new Function('module', 'exports', readFileSync(path.join(B, 'vendor/jszip.min.js'), 'utf8'))(mod, mod.exports); globalThis.JSZip = mod.exports;
}
const load = async (root) => {
  const u = (f) => import(pathToFileURL(path.join(root, f)));
  const [parser, scene, edit, resolve] = await Promise.all([u('js/pptx/parser.js'), u('js/model/scene.js'), u('js/model/edit-state.js'), u('js/model/resolve.js')]);
  const buildScene = async (parsed, i, o) => { const sc = await scene.buildScene(parsed, i, o); await resolve.resolveScene(sc); return sc; }; // (as the renderer does before it draws: text and style exist only after that)
  return { parsePptx: parser.parsePptx, buildScene, createEditState: edit.createEditState };
};
const [MA, MB] = [await load(A), await load(B)];
const FIX = ['n4-duplicate.pptx', 'n3-layers.pptx', 'n2-delete.pptx', 'p321-selection.pptx'].filter((f) => readdirSync(path.join(B, 'tests/fixtures')).includes(f));
const decks = {};
for (const [tag, M, root] of [['a', MA, A], ['b', MB, B]]) { decks[tag] = {}; for (const f of FIX) decks[tag][f] = await M.parsePptx(new Uint8Array(readFileSync(path.join(root, 'tests/fixtures', f)))); }

const prng = (seed) => { let s = seed >>> 0; return () => { s = (Math.imul(s, 1664525) + 1013904223) >>> 0; return s / 4294967296; }; };
const sig = (es) => JSON.stringify([es.list(), es.listResizes(), es.listTexts(), es.listStyles(), es.listAdded(), es.listDeleted(), es.listStacks(), es.listRotations()]);
const KINDS = ['rect', 'ellipse', 'line', 'arrow', 'roundRect', 'textbox'];
let compared = 0; let explained = 0; let bad = 0; let dupMade = 0; const notes = [];

for (let run = 0; run < RUNS; run++) {
  const rnd = prng(0x5eed + run * 7919); const file = FIX[run % FIX.length];
  const side = (tag, M) => ({ es: M.createEditState(), parsed: decks[tag][file], M, seen: new Set() });
  const S = [side('a', MA), side('b', MB)];
  let diverged = false;
  for (let step = 0; step < STEPS && !diverged; step++) {
    const slide = Math.floor(rnd() * S[0].parsed.slides.length);
    const kind = ['move', 'move', 'resize', 'style', 'text', 'delete', 'dup', 'dup', 'add', 'add', 'addtext', 'reorder', 'remove', 'remove', 'undo', 'undo', 'redo'][Math.floor(rnd() * 17)];
    const r1 = rnd(); const r2 = rnd(); const r3 = rnd(); const r4 = rnd();
    const out = [];
    for (const s of S) {
      const sc = await s.M.buildScene(s.parsed, slide, { added: s.es.addedFor(s.parsed.slides[slide].part), deleted: s.es.deletedFor(s.parsed.slides[slide].part), rotations: s.es.rotationsFor(s.parsed.slides[slide].part) });
      const live = sc.all.filter((e) => e.origin === 'slide' && !e.deleted && !e.hidden && e.world && e.kind !== 'alt' && !String(e.id).includes('~'));
      const leaf = live.filter((e) => e.kind !== 'group'); const added = live.filter((e) => e.added);
      const pick = (l, r) => (l.length ? l[Math.floor(r * l.length)] : null); const es = s.es; let res = null;
      if (kind === 'move' && leaf.length) res = es.commit(sc, pick(leaf, r1).id, Math.round(r2 * 80 - 40), Math.round(r3 * 80 - 40));
      else if (kind === 'resize') { const e = pick(leaf.filter((x) => x.world.w / 12700 > 25 && x.world.h / 12700 > 25 && x.kind !== 'line'), r1); if (e) res = es.commitResize(sc, e.id, { w: e.world.w / 12700 + Math.round(r2 * 40), h: e.world.h / 12700 + Math.round(r3 * 40), tx: Math.round(r4 * 6), ty: 0 }); }
      else if (kind === 'style') { const e = pick(leaf.filter((x) => x.tag === 'sp' && x.kind === 'shape' && x.style && x.style.fill && x.style.fill.type !== 'image'), r1); if (e) res = es.commitStyle(sc, e.id, { fill: { hex: ['FF0000', '00FF00', '0000FF', '123456'][Math.floor(r2 * 4)] } }); }
      else if (kind === 'text') { const e = pick(leaf.filter((x) => x.tag === 'sp' && x.kind === 'shape' && x.text && x.text.paras.some((p) => p.runs.some((r) => !r.br && r.text)) && !x.added), r1); if (e) { let p = -1; let r = -1; e.text.paras.forEach((pp, pi) => pp.runs.forEach((rr, ri) => { if (p < 0 && !rr.br && rr.text) { p = pi; r = ri; } })); res = es.commitText(sc, e.id, { paras: [{ p, runs: [{ r, text: `T${step}` }] }] }); } }
      else if (kind === 'delete') { const e = pick(live.filter((x) => !x.added), r1); if (e) res = es.deleteNative(sc, e.id); }
      else if (kind === 'dup') { const e = pick(live, r1); if (e) res = es.duplicateElement(sc, e.id); }
      else if (kind === 'add') res = es.addElement(sc, KINDS[Math.floor(r1 * KINDS.length)]);
      else if (kind === 'addtext') es.history.run('Add text box with text', () => { const a = es.addElement(sc, 'textbox'); if (a.ok) es.setAddedText(a.id, [`Box ${step}`]); res = a; });
      else if (kind === 'reorder') { const e = pick(live, r1); if (e) res = es.reorderElement(sc, e.id, ['front', 'back', 'forward', 'backward'][Math.floor(r2 * 4)]); }
      else if (kind === 'remove') { const e = pick(added, r1); if (e) res = es.removeAdded(e.id); }
      else if (kind === 'undo') res = es.history.undo(); else if (kind === 'redo') res = es.history.redo();
      out.push({ res: res && typeof res === 'object' ? { ok: res.ok, reason: res.reason, id: res.id, ids: res.box && res.box.ids, rels: res.box && res.box.rels ? res.box.rels.map((x) => x.rid) : undefined } : res, sig: sig(es), rels: res && res.ok && res.box && res.box.rels ? res.box.rels.map((x) => Number(String(x.rid).replace(/\D/g, ''))) : [], made: res && res.ok && res.id && ['add', 'addtext', 'dup'].includes(kind) ? res.id : null, s });
    }
    // ids minted on this step. E1 side: never one it minted before, and always above everything it minted before on that part. E0 side: remember whether it went backwards (reissued an id,
    // or fell back below an id it had issued: the highest was removed), which is exactly what the ledger forbids.
    const num = (id) => Number(String(id).split('#').pop()); const partOf = (id) => String(id).split('#')[0];
    let backwards = false;
    if (out[1].made) {
      const high = S[1].high || (S[1].high = new Map()); const p = partOf(out[1].made); const n = num(out[1].made);
      if (S[1].seen.has(out[1].made) || n <= (high.get(p) || 0)) { dupMade++; bad++; notes.push(`run ${run} step ${step}: the E1 tree made ${out[1].made} again or below an id it made before`); }
      S[1].seen.add(out[1].made); high.set(p, Math.max(high.get(p) || 0, n));
    }
    if (out[0].made) {
      const high = S[0].high || (S[0].high = new Map()); const p = partOf(out[0].made); const n = num(out[0].made);
      backwards = S[0].seen.has(out[0].made) || n <= (high.get(p) || 0);
      S[0].seen.add(out[0].made); high.set(p, Math.max(high.get(p) || 0, n));
    }
    const relCheck = (si) => { const high = S[si].relHigh || (S[si].relHigh = new Map()); const o = out[si]; if (!o.rels.length) return false; const p = o.made ? partOf(o.made) : '?'; const top = high.get(p) || 0; const back = o.rels.some((n) => n <= top); high.set(p, Math.max(top, ...o.rels)); return back; };
    if (relCheck(1)) { dupMade++; bad++; notes.push(`run ${run} step ${step}: the E1 tree made a relationship id again or below an earlier one`); }
    if (relCheck(0)) backwards = true;
    const reuseInA = backwards;
    if (JSON.stringify(out[0].res) === JSON.stringify(out[1].res) && out[0].sig === out[1].sig) { compared++; continue; }
    if (reuseInA) { explained++; diverged = true; continue; } // the intended difference: the E0 tree reissued an id
    bad++; notes.push(`run ${run} (${file}) step ${step} ${kind}: E0 ${JSON.stringify(out[0].res)} / E1 ${JSON.stringify(out[1].res)}`); diverged = true;
  }
}
console.log(`runs ${RUNS} x up to ${STEPS} steps on ${FIX.join(', ')}`);
console.log(`steps identical in both trees: ${compared}; runs that ended at the first id the E0 tree reissued (intended difference): ${explained}; unexplained differences: ${bad}; ids the E1 tree made again or below an earlier one: ${dupMade}`);
for (const n of notes.slice(0, 10)) console.log('FAIL   ' + n);
console.log(`\n${bad === 0 ? 'PASS' : 'FAIL'}`);
process.exit(bad === 0 ? 0 : 1);
