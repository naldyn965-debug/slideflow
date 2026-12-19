// E1 test: identity (js/model/identity.js, the id ledger in the edit-state) and the Effective Document State (js/model/effective.js). Node only, no browser.
// Parts: (A) identity.js on its own (no DOM); (B) the ledger inside the edit-state, on plain scenes (no DOM); (C)+(D) real decks: ids of copies, the effective state against
// the accessors the renderer and the panels use, immutability of the file, determinism, diff, manifest, headless use. Parts C and D need a DOM (jsdom after `npm i`; without one they print SKIPPED).
// Run: node tests/e1-identity.mjs       (FOOD_PPTX=/path/FOOD.pptx adds the FOOD deck to part D)
import { readFileSync, readdirSync, existsSync, mkdtempSync, mkdirSync, cpSync, writeFileSync, appendFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { createRequire } from 'node:module';
import { createHash } from 'node:crypto';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
let pass = 0; let fail = 0; const skipped = [];
const ok = (c, m, extra) => { if (c) pass++; else { fail++; console.log(`FAIL   ${m}${extra !== undefined ? '  -> ' + JSON.stringify(extra).slice(0, 400) : ''}`); } };
const same = (a, b) => JSON.stringify(a) === JSON.stringify(b);
const throws = (f) => { try { f(); return false; } catch { return true; } };
const src = (f) => readFileSync(path.join(ROOT, f), 'utf8');
const mod = (f) => import(pathToFileURL(path.join(ROOT, f)));
const bare = (t) => t.replace(/\/\*[\s\S]*?\*\//g, '').replace(/\/\/.*$/gm, '').replace(/'(?:[^'\\\n]|\\.)*'/g, "''").replace(/`(?:[^`\\]|\\.)*`/g, '``');
const prng = (seed) => { let s = seed >>> 0; return () => { s = (Math.imul(s, 1664525) + 1013904223) >>> 0; return s / 4294967296; }; };

const I = await mod('js/model/identity.js');
const ES = await mod('js/model/edit-state.js');

// ---------- (A) identity.js ----------
{
  ok(same(I.parseId('ppt/slides/slide1.xml#12'), { kind: 'xml', part: 'ppt/slides/slide1.xml', xmlId: 12, suffix: '' }), 'parseId: an id of the file');
  ok(I.parseId('p#7~2').suffix === '~2' && I.parseId('p#7~2').xmlId === 7, 'parseId: a repeated id made unique (~2)');
  ok(same(I.parseId('ppt/slides/slide2.xml@0/3'), { kind: 'path', part: 'ppt/slides/slide2.xml', path: '0/3' }), 'parseId: an element without an id in the file (path id)');
  ok([null, undefined, 5, '', 'nohash', '#3', 'p#'].every((x) => I.parseId(x) === null), 'parseId: anything else is null');
  ok(I.makeId('p', 9) === 'p#9' && I.parseId(I.makeId('ppt/slides/slide3.xml', 41)).xmlId === 41, 'makeId and parseId agree');

  const L = I.createIdLedger();
  ok(L.next('p') === 1 && L.high('p') === 0 && !L.wasIssued('p', 1), 'an empty ledger starts at 1');
  ok(L.next('p', 11) === 12, 'next() is above the ids the slide has now');
  L.issue('p', 12); L.issue('p', 5);
  ok(L.high('p') === 12 && L.wasIssued('p', 5) && L.wasIssued('p', 12) && !L.wasIssued('p', 6), 'issue() remembers exactly the numbers issued');
  ok(L.next('p', 3) === 13 && L.next('p', 40) === 41, 'next() is above the highest number ever issued AND above the slide floor');
  ok(L.next('q', 0) === 1 && L.high('q') === 0, 'parts are independent');
  ok([0, -1, 1.5, NaN, '3', null, 2 ** 31].every((n) => throws(() => L.issue('p', n))) && throws(() => L.issue('', 3)) && throws(() => L.issue(5, 3)), 'bad numbers and bad parts are refused');
  ok(L.high('p') === 12, 'a refused number changed nothing');
  L.issueRel('p', 9); ok(L.relHigh('p') === 9 && L.nextRel('p', 2) === 10 && L.relHigh('q') === 0, 'relationship ids have their own ledger');
  const snap = L.snapshot(); snap.shapes.p.push(999); snap.shapes.z = [1];
  ok(L.high('p') === 12 && L.high('z') === 0, 'a snapshot is a copy: changing it changes nothing');
  const L2 = I.createIdLedger(L.snapshot());
  ok(same(L2.snapshot(), L.snapshot()) && L2.next('p', 0) === 13 && L2.wasIssued('p', 5), 'a ledger rebuilt from a snapshot is the same ledger');
  ok(same(JSON.parse(JSON.stringify(L.snapshot())), L.snapshot()) && same(L.snapshot().shapes.p, [5, 12]), 'a snapshot is plain, sorted, JSON-safe data');
  ok([{}, { schema: 2, shapes: {}, rels: {} }, { schema: 1, shapes: [], rels: null }, { schema: 1, shapes: { p: 'x' }, rels: {} }, { schema: 1, shapes: { p: [0] }, rels: {} }, 'x', 5].every((s) => throws(() => I.createIdLedger(s))), 'a bad snapshot is refused, never half read');

  const fp = I.elementFingerprint;
  const a = { kind: 'shape', tag: 'sp', name: 'Title 1', ph: { type: 'title', idx: null }, geom: 'rect', text: { paras: [{ runs: [{ text: 'Hello  world' }] }] }, xfrm: { x: 1 } };
  ok(fp(a).hash === fp({ ...a, xfrm: { x: 99999 }, world: { cx: 5 }, style: { fill: 'red' } }).hash, 'a fingerprint ignores position, size and style (an edit does not change it)');
  ok(fp(a).hash === fp({ ...a, text: { paras: [{ runs: [{ text: ' Hello world ' }] }] } }).hash, 'a fingerprint ignores whitespace differences in the text');
  ok(fp(a).hash !== fp({ ...a, name: 'Title 2' }).hash && fp(a).hash !== fp({ ...a, geom: 'ellipse' }).hash && fp(a).hash !== fp({ ...a, text: { paras: [{ runs: [{ text: 'Other' }] }] } }).hash && fp(a).hash !== fp({ ...a, kind: 'image' }).hash, 'a fingerprint changes with name, geometry, text and kind');
  ok(/^[0-9a-f]{8}$/.test(fp(a).hash) && typeof fp(null).hash === 'string', 'a fingerprint is 8 hex digits and never throws');

  const E = (id, name, over = {}) => ({ id, part: id.split('#')[0], origin: 'file', kind: 'shape', tag: 'sp', name, parentId: null, fp: fp({ kind: 'shape', tag: 'sp', name }), ...over });
  const old = [E('s#2', 'A'), E('s#3', 'B'), E('s#4', 'C'), E('s#5', 'C'), E('s#6', 'D')];
  const M = I.buildManifest(old, { deck: 'x' });
  ok(M.kind === 'sf-identity-manifest' && M.schema === 1 && M.count === 5 && M.entries[0].xmlId === 2 && M.entries[4].order === 4 && M.meta.deck === 'x' && same(JSON.parse(JSON.stringify(M)), M), 'buildManifest: plain data with order and xml ids');
  let r = I.matchIdentity(M, old);
  ok(r.matched.length === 5 && r.matched.every((x) => x.by === 'id' && !x.drift) && !r.missing.length && !r.appeared.length && !r.ambiguous.length, 'the same deck: everything matches by id');
  r = I.matchIdentity(M, [E('s#2', 'A'), E('s#3', 'B-edited'), E('s#4', 'C'), E('s#5', 'C'), E('s#6', 'D')]);
  ok(r.matched.find((x) => x.from === 's#3').drift === true && r.matched.filter((x) => x.drift).length === 1, 'the same id with another fingerprint matches by id and is marked as drift');
  const renumbered = [E('s#12', 'A'), E('s#13', 'B'), E('s#14', 'C'), E('s#15', 'C'), E('s#16', 'D'), E('s#17', 'NEW')];
  r = I.matchIdentity(M, renumbered);
  ok(r.matched.length === 5 && r.matched.filter((x) => x.by === 'fingerprint').length === 3 && r.matched.filter((x) => x.by === 'fingerprint-order').length === 2, 'ids rewritten by another program: unique fingerprints match, alike elements are paired in order');
  ok(r.matched.find((x) => x.from === 's#2').to === 's#12' && r.matched.find((x) => x.from === 's#4').by === 'fingerprint-order' && same(r.appeared, ['s#17']) && !r.missing.length, 'the new element is reported as appeared, nothing is invented');
  r = I.matchIdentity(M, [E('s#12', 'A'), E('s#14', 'C')]);
  ok(same([...r.missing].sort(), ['s#3', 's#6']), 'elements that vanished are reported as missing, never matched by guess');
  ok(r.ambiguous.length === 1 && r.ambiguous[0].from.length === 2 && r.ambiguous[0].to.length === 1 && !r.matched.some((x) => x.from === 's#4' || x.from === 's#5'), 'two alike elements and one candidate: ambiguous, neither is matched');
  ok(I.matchIdentity(M, [E('s#2', 'A', { kind: 'image', fp: fp({ kind: 'image', tag: 'pic', name: 'A' }) })]).matched.length === 0, 'the same id with another kind is not the same element');
  ok(throws(() => I.matchIdentity({}, [])) && throws(() => I.matchIdentity({ kind: 'sf-identity-manifest', schema: 9, entries: [] }, [])), 'a bad manifest is refused');
  const code = bare(src('js/model/identity.js'));
  ok(!/^import /m.test(code) && !/\b(document|window|localStorage|sessionStorage|fetch|XMLHttpRequest|DOMParser|indexedDB|firebase|Date\.now|Math\.random)\b/.test(code), 'identity.js has no imports, no DOM, no storage, no network, no clock and no randomness');
}

// ---------- (B) the ledger in the edit-state, on plain scenes ----------
{
  const scene = (part, ids) => ({ part, width: 9144000, height: 6858000, byId: new Map(ids.map((n) => [`${part}#${n}`, {}])) });
  const idsOf = (es) => es.listAdded().map((x) => x.id);
  let es = ES.createEditState(); const s1 = scene('p', [1, 2, 3, 4]);
  const a = es.addElement(s1, 'rect'); const b = es.addElement(s1, 'rect'); const c = es.addElement(s1, 'ellipse');
  ok(a.id === 'p#5' && b.id === 'p#6' && c.id === 'p#7', 'compatibility: the first ids are the highest id of the slide + 1, as before');
  es.removeAdded(a.id); ok(es.addElement(s1, 'rect').id === 'p#8', 'compatibility (elements.mjs): after a removal the next id is above every id in use');
  es = ES.createEditState(); const x1 = es.addElement(s1, 'rect').id; const x2 = es.addElement(s1, 'rect').id;
  ok(es.removeAdded(x2), 'setup: the element with the highest id is removed');
  const x3 = es.addElement(s1, 'rect').id;
  ok(x3 !== x2 && Number(x3.split('#')[1]) > Number(x2.split('#')[1]), 'E1: the id of a removed element is NOT issued again', [x2, x3]);
  ok(es.wasIssued(x2) && es.wasIssued(x1) && es.wasIssued(x3) && !es.wasIssued('p#99') && !es.wasIssued('p#1~2') && !es.wasIssued('nope'), 'wasIssued() knows removed ids as well as live ones');
  const ledger0 = JSON.stringify(es.idLedger());
  es.history.undo(); es.history.undo(); es.history.undo(); es.history.redo();
  ok(JSON.stringify(es.idLedger()) === ledger0, 'Undo and Redo never take a number back: the ledger is not part of the history');
  es.history.undo(); const x4 = es.addElement(s1, 'rect').id;
  ok(Number(x4.split('#')[1]) > Number(x3.split('#')[1]), 'E1: a new element after an Undo gets a new id', [x3, x4]);
  es.clear(); const x5 = es.addElement(s1, 'rect').id;
  ok(Number(x5.split('#')[1]) > Number(x4.split('#')[1]) && es.listAdded().length === 1, 'E1: clear() empties the content but not the ledger');
  const keep = es.history.undoCount; es.history.undo(); es.history.redo();
  ok(es.getAdded(x5) && es.history.undoCount === keep, 'Undo then Redo (nothing in between) brings the same element back with the same id');

  es = ES.createEditState(); const p2 = scene('q', [1]);
  ok(es.addElement(s1, 'rect').id === 'p#5' && es.addElement(p2, 'rect').id === 'q#2', 'slides have their own numbers');
  es.removeAdded('q#2'); ok(es.addElement(s1, 'rect').id === 'p#6' && es.addElement(p2, 'rect').id === 'q#3', 'a removal on one slide changes nothing on another, and still is not reissued');

  const seeded = ES.createEditState({ idLedger: { schema: 1, shapes: { p: [60] }, rels: {} } });
  ok(seeded.addElement(s1, 'rect').id === 'p#61' && same(seeded.idLedger().shapes.p, [60, 61]), 'an edit-state made with a saved ledger continues above it');
  ok(throws(() => ES.createEditState({ idLedger: { schema: 7 } })), 'an edit-state refuses a bad saved ledger');
  const copy = es.idLedger(); copy.shapes.p.push(1000); ok(!es.wasIssued('p#1000') && es.idLedger().shapes.p.indexOf(1000) < 0, 'idLedger() hands out a copy');
  const v0 = es.version; es.idLedger(); es.wasIssued('p#1'); ok(es.version === v0, 'reading the ledger does not change the content version');

  // a long seeded run: every id ever made is unique and, on a slide, strictly increasing
  const rnd = prng(20261215); es = ES.createEditState(); const made = []; const sc = scene('r', [1, 2, 3]);
  for (let n = 0; n < 600; n++) {
    const k = rnd();
    if (k < 0.4) { const r = es.addElement(sc, ['rect', 'ellipse', 'textbox', 'line'][Math.floor(rnd() * 4)]); if (r.ok) made.push(r.id); }
    else if (k < 0.62) { const l = idsOf(es); if (l.length) es.removeAdded(l[Math.floor(rnd() * l.length)]); }
    else if (k < 0.82) es.history.undo(); else if (k < 0.95) es.history.redo(); else if (rnd() < 0.5) es.clear();
  }
  const nums = made.map((i) => Number(i.split('#')[1]));
  ok(made.length > 100 && new Set(made).size === made.length, `600 random operations made ${made.length} elements: no id was made twice`);
  ok(nums.every((n, i) => i === 0 || n > nums[i - 1]), 'ids made on one slide only ever go up');
  ok(made.every((i) => es.wasIssued(i)), 'every id that was made is in the ledger');
}

// ---------- DOM for the parts that read real decks ----------
let haveDom = !!(globalThis.DOMParser && globalThis.XMLSerializer && globalThis.JSZip);
if (!haveDom) {
  try {
    const { JSDOM } = createRequire(import.meta.url)('jsdom'); const w = new JSDOM('').window;
    globalThis.DOMParser ||= w.DOMParser; globalThis.XMLSerializer ||= w.XMLSerializer; globalThis.Node ||= w.Node;
    const m = { exports: {} }; new Function('module', 'exports', src('vendor/jszip.min.js'))(m, m.exports); globalThis.JSZip = m.exports; haveDom = true;
  } catch (e) { skipped.push(`parts C and D (copies, effective state on real decks): no DOM available (${String(e.message).split('\n')[0]}); run \`npm i\` first`); }
}

if (haveDom) {
  const { parsePptx } = await mod('js/pptx/parser.js'); const { buildScene: build0 } = await mod('js/model/scene.js'); const { resolveScene } = await mod('js/model/resolve.js'); const EF = await mod('js/model/effective.js');
  const buildScene = async (parsed, i, o) => { const sc = await build0(parsed, i, o); await resolveScene(sc); return sc; }; // (what the renderer does before it draws)
  const load = async (f) => parsePptx(new Uint8Array(readFileSync(path.join(ROOT, 'tests/fixtures', f))));
  const sceneOf = (parsed, i, es) => buildScene(parsed, i, es ? EF.sceneInputs(es, parsed.slides[i].part) : {});
  const deckFiles = readdirSync(path.join(ROOT, 'tests/fixtures')).filter((f) => f.endsWith('.pptx')).sort();
  const decks = []; for (const f of deckFiles) { try { decks.push([f, await load(f)]); } catch { /* the deliberately broken decks are rejected by the parser */ } }
  const lead = new Map(decks);
  if (process.env.FOOD_PPTX && existsSync(process.env.FOOD_PPTX)) decks.push(['FOOD', await parsePptx(new Uint8Array(readFileSync(process.env.FOOD_PPTX)))]); else skipped.push('FOOD deck not set (FOOD_PPTX): the FOOD deck was not part of the effective-state checks');
  ok(decks.length >= 40, `${decks.length} decks parse`);

  // ---------- (C) ids on real decks ----------
  {
    const N = lead.get('n4-duplicate.pptx'); let all = 0; let bad = 0; let diff = 0;
    for (const [, parsed] of decks) for (let i = 0; i < parsed.slides.length; i++) {
      const s1 = await sceneOf(parsed, i); const s2 = await sceneOf(parsed, i); const mine = s1.all.filter((e) => e.origin === 'slide').map((e) => e.id);
      all += mine.length; if (new Set(mine).size !== mine.length || mine.some((id) => !I.parseId(id))) bad++; if (!same(mine, s2.all.filter((e) => e.origin === 'slide').map((e) => e.id))) diff++;
    }
    ok(all > 500 && bad === 0, `backward compatibility: ${all} element ids on ${decks.length} decks are unique and have the format of the file (${bad} slides with a problem)`);
    ok(diff === 0, 'a scene built twice gives the same ids');
    const es = ES.createEditState(); const sc0 = await sceneOf(N, 0, es);
    const before = sc0.all.filter((e) => e.origin === 'slide').map((e) => e.id);
    es.addElement(sc0, 'rect'); es.commit(sc0, before[0], 5, 5); const sc1 = await sceneOf(N, 0, es);
    ok(same(sc1.all.filter((e) => e.origin === 'slide' && !e.added).map((e) => e.id), before), 'the ids of the elements of the file do not change when elements are made or edited');

    const es2 = ES.createEditState(); const sA = await sceneOf(N, 0, es2); const target = sA.all.find((e) => e.kind === 'image' && e.origin === 'slide' && !e.deleted && !e.hidden);
    const r1 = es2.duplicateNative(sA, target.id); ok(r1.ok && r1.box.rels.length >= 1, 'a copy of a picture holds a relationship of its own', r1.reason);
    es2.removeAdded(r1.id); const sB = await sceneOf(N, 0, es2); const r2 = es2.duplicateNative(sB, target.id);
    const n1 = Number(r1.id.split('#')[1]); const n2 = Number(r2.id.split('#')[1]);
    ok(r2.ok && n2 > n1 && r2.id !== r1.id, 'E1: a copy made after the previous copy was removed gets a new shape id', [r1.id, r2.id]);
    const rid = (r) => Number(r.box.rels[0].rid.replace(/\D/g, ''));
    ok(rid(r2) > rid(r1), 'E1: ... and a new relationship id', [r1.box.rels[0].rid, r2.box.rels[0].rid]);
    ok(es2.wasIssued(r1.id) && es2.wasIssued(r2.id) && es2.idLedger().rels['ppt/slides/slide1.xml'].includes(rid(r1)), 'both are in the ledger');
    const es3 = ES.createEditState(); const sG = await sceneOf(N, 1, es3); const gr = sG.all.find((e) => e.kind === 'group' && e.origin === 'slide' && !e.deleted && !e.hidden && e.childIds.length >= 2);
    const c1 = es3.duplicateNative(sG, gr.id); es3.removeAdded(c1.id); const c2 = es3.duplicateNative(await sceneOf(N, 1, es3), gr.id);
    ok(c1.ok && c2.ok && Math.min(...c2.box.ids) > Math.max(...c1.box.ids), 'E1: a copy of a group after its earlier copy was removed: every new shape id is above every id of the removed copy', [c1.box.ids, c2.box.ids]);
    const es4 = ES.createEditState(); const sD = await sceneOf(N, 0, es4); const top = [...sD.all].filter((e) => e.origin === 'slide').sort((a, b) => Number(b.xmlId) - Number(a.xmlId))[0];
    const del = es4.deleteNative(sD, top.id); const mk = es4.addElement(await sceneOf(N, 0, es4), 'rect');
    ok(del.ok && mk.ok && Number(mk.id.split('#')[1]) > Number(top.xmlId), 'compatibility (native-delete): after deleting the element with the highest id the next new element is above it');
  }

  // ---------- (D) the effective state ----------
  const live = (sc) => sc.all.filter((e) => e.origin === 'slide' && !e.deleted);
  const toStr = (b) => (b ? JSON.stringify(b) : '');
  const rendered = src('js/ui/rendered.js'); const effSrc = src('js/model/effective.js');

  { // no edits
    let bad = 0; let n = 0; let frozenBad = 0; let jsonBad = 0;
    for (const [, parsed] of decks) {
      const es = ES.createEditState(); const doc = await EF.effectiveDocument(parsed, es);
      for (const s of doc.slides) {
        const sc = await sceneOf(parsed, s.index, es); const L = live(sc);
        if (s.elements.length !== L.length || s.counts.live !== L.length || s.removed.length) bad++;
        for (const e of s.elements) { n++; const o = sc.byId.get(e.id); if (!o || e.origin !== 'file' || e.edited.moved || e.edited.text || e.z !== o.z || (e.box && o.world && (e.box.cx !== o.world.cx || e.box.w !== o.world.w))) bad++; if (!Object.isFrozen(e) || !Object.isFrozen(e.edited)) frozenBad++; }
      }
      try { if (!JSON.parse(JSON.stringify(doc)).slides) jsonBad++; } catch { jsonBad++; }
      if (!Object.isFrozen(doc) || !Object.isFrozen(doc.slides) || !Object.isFrozen(doc.ids)) frozenBad++;
    }
    ok(n > 500 && bad === 0, `without edits the effective state of ${decks.length} decks is the file: ${n} elements, same count, same z, same box, all 'file' (${bad} differences)`);
    ok(frozenBad === 0 && jsonBad === 0, 'the state is deeply frozen and JSON-safe data');
    const N = lead.get('n4-duplicate.pptx'); const es = ES.createEditState(); const d1 = await EF.effectiveDocument(N, es); const d2 = await EF.effectiveDocument(N, es);
    ok(d1 === d2 && EF.effectiveSignature(d1) === EF.effectiveSignature(await EF.effectiveDocument(N, es, { fresh: true })), 'the same content gives the same object and the same signature, also when built again');
    const first = d1.slides[0].elements[0]; let mut = false; try { 'use strict'; first.name = 'x'; mut = first.name === 'x'; } catch { mut = false; }
    ok(!mut, 'a consumer cannot change the state');
    ok(Object.values(d1.index).length === d1.slides.reduce((a, s) => a + s.elements.length, 0) && d1.slides.every((s) => s.elements.every((e, k) => EF.getEffective(d1, e.id) === e && d1.index[e.id][1] === k)) && EF.getEffective(d1, 'nope#1') === null, 'index and getEffective find every element');
    ok(JSON.stringify(d1).indexOf('"el"') < 0 && !/\[object/.test(JSON.stringify(d1)), 'no XML node is part of the state');
  }

  { // edits are applied, and agree with the accessors the renderer and the panels use
    const N = lead.get('n4-duplicate.pptx'); const es = ES.createEditState(); const D0 = await EF.effectiveDocument(N, es);
    const sc = await sceneOf(N, 0, es); const hasTxt = (e) => e.kind === 'shape' && e.world && e.origin === 'slide' && !e.deleted && !e.hidden && e.tag === 'sp' && e.text && e.text.paras.some((p) => p.runs.some((r) => !r.br && r.text));
    let sh = sc.all.find(hasTxt); let shSc = sc; for (let i = 1; !sh && i < N.slides.length; i++) { shSc = await sceneOf(N, i, es); sh = shSc.all.find(hasTxt); }
    const t = sc.all.find((e) => e.kind === 'shape' && e.world && e.origin === 'slide' && !e.deleted);
    const mv = es.commit(sc, t.id, 10, 5); const g0 = EF.getEffective(D0, t.id); const D1 = await EF.effectiveDocument(N, es); const g1 = EF.getEffective(D1, t.id);
    ok(mv.ok && g1.edited.moved && g1.box.cx === g0.box.cx + 10 * 12700 && g1.box.cy === g0.box.cy + 5 * 12700 && g1.box.w === g0.box.w, 'a move shows in the box (points to EMU) and in the frame', [g0.box, g1.box]);
    const f = es.frame(t.id); ok(f && g1.frame.x === f.x && g1.frame.y === f.y && g1.frame.w === g0.frame.w, 'the frame is the accessor frame(id): own <a:off> after the edit');
    const rz = es.commitResize(sc, t.id, { w: g0.box.w / 12700 + 20, h: g0.box.h / 12700 + 10, tx: 4, ty: 2 }); const g2 = EF.getEffective(await EF.effectiveDocument(N, es), t.id);
    ok(rz.ok && g2.edited.resized && Math.abs(g2.box.w - (g0.box.w + 20 * 12700)) < 2 && g2.frame.w === es.frame(t.id).w, 'a resize shows in box and frame');
    ok(g2.bounds.w >= g2.box.w - 1 && g2.bounds.x <= g2.box.cx && g2.bounds.y <= g2.box.cy, 'bounds is the axis-aligned box of the drawn frame');
    const ro = es.commitRotation(sc, t.id, 33); const g3 = EF.getEffective(await EF.effectiveDocument(N, es), t.id);
    ok(ro.ok && g3.edited.rotated && Math.abs(g3.frame.rot - 33) < 0.01 && Math.abs(g3.box.rot - 33) < 0.01, 'a rotation shows in frame and box');
    const A = es.addElement(sc, 'rect'); const DA = await EF.effectiveDocument(N, es); const eA = EF.getEffective(DA, A.id);
    ok(A.ok && eA && eA.origin === 'added' && DA.slides[0].elements.at(-1).id === A.id, 'an added element is in the state, origin "added", on top');
    const sc2 = await sceneOf(N, 0, es); const B = es.addElement(sc2, 'ellipse'); es.reorderAdded(A.id, 'front');
    const DB = await EF.effectiveDocument(N, es); const order = DB.slides[0].elements.filter((e) => e.origin === 'added').map((e) => e.id);
    ok(same(order, es.layerOrder(sc.part)) && order.at(-1) === A.id && order[0] === B.id, 'the stacking order of added elements is the one of layerOrder()', [order, es.layerOrder(sc.part)]);
    const sc3 = await sceneOf(N, 0, es); const pic = sc3.all.find((e) => e.kind === 'image' && e.origin === 'slide' && !e.deleted && !e.hidden); const cp = es.duplicateNative(sc3, pic.id);
    const DC = await EF.effectiveDocument(N, es); const eC = EF.getEffective(DC, cp.id); ok(cp.ok && eC.origin === 'clone', 'a copy of an element of the file is in the state with origin "clone"');
    const sc4 = await sceneOf(N, 1, es); const grp = sc4.all.find((e) => e.kind === 'group' && e.origin === 'slide' && !e.deleted && !e.hidden && e.childIds.length >= 2); const gc = es.duplicateNative(sc4, grp.id);
    const DG = await EF.effectiveDocument(N, es); const unit = EF.getEffective(DG, gc.id); ok(gc.ok && unit.origin === 'clone' && unit.childIds.length >= 2 && unit.childIds.every((k) => EF.getEffective(DG, k) && EF.getEffective(DG, k).origin === 'clone'), 'the shapes inside a copy of a group are "clone" as well');
    const sc6 = await sceneOf(N, 0, es); const up = sc6.all.find((e) => e.origin === 'slide' && !e.deleted && !e.added && e.parentId == null && e.kind === 'shape' && e.world && e.id !== t.id);
    const ro2 = es.reorderElement(sc6, up.id, 'front'); const sc6b = await sceneOf(N, 0, es); const zs = es.layerZ(sc6b); const DR = await EF.effectiveDocument(N, es);
    ok(ro2.ok && zs.has(up.id) && EF.getEffective(DR, up.id).z === zs.get(up.id) && DR.slides[0].elements.filter((e) => e.origin === 'file' && e.parentId == null).at(-1).id === up.id, 'a reordered element of the file: its z is the one of layerZ() and it is drawn last among the elements of the file', [ro2, zs.get(up.id)]);
    const sc5 = await sceneOf(N, 0, es); const victim = sc5.all.find((e) => e.origin === 'slide' && !e.deleted && !e.added && e.kind === 'shape' && e.id !== t.id && e.world); const dl = es.deleteNative(sc5, victim.id);
    const DD = await EF.effectiveDocument(N, es); ok(dl.ok && !EF.getEffective(DD, victim.id) && DD.slides[0].removed.some((r) => r.id === victim.id) && same(DD.slides[0].removed.map((r) => r.id).sort(), es.deletedFor(sc.part).map((r) => r.id).sort()), 'a deleted element leaves the live list and is named in `removed` (its id stays taken)');
    ok(es.wasIssued(A.id) && DD.ids.shapes[sc.part].includes(Number(A.id.split('#')[1])), 'the state carries the ledger');

    // everything, for every element of this heavily edited state, against the accessors
    let bad = [];
    for (const s of DD.slides) {
      const scn = await sceneOf(N, s.index, es); const z = es.layerZ(scn);
      for (const e of s.elements) {
        const o = scn.byId.get(e.id); const fr = es.frame(e.id);
        if (!o) { bad.push(['phantom', e.id]); continue; }
        if (fr && (e.frame.x !== fr.x || e.frame.y !== fr.y)) bad.push(['frame', e.id]);
        if (e.z !== (z.has(e.id) ? z.get(e.id) : o.z)) bad.push(['z', e.id]);
        if (o.text && !same(e.text, JSON.parse(JSON.stringify(es.effectiveStyledText(o))))) bad.push(['text', e.id]);
        if (e.edited.moved !== !!es.get(e.id) || e.edited.resized !== es.hasResize(e.id) || e.edited.text !== es.hasText(e.id) || e.edited.style !== es.hasStyle(e.id) || e.edited.rotated !== es.hasRotation(e.id)) bad.push(['flags', e.id]);
      }
      const zs = s.elements.map((e) => e.z); if (!zs.every((v, k) => k === 0 || v >= zs[k - 1])) bad.push(['order', s.index]);
      const lv = live(scn).map((e) => e.id).sort(); if (!same(lv, s.elements.map((e) => e.id).sort())) bad.push(['loss', s.index]);
    }
    ok(bad.length === 0, 'against the accessors (frame, z, effectiveStyledText, flags, order): no element differs, none is lost or invented', bad.slice(0, 4));
  }


  { // text and style edits, on a deck that has text and solid fills
    const S = lead.get('p326a-styles.pptx') || lead.get('p321-selection.pptx'); const es = ES.createEditState(); let tDone = 0; let sDone = 0; let tBad = 0; let sBad = 0; let stDone = 0; let stBad = 0;
    for (let i = 0; i < S.slides.length; i++) {
      const sc = await sceneOf(S, i, es);
      const t = sc.all.find((e) => e.kind === 'shape' && e.tag === 'sp' && e.world && e.origin === 'slide' && !e.deleted && !e.hidden && e.text && e.text.paras.some((p) => p.runs.some((r) => !r.br && r.text)) && !es.hasText(e.id));
      if (t) { let p = -1; let r = -1; t.text.paras.forEach((pp, pi) => pp.runs.forEach((rr, ri) => { if (p < 0 && !rr.br && rr.text) { p = pi; r = ri; } })); const res = es.commitText(sc, t.id, { paras: [{ p, runs: [{ r, text: 'EDITED' }] }] }); if (res.ok) { tDone++; const g = EF.getEffective(await EF.effectiveDocument(S, es), t.id); const acc = es.effectiveStyledText((await sceneOf(S, i, es)).byId.get(t.id)); if (!(g.edited.text && g.plain.includes('EDITED') && same(g.text, JSON.parse(JSON.stringify(acc))))) tBad++; } }
      const f = sc.all.find((e) => e.kind === 'shape' && e.tag === 'sp' && e.style && e.style.fill && e.style.fill.type === 'solid' && e.origin === 'slide' && !e.deleted && !es.hasStyle(e.id));
      if (t && es.hasText(t.id) && !es.hasStyle(t.id)) { const st = es.commitStyle(sc, t.id, { text: { color: 'FF0000' } }); if (st.ok) { const o = (await sceneOf(S, i, es)).byId.get(t.id); const g = EF.getEffective(await EF.effectiveDocument(S, es), t.id); stBad += (same(g.text, JSON.parse(JSON.stringify(es.effectiveStyledText(o)))) && !same(g.text, JSON.parse(JSON.stringify(es.effectiveText(o)))) && g.edited.style) ? 0 : 1; stDone++; } }
      if (f) { const res = es.commitStyle(sc, f.id, { fill: { hex: '123456' } }); if (res.ok) { sDone++; const g = EF.getEffective(await EF.effectiveDocument(S, es), f.id); if (!(g.edited.style && g.style.fill.hex === '123456' && same(g.style, JSON.parse(JSON.stringify(es.effectiveStyle((await sceneOf(S, i, es)).byId.get(f.id))))))) sBad++; } }
    }
    ok(tDone >= 1 && tBad === 0, `a text edit shows in the state, in \`text\` and \`plain\`, and equals the accessor effectiveStyledText (${tDone} edits)`);
    ok(stDone >= 1 && stBad === 0, `a text style edit (colour) shows in \`text\`: it equals effectiveStyledText and differs from the text edit alone (${stDone} edits)`);
    ok(sDone >= 1 && sBad === 0, `a style edit shows in \`style\` and equals the accessor effectiveStyle (${sDone} edits)`);
  }

  { // immutability of the file, determinism, replay
    const N = await load('n4-duplicate.pptx'); const raw = readFileSync(path.join(ROOT, 'tests/fixtures/n4-duplicate.pptx')); const hash = (b) => createHash('sha256').update(b).digest('hex');
    const snapDocs = async (parsed) => { const out = []; for (let i = 0; i < parsed.slides.length; i++) { const sc = await buildScene(parsed, i, {}); out.push(new XMLSerializer().serializeToString(sc.doc)); } return hash(out.join('\n')); };
    const partsHash = async (z) => { const h = createHash('sha256'); for (const n of Object.keys(z.files).sort()) { const f = z.files[n]; h.update(n); if (!f.dir) h.update(Buffer.from(await f.async('uint8array'))); } return h.digest('hex'); };
    ok(N.zip && Object.keys(N.zip.files).length > 20, 'setup: the parsed deck exposes its package parts');
    const before = await snapDocs(N); const parts0 = await partsHash(N.zip);
    const es = ES.createEditState(); const rnd = prng(77); const sigs = [];
    const ops = async () => {
      for (let step = 0; step < 50; step++) {
        const i = Math.floor(rnd() * N.slides.length); const sc = await sceneOf(N, i, es); const lv = live(sc).filter((e) => e.world && !e.hidden && e.kind !== 'alt' && !String(e.id).includes('~')); const pick = () => lv[Math.floor(rnd() * lv.length)];
        const k = Math.floor(rnd() * 8);
        if (k === 0 && lv.length) es.commit(sc, pick().id, Math.round(rnd() * 40), Math.round(rnd() * 40)); else if (k === 1) es.addElement(sc, 'rect'); else if (k === 2 && lv.length) es.duplicateElement(sc, pick().id);
        else if (k === 3) { const a = lv.filter((e) => e.added); if (a.length) es.removeAdded(a[0].id); } else if (k === 4) { const d = lv.filter((e) => !e.added && e.kind !== 'group'); if (d.length && rnd() < 0.3) es.deleteNative(sc, d[0].id); }
        else if (k === 5 && lv.length) es.reorderElement(sc, pick().id, ['front', 'back', 'forward', 'backward'][Math.floor(rnd() * 4)]); else if (k === 6) es.history.undo(); else if (k === 7) es.history.redo();
        sigs.push(EF.effectiveSignature(await EF.effectiveDocument(N, es)));
      }
    };
    const v0 = es.version; await EF.effectiveDocument(N, es); await EF.effectiveDocument(N, es, { fresh: true }); ok(es.version === v0, 'building the effective state does not change the content version');
    await ops();
    ok(hash(raw) === hash(readFileSync(path.join(ROOT, 'tests/fixtures/n4-duplicate.pptx'))) && (await snapDocs(N)) === before && (await partsHash(N.zip)) === parts0, 'the original is immutable: after 50 edits and 50 effective states the file, the parsed slide documents and the bytes of every package part are exactly as they were');
    ok(new Set(sigs).size > 10, `the signature follows the content (${new Set(sigs).size} different states in 50 steps)`);
    // undo walk: every state is reproduced exactly
    const final = EF.effectiveSignature(await EF.effectiveDocument(N, es)); const walk = [final];
    while (es.history.canUndo) { es.history.undo(); walk.push(EF.effectiveSignature(await EF.effectiveDocument(N, es))); }
    const initial = EF.effectiveSignature(await EF.effectiveDocument(ES.createEditState() && N, ES.createEditState()));
    ok(walk.at(-1) === initial, 'undoing everything gives the state of the untouched file (ADR-3 equivalence by signature)');
    while (es.history.canRedo) es.history.redo();
    ok(EF.effectiveSignature(await EF.effectiveDocument(N, es)) === final, 'redoing everything gives the final state again, exactly (ADR-1: deterministic replay)');
    // two independent edit-states, the same operations, the same state
    const run = async () => { const e = ES.createEditState(); const s0 = await sceneOf(N, 0, e); const t = live(s0).find((x) => x.kind === 'shape' && x.world); e.commit(s0, t.id, 7, 3); e.addElement(await sceneOf(N, 0, e), 'rect'); e.deleteNative(await sceneOf(N, 1, e), live(await sceneOf(N, 1, e)).find((x) => x.kind === 'shape' && x.world && !x.added).id); return EF.effectiveSignature(await EF.effectiveDocument(N, e)); };
    ok((await run()) === (await run()), 'the same operations on two edit-states give the same effective state');
  }

  { // diff, manifest, headless, consistency of consumers, preservation
    const N = lead.get('n4-duplicate.pptx'); const es = ES.createEditState(); const D0 = await EF.effectiveDocument(N, es); const sc = await sceneOf(N, 0, es);
    const lv = live(sc).filter((e) => e.kind === 'shape' && e.world && !e.hidden); const t = lv[0]; es.commit(sc, t.id, 12, 0); const a = es.addElement(sc, 'rect');
    const sc1 = await sceneOf(N, 0, es); const del = es.deleteNative(sc1, lv[1].id);
    const D1 = await EF.effectiveDocument(N, es); const df = EF.diffEffective(D0, D1);
    ok(same(df.added, [a.id]) && df.removed.includes(lv[1].id) && df.modified.some((m) => m.id === t.id && m.fields.includes('box') && m.fields.includes('frame')) && same(df.slidesTouched, [0]) && df.counts.modifiedExisting >= 1 && del.ok, 'diffEffective names what changed: the added element, the removed ones, the modified one with its fields, the slide touched', df.counts);
    ok(EF.diffEffective(D1, D1).counts.added + EF.diffEffective(D1, D1).counts.removed + EF.diffEffective(D1, D1).counts.modified === 0 && EF.diffEffective(D0, D0).slidesTouched.length === 0, 'a state against itself differs in nothing');
    const mA = EF.effectiveManifest(D0); const es2 = ES.createEditState(); const s2 = await sceneOf(N, 0, es2); es2.commit(s2, t.id, 30, 30); es2.commitResize(s2, t.id, { w: 40, h: 40, tx: 0, ty: 0 }); const mB = EF.effectiveManifest(await EF.effectiveDocument(N, es2));
    ok(mA.count === D0.slides.reduce((n, s) => n + s.elements.length, 0) && mA.entries.every((x, k) => mB.entries[k].fp.hash === x.fp.hash), 'the manifest fingerprints do not change when elements are moved or resized');
    const mt = I.matchIdentity(mA, mB.entries); ok(mt.matched.length === mA.count && mt.matched.every((x) => x.by === 'id' && !x.drift) && !mt.missing.length, 'a manifest matched against the edited state: every element by id');
    const rew = mB.entries.map((x, k) => ({ ...x, id: `${x.part}#7${String(k).padStart(4, '0')}` })); const mr = I.matchIdentity(mA, rew);
    ok(mr.matched.length + mr.ambiguous.reduce((n, a2) => n + a2.from.length, 0) + mr.missing.length === mA.count && mr.matched.length > mA.count / 2 && !mr.matched.some((x) => x.by === 'id'), 'every id rewritten: most elements are matched by fingerprint, the rest is reported (ambiguous or missing), never guessed', { matched: mr.matched.length, amb: mr.ambiguous.length, missing: mr.missing.length, of: mA.count });
    ok(mA.meta.signature === EF.effectiveSignature(D0) && mA.kind === 'sf-identity-manifest', 'the manifest carries the signature of its state');

    const H = EF.openDocument(N); const hs = await sceneOf(N, 0, H.edits); const hd0 = await H.effective(); H.edits.commit(hs, live(hs).find((e) => e.kind === 'shape' && e.world).id, 20, 20); const hd1 = await H.effective();
    ok(hd0 !== hd1 && EF.diffEffective(hd0, hd1).counts.modified === 1 && H.edits === (await mod('js/model/edit-state.js')).editStateOf(N), 'headless: openDocument() writes through the deck\'s edit-state and reads the effective state, no UI involved');

    // the consumers: one place says how a scene is built from the records
    ok(/buildScene\(parsed, i, \{ added: edits\.addedFor\(part\), deleted: edits\.deletedFor\(part\), rotations: edits\.rotationsFor\(part\) \}\)/.test(rendered) && same(Object.keys(EF.sceneInputs(es, sc.part)), ['added', 'deleted', 'rotations']), 'the renderer builds its scenes from exactly the records sceneInputs() gives (a change of either fails here)');
    ok(!/\b(document|window|localStorage|sessionStorage|fetch|XMLHttpRequest|indexedDB|firebase)\b/.test(bare(effSrc)), 'effective.js touches no DOM globals, storage or network');
    ok(same([...effSrc.matchAll(/^import .* from '([^']+)';/gm)].map((m) => m[1]).sort(), ['./edit-state.js', './identity.js', './resolve.js', './scene.js']), 'effective.js imports only scene.js, resolve.js, edit-state.js and identity.js');

    // preservation: what the editor does not understand stays in the state
    const un = []; for (let i = 0; i < N.slides.length; i++) { const s = await sceneOf(N, i); un.push(...live(s).filter((e) => e.kind === 'unknown' || e.kind === 'chart' || e.kind === 'table' || e.kind === 'alt').map((e) => e.id)); }
    const Ds = await EF.effectiveDocument(N, ES.createEditState()); const inDoc = new Set(Ds.slides.flatMap((s) => s.elements.map((e) => e.id)));
    ok(un.length >= 3 && un.every((id) => inDoc.has(id)), `charts, tables, alternate content and unknown elements are kept (${un.length} of them), with their support notes`);
    const U = lead.get('p31-unsupported.pptx'); if (U) { const DU = await EF.effectiveDocument(U, ES.createEditState()); let n = 0; for (let i = 0; i < U.slides.length; i++) n += live(await sceneOf(U, i)).length; ok(DU.slides.reduce((a, s) => a + s.elements.length, 0) === n && n > 0, 'p31-unsupported: nothing is dropped from the state'); }
  }
} else { skipped.push('E1 parts C and D were not run (see above)'); }

// ---------- (E) the E1 file boundary (needs no DOM) ----------
{
  const G = await mod('tools/e1-boundary-check.mjs'); const M = JSON.parse(src('tools/e1-e0-manifest.json'));
  const r = G.check(ROOT);
  ok(r.violations.length === 0, `tree respects the E1 boundary: ${r.violations.join(' | ')}`);
  ok(M.fileCount === 252 && r.checked === 252 && M.treeManifest === 'a8f508a5fde9ba4834bdabae1c92a8c2a61ab875a6fefc61970f6c9dd4c48523', 'the baseline manifest is the E0 tree as delivered (252 files, manifest a8f508a5...)');
  ok(r.notes.some((n) => /edit-state\.js: only the id-ledger lines/.test(n)) && r.notes.some((n) => /native-layers\.mjs: exactly one line/.test(n)), 'edit-state.js changed only in the ledger lines; native-layers.mjs in exactly one line');
  const tmp = mkdtempSync(path.join(tmpdir(), 'e1-gate-'));
  const copy = () => { const d = mkdtempSync(path.join(tmp, 'c-')); for (const f of readdirSync(ROOT)) if (!['node_modules', '.git', '.github'].includes(f)) cpSync(path.join(ROOT, f), path.join(d, f), { recursive: true }); return d; };
  const edit = (d, f, fn) => { const q = path.join(d, f); writeFileSync(q, fn(readFileSync(q, 'utf8'))); };
  const cases = [
    ['edit-state: a line that is not the ledger', (d) => appendFileSync(path.join(d, 'js/model/edit-state.js'), '\nconst unrelatedChange = 1;'), /edit-state\.js: more than the id-ledger lines changed/],
    ['edit-state: a ledger line removed (the gate allows it; the behaviour tests above catch it)', (d) => edit(d, 'js/model/edit-state.js', (t) => t.replace(/^.*ledger\.issue\(scene\.part, xmlId\);\n/m, '')), null],
    ['edit-state: an old line changed', (d) => edit(d, 'js/model/edit-state.js', (t) => t.replace('const taken = new Set(', 'const taken = new Set( ')), /edit-state\.js: more than the id-ledger lines changed/],
    ['native-layers.mjs: a second line', (d) => appendFileSync(path.join(d, 'tests/native-layers.mjs'), "\nck(true, 'x');"), /native-layers\.mjs: more than the one setup line/],
    ['protected: js/ui', (d) => appendFileSync(path.join(d, 'js/ui/rendered.js'), '\n// x'), /PROTECTED file changed: js\/ui\/rendered\.js/],
    ['protected: js/render', (d) => appendFileSync(path.join(d, 'js/render/render.js'), '\n// x'), /PROTECTED file changed: js\/render\/render\.js/],
    ['protected: js/store', (d) => appendFileSync(path.join(d, 'js/store/index.js'), '\n// x'), /PROTECTED file changed: js\/store\/index\.js/],
    ['protected: css', (d) => appendFileSync(path.join(d, 'css/styles.css'), '\n/* x */'), /PROTECTED file changed: css\/styles\.css/],
    ['protected: index.html', (d) => appendFileSync(path.join(d, 'index.html'), '\n<!-- x -->'), /PROTECTED file changed: index\.html/],
    ['protected: vercel.json', (d) => appendFileSync(path.join(d, 'vercel.json'), '\n'), /PROTECTED file changed: vercel\.json/],
    ['protected: vendor', (d) => appendFileSync(path.join(d, 'vendor/jszip.min.js'), '\n// x'), /PROTECTED file changed: vendor\/jszip\.min\.js/],
    ['frozen: history.js', (d) => appendFileSync(path.join(d, 'js/model/history.js'), '\n// x'), /frozen file changed: js\/model\/history\.js/],
    ['frozen: scene.js', (d) => appendFileSync(path.join(d, 'js/model/scene.js'), '\n// x'), /frozen file changed: js\/model\/scene\.js/],
    ['frozen: resolve.js', (d) => appendFileSync(path.join(d, 'js/model/resolve.js'), '\n// x'), /frozen file changed: js\/model\/resolve\.js/],
    ['frozen: a test of N5', (d) => appendFileSync(path.join(d, 'tests/undo-redo.mjs'), '\n// x'), /frozen file changed: tests\/undo-redo\.mjs/],
    ['new file in js/model', (d) => writeFileSync(path.join(d, 'js/model/other.js'), ''), /new file outside the allowed set: js\/model\/other\.js/],
    ['new file in js/ui', (d) => writeFileSync(path.join(d, 'js/ui/x.js'), ''), /new file outside the allowed set: js\/ui\/x\.js/],
    ['a dependency', (d) => edit(d, 'package.json', (t) => { const j = JSON.parse(t); j.devDependencies.left = '1.0.0'; return JSON.stringify(j, null, 2); }), /devDependencies changed/],
    ['a script removed', (d) => edit(d, 'package.json', (t) => { const j = JSON.parse(t); delete j.scripts['test:e0']; return JSON.stringify(j, null, 2); }), /script "test:e0" changed or removed/],
    ['a file deleted', (d) => rmSync(path.join(d, 'js/model/align.js')), /missing: js\/model\/align\.js/],
    ['allowed: docs, tools, a new e1 test, README', (d) => { writeFileSync(path.join(d, 'docs/new.md'), 'x'); writeFileSync(path.join(d, 'tools/new.mjs'), 'x'); writeFileSync(path.join(d, 'tests/e1-more.mjs'), 'x'); appendFileSync(path.join(d, 'README.md'), '\nx'); }, null],
  ];
  for (const [name, fn, want] of cases) {
    const d = copy(); fn(d); const v = G.check(d).violations;
    if (want) ok(v.some((x) => want.test(x)), `E1 gate catches: ${name} (got ${JSON.stringify(v)})`); else ok(v.length === 0, `E1 gate allows: ${name} (got ${JSON.stringify(v)})`);
  }
  rmSync(tmp, { recursive: true, force: true });
}

if (skipped.length) for (const s of skipped) console.log(`SKIPPED: ${s}`);
console.log(`\n${pass} passed, ${fail} failed`);
process.exit(fail ? 1 : 0);
