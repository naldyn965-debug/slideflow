// E2 test: Commands & Patches (js/model/patch.js, command-registry.js, command-set.js, commands.js and the two new methods of the edit-state).
// Parts: (A) patch.js on its own (no DOM); (B) the registry and the argument checker (no DOM); (C) the edit-state's contentSnapshot / applyContent and the unchanged API (no DOM); (D) static guards;
// (E) the E2 file boundary and its self-tests; (F) commands, patches, journal, undo / redo and replay on REAL decks: tests/e2-core.mjs runs in the page of headless Chromium (a real DOM, the app's own vendor/jszip), served with
// the real vercel.json headers. Without Playwright / Chromium, part F prints SKIPPED (and the runner counts that as not passed).
// Run: node tests/e2-commands.mjs     (SF_NOBROWSER=1 skips part F on purpose)
import { readFileSync, existsSync, statSync, readdirSync, mkdtempSync, cpSync, writeFileSync, appendFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import http from 'node:http';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
let pass = 0; let fail = 0; const skipped = [];
const NOSTATIC = process.env.SF_NOSTATIC === '1'; // the static source guards and the file gate are switched off in a mutation run (a mutation must then be killed by behaviour)
const ok = (c, m, extra) => { if (c) pass++; else { fail++; console.log(`FAIL   ${m}${extra !== undefined ? '  -> ' + JSON.stringify(extra).slice(0, 400) : ''}`); } };
const guard = (c, m, e) => ok(NOSTATIC || c, m, e);
const same = (a, b) => JSON.stringify(a) === JSON.stringify(b);
const throws = (f) => { try { f(); return false; } catch { return true; } };
const src = (f) => readFileSync(path.join(ROOT, f), 'utf8');
const mod = (f) => import(pathToFileURL(path.join(ROOT, f)).href);
const bare = (t) => t.replace(/\/\*[\s\S]*?\*\//g, '').replace(/\/\/.*$/gm, '').replace(/'(?:[^'\\\n]|\\.)*'/g, "''").replace(/`(?:[^`\\]|\\.)*`/g, '``');
const prng = (seed) => { let s = seed >>> 0; return () => { s = (Math.imul(s, 1664525) + 1013904223) >>> 0; return s / 4294967296; }; };
const imports = (f) => [...src(f).matchAll(/^import .* from '([^']+)';/gm)].map((m) => m[1]).sort();

const P = await mod('js/model/patch.js'); const RG = await mod('js/model/command-registry.js'); const ES = await mod('js/model/edit-state.js');

// ---------- (A) patch.js on its own ----------
{
  ok(P.PATCH_SCHEMA === 1 && P.JOURNAL_SCHEMA === 1 && P.PATCH_KIND === 'sf-patch' && P.JOURNAL_KIND === 'sf-command-journal', 'schema 1 for patches and for journals');
  ok(same(P.SLOTS, ['moves', 'resizes', 'texts', 'styles', 'added', 'deleted', 'stacks', 'rotations']) && Object.isFrozen(P.SLOTS) && Object.isFrozen(P.PATCH_MIGRATIONS) && Object.keys(P.PATCH_MIGRATIONS).length === 0, 'the eight slots; no migration exists yet (schema 1 is the first)');
  ok(P.canon({ b: 1, a: { d: undefined, c: [2, { z: 1, y: 2 }] } }) === '{"a":{"c":[2,{"y":2,"z":1}]},"b":1}', 'canon: keys sorted, undefined left out');
  ok(P.canon({ a: 1, b: undefined }) === P.canon({ b: undefined, a: 1 }) && P.canon({ a: 1 }) === P.canon({ a: 1, b: undefined }), 'canon: key order and undefined do not matter');
  ok(/^[0-9a-f]{16}$/.test(P.checksum('x')) && P.checksum('x') === P.checksum('x') && P.checksum('x') !== P.checksum('y') && P.checksum('ab') !== P.checksum('ba'), 'checksum: 16 hex digits, stable, order sensitive');

  const rec = {
    moves: (id, dx = 1, dy = 2) => ({ id, part: 'p', slideIndex: 0, parentId: null, kind: 'shape', slideDelta: { dx, dy }, localDelta: { dx: dx * 12700, dy: dy * 12700 }, origin: { x: 5, y: 6 }, position: { x: 7, y: 8 } }),
    resizes: (id, w = 10) => ({ id, part: 'p', slideFrame: { w, h: 5, tx: 0, ty: 0 }, scale: { sx: 1, sy: 1 }, origin: { x: 0, y: 0, w: 5, h: 5 }, extent: { w, h: 5 }, localShift: { dx: 0, dy: 0 }, position: { x: 0, y: 0 } }),
    rotations: (id, rot = 10) => ({ id, part: 'p', rot, origin: { rot: 0 } }), texts: (id, t = 'a') => ({ id, part: 'p', paras: [{ p: 0, runs: [{ r: 0, text: t, was: 'x' }] }] }), styles: (id, h = 'FF0000') => ({ id, part: 'p', fill: { hex: h }, was: { fill: { type: 'none' } } }),
    added: (id, n = 5) => ({ id, part: 'p', xmlId: n, kind: 'rect', name: `Rect ${n}` }), deleted: (id) => ({ id, part: 'p', role: 'target', cause: id }), stacks: (key, order = ['a', 'b']) => ({ key, part: 'p', orig: ['a', 'b'], order }),
  };
  const mkc = (o = {}) => { const c = P.emptyContent(); for (const [k, v] of Object.entries(o)) c[k] = v; return c; };
  const rnd = prng(99); const pickKeys = (n) => Array.from({ length: n }, (_, i) => `p#${i + 1}`);
  const randomContent = () => {
    const c = P.emptyContent();
    for (const slot of ['moves', 'resizes', 'rotations', 'texts', 'styles']) { const ks = pickKeys(6).filter(() => rnd() < 0.45); c[slot] = ks.map((k) => [k, rec[slot](k, Math.round(rnd() * 50))]); }
    c.added = pickKeys(6).filter(() => rnd() < 0.5).sort(() => rnd() - 0.5).map((k, i) => [k, rec.added(k, i + 1)]); c.deleted = pickKeys(6).filter(() => rnd() < 0.3).map((k) => [k, rec.deleted(k)]);
    c.stacks = ['s1', 's2', 's3'].filter(() => rnd() < 0.5).map((k) => [k, rec.stacks(k, rnd() < 0.5 ? ['a', 'b'] : ['b', 'a'])]); return c;
  };
  const mutate = (a) => {
    const c = JSON.parse(JSON.stringify(a));
    for (const slot of P.SLOTS) {
      if (rnd() < 0.4) c[slot] = c[slot].filter(() => rnd() > 0.35);
      if (rnd() < 0.4) c[slot] = c[slot].map(([k, r]) => (rnd() < 0.4 ? [k, slot === 'stacks' ? rec.stacks(k, ['b', 'a']) : slot === 'added' ? { ...r, name: r.name + '!' } : slot === 'deleted' ? { ...r, cause: 'z' } : rec[slot](k, Math.round(rnd() * 90))] : [k, r]));
      if (rnd() < 0.4) { const have = new Set(c[slot].map((x) => x[0])); for (const k of [...pickKeys(8), 's1', 's2', 's3'].filter((k) => (slot === 'stacks') === k.startsWith('s'))) if (!have.has(k) && rnd() < 0.3) c[slot].push([k, slot === 'stacks' ? rec.stacks(k) : slot === 'added' ? rec.added(k, 9) : rec[slot](k)]); }
      if (rnd() < 0.35) c[slot] = c[slot].sort(() => rnd() - 0.5);
    }
    return c;
  };

  const a1 = mkc({ added: [['p#1', rec.added('p#1', 1)], ['p#2', rec.added('p#2', 2)], ['p#3', rec.added('p#3', 3)]], moves: [['p#1', rec.moves('p#1')]] });
  ok(P.buildPatch(a1, JSON.parse(JSON.stringify(a1))) === null && P.buildPatch(P.emptyContent(), P.emptyContent()) === null, 'buildPatch: the same content gives no patch');
  const b1 = mkc({ added: [['p#1', rec.added('p#1', 1)], ['p#3', rec.added('p#3', 3)], ['p#9', rec.added('p#9', 9)]], moves: [['p#1', rec.moves('p#1', 5, 5)], ['p#2', rec.moves('p#2')]] });
  const p1 = P.buildPatch(a1, b1, { schema: 1, shapes: { p: [1, 2, 3] }, rels: {} }, { schema: 1, shapes: { p: [1, 2, 3, 9] }, rels: { p: [4] } });
  ok(P.checkPatch(p1).ok && same(Object.keys(p1.slots), ['moves', 'added']), 'buildPatch: a well formed patch that names only the slots that changed');
  ok(same(p1.slots.added.ops.map((o) => [o.key, o.before === null, o.after === null]), [['p#2', false, true], ['p#9', true, false]]), 'ops: the old keys in their order (deleted / replaced) first, then the created keys');
  ok(same(p1.slots.moves.ops.map((o) => [o.key, o.before === null, o.after === null]), [['p#1', false, false], ['p#2', true, false]]) && !p1.slots.moves.order, 'a replacement keeps its place and a creation goes at the end: no order is written (compact)');
  ok(same(p1.slots.added.order, { before: ['p#1', 'p#2', 'p#3'], after: ['p#1', 'p#3', 'p#9'] }), 'a deletion from the middle needs the order: an undo must put the element back in the SAME place, so the patch holds the order both ways');
  ok(same(p1.ledger, { shapes: { p: [9] }, rels: { p: [4] } }), 'the ledger part holds only the numbers that are new');
  ok(JSON.stringify(P.buildPatch(a1, b1)) === JSON.stringify(P.buildPatch(a1, b1)) && P.buildPatch(a1, b1).digest === P.buildPatch(JSON.parse(JSON.stringify(a1)), JSON.parse(JSON.stringify(b1))).digest, 'the same input gives the same patch, byte for byte');
  { const A = JSON.parse(JSON.stringify(a1)); const p = P.buildPatch(A, b1); A.moves[0][1].slideDelta.dx = 77; ok(p.slots.moves.ops[0].before.slideDelta.dx === 1, 'a patch shares nothing with the contents it was made from'); }
  const f = P.applyPatch(a1, p1); ok(f.ok && P.sameContent(f.content, b1) && same(f.slots, ['moves', 'added']) && same(f.content.added.map((x) => x[0]), ['p#1', 'p#3', 'p#9']), 'applyPatch forward gives exactly the content the patch was made for');
  ok(P.canon(a1) === P.canon(mkc({ added: a1.added, moves: a1.moves })) && same(a1.added.map((x) => x[0]), ['p#1', 'p#2', 'p#3']), 'the content given to applyPatch is not changed');
  const bk = P.applyPatch(f.content, p1, 'back'); ok(bk.ok && P.sameContent(bk.content, a1), 'applyPatch back gives the content before');
  const inv = P.invertPatch(p1); ok(P.checkPatch(inv).ok && !inv.ledger && P.applyPatch(f.content, inv).ok && P.sameContent(P.applyPatch(f.content, inv).content, a1), 'invertPatch gives a valid patch that undoes it, and issues no ids (a number is never given back)');

  // order
  { const A = mkc({ added: ['x', 'y', 'z'].map((k, i) => [k, rec.added(k, i + 1)]) }); const B = mkc({ added: ['z', 'x', 'y'].map((k) => [k, A.added.find((e) => e[0] === k)[1]]) });
    const p = P.buildPatch(A, B); ok(p.slots.added.ops.length === 0 && same(p.slots.added.order, { before: ['x', 'y', 'z'], after: ['z', 'x', 'y'] }), 'a reordering of the elements made in the preview: NO record changes, the patch holds the order both ways');
    ok(P.sameContent(P.applyPatch(A, p).content, B) && P.sameContent(P.applyPatch(B, p, 'back').content, A) && same(P.applyPatch(A, p).content.added.map((x) => x[0]), ['z', 'x', 'y']), 'applied, the order is exactly the new one; undone, exactly the old one');
    const C = mkc({ added: ['x', 'z'].map((k) => [k, A.added.find((e) => e[0] === k)[1]]) }); const dp = P.buildPatch(A, C); const back = P.applyPatch(C, dp, 'back');
    ok(dp.slots.added.order && back.ok && same(back.content.added.map((x) => x[0]), ['x', 'y', 'z']), 'a deletion from the middle: its undo puts the element back in the SAME place');
    const tail = mkc({ added: ['x', 'y'].map((k) => [k, A.added.find((e) => e[0] === k)[1]]) }); const tp = P.buildPatch(A, tail); ok(!tp.slots.added.order && same(P.applyPatch(tail, tp, 'back').content.added.map((x) => x[0]), ['x', 'y', 'z']), 'a deletion at the end is compact (no order written) and undone in place');
    const D = mkc({ added: ['x', 'z', 'y'].map((k) => [k, A.added.find((e) => e[0] === k)[1]]) }); const E2p = P.buildPatch(C, D); ok(P.sameContent(P.applyPatch(C, E2p).content, D) && P.sameContent(P.applyPatch(D, E2p, 'back').content, C), 'a creation in the middle of the order is carried by an explicit order, in both directions'); }

  // preconditions
  { const stale = mkc({ added: [['p#1', rec.added('p#1', 1)], ['p#2', rec.added('p#2', 7)], ['p#3', rec.added('p#3', 3)]], moves: [['p#1', rec.moves('p#1')]] });
    const r = P.applyPatch(stale, p1); ok(!r.ok && r.reason === 'conflict' && r.content === undefined, 'a record that is not what the patch says it was: conflict, and nothing returned', r.reason);
    ok(P.applyPatch(P.emptyContent(), p1).reason === 'conflict' && P.applyPatch(b1, p1).reason === 'conflict', 'applied to a content that lacks the old records, or that already has the new ones: conflict');
    const ord = mkc({ added: [['p#3', rec.added('p#3', 3)], ['p#2', rec.added('p#2', 2)], ['p#1', rec.added('p#1', 1)]], moves: a1.moves }); const q = P.buildPatch(a1, mkc({ added: [['p#2', rec.added('p#2', 2)], ['p#1', rec.added('p#1', 1)], ['p#3', rec.added('p#3', 3)]], moves: a1.moves }));
    ok(P.applyPatch(ord, q).reason === 'conflict', 'a patch that holds an order does not apply to a content with another order'); }
  { const c = mkc({ added: [['p#9', rec.added('p#9', 9)]] }); const p = P.buildPatch(P.emptyContent(), c); const twice = P.applyPatch(c, p); ok(p.slots.added.ops[0].before === null && twice.ok === false && twice.reason === 'conflict' && /exists already/.test(twice.detail) && P.applyPatch(P.emptyContent(), p).ok, 'a creation onto a key that exists already is a conflict (applying a patch twice is refused for the right reason)', twice.reason); }
  ok(P.applyPatch({ moves: [] }, p1).reason === 'bad-content' && P.applyPatch(a1, { ...p1, digest: 'x' }).reason === 'bad-digest', 'bad content and a bad checksum are refused');

  // property: random pairs
  { let n = 0; let withOrder = 0; let bad = 0; let nulls = 0;
    for (let i = 0; i < 500; i++) {
      const a = randomContent(); const b = mutate(a); const p = P.buildPatch(a, b);
      if (!p) { nulls++; if (!P.sameContent(a, b)) bad++; continue; }
      n++; const rt = JSON.parse(JSON.stringify(p)); const f2 = P.applyPatch(a, rt); const b2 = f2.ok ? P.applyPatch(f2.content, rt, 'back') : null;
      if (!(P.checkPatch(rt).ok && f2.ok && P.sameContent(f2.content, b) && b2.ok && P.sameContent(b2.content, a))) bad++;
      if (!P.applyPatch(f2.content, rt).ok === false && P.sameContent(a, b) === false) bad++; // applying twice must conflict
      const inv = P.invertPatch(P.invertPatch(p)); if (!p.ledger && P.canon(inv) !== P.canon(p)) bad++;
      if (Object.values(p.slots).some((s) => s.order)) withOrder++;
    }
    ok(bad === 0 && n > 300, `500 random content pairs (${n} different, ${nulls} equal, ${withOrder} with an explicit order): the patch applies forward to the second, back to the first, survives JSON, cannot be applied twice, and inverting twice is the identity`, { bad, n }); }

  // checks
  ok(['', null, 5, [], {}, { kind: 'sf-patch' }].every((x) => !P.checkPatch(x).ok), 'checkPatch: junk is refused');
  { const t = (f) => { const p = JSON.parse(JSON.stringify(p1)); f(p); return P.checkPatch(p); };
    ok(t((p) => { p.slots.moves.ops[0].after.slideDelta.dx = 9; }).reason === 'bad-digest', 'a changed value: bad-digest');
    ok(t((p) => { p.extra = 1; }).reason === 'malformed' && t((p) => { p.slots.nope = { ops: [] }; }).reason === 'malformed' && t((p) => { p.slots.moves.ops[1].key = p.slots.moves.ops[0].key; }).reason === 'malformed' && t((p) => { p.slots.moves.ops.push({ key: 'z', before: null, after: null }); }).reason === 'malformed', 'unknown fields and slots, a key twice, an op that changes nothing: malformed');
    ok(t((p) => { p.schema = 2; }).reason === 'future-schema' && t((p) => { p.schema = 0; }).reason === 'bad-schema', 'a newer schema is refused, never half read');
    const forged = (f) => { const p = JSON.parse(JSON.stringify(p1)); f(p); return P.checkPatch(P.sealPatch({ slots: p.slots, ledger: p.ledger })); };
    ok(forged((p) => { p.slots.moves.ops[0].after.id = 'other'; }).reason === 'bad-record' && forged((p) => { p.slots.moves.ops[0].after.part = ''; }).reason === 'bad-record' && forged((p) => { p.slots.moves.ops[0].after.slideDelta.dx = null; }).reason === 'bad-record' && forged((p) => { p.slots.added.ops[1].after.xmlId = 0; }).reason === 'bad-record' && forged((p) => { p.slots.added.ops[1].after = 5; }).reason === 'bad-record', 'a forged patch with a correct checksum but a malformed record is refused (id, part, numbers)');
    ok(forged((p) => { p.ledger.shapes.p = [0]; }).reason === 'malformed' && forged((p) => { p.ledger.junk = {}; }).reason === 'malformed', 'a forged ledger is refused'); }
  { const s = P.summarizePatch(p1); ok(same(s.slots.added, { created: 1, replaced: 0, deleted: 1, reordered: true }) && same(s.slots.moves, { created: 1, replaced: 1, deleted: 0, reordered: false }) && same(s.ids, ['p#1', 'p#2', 'p#9']) && s.ledger === 2, 'summarizePatch: what a patch touches, for display'); }
  ok(P.contentProblem(P.emptyContent()) === null && P.contentProblem({}) !== null && P.contentProblem({ ...P.emptyContent(), moves: [['a', {}], ['a', {}]] }) !== null && P.contentProblem({ ...P.emptyContent(), extra: [] }) !== null && P.contentProblem({ ...P.emptyContent(), moves: [['a']] }) !== null, 'contentProblem: shape of a content');
  ok(P.contentDigest(a1) === P.contentDigest(JSON.parse(JSON.stringify(a1))) && P.contentDigest(a1) !== P.contentDigest(b1) && P.contentDigest(mkc({ added: [...a1.added].reverse() })) !== P.contentDigest(mkc({ added: a1.added })), 'contentDigest: equal content, equal digest; the ORDER of a slot counts');
  ok(P.recordProblem('moves', 'p#1', rec.moves('p#1')) === null && P.recordProblem('moves', 'p#2', rec.moves('p#1')) !== null && P.recordProblem('stacks', 's', rec.stacks('s')) === null && P.recordProblem('stacks', 'x', rec.stacks('s')) !== null && P.recordProblem('texts', 'p#1', { id: 'p#1', part: 'p', paras: 'no' }) !== null, 'recordProblem: id matches the key, numbers are finite, the fields of each slot');

  // schema versioning
  { const mig = { 1: (d) => ({ ...d, schema: 2, note: 'migrated' }) };
    ok(P.migrate({ schema: 1, a: 1 }, 2, mig).ok && P.migrate({ schema: 1, a: 1 }, 2, mig).doc.schema === 2 && P.migrate({ schema: 1, a: 1 }, 2, mig).from === 1, 'migrate: an older document is stepped up to the current schema');
    const input = { schema: 1, a: { b: 1 } }; P.migrate(input, 2, { 1: (d) => { d.a.b = 99; d.schema = 2; return d; } }); ok(input.a.b === 1 && input.schema === 1, 'a migration works on a copy: the input is not changed');
    ok(P.migrate({ schema: 3 }, 2, mig).reason === 'future-schema' && P.migrate({ schema: 0 }, 2, mig).reason === 'bad-schema' && P.migrate({ schema: 1.5 }, 2, mig).reason === 'bad-schema' && P.migrate(null, 2, mig).reason === 'bad-schema', 'migrate: a newer schema and a malformed one are refused');
    ok(P.migrate({ schema: 1 }, 3, mig).reason === 'no-migration' && P.migrate({ schema: 1 }, 2, { 1: (d) => d }).reason === 'bad-migration' && P.migrate({ schema: 1 }, 2, { 1: () => { throw new Error('x'); } }).reason === 'bad-migration', 'migrate: a missing step, a step that does not advance, a step that throws');
    ok(P.migrate({ schema: 1 }, 3, { 1: (d) => ({ ...d, schema: 2 }), 2: (d) => ({ ...d, schema: 3, two: true }) }).doc.two === true, 'migrate: a chain of two steps');
    const r = P.readPatch(p1); ok(r.ok && r.patch.digest === p1.digest, 'readPatch: the current schema is read as it is');
    ok(P.readPatch({ ...p1, schema: 2 }).reason === 'future-schema' && P.readPatch({ ...p1, digest: 'x' }).reason === 'bad-digest' && P.readPatch(7).reason === 'bad-schema', 'readPatch: a newer schema, a bad checksum, junk');
    const old = { schema: 1, kind: 'sf-patch', legacy: true }; const r2 = P.readPatch(old, { current: 2, migrations: { 1: (d) => ({ schema: 2, kind: 'sf-patch', slots: {}, from: d.legacy }) } }); ok(r2.ok && r2.patch.schema === 2 && r2.patch.from === true, 'readPatch reads an older patch through the migration it is given (the mechanism; there is no real older format yet)'); }
  const code = bare(src('js/model/patch.js')); guard(!/^import /m.test(code) && !/\b(document|window|localStorage|sessionStorage|fetch|XMLHttpRequest|DOMParser|indexedDB|firebase|Date\.now|new Date|Math\.random|performance|crypto|process|require)\b/.test(code), 'patch.js has no imports, no DOM, no storage, no network, no clock, no randomness');
}

// ---------- (B) the registry and the argument checker ----------
{
  const mk = (o = {}) => ({ name: 'x.y', version: 1, summary: 's', args: {}, label: 'L', run: async () => ({ ok: true }), ...o });
  const r = RG.createRegistry(); ok(r.size === 0 && r.names().length === 0 && !r.sealed && r.get('x.y') === null && !r.has('x.y'), 'a new registry is empty');
  ok(r.register(mk()) === r && r.has('x.y') && r.size === 1, 'register returns the registry');
  ok(throws(() => r.register(mk())), 'a name is registered once');
  for (const bad of ['x', 'X.y', 'x.Y', 'x..y', '.x.y', 'x y.z', '1x.y', '', null, 5]) ok(throws(() => RG.createRegistry().register(mk({ name: bad }))), `name ${JSON.stringify(bad)} is refused`);
  ok(throws(() => RG.createRegistry().register(mk({ version: 0 }))) && throws(() => RG.createRegistry().register(mk({ version: 1.5 }))) && throws(() => RG.createRegistry().register(mk({ summary: '' }))) && throws(() => RG.createRegistry().register(mk({ run: null }))) && throws(() => RG.createRegistry().register(mk({ label: 5 }))) && throws(() => RG.createRegistry().register(mk({ intent: 'x' }))) && throws(() => RG.createRegistry().register(mk({ args: [] }))), 'version, summary, run, label, intent and args are checked');
  ok(throws(() => RG.createRegistry().register(mk({ args: { a: { type: 'nope' } } }))) && throws(() => RG.createRegistry().register(mk({ args: { a: { type: 'enum' } } }))) && throws(() => RG.createRegistry().register(mk({ args: { a: { type: 'array' } } }))) && throws(() => RG.createRegistry().register(mk({ args: { a: { type: 'object', fields: { b: { type: 'x' } } } } }))), 'an argument spec is checked when registered (type, enum values, array element, nested fields)');
  const d = r.get('x.y'); ok(Object.isFrozen(d) && Object.isFrozen(d.args) && d.label({}) === 'L' && d.intent({}) === 'L', 'a definition is frozen; label and intent default sensibly');
  r.register(mk({ name: 'a.b', label: (a) => `Label ${a.n}`, intent: (a) => `Intent ${a.n}`, args: { n: { type: 'int' } } })); ok(r.get('a.b').label({ n: 3 }) === 'Label 3' && r.get('a.b').intent({ n: 3 }) === 'Intent 3' && same(r.names(), ['a.b', 'x.y']), 'label and intent can be functions of the arguments; names are sorted');
  const ls = r.list(); ls[0].args.n = 'changed'; ok(ls[0].name === 'a.b' && r.get('a.b').args.n.type === 'int' && !Object.keys(ls[0]).includes('run'), 'list() gives plain copies (no run function) that cannot change the registry');
  r.seal(); ok(r.sealed && throws(() => r.register(mk({ name: 'z.z' }))), 'a sealed registry takes no more commands');

  const C = (spec, args) => RG.checkArgs(spec, args); const S = { id: { type: 'string' }, n: { type: 'number' }, k: { type: 'int', min: 0, max: 9 }, f: { type: 'boolean', optional: true }, e: { type: 'enum', values: ['a', 'b'], optional: true }, l: { type: 'array', of: { type: 'string' }, minItems: 1, maxItems: 2, optional: true }, z: { type: 'number', nullable: true, optional: true }, o: { type: 'object', optional: true, fields: { q: { type: 'int' }, r: { type: 'string', optional: true } } }, j: { type: 'json', optional: true } };
  const base = { id: 'a', n: 1.5, k: 3 };
  ok(C(S, base).ok && same(C(S, base).value, base), 'checkArgs: a good set comes back as an equal copy');
  ok(same(Object.keys(C(S, { k: 1, n: 2, id: 'x', e: 'a' }).value), ['id', 'n', 'k', 'e']), 'the normalised copy has the keys in the order of the definition');
  const bad = (a) => !C(S, a).ok; const g = { id: 'a', n: 1, k: 1 };
  ok(bad({ ...g, x: 1 }) && bad({ id: 'a', n: 1 }) && bad({ ...g, id: '' }) && bad({ ...g, id: 5 }) && bad({ ...g, n: '1' }) && bad({ ...g, n: NaN }) && bad({ ...g, n: Infinity }) && bad({ ...g, n: -Infinity }) && bad({ ...g, n: null }) && bad(null) && bad([]) && bad('x') && bad(undefined), 'unknown keys, missing keys, empty strings, wrong types, NaN, Infinity, null, and non-objects are refused');
  ok(bad({ ...g, k: 1.5 }) && bad({ ...g, k: -1 }) && bad({ ...g, k: 10 }) && bad({ ...g, e: 'c' }) && bad({ ...g, f: 1 }) && bad({ ...g, l: [] }) && bad({ ...g, l: ['a', 'b', 'c'] }) && bad({ ...g, l: [1] }) && bad({ ...g, o: { q: 1.5 } }) && bad({ ...g, o: { q: 1, extra: 1 } }) && bad({ ...g, o: { r: 'x' } }) && bad({ ...g, o: [] }), 'integer range, enum, boolean, array bounds and element type, nested object fields (strict and required)');
  ok(C(S, { ...g, z: null }).ok && C(S, { ...g, f: undefined }).ok && !('f' in C(S, { ...g, f: undefined }).value) && C(S, { ...g, l: ['a'], o: { q: 2 }, j: { any: [1, { b: null }] } }).ok, 'nullable, optional (also an undefined one), nested, free JSON');
  ok(bad({ ...g, j: () => 1 }) && bad({ ...g, j: { f: () => 1 } }) && bad({ ...g, j: new Date() }) && bad({ ...g, j: { n: NaN } }) && bad({ ...g, j: [undefined].concat([Symbol('x')]) }) && bad({ ...g, j: new (class A { })() }), 'free JSON refuses functions, class instances, NaN and symbols');
  { const deep = {}; let c = deep; for (let i = 0; i < 100; i++) { c.n = {}; c = c.n; } ok(bad({ ...g, j: deep }) && RG.jsonSafe({ a: [1, 'x', null, true] }) && !RG.jsonSafe({ a: undefined }), 'free JSON has a depth limit (and an undefined member is not JSON)'); }
  { const input = { ...g, o: { q: 1 }, l: ['a'] }; const out = C(S, input).value; out.o.q = 99; out.l.push('z'); ok(input.o.q === 1 && input.l.length === 1, 'the normalised copy shares nothing with the input'); }
  ok(!C({ s: { type: 'string', max: 3 } }, { s: 'abcd' }).ok && C({ s: { type: 'string', allowEmpty: true } }, { s: '' }).ok && !C({ s: { type: 'number', min: 0 } }, { s: -1 }).ok, 'string max, allowEmpty, number min');
  const code = bare(src('js/model/command-registry.js')); guard(!/^import /m.test(code) && !/\b(document|window|localStorage|fetch|DOMParser|Date\.now|Math\.random)\b/.test(code), 'command-registry.js has no imports, no DOM, no clock, no randomness');
}

// ---------- (C) the edit-state: two new methods, nothing else changed ----------
{
  const M = JSON.parse(src('tools/e2-e1-manifest.json')); const es0 = ES.createEditState(); const now = {}; for (const k of Object.keys(es0).sort()) { const d = Object.getOwnPropertyDescriptor(es0, k); now[k] = typeof d.value === 'function' ? d.value.length : d.get ? 'getter' : typeof d.value; }
  ok(Object.keys(M.api).length === 75 && Object.keys(M.api).every((k) => now[k] === M.api[k]), 'every method of the E1 edit-state is still there with the same arity (75 of them)', Object.keys(M.api).filter((k) => now[k] !== M.api[k]));
  ok(same(Object.keys(now).filter((k) => !(k in M.api)).sort(), ['applyContent', 'contentSnapshot']), 'the API grows by exactly two methods: contentSnapshot and applyContent');
  const scene = (part, ids) => ({ part, width: 9144000, height: 6858000, index: 0, byId: new Map(ids.map((n) => [`${part}#${n}`, {}])) });
  const s1 = scene('p', [1, 2, 3]);
  { const es = ES.createEditState(); const c = es.contentSnapshot(); ok(same(Object.keys(c), P.SLOTS) && P.SLOTS.every((k) => Array.isArray(c[k]) && c[k].length === 0) && P.contentProblem(c) === null, 'contentSnapshot of a new state: the eight slots of patch.js, in order, empty'); }
  { const es = ES.createEditState(); const a = es.addElement(s1, 'rect'); const b = es.addElement(s1, 'textbox'); es.reorderAdded(a.id, 'front'); const c = es.contentSnapshot();
    ok(same(c.added.map((x) => x[0]), [b.id, a.id]) && P.contentProblem(c) === null && P.canon(c.added[1][1]) === P.canon(es.getAdded(a.id)), 'contentSnapshot: the records, in the order of the state (the stacking order of the elements made in the preview)');
    c.added[0][1].name = 'hacked'; c.added.pop(); ok(es.getAdded(b.id).name !== 'hacked' && es.listAdded().length === 2, 'contentSnapshot shares nothing with the state');
    const v = es.version; es.contentSnapshot(); ok(es.version === v && es.history.undoCount === 3, 'it only reads (no version change, no history entry)'); }
  { const es = ES.createEditState(); const a = es.addElement(s1, 'rect'); const c1 = es.contentSnapshot(); const L = JSON.stringify(es.idLedger()); const h = es.history.undoCount; const v = es.version;
    const bad = [null, 5, [], { nope: [] }, { moves: 'x' }, { moves: [['a']] }, { moves: [[5, {}]] }, { moves: [['a', null]] }, { moves: [['a', []]] }, { moves: [['a', {}], ['a', {}]] }];
    ok(bad.every((x) => es.applyContent(x, null, 'x').ok === false && es.applyContent(x, null, 'x').reason === 'invalid') && JSON.stringify(es.contentSnapshot()) === JSON.stringify(c1) && es.version === v && es.history.undoCount === h, 'applyContent refuses a malformed argument and changes nothing');
    const badIssued = [{ shapes: { p: [0] } }, { shapes: { p: ['1'] } }, { rels: { '': [1] } }, { shapes: { p: 'x' } }, { shapes: [] }];
    ok(badIssued.every((i) => es.applyContent({ moves: [['k', { id: 'k' }]] }, i, 'x').ok === false) && JSON.stringify(es.contentSnapshot()) === JSON.stringify(c1) && JSON.stringify(es.idLedger()) === L && es.version === v, 'a bad `issued` is refused BEFORE anything is written (neither the content nor the ledger moves)');
    const r = es.applyContent({ moves: [['p#1', { id: 'p#1', part: 'p', kind: 'shape', slideDelta: { dx: 1, dy: 1 } }]] }, { shapes: { p: [40] }, rels: { p: [7] } }, 'My step');
    ok(r.ok && same(r.slots, ['moves']) && es.version > v && es.history.undoCount === h + 1 && es.history.undoLabel === 'My step' && es.contentSnapshot().moves.length === 1 && es.contentSnapshot().added.length === 1, 'applyContent: replaces the NAMED slots only, is ONE history step with the label, moves the version');
    ok(es.wasIssued('p#40') && es.idLedger().rels.p.includes(7), 'the ids it issues are in the ledger');
    es.history.undo(); ok(es.contentSnapshot().moves.length === 0 && es.wasIssued('p#40') && es.idLedger().rels.p.includes(7), 'the history undoes it, and the ledger does not give the numbers back');
    ok(es.addElement(s1, 'rect').id === 'p#41', 'the next element is made above the numbers that were issued');
    ok(es.applyContent({}, null).ok && es.history.undoLabel !== undefined && es.applyContent({ added: [] }, null, '').ok && es.getAdded(a.id) === null, 'no label: a default one; an empty list for a slot empties it');
    const src2 = { moves: [['q', { id: 'q', part: 'p' }]] }; es.applyContent(src2, null, 'x'); src2.moves[0][1].id = 'changed'; ok(es.contentSnapshot().moves[0][1].id === 'q', 'applyContent stores copies: changing the argument afterwards changes nothing'); }
  { // the same content through applyContent equals what the operations made
    const A = ES.createEditState(); const B = ES.createEditState(); A.addElement(s1, 'rect'); A.addElement(s1, 'ellipse'); A.commit({ ...s1, byId: new Map([['p#1', {}]]) }, 'p#1', 0, 0);
    B.applyContent(A.contentSnapshot(), A.idLedger(), 'copy'); ok(P.sameContent(A.contentSnapshot(), B.contentSnapshot()) && JSON.stringify(A.idLedger()) === JSON.stringify(B.idLedger()) && JSON.stringify(A.listAdded()) === JSON.stringify(B.listAdded()), 'a state filled through applyContent holds the same content and ledger as the state it was copied from');
    ok(B.addElement(s1, 'rect').id === A.addElement(s1, 'rect').id, 'and makes the same next id'); }
  { const es = ES.createEditState(); const before = es.history.undoCount; es.applyContent({ added: [['p#5', { id: 'p#5', part: 'p', kind: 'rect', xmlId: 5, name: 'R' }]] }, null, 'Seed'); const u = es.history.undo(); ok(u.ok && es.contentSnapshot().added.length === 0 && before === 0, 'a record placed by applyContent is undone by the N5 history like any other'); }
  const code = src('js/model/edit-state.js'); guard(same(imports('js/model/edit-state.js'), ['./history.js', './icons.js', './identity.js', './native-delete.js', './native-duplicate.js', './native-layers.js', './resize-limits.js', './scene.js', './textbox.js', './transform.js']) && (code.match(/\/\/ E2/g) || []).length >= 10, 'edit-state.js imports nothing new for E2 (the same ten modules as in E1)');
}

// ---------- (D) static guards ----------
if (!NOSTATIC) {
  ok(same(imports('js/model/command-set.js'), ['./align.js', './command-registry.js', './edit-state.js', './effective.js', './textbox.js']), 'command-set.js imports only the registry, align.js, edit-state.js (styleLabel), effective.js and textbox.js');
  ok(same(imports('js/model/commands.js'), ['./command-registry.js', './command-set.js', './edit-state.js', './effective.js', './identity.js', './patch.js', './resolve.js', './scene.js']), 'commands.js imports only the registry, the command set, the edit-state, the effective state, identity, patch, scene and resolve');
  for (const f of ['command-registry', 'command-set', 'commands', 'patch']) ok(!/\b(localStorage|sessionStorage|indexedDB|firebase|XMLHttpRequest|fetch\(|document\.|window\.|Math\.random|Date\.now|new Date)\b/.test(bare(src(`js/model/${f}.js`))), `${f}.js touches no storage, network, DOM globals, clock or randomness`);
  const app = [...readdirSync(path.join(ROOT, 'js/ui')), ...readdirSync(path.join(ROOT, 'js/render'))].length > 0 && ['js/ui', 'js/render', 'js/views', 'js/store', 'js/app.js'].every((d) => { const full = path.join(ROOT, d); const files = statSync(full).isDirectory() ? readdirSync(full).filter((x) => x.endsWith('.js')).map((x) => `${d}/${x}`) : [d]; return files.every((f) => !/\b(patch|commands|command-set|command-registry)\.js/.test(src(f))); });
  ok(app, 'nothing of the app (ui, render, views, store) imports the new modules: the UI and its N5 history are untouched');
}

// ---------- (E) the E2 file boundary ----------
if (!NOSTATIC) {
  const G = await mod('tools/e2-boundary-check.mjs'); const M = JSON.parse(src('tools/e2-e1-manifest.json')); const r = G.check(ROOT);
  ok(r.violations.length === 0, `tree respects the E2 boundary: ${r.violations.join(' | ')}`);
  ok(M.fileCount === 260 && r.checked === 260 && /^[0-9a-f]{64}$/.test(M.treeManifest) && M.baseline === 'E1', 'the baseline manifest is the E1 tree as delivered (260 files)');
  ok(r.notes.some((n) => /edit-state\.js: only lines marked E2 changed \(0 replaced, \d+ written\)/.test(n)), 'edit-state.js: lines added, none changed or removed, every one marked E2');
  const E1G = await mod('tools/e1-boundary-check.mjs'); const r1 = E1G.check(ROOT); ok(r1.violations.length === 0 && r1.notes.some((n) => /edit-state\.js: only the id-ledger lines/.test(n)), `the E1 gate, read on this tree, still passes and still sees only the ledger lines of E1 in edit-state.js: ${r1.violations.join(' | ')}`);
  const tmp = mkdtempSync(path.join(tmpdir(), 'e2-gate-'));
  const copy = () => { const d = mkdtempSync(path.join(tmp, 'c-')); for (const f of readdirSync(ROOT)) if (!['node_modules', '.git', '.github'].includes(f)) cpSync(path.join(ROOT, f), path.join(d, f), { recursive: true }); return d; };
  const edit = (d, f, fn) => { const q = path.join(d, f); writeFileSync(q, fn(readFileSync(q, 'utf8'))); };
  const cases = [
    ['edit-state: an added line that is not marked E2', (d) => appendFileSync(path.join(d, 'js/model/edit-state.js'), '\nconst unrelated = 1;'), /edit-state\.js: more than the lines marked E2 changed/],
    ['edit-state: an old line changed', (d) => edit(d, 'js/model/edit-state.js', (t) => t.replace('const num = (v) =>', 'const num = (w) =>')), /edit-state\.js: more than the lines marked E2 changed/],
    ['edit-state: an old line removed', (d) => edit(d, 'js/model/edit-state.js', (t) => t.replace(/^.*ledger\.issue\(scene\.part, xmlId\);\n/m, '')), /edit-state\.js: more than the lines marked E2 changed/],
    ['history.js (protected)', (d) => appendFileSync(path.join(d, 'js/model/history.js'), '\n// E2'), /frozen file changed: js\/model\/history\.js/], ['effective.js', (d) => appendFileSync(path.join(d, 'js/model/effective.js'), '\n// E2'), /frozen file changed: js\/model\/effective\.js/],
    ['identity.js', (d) => appendFileSync(path.join(d, 'js/model/identity.js'), '\n// E2'), /frozen file changed: js\/model\/identity\.js/], ['js/ui', (d) => appendFileSync(path.join(d, 'js/ui/rendered.js'), '\n// E2'), /PROTECTED file changed: js\/ui\/rendered\.js/],
    ['js/render', (d) => appendFileSync(path.join(d, 'js/render/selection.js'), '\n// E2'), /PROTECTED file changed: js\/render\/selection\.js/], ['css', (d) => appendFileSync(path.join(d, 'css/styles.css'), '\n/* E2 */'), /PROTECTED file changed: css\//],
    ['index.html', (d) => appendFileSync(path.join(d, 'index.html'), '\n<!-- E2 -->'), /PROTECTED file changed: index\.html/], ['scene.js', (d) => appendFileSync(path.join(d, 'js/model/scene.js'), '\n// E2'), /frozen file changed: js\/model\/scene\.js/],
    ['an existing test', (d) => appendFileSync(path.join(d, 'tests/render.mjs'), '\n// E2'), /frozen file changed: tests\/render\.mjs/], ['undo-redo.mjs: a line not marked E2', (d) => appendFileSync(path.join(d, 'tests/undo-redo.mjs'), '\nconst x = 1;'), /undo-redo\.mjs: more than the lines marked E2 changed/], ['undo-redo.mjs: a line removed', (d) => edit(d, 'tests/undo-redo.mjs', (t) => t.replace(/^.*every method of the edit-state is classified.*\n/m, '')), /undo-redo\.mjs: more than the lines marked E2 changed/], ['an E1 test', (d) => appendFileSync(path.join(d, 'tests/e1-identity.mjs'), '\n// E2'), /frozen file changed: tests\/e1-identity\.mjs/],
    ['e1-boundary-check: a line not marked E2', (d) => appendFileSync(path.join(d, 'tools/e1-boundary-check.mjs'), '\nconst x = 1;'), /e1-boundary-check\.mjs: more than the lines marked E2 changed/], ['e0-foundation: a line not marked E2', (d) => appendFileSync(path.join(d, 'tests/e0-foundation.mjs'), "\nok(true, 'x');"), /e0-foundation\.mjs: more than the lines marked E2 changed/],
    ['new file in js/model', (d) => writeFileSync(path.join(d, 'js/model/new.js'), ''), /new file outside the allowed set: js\/model\/new\.js/], ['new file in js/ui', (d) => writeFileSync(path.join(d, 'js/ui/new.js'), ''), /new file outside the allowed set: js\/ui\/new\.js/],
    ['new dependency', (d) => edit(d, 'package.json', (t) => { const j = JSON.parse(t); j.devDependencies.left = '1.0.0'; return JSON.stringify(j, null, 2); }), /devDependencies changed/], ['removed script', (d) => edit(d, 'package.json', (t) => { const j = JSON.parse(t); delete j.scripts.test; return JSON.stringify(j, null, 2); }), /script "test" changed or removed/],
    ['deleted file', (d) => rmSync(path.join(d, 'js/model/align.js')), /missing: js\/model\/align\.js/], ['deleted history.js', (d) => rmSync(path.join(d, 'js/model/history.js')), /missing: js\/model\/history\.js/],
    ['allowed: docs, a new E2 tool, a new E2 test, TESTING.md', (d) => { appendFileSync(path.join(d, 'TESTING.md'), '\nx'); writeFileSync(path.join(d, 'docs/adr/ADR-9.md'), 'x'); writeFileSync(path.join(d, 'tools/e2-new.mjs'), 'x'); writeFileSync(path.join(d, 'tests/e2-more.mjs'), 'x'); }, null],
  ];
  for (const [name, fn, want] of cases) { const d = copy(); fn(d); const v = G.check(d).violations; if (want) ok(v.some((x) => want.test(x)), `E2 gate catches: ${name} (got ${JSON.stringify(v)})`); else ok(v.length === 0, `E2 gate allows: ${name} (got ${JSON.stringify(v)})`); }
  rmSync(tmp, { recursive: true, force: true });
}

// ---------- (F) the real decks, in a real browser ----------
if (process.env.SF_NOBROWSER === '1') skipped.push('part F (commands on real decks) switched off by SF_NOBROWSER=1');
else {
  let chromium = null; try { ({ chromium } = await import('playwright')); } catch (e) { skipped.push(`part F (commands on real decks): Playwright is not installed (${String(e.message).split('\n')[0]}); run \`npm install && npx playwright install chromium\``); }
  if (chromium) {
    const MIME = { html: 'text/html; charset=utf-8', js: 'text/javascript; charset=utf-8', mjs: 'text/javascript; charset=utf-8', css: 'text/css; charset=utf-8', json: 'application/json', svg: 'image/svg+xml', png: 'image/png', ttf: 'font/ttf', woff2: 'font/woff2', txt: 'text/plain; charset=utf-8' };
    const vercel = JSON.parse(src('vercel.json')); const headers = Object.fromEntries((vercel.headers?.[0]?.headers || []).map((h) => [h.key, h.value]));
    const server = http.createServer((req, res) => { const u = decodeURIComponent(req.url.split('?')[0]); const f = path.join(ROOT, u === '/' ? 'index.html' : u); if (!f.startsWith(ROOT) || !existsSync(f) || statSync(f).isDirectory()) { res.writeHead(404); res.end('nf'); return; } res.writeHead(200, { ...headers, 'Content-Type': MIME[f.split('.').pop()] || 'application/octet-stream' }); res.end(readFileSync(f)); });
    await new Promise((r) => server.listen(0, r)); const BASE = `http://localhost:${server.address().port}`;
    let browser = null; try { browser = await chromium.launch(); } catch (e) { skipped.push(`part F: Chromium does not launch (${String(e.message).split('\n')[0]}); run \`npx playwright install chromium\``); }
    if (browser) {
      const page = await (await browser.newContext()).newPage(); const errors = []; page.on('pageerror', (e) => errors.push(e.message));
      await page.goto(BASE + '/index.html'); await page.waitForSelector('.shell');
      const t0 = Date.now();
      const out = await page.evaluate(async () => {
        const { runCore } = await import('/tests/e2-core.mjs');
        return runCore({ mod: (f) => import('/' + f), fixture: async (n) => new Uint8Array(await (await fetch('/tests/fixtures/' + n)).arrayBuffer()) });
      }).catch((e) => ({ pass: 0, fail: [`part F crashed: ${String(e.message).split('\n').slice(0, 4).join(' | ')}`], notes: [] }));
      for (const l of out.fail) console.log('FAIL   ' + l);
      pass += out.pass; fail += out.fail.length; console.log(`part F: ${out.pass} passed, ${out.fail.length} failed (${Math.round((Date.now() - t0) / 1000)} s, real Chromium)`);
      ok(errors.length === 0, 'no page error during part F', errors.slice(0, 3));
      await browser.close();
    }
    server.close();
  }
}

if (skipped.length) for (const s of skipped) console.log(`SKIPPED: ${s}`);
console.log(`\n${pass} passed, ${fail} failed`);
process.exit(fail ? 1 : 0);
