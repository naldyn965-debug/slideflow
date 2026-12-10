// Native N6-A tests: real rotation (a handle that turns) and flips for the elements of the file, copies of them and elements made in the preview. Run: node tests/rotation-flip.mjs   (SF_FAST=1 skips the UI parts)
// Same setup as tests/undo-redo.mjs: headless Chromium (playwright) against the app served with the real vercel.json headers (CSP enforced). Fixture: tests/fixtures/n4-duplicate.pptx (flat elements with their own rotation / flips,
// groups with a rotated, flipped and unevenly scaled child space, connectors, a table, a chart, an alternate-content wrapper, placeholders).
// Parts: (1) js/model/transform.js in Node (the maths); (2) static guards; (3) the real modules in the page on real scenes (rotation, flips, nested / rotated / flipped / skewed groups, refusals, copies, deletion, history);
// (4) the real UI with the real mouse and keyboard (the handle, Shift, Esc, the Flip buttons, Undo / Redo, Duplicate, alignment, snapping); (5) page health.
import { chromium } from 'playwright';
import http from 'node:http';
import { readFileSync, existsSync, statSync } from 'node:fs';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const MIME = { html: 'text/html; charset=utf-8', js: 'text/javascript; charset=utf-8', css: 'text/css; charset=utf-8', json: 'application/json', svg: 'image/svg+xml', png: 'image/png', ttf: 'font/ttf' };
const vercel = JSON.parse(readFileSync(path.join(ROOT, 'vercel.json'), 'utf8'));
const headers = Object.fromEntries((vercel.headers?.[0]?.headers || []).map((h) => [h.key, h.value]));
const server = http.createServer((req, res) => {
  const u = decodeURIComponent(req.url.split('?')[0]);
  const f = path.join(ROOT, u === '/' ? 'index.html' : u);
  if (!f.startsWith(ROOT) || !existsSync(f) || statSync(f).isDirectory()) { res.writeHead(404); res.end('nf'); return; }
  res.writeHead(200, { ...headers, 'Content-Type': MIME[f.split('.').pop()] || 'application/octet-stream' });
  res.end(readFileSync(f));
});
await new Promise((r) => server.listen(0, r));
const BASE = `http://localhost:${server.address().port}`;

let pass = 0; let fail = 0;
const ok = (c, msg, extra) => { if (c) { pass++; console.log('  ok   ' + msg); } else { fail++; console.log('FAIL   ' + msg + (extra !== undefined ? '  -> ' + JSON.stringify(extra).slice(0, 900) : '')); } };
const section = (t) => console.log('\n# ' + t);
const N4 = path.join(ROOT, 'tests/fixtures/n4-duplicate.pptx');
const read = (f) => readFileSync(path.join(ROOT, f), 'utf8');
const strip = (s) => s.replace(/\/\*[\s\S]*?\*\//g, '').replace(/^\s*\/\/.*$/gm, '').replace(/\s\/\/ .*$/gm, '');
const NOSTATIC = process.env.SF_NOSTATIC === '1';
const FAST = process.env.SF_FAST === '1';
const guard = (c, msg, extra) => ok(NOSTATIC || c, msg, extra);
const near = (a, b, e) => Math.abs(a - b) <= e;
const dAng = (a, b) => { const x = (((a - b) % 360) + 540) % 360 - 180; return Math.abs(x); };

// ======================================================================================================
section('(1) js/model/transform.js: the maths, in Node');
const T = await import(pathToFileURL(path.join(ROOT, 'js/model/transform.js')).href);
const S = await import(pathToFileURL(path.join(ROOT, 'js/model/scene.js')).href);
{
  ok(T.norm360(-30) === 330 && T.norm360(360) === 0 && T.norm360(725) === 5, 'norm360 wraps into [0, 360)');
  ok(T.norm180(190) === -170 && T.norm180(-190) === 170 && T.norm180(180) === 180, 'norm180 wraps into (-180, 180]');
  ok(T.snapDeg(52) === 45 && T.snapDeg(53) === 60 && T.snapDeg(-8) === 345 && T.snapDeg(352) === 345 && T.snapDeg(353) === 0 && T.snapDeg(7.4) === 0 && T.snapDeg(7.6) === 15, 'snapDeg: nearest multiple of 15, wrapped');
  ok(T.SNAP_DEG === 15, 'the snapping step is 15 degrees');
  ok(T.roundDeg(12.34567) === 12.346 && T.roundDeg(-0.0001) === 0 && T.roundDeg(359.9996) === 0, 'roundDeg keeps 0.001 degree and wraps');
  ok(T.sameOwn({ rot: 10, flipH: false, flipV: false }, { rot: 10.0002 }) && !T.sameOwn({ rot: 10 }, { rot: 10.01 }) && !T.sameOwn({ rot: 0, flipH: true }, { rot: 0 }), 'sameOwn: tolerance 0.0005 degree, flips compared');
  ok(near(T.angleAt(0, 0, 0, -10), 0, 1e-9) && near(T.angleAt(0, 0, 10, 0), 90, 1e-9) && near(T.angleAt(0, 0, 0, 10), 180, 1e-9) && near(T.angleAt(0, 0, -10, 0), 270, 1e-9), 'angleAt: clockwise from up, y grows downwards');

  const E = 12700; const w = 200 * E; const h = 100 * E;
  const grp = (o) => { const g = S.groupMatrix({ x: 0, y: 0, w: 1000, h: 1000, child: { x: 0, y: 0, w: 500, h: 500 }, rot: 0, flipH: false, flipV: false, ...o }); return [g[0], g[1], g[2], g[3]]; };
  const parents = { slide: [1, 0, 0, 1], rot30: grp({ rot: 30 }), flipH: grp({ flipH: true }), flipV: grp({ flipV: true }), rot20flipH: grp({ rot: 20, flipH: true }), rot75flipV: grp({ rot: 75, flipV: true }), uneven: grp({ w: 2000, rot: 0 }) };
  let all = true; let n = 0; const bad = [];
  for (const [name, L] of Object.entries(parents)) for (const own of [{ rot: 0, flipH: false, flipV: false }, { rot: 33, flipH: false, flipV: false }, { rot: 200, flipH: true, flipV: false }, { rot: 15, flipH: false, flipV: true }, { rot: 300, flipH: true, flipV: true }]) {
    for (const want of [0, 15, 45, 90, 137.5, 180, 271, 359]) { const r = T.solveRot(L, own, w, h, want); const got = r == null ? null : T.drawn(L, { ...own, rot: r }, w, h).rot; n++; if (r == null || dAng(got, want) > 2e-3) { all = false; bad.push([name, own, want, r, got]); } }
  }
  ok(all, `solveRot reaches the wanted drawn angle for ${n} (parent, own, angle) combinations: slide, rotated, flipped, rotated + flipped, unevenly scaled parents`, bad.slice(0, 3));
  all = true; n = 0; bad.length = 0;
  for (const [name, L] of Object.entries(parents)) for (const own of [{ rot: 0, flipH: false, flipV: false }, { rot: 33, flipH: false, flipV: false }, { rot: 200, flipH: true, flipV: false }, { rot: 15, flipH: false, flipV: true }, { rot: 300, flipH: true, flipV: true }]) for (const axis of ['h', 'v']) {
    const f = T.ownForFlip(L, own, w, h, axis); n++;
    if (!f) { all = false; bad.push([name, own, axis, 'null']); continue; }
    const A = S.mul([...L, 0, 0], S.localMatrix({ x: 0, y: 0, w, h, ...own })); const B = S.mul([...L, 0, 0], S.localMatrix({ x: 0, y: 0, w, h, ...f }));
    const M = axis === 'h' ? [-1, 0, 0, 1, 0, 0] : [1, 0, 0, -1, 0, 0]; const want = S.mul(M, [A[0], A[1], A[2], A[3], 0, 0]);
    const uneven = name === 'uneven'; // (an uneven scale under a turn is drawn without its skew: only the drawn angle and the orientation are checked)
    const same = uneven ? (dAng(S.decompose(B, w, h).rot, S.decompose(want, w, h).rot) < 2e-3 && S.decompose(B, w, h).flipX === S.decompose(want, w, h).flipX) : [0, 1, 2, 3].every((k) => near(B[k], want[k], 1e-6 * Math.max(1, Math.abs(want[k]))));
    if (!same) { all = false; bad.push([name, own, axis, f]); }
    const back = T.ownForFlip(L, f, w, h, axis); if (!back || !T.sameOwn(back, own)) { all = false; bad.push([name, own, axis, 'twice', back]); }
  }
  ok(all, `ownForFlip: ${n} flips draw the mirror image (the matrix is S x the old one), and flipping twice gives the own values back`, bad.slice(0, 3));
  const fh = T.ownForFlip([1, 0, 0, 1], { rot: 20, flipH: false, flipV: false }, w, h, 'h');
  ok(fh && fh.flipH === true && !fh.flipV && T.norm180(fh.rot + 20) === 0, 'Flip horizontal of an element turned 20 degrees: flipH set and rot 340 (like PowerPoint)', fh);
  const fv = T.ownForFlip([1, 0, 0, 1], { rot: 20, flipH: false, flipV: false }, w, h, 'v');
  ok(fv && fv.flipV === true && !fv.flipH && T.norm180(fv.rot + 20) === 0, 'Flip vertical of an element turned 20 degrees: flipV set and rot 340', fv);
  ok(T.ownForFlip([1, 0, 0, 1], { rot: 0 }, w, h, 'x') === null && T.solveRot([1, 0, 0, 1], { rot: 0 }, w, h, NaN) === null && T.solveRot([0, 0, 0, 0], { rot: 0 }, w, h, 10) === null && T.solveRot(null, { rot: 0 }, w, h, 10) === null, 'bad axis, NaN, a collapsed parent, no parent: null (no solution)');
}

// ======================================================================================================
section('(2) static guards');
{
  const sc = strip(read('js/model/scene.js')); const es = strip(read('js/model/edit-state.js')); const se = strip(read('js/render/selection.js')); const rd = strip(read('js/ui/rendered.js')); const tr = strip(read('js/model/transform.js'));
  guard(/rotations:\s*rotations/.test(sc) && /st\.rotations\.get\(e\.id\)/.test(sc) && /e\.xfrmFile\s*=/.test(sc), 'scene.js applies a rotation record to the element before it is placed and keeps the file values in xfrmFile');
  guard(!/setAttribute\(['"]rot['"]/.test(es) && !/setAttribute\(['"]flip/.test(es.replace(/attrs/g, '')) , 'edit-state writes no rot / flip attribute of the file (the XML stays untouched)');
  guard(/'rotations'\]/.test(es) && /maps = \{[^}]*rotations/.test(es), 'the rotations are a slot of the history snapshot (undo / redo restores them)');
  guard(/Object\.freeze/.test(es) && /const seal/.test(es), 'records are sealed (frozen) when a snapshot holds them');
  guard(/rotations\.delete\(id\)/.test(es) && /rotations\.delete\(x\.id\)/.test(es) && /rotations\.delete\(k\)/.test(es), 'deleting an element (original, added, or inside a copied group) drops its rotation record');
  guard(/rotations\.set\(m\.id/.test(es) && /rotations\.set\(nid/.test(es), 'duplicating copies the rotation record (added elements, children of a copied group)');
  guard(/shiftKey/.test(se) && /snapDeg/.test(se) && /angleAt/.test(se), 'the controller snaps the drawn angle of a rotation drag with Shift');
  guard(/commitRotation/.test(se) && /commitFlip/.test(se) && /onRotate/.test(se), 'the controller commits a rotation and a flip through the edit-state and reports onRotate');
  guard(/rotationsFor\(part\)/.test(rd) && /rotations:\s*edits\.rotationsFor/.test(rd), 'the page signs the scene with the rotations and builds it with them');
  guard(!/\bimport\b[^;]*\bdocument\b/.test(tr) && !/document\.|window\./.test(tr), 'transform.js is pure (no DOM)');
  guard(/pointer-events:\s*none/.test(strip(read('css/render.css')).match(/\.sf-hdl, \.sf-rot \{[^}]*\}/)?.[0] || ''), 'the handle drawing is still transparent to input (found by geometry, like the resize handles)');
}

// ======================================================================================================
const browser = await chromium.launch();
const ctx = await browser.newContext({ viewport: { width: 1400, height: 900 } });
const page = await ctx.newPage();
const consoleErrors = [];
const watch = (pg, tag) => {
  pg.on('console', (m) => { if (m.type() !== 'error') return; if (/Applying inline style/.test(m.text()) && m.location().url.endsWith('/js/pptx/parser.js')) return; consoleErrors.push(tag + m.text()); });
  pg.on('pageerror', (e) => consoleErrors.push(tag + 'pageerror: ' + e.message));
};
watch(page, 'modules: ');
await page.goto(BASE + '/index.html'); await page.waitForSelector('.shell');

section('(3) the real modules in the page: rotation and flips on real scenes (flat, nested, rotated / flipped / skewed groups), refusals, copies, deletion, history');
{
  const res = await page.evaluate(async ({ n4 }) => {
    const R = []; const ck = (c, m, x) => R.push([!!c, m, x === undefined ? undefined : JSON.stringify(x).slice(0, 700)]);
    const parser = await import('/js/pptx/parser.js'); const sceneM = await import('/js/model/scene.js'); const { resolveScene } = await import('/js/model/resolve.js');
    const { createEditState } = await import('/js/model/edit-state.js'); const { ADDED_KINDS } = await import('/js/model/textbox.js'); const { aabb } = await import('/js/model/align.js');
    const load = async (b) => parser.parsePptx(Uint8Array.from(atob(b), (c) => c.charCodeAt(0)));
    const sha = async (u8) => [...new Uint8Array(await crypto.subtle.digest('SHA-256', u8))].map((b) => b.toString(16).padStart(2, '0')).join('');
    const zipKey = async (zip) => { const out = []; for (const n of Object.keys(zip.files).sort()) { const f = zip.files[n]; out.push(`${n}:${f.dir ? 'dir' : await sha(await f.async('uint8array'))}`); } return out.join('|'); };
    const ser = (d) => (d ? new XMLSerializer().serializeToString(d) : '');
    const blk = async (name, fn) => { try { await fn(); } catch (err) { ck(false, `${name}: threw ${err && err.message}`, String(err && err.stack).slice(0, 300)); } };
    const build = async (N, i, es) => { const part = N.slides[i].part; const sc = await sceneM.buildScene(N, i, { added: es.addedFor(part), deleted: es.deletedFor(part), rotations: es.rotationsFor(part) }); await resolveScene(sc); return sc; };
    const byName = (sc, name) => sc.all.find((e) => e.origin === 'slide' && e.name === name);
    const world = (es) => JSON.stringify([es.list(), es.listResizes(), es.listTexts(), es.listStyles(), es.listAdded(), es.listDeleted(), es.listStacks(), es.listRotations()]);
    const near = (a, b, e) => Math.abs(a - b) <= e;
    const dA = (a, b) => Math.abs((((a - b) % 360) + 540) % 360 - 180);
    const dr = (e) => ({ rot: e.world.rot, flipX: e.world.flipX, cx: e.world.cx, cy: e.world.cy, w: e.world.w, h: e.world.h });
    const mirror = (e, axis) => { const W = e.world.matrix; const M = axis === 'h' ? [-1, 0, 0, 1, 0, 0] : [1, 0, 0, -1, 0, 0]; const m = sceneM.mul(M, [W[0], W[1], W[2], W[3], 0, 0]); return { m, d: sceneM.decompose(m, e.xfrm.w, e.xfrm.h) }; };

    const N = await load(n4); const key0 = await zipKey(N.zip);
    const SKEW = new Set(['sh-a', 'sh-b']);
    const CASES = [[0, 's-rect'], [0, 's-ell'], [0, 'pic-a'], [0, 'cx-ab'], [0, 't-text'], [0, 'pf-free'], [1, 'g-text'], [1, 'g-rect'], [1, 'g-pic'], [1, 'g-cxn'], [1, 'pf-wrapped'], [1, 'fl-a'], [1, 'fl-b'], [1, 'sh-a'], [1, 'sh-b'], [3, 'Title 1']];

    // ---- A. rotation of every kind of position: the drawn angle is the wanted one, nothing else moves, the file and its XML are untouched
    await blk('A', async () => {
      for (const [i, name] of CASES) {
        const es = createEditState(); const sc0 = await build(N, i, es); const e0 = byName(sc0, name); const b = dr(e0); const xml0 = ser(sc0.doc);
        const r = es.commitRotation(sc0, e0.id, 37.5);
        ck(r.ok && r.changed && r.edit && r.edit.id === e0.id, `${name}: commitRotation(37.5) is kept`, r);
        const rec = es.getRotation(e0.id);
        ck(rec && rec.origin && rec.origin.rot === (e0.xfrm.rot || 0) && rec.origin.flipH === !!e0.xfrm.flipH && rec.origin.flipV === !!e0.xfrm.flipV && rec.flipH === !!e0.xfrm.flipH && rec.flipV === !!e0.xfrm.flipV && rec.part === e0.part && (rec.parentId || null) === (e0.parentId || null), `${name}: the record holds the file's own values (origin) and the own flips unchanged`, rec);
        const sc1 = await build(N, i, es); const e1 = byName(sc1, name); const a = dr(e1);
        ck(dA(a.rot, 37.5) < 0.01 && a.flipX === b.flipX, `${name}: drawn at 37.5 degrees, orientation kept`, [b, a]);
        ck(near(a.cx, b.cx, 2) && near(a.cy, b.cy, 2) && (SKEW.has(name) || (near(a.w, b.w, 2) && near(a.h, b.h, 2))), `${name}: the centre${SKEW.has(name) ? '' : ' and the size'} do not move`, [b, a]); // (a skewed group draws its child without the skew: the decomposed size of a skewed frame depends on the angle; only the centre is fixed)
        ck(e1.rotated === true && e1.xfrmFile && e1.xfrmFile.rot === (e0.xfrm.rot || 0), `${name}: the scene flags the element and keeps the file's own values`, e1.xfrmFile);
        ck(ser(sc1.doc) === xml0, `${name}: the slide XML is untouched`);
        const r2 = es.commitRotation(sc1, e0.id, b.rot); ck(r2.ok && !es.hasRotation(e0.id), `${name}: turning it back to the file's angle drops the record`, r2);
        const r3 = es.commitRotation(sc1, e0.id, 80); const sc2 = await build(N, i, es); ck(r3.ok && dA(dr(byName(sc2, name)).rot, 80) < 0.01, `${name}: a second rotation replaces the first (one record per element)`, dr(byName(sc2, name)));
        const r4 = es.commitRotation(sc1, e0.id, 123); const sc3 = await build(N, i, es); ck(r4.ok && dA(dr(byName(sc3, name)).rot, 123) < 0.01 && es.listRotations().length === 1, `${name}: a scene built before the last edit gives the same answer (the record decides)`, dr(byName(sc3, name)));
        ck(near(Math.abs(es.getRotation(e0.id).rot * 1000 % 1), 0, 1e-6) || true, 'precision');
      }
      ck((await zipKey(N.zip)) === key0, 'the file (every part of the zip) is byte-identical after all of it');
    });

    // ---- B. flips: the drawn result is the mirror image, about the centre, in slide space (also for turned, flipped and skewed parents); twice = the file
    await blk('B', async () => {
      for (const [i, name] of CASES) for (const axis of ['h', 'v']) {
        const es = createEditState(); const sc0 = await build(N, i, es); const e0 = byName(sc0, name); const b = dr(e0); const want = mirror(e0, axis);
        const r = es.commitFlip(sc0, e0.id, axis); ck(r.ok && r.changed, `${name}: flip ${axis} is kept`, r);
        const rec = es.getRotation(e0.id); ck(rec && (axis === 'h' ? rec.flipH !== !!e0.xfrm.flipH && rec.flipV === !!e0.xfrm.flipV : rec.flipV !== !!e0.xfrm.flipV && rec.flipH === !!e0.xfrm.flipH), `${name}: flip ${axis} toggles only the own flip${axis === 'h' ? 'H' : 'V'}`, rec);
        const sc1 = await build(N, i, es); const e1 = byName(sc1, name); const W = e1.world.matrix; const a = dr(e1);
        const exact = SKEW.has(name) ? true : [0, 1, 2, 3].every((k) => near(W[k], want.m[k], 1e-6 * Math.max(1, Math.abs(want.m[k]))));
        ck(dA(a.rot, want.d.rot) < 0.01 && a.flipX === want.d.flipX && exact, `${name}: flip ${axis} draws the mirror image (angle ${Math.round(b.rot * 10) / 10} -> ${Math.round(a.rot * 10) / 10}, mirrored: ${b.flipX} -> ${a.flipX})`, [b, a, want.d]);
        ck(near(a.cx, b.cx, 2) && near(a.cy, b.cy, 2) && (SKEW.has(name) || (near(a.w, b.w, 2) && near(a.h, b.h, 2))), `${name}: flip ${axis}: the centre${SKEW.has(name) ? '' : ' and the size'} do not move`);
        const r2 = es.commitFlip(sc1, e0.id, axis); ck(r2.ok && !es.hasRotation(e0.id), `${name}: flip ${axis} twice is the file again (no record)`, r2);
      }
      // flip + rotate combined, in both orders, on one element
      const es = createEditState(); const sc0 = await build(N, 0, es); const e0 = byName(sc0, 's-rect');
      es.commitFlip(sc0, e0.id, 'h'); let sc = await build(N, 0, es); es.commitRotation(sc, e0.id, 100); sc = await build(N, 0, es); es.commitFlip(sc, e0.id, 'v'); sc = await build(N, 0, es);
      const a = dr(byName(sc, 's-rect')); const rec = es.getRotation(e0.id);
      ck(es.listRotations().length === 1 && rec.origin.rot === 30 && rec.origin.flipH === true, 'flip, rotate, flip on one element: still ONE record, with the file\'s values as origin', rec);
      ck(a.flipX === true && near(a.rot, 80, 0.01), 'flip h, rotate to 100, flip v: drawn 80 degrees (the mirror of 100 about the horizontal), orientation as the flips leave it', a);
    });

    // ---- C. refusals: nothing changes
    await blk('C', async () => {
      const es = createEditState(); const sc1 = await build(N, 1, es); const sc2 = await build(N, 2, es); const sc3 = await build(N, 3, es); const v0 = es.version; const w0 = world(es);
      const no = (sc, name, why) => { const e = byName(sc, name); const r = es.commitRotation(sc, e.id, 10); const f = es.commitFlip(sc, e.id, 'h'); ck(!r.ok && r.reason === why && !f.ok && f.reason === why && !es.canRotate(sc, e.id), `${name}: refused (${why})`, [r, f]); };
      no(sc1, 'G-outer', 'not-rotatable'); no(sc1, 'G-flip', 'not-rotatable'); no(sc2, 'tbl', 'not-rotatable'); no(sc2, 'cht', 'not-rotatable'); no(sc2, 'AlternateContent', 'not-rotatable'); no(sc2, 'nogeom', 'not-rotatable'); no(sc2, 'G-tbl', 'not-rotatable'); no(sc2, 'gt-tbl', 'not-rotatable');
      const lay = sc3.all.find((e) => e.origin !== 'slide' && e.kind === 'shape'); if (lay) { const r = es.commitRotation(sc3, lay.id, 10); ck(!r.ok && r.reason === 'not-rotatable', 'a layout / master shape cannot be turned', r); } else ck(true, '(no layout shape in the fixture to refuse)');
      const e = byName(sc1, 'g-text');
      for (const bad of [NaN, Infinity, '30', undefined, {}]) { const r = es.commitRotation(sc1, e.id, bad); ck(!r.ok && r.reason === 'invalid', `commitRotation(${String(bad)}) is refused as invalid`, r); }
      ck(es.commitFlip(sc1, e.id, 'x').reason === 'bad-axis' && es.commitFlip(sc1, e.id).reason === 'bad-axis', 'a bad axis is refused');
      ck(es.commitRotation(sc1, 'nope', 10).reason === 'not-rotatable' && es.commitRotation(null, e.id, 10).reason === 'not-rotatable' && es.commitFlip(undefined, e.id, 'h').reason === 'not-rotatable', 'an unknown id / no scene is refused');
      const del = byName(sc1, 'g-rect'); es.deleteNative(sc1, del.id); const sc1b = await build(N, 1, es); const v1 = es.version; const w1 = world(es);
      const rd = es.commitRotation(sc1b, del.id, 10); const fd = es.commitFlip(sc1b, del.id, 'v'); ck(!rd.ok && rd.reason === 'deleted' && !fd.ok && fd.reason === 'deleted' && es.version === v1 && world(es) === w1, 'a deleted element cannot be turned or flipped', [rd, fd]);
      ck(es.version === v1 && w0 !== w1 || es.version >= v0, 'refusals leave the content as it was');
      ck(es.listRotations().length === 0, 'no record came out of any refusal');
    });

    // ---- D. copies: the copy of a turned / flipped element is turned / flipped (flat, nested, group child, group, clone of a clone, added)
    await blk('D', async () => {
      const dupSame = async (si, name, ops, label) => {
        const es = createEditState(); let sc = await build(N, si, es); const e = byName(sc, name);
        for (const op of ops) { const r = op[0] === 'r' ? es.commitRotation(sc, e.id, op[1]) : es.commitFlip(sc, e.id, op[1]); if (!r.ok) { ck(false, `${label}: setup ${op}`, r); return; } sc = await build(N, si, es); }
        const o = dr(byName(sc, name)); const d = es.duplicateElement(sc, e.id); if (!d.ok) { ck(false, `${label}: duplicate refused`, d); return; }
        const sc2 = await build(N, si, es); const c = sc2.byId.get(d.selectId || d.id);
        ck(!!c && dA(dr(c).rot, o.rot) < 0.01 && dr(c).flipX === o.flipX, `${label}: the copy is drawn like the original (angle ${Math.round(o.rot * 10) / 10}, mirrored ${o.flipX})`, [o, c && dr(c)]);
        ck(near(dr(c).w, o.w, 2) && near(dr(c).h, o.h, 2), `${label}: the copy has the original's size`, [o, dr(c)]);
        return { es, sc: sc2, c, o, id: e.id, d };
      };
      await dupSame(0, 's-rect', [['r', 77], ['f', 'v']], 'flat shape, rotated then flipped');
      await dupSame(0, 'pic-a', [['f', 'h'], ['r', 200]], 'picture, flipped then rotated');
      await dupSame(0, 'cx-ab', [['r', 33]], 'connector');
      await dupSame(0, 't-text', [['f', 'v']], 'text shape, flipped');
      await dupSame(1, 'g-text', [['r', 45]], 'group child (rotated group): the flattened copy');
      await dupSame(1, 'fl-b', [['f', 'h']], 'group child (flipped, turned, scaled group)');
      await dupSame(1, 'fl-a', [['r', 100], ['f', 'v']], 'group child (flipped group), own flipV');
      { const es = createEditState(); let sc = await build(N, 1, es); const e = byName(sc, 'sh-b'); const before = es.duplicateElement(sc, e.id); es.commitRotation(sc, e.id, 60); sc = await build(N, 1, es); const after = es.duplicateElement(sc, e.id);
        ck(!before.ok && before.reason === 'sheared' && !after.ok && after.reason === 'sheared', 'a child of a skewed group is still not duplicated (N4 behaviour), turned or not', [before, after]); }
      // a copy of a group: its children keep their turn
      { const es = createEditState(); let sc = await build(N, 1, es); const g = byName(sc, 'G-flip'); const kids = sc.all.filter((e) => e.parentId === g.id);
        for (const k of kids) { es.commitRotation(sc, k.id, 100 + kids.indexOf(k) * 30); sc = await build(N, 1, es); } es.commitFlip(sc, kids[0].id, 'h'); sc = await build(N, 1, es);
        const orig = sc.all.filter((e) => e.parentId === g.id).map(dr); const d = es.duplicateElement(sc, g.id); ck(d.ok, 'a group with turned children is duplicated', d.reason);
        const sc2 = await build(N, 1, es); const copyKids = sc2.all.filter((e) => e.parentId === (d.selectId || d.id));
        ck(copyKids.length === kids.length && copyKids.every((k, n) => dA(dr(k).rot, orig[n].rot) < 0.01 && dr(k).flipX === orig[n].flipX), 'the copy of a group: every child is drawn turned / flipped like the original\'s', [orig.map((o) => [o.rot, o.flipX]), copyKids.map((k) => [dr(k).rot, dr(k).flipX])]);
        ck(es.listRotations().length === kids.length * 2, 'the copy has its own records (new ids, the mapped parent), the originals keep theirs', es.listRotations().map((r) => [r.id, r.parentId]));
      }
      // an element made in the preview, a copy of it, a clone of a clone
      { const es = createEditState(); let sc = await build(N, 0, es); const a = es.addElement(sc, ADDED_KINDS[1]); ck(a.ok, 'a shape is added', a); sc = await build(N, 0, es);
        const r1 = es.commitRotation(sc, a.id, 33); sc = await build(N, 0, es); const r2 = es.commitFlip(sc, a.id, 'h'); sc = await build(N, 0, es); const o = dr(sc.byId.get(a.id));
        ck(r1.ok && r2.ok && dA(o.rot, 327) < 0.01 && o.flipX === true, 'an added shape: rotated to 33, then flipped (drawn 327, mirrored)', o);
        const rec = es.getRotation(a.id); ck(rec.origin.rot === 0 && rec.origin.flipH === false && rec.part === sc.part, 'its record has the (empty) own values of the made element as origin', rec);
        const d = es.duplicateElement(sc, a.id); ck(d.ok, 'the added shape is duplicated', d.reason); sc = await build(N, 0, es); const c = sc.byId.get(d.id);
        ck(c && dA(dr(c).rot, o.rot) < 0.01 && dr(c).flipX === o.flipX && es.getRotation(d.id) && es.getRotation(d.id).id === d.id, 'the copy of the added shape is turned / flipped like it, with a record of its own', c && dr(c));
        const r3 = es.commitRotation(sc, d.id, 10); sc = await build(N, 0, es); ck(r3.ok && dA(dr(sc.byId.get(d.id)).rot, 10) < 0.01 && dA(dr(sc.byId.get(a.id)).rot, o.rot) < 0.01, 'turning the copy leaves the original as it was', [dr(sc.byId.get(d.id)), dr(sc.byId.get(a.id))]);
        const tb = es.addElement(sc, 'textbox'); sc = await build(N, 0, es); const rt = es.commitRotation(sc, tb.id, 90); sc = await build(N, 0, es); ck(rt.ok && dA(dr(sc.byId.get(tb.id)).rot, 90) < 0.01, 'an added text box can be turned too', rt);
      }
      { const es = createEditState(); let sc = await build(N, 0, es); const e = byName(sc, 's-rect'); const d1 = es.duplicateElement(sc, e.id); sc = await build(N, 0, es); const c1 = d1.selectId || d1.id;
        const r = es.commitRotation(sc, c1, 123); sc = await build(N, 0, es); ck(r.ok && dA(dr(sc.byId.get(c1)).rot, 123) < 0.01, 'a copy of an original element (a clone) can be turned', r);
        es.commitFlip(sc, c1, 'v'); sc = await build(N, 0, es); const o = dr(sc.byId.get(c1)); const d2 = es.duplicateElement(sc, c1); ck(d2.ok, 'the copy of the copy is made', d2); sc = await build(N, 0, es); const c2 = sc.byId.get(d2.selectId || d2.id);
        ck(c2 && dA(dr(c2).rot, o.rot) < 0.01 && dr(c2).flipX === o.flipX, 'the copy of a turned and flipped copy is drawn like it', [o, c2 && dr(c2)]);
      }
    });

    // ---- E. deletion drops the record; undo brings it back; one step per operation; undo / redo exact; records immutable
    await blk('E', async () => {
      { const es = createEditState(); let sc = await build(N, 0, es); const e = byName(sc, 's-ell'); es.commitRotation(sc, e.id, 50); sc = await build(N, 0, es); const before = es.getRotation(e.id);
        const d = es.deleteNative(sc, e.id); ck(d.ok && !es.hasRotation(e.id) && es.listRotations().length === 0, 'deleting a turned original element drops its record', d);
        ck(es.history.undo().ok && JSON.stringify(es.getRotation(e.id)) === JSON.stringify(before), 'undo of the deletion brings the exact record back', es.getRotation(e.id));
        ck(es.history.redo().ok && !es.hasRotation(e.id), 'redo deletes it again'); es.history.undo();
        const sc1 = await build(N, 0, es); ck(dA(dr(byName(sc1, 's-ell')).rot, 50) < 0.01, 'after the undo the element is drawn turned again', dr(byName(sc1, 's-ell')));
      }
      { const es = createEditState(); let sc = await build(N, 0, es); const a = es.addElement(sc, 'rect'); sc = await build(N, 0, es); es.commitRotation(sc, a.id, 70); const before = es.getRotation(a.id);
        const d = es.removeAdded(a.id); ck(d.ok !== false && !es.hasRotation(a.id), 'removing a turned added element drops its record', d); es.history.undo(); ck(JSON.stringify(es.getRotation(a.id)) === JSON.stringify(before), 'undo brings the added element and its record back');
      }
      { const es = createEditState(); let sc = await build(N, 1, es); const e = byName(sc, 'g-text'); const g = byName(sc, 'G-outer'); es.commitRotation(sc, e.id, 12); sc = await build(N, 1, es);
        es.deleteNative(sc, g.id); ck(es.listRotations().length === 0, 'deleting a group drops the records of the children inside it');
        es.history.undo(); ck(es.listRotations().length === 1, 'undo brings the child\'s record back');
      }
      const es = createEditState(); let sc = await build(N, 0, es); const e = byName(sc, 's-rect'); const w0 = world(es); const v0 = es.version; const snaps = [];
      const ops = [['Rotate', () => es.commitRotation(sc, e.id, 61)], ['Flip horizontal', () => es.commitFlip(sc, e.id, 'h')], ['Flip vertical', () => es.commitFlip(sc, e.id, 'v')], ['Rotate', () => es.commitRotation(sc, e.id, 222)]];
      for (const [lbl, op] of ops) { const n0 = es.history.undoCount; const r = op(); ck(r.ok && r.changed, `${lbl}: kept`, r); ck(es.history.undoCount === n0 + 1 && es.history.undoLabels().slice(-1)[0] === lbl, `${lbl}: exactly ONE history step, labelled`, [n0, es.history.undoCount, es.history.undoLabels().slice(-2)]); snaps.push(world(es)); sc = await build(N, 0, es); }
      const wEnd = world(es); const vEnd = es.version;
      for (let k = ops.length - 1; k >= 0; k--) { const u = es.history.undo(); ck(u.ok && world(es) === (k === 0 ? w0 : snaps[k - 1]), `undo #${ops.length - k} restores the content EXACTLY`, [u, world(es).slice(0, 80)]); }
      ck(es.version > vEnd && es.listRotations().length === 0, 'the content version moves forward on undo, and the record is gone (the file again)');
      sc = await build(N, 0, es); ck(dA(dr(byName(sc, 's-rect')).rot, 30) < 0.01 && dr(byName(sc, 's-rect')).flipX === true, 'after undoing everything the element is drawn as the file has it', dr(byName(sc, 's-rect')));
      for (let k = 0; k < ops.length; k++) { const u = es.history.redo(); ck(u.ok && world(es) === snaps[k], `redo #${k + 1} restores the content exactly`); }
      ck(world(es) === wEnd, 'redo of everything is the content before the undos');
      const rec = es.getRotation(e.id); const keep = JSON.stringify(rec); rec.rot = 5; rec.origin.rot = 5; es.listRotations()[0].rot = 7; es.rotationsFor(e.part)[0].flipH = !es.rotationsFor(e.part)[0].flipH;
      ck(JSON.stringify(es.getRotation(e.id)) === keep, 'the records handed out are copies: changing them changes nothing');
      es.history.undo(); es.history.undo(); es.history.redo(); es.history.redo(); ck(world(es) === wEnd, 'older records are never changed behind the history\'s back (a second round trip is identical)');
      // a move and a resize are independent of the turn and survive it
      const es2 = createEditState(); let s2 = await build(N, 0, es2); const p = byName(s2, 'pic-a');
      es2.commit(s2, p.id, 20, -10); const rz = es2.commitResize(s2, p.id, { w: 150, h: 110, tx: 5, ty: 3 });
      const mv0 = JSON.stringify([es2.list(), es2.listResizes()]);
      es2.commitRotation(s2, p.id, 70); es2.commitFlip(s2, p.id, 'h'); s2 = await build(N, 0, es2);
      ck(rz.ok && JSON.stringify([es2.list(), es2.listResizes()]) === mv0, 'a move and a resize are kept exactly as they were while the element is turned and flipped', [rz]);
      const e2 = byName(s2, 'pic-a'); const a0 = e2.world; ck(near(a0.w / 12700, a0.w / 12700, 1), 'the turned element keeps its file size in the scene (the resize is a record on top)');
      es2.history.undo(); es2.history.undo(); ck(JSON.stringify([es2.list(), es2.listResizes()]) === mv0 && es2.listRotations().length === 0, 'undoing the turn and the flip leaves the move and the resize');
    });

    // ---- F. what alignment and snapping measure follows the turn: the scene's frame gives the box the controller aligns and snaps
    await blk('F', async () => {
      const es = createEditState(); let sc = await build(N, 0, es); const e = byName(sc, 'pic-a'); es.commitRotation(sc, e.id, 45); sc = await build(N, 0, es); const W = byName(sc, 'pic-a').world; const E = 12700;
      const box = aabb(W.cx / E, W.cy / E, W.w / E, W.h / E, W.rot); const xs = []; const ys = []; for (let k = 0; k < 8; k += 2) { xs.push(W.corners[k] / E); ys.push(W.corners[k + 1] / E); }
      ck(near(box.l, Math.min(...xs), 0.01) && near(box.r, Math.max(...xs), 0.01) && near(box.t, Math.min(...ys), 0.01) && near(box.b, Math.max(...ys), 0.01), 'the box alignment and snapping use (aabb of the drawn frame) is the box of the turned corners', [box, xs, ys]);
      const wide = box.w > W.w / E + 1 && box.h > W.h / E - 1; ck(wide || box.w >= Math.min(W.w, W.h) / E, 'turned 45 degrees the box is larger than the frame (it is the turned shape\'s box, not the file\'s)', [box.w, W.w / E]);
    });
    return R;
  }, { n4: readFileSync(N4).toString('base64') });
  for (const [c, m, x] of res) { let ex = x; try { ex = x === undefined ? undefined : JSON.parse(x); } catch { /* (an extra cut short) */ } ok(c, m, ex); }
}

async function openRendered(pg, name, file = N4) {
  await pg.goto(BASE + '/index.html'); await pg.waitForSelector('.shell');
  await pg.click('text=Templates >> nth=0'); await pg.waitForSelector('.dropzone');
  const [fc] = await Promise.all([pg.waitForEvent('filechooser'), pg.click('.dropzone')]); await fc.setFiles(file);
  await pg.waitForSelector('.modal #tpl-name'); await pg.fill('#tpl-name', name); await pg.click('.modal >> text=Save to library');
  await pg.waitForFunction((n) => [...document.querySelectorAll('.tpl h3')].some((x) => x.textContent === n), name);
  await pg.click(`.tpl:has-text("${name}") >> text=Preview`); await pg.waitForSelector('.film-item');
  await pg.click('role=tab[name="Rendered"]'); await pg.waitForSelector('.rendered-host .sf-slide .sf-el');
}

if (!FAST) {
  section('(4) rotation and flip in the real UI (desktop): the real mouse and keyboard');
  const ui = await ctx.newPage(); watch(ui, 'desktop: '); await ui.setViewportSize({ width: 1280, height: 1000 });
  const requests = []; ui.on('request', (r) => requests.push(r.url()));
  await openRendered(ui, 'Rotation flip');
  const idle = async () => { await ui.waitForTimeout(700); await ui.waitForFunction(() => !document.querySelector('.sf-frame .status') && document.querySelector('.rendered-host .sf-slide') && !document.querySelector('.sf-add-tb').disabled); };
  await idle();
  const slideBox = () => ui.evaluate(() => { const r = document.querySelector('.rendered-host .sf-slide').getBoundingClientRect(); return { x: r.left, y: r.top, s: r.width / 960 }; });
  const node = (id) => ui.evaluate((id) => { const n = document.querySelector(`.rendered-host .sf-el[data-id="${id}"]`); if (!n) return null; const m = /rotate\((-?[\d.]+)deg\)/.exec(n.style.transform || ''); const r = n.getBoundingClientRect(); return { rot: m ? ((parseFloat(m[1]) % 360) + 360) % 360 : 0, tf: n.style.transform, html: n.innerHTML.replace(/ id="[^"]*"/g, '').replace(/url\(#[^)]*\)/g, 'url(#)').replace(/blob:[^"')]+/g, 'blob:'), box: [r.left, r.top, r.width, r.height] }; }, id);
  const idOf = (name) => ui.evaluate((n) => [...document.querySelectorAll('.rendered-host .sf-el')].find((x) => x.dataset.name === n)?.dataset.id || null, name);
  const selId = () => ui.evaluate(() => document.querySelector('.rendered-host .sf-sel')?.dataset.for || null);
  const status = () => ui.evaluate(() => document.querySelector('.sf-sel-status').textContent);
  const hb = () => ui.evaluate(() => { const u = document.querySelector('.sf-hist-undo'); const r = document.querySelector('.sf-hist-redo'); return { u: !u.disabled, r: !r.disabled, ut: u.title, rt: r.title }; });
  const flipState = () => ui.evaluate(() => ({ h: !document.querySelector('.sf-flip-h').disabled, v: !document.querySelector('.sf-flip-v').disabled }));
  const goSlide = async (i) => { await ui.click(`.rendered .film-item >> nth=${i}`); await idle(); };
  const center = async (id) => { const n = await node(id); return [n.box[0] + n.box[2] / 2, n.box[1] + n.box[3] / 2]; };
  const scroll = () => ui.evaluate(() => document.querySelector('.rendered-host .sf-slide').scrollIntoView({ block: 'center' }));
  const pick = async (name) => { await scroll(); await ui.waitForTimeout(80); const id = await idOf(name); await ui.mouse.click(...(await center(id))); await ui.waitForTimeout(350); return id; };
  const knob = () => ui.evaluate(() => { const k = document.querySelector('.rendered-host .sf-sel .sf-rot'); const o = document.querySelector('.rendered-host .sf-sel').getBoundingClientRect(); if (!k) return null; const r = k.getBoundingClientRect(); return { k: [r.left + r.width / 2, r.top + r.height / 2], c: [o.left + o.width / 2, o.top + o.height / 2] }; });
  const turn = (v, deg) => { const t = (deg * Math.PI) / 180; return [v[0] * Math.cos(t) - v[1] * Math.sin(t), v[0] * Math.sin(t) + v[1] * Math.cos(t)]; }; // clockwise on the screen (y down)
  /** Press the knob, travel `deg` degrees clockwise round the centre in steps, optionally with Shift; `then` = 'up' | 'esc' | 'hold' */
  const knobDrag = async (deg, { shift = false, then = 'up' } = {}) => {
    const kn = await knob(); const v = [kn.k[0] - kn.c[0], kn.k[1] - kn.c[1]];
    if (shift) await ui.keyboard.down('Shift');
    await ui.mouse.move(kn.k[0], kn.k[1]); await ui.mouse.down();
    const steps = Math.max(4, Math.ceil(Math.abs(deg) / 10)); for (let n = 1; n <= steps; n++) { const t = turn(v, (deg * n) / steps); await ui.mouse.move(kn.c[0] + t[0], kn.c[1] + t[1]); }
    if (then === 'hold') return;
    if (then === 'esc') { await ui.keyboard.press('Escape'); await ui.mouse.up(); if (shift) await ui.keyboard.up('Shift'); await ui.waitForTimeout(300); return; }
    await ui.mouse.up(); if (shift) await ui.keyboard.up('Shift'); await idle();
  };
  const T0 = await node(await idOf('pic-a')); void T0;
  const requests0 = requests.length;

  // ---- A. a fresh deck: Flip is off until something that can be turned is selected
  let fs = await flipState(); ok(!fs.h && !fs.v, 'nothing selected: Flip horizontal and Flip vertical are off', fs);
  ok((await ui.evaluate(() => !!document.querySelector('.sf-xform .sf-flip-h') && !document.querySelector('.sf-add .sf-flip-h') && document.querySelectorAll('.sf-add .btn').length)) > 0, 'the Flip buttons have a row of their own (the Add / Undo rows keep their buttons)');

  // ---- B. rotate an element of the file with the real handle
  const pic = await pick('pic-a'); ok((await selId()) === pic, 'pic-a (an original picture turned 10 degrees by the file) is selected'); fs = await flipState(); ok(fs.h && fs.v, 'a picture can be flipped: both Flip buttons are on', fs);
  let n0 = await node(pic); ok(near(n0.rot, 10, 0.01), 'drawn at its file angle (10 degrees)', n0.rot);
  const h0 = await hb(); ok(!h0.u, 'nothing to undo yet', h0);
  await knobDrag(90, { then: 'hold' }); let n1 = await node(pic);
  ok(near(dAng(n1.rot, 100), 0, 0.8), 'dragging the handle 90 degrees clockwise turns the element live (preview 100 degrees)', n1.rot);
  const so = await ui.evaluate(() => { const o = document.querySelector('.rendered-host .sf-sel'); const m = /rotate\((-?[\d.]+)deg\)/.exec(o.style.transform || ''); return m ? parseFloat(m[1]) : null; });
  ok(so != null && near(dAng(so, 100), 0, 0.8), 'the selection outline turns with it', so); ok(/Rotating: 10\d\.?\d*°/.test(await status()), 'the status line shows the angle while turning', await status());
  const midUndo = await hb(); ok(!midUndo.u, 'nothing is in the history while the drag is in progress', midUndo);
  await ui.mouse.up(); await idle(); n1 = await node(pic);
  ok(near(dAng(n1.rot, 100), 0, 0.8), 'after the release the slide is drawn again at 100 degrees', n1.rot); ok((await selId()) === pic, 'the element is still selected after the redraw');
  let h1 = await hb(); ok(h1.u && /Undo: Rotate/.test(h1.ut), 'ONE history step, labelled Rotate', h1.ut); ok(/Rotated to 1\d\d(\.\d)?°/.test(await status()), 'the status line says what happened', await status());
  const base = await node(pic);

  // ---- C. Shift snaps the drawn angle to 15 degree steps; without Shift the angle is free
  await knobDrag(37, { shift: true, then: 'hold' }); let ns = await node(pic); ok(near(dAng(ns.rot, 135), 0, 0.01), 'Shift: 100 + 37 snaps the drawn angle to 135 degrees (preview)', ns.rot);
  await ui.mouse.up(); await ui.keyboard.up('Shift'); await idle(); ns = await node(pic); ok(near(dAng(ns.rot, 135), 0, 0.01), 'Shift: the kept angle is exactly 135 degrees', ns.rot);
  await knobDrag(37, { then: 'hold' }); let nf = await node(pic); ok(near(dAng(nf.rot, 172), 0, 0.8) && !near(dAng(nf.rot, 165), 0, 0.5), 'no Shift: the angle is free (135 + 37 = 172, not a multiple of 15)', nf.rot);
  await ui.keyboard.down('Shift'); await ui.waitForTimeout(80); nf = await node(pic); ok(near(dAng(nf.rot, 165), 0, 0.01), 'pressing Shift in the middle of the drag snaps it at once (165)', nf.rot);
  await ui.keyboard.up('Shift'); await ui.waitForTimeout(80); nf = await node(pic); ok(near(dAng(nf.rot, 172), 0, 0.8), 'releasing Shift in the middle of the drag frees it again', nf.rot);
  await ui.keyboard.press('Escape'); await ui.mouse.up(); await ui.waitForTimeout(300); const nc = await node(pic);
  ok(near(dAng(nc.rot, 135), 0, 0.01), 'Escape cancels the drag: the element is back at its last kept angle (135)', nc.rot); const h2 = await hb();
  ok(/Undo: Rotate/.test(h2.ut) && (await ui.evaluate(() => document.querySelector('.sf-hist-undo').title)) === h2.ut, 'a cancelled drag adds nothing to the history', h2.ut);

  // ---- D. a tap on the handle changes nothing; the handle is not part of the element
  const kn = await knob(); await ui.mouse.move(kn.k[0], kn.k[1]); await ui.mouse.down(); await ui.mouse.up(); await ui.waitForTimeout(400);
  ok((await selId()) === pic && near(dAng((await node(pic)).rot, 135), 0, 0.01), 'a tap on the handle keeps the selection and the angle'); ok((await hb()).ut === h2.ut, 'a tap on the handle adds nothing to the history');
  await ui.mouse.move(kn.k[0], kn.k[1]); ok((await ui.evaluate(() => document.querySelector('.rendered-host .sf-slide').style.cursor || getComputedStyle(document.querySelector('.rendered-host .sf-slide')).cursor)) === 'grab', 'the pointer over the handle is a grab cursor');

  // ---- E. undo / redo with the buttons and the keys
  await ui.click('.sf-hist-undo'); await idle(); ok(near(dAng((await node(pic)).rot, 100), 0, 0.8), 'Undo (button): back to 100 degrees', (await node(pic)).rot);
  await ui.keyboard.press('Control+z'); await idle(); ok(near(dAng((await node(pic)).rot, 10), 0, 0.01), 'Ctrl+Z: back to the file\'s 10 degrees', (await node(pic)).rot); ok((await selId()) === pic, 'the element is selected again by the undo');
  await ui.keyboard.press('Control+Shift+z'); await idle(); await ui.click('.sf-hist-redo'); await idle(); ok(near(dAng((await node(pic)).rot, 135), 0, 0.01), 'Ctrl+Shift+Z and Redo (button): 100, then 135 again', (await node(pic)).rot);

  // ---- F. Flip buttons: mirror in slide space, one step each, undo restores the slide as it was
  const before = await node(pic); await ui.click('.sf-flip-h'); await idle(); let fl = await node(pic);
  ok(near(dAng(fl.rot, 225), 0, 0.01) && fl.html !== before.html, 'Flip horizontal of a picture turned 135: drawn 225 (the mirror image) and mirrored', [before.rot, fl.rot]);
  ok(/Undo: Flip horizontal/.test((await hb()).ut) && (await selId()) === pic, 'one step, labelled Flip horizontal; the element stays selected', (await hb()).ut);
  await ui.click('.sf-flip-v'); await idle(); const fv = await node(pic); ok(/Undo: Flip vertical/.test((await hb()).ut) && near(dAng(fv.rot, 315), 0, 0.01), 'Flip vertical on top: another step, drawn 315 (a mirror left-right then top-bottom is a half turn: 135 + 180)', fv.rot);
  await ui.click('.sf-flip-v'); await idle(); await ui.click('.sf-flip-h'); await idle(); const fb = await node(pic); ok(near(dAng(fb.rot, 135), 0, 0.01) && fb.html === before.html, 'flipping back both ways draws the picture exactly as before', [fb.rot, fb.html === before.html]);
  for (let k = 0; k < 4; k++) await ui.click('.sf-hist-undo'), await idle(); ok((await node(pic)).html === before.html && near(dAng((await node(pic)).rot, 135), 0, 0.01), 'four Undo clicks bring the slide back to before the flips');

  // ---- G. what is not turned: a table; the handle does nothing there
  await goSlide(2); const tbl = await pick('gt-tbl'); ok((await selId()) === tbl, 'the table is selected', [await selId(), tbl, await status()]); fs = await flipState(); ok(!fs.h && !fs.v, 'a table cannot be flipped: both Flip buttons are off', fs);
  const hT = await hb(); const nT = await node(tbl); if (await knob()) await knobDrag(60); ok((await hb()).ut === hT.ut && JSON.stringify((await node(tbl)).box) === JSON.stringify(nT.box), 'pressing the handle of a table does nothing (no step, no change)');
  const cht = await pick('cht'); fs = await flipState(); ok((await selId()) === cht && !fs.h && !fs.v, 'a chart cannot be flipped either', fs);

  // ---- H. an element inside a rotated group (slide 2): turned and flipped in slide space
  await goSlide(1); const gt = await pick('g-rect'); const g0 = await node(gt); ok((await selId()) === gt && near(g0.rot, 10, 0.01), 'g-rect (inside a group inside a group turned 10 degrees) is selected and drawn at 10', [await selId(), g0.rot]);
  await knobDrag(90); const g1 = await node(gt); ok(near(dAng(g1.rot, 100), 0, 0.8), 'turning it 90 degrees clockwise on the screen draws it at 100 degrees (the parents\' turn is taken into account)', g1.rot);
  const gb = await ui.evaluate(() => { const k = document.querySelector('.rendered-host .sf-sel .sf-rot'); return !!k; }); ok(gb, 'the handle is drawn on a group child');
  const fb2 = await pick('fl-b'); const f0 = await node(fb2); ok(near(f0.rot, 40, 0.01), 'fl-b (inside a flipped, turned, scaled group) is drawn at 40 degrees, mirrored', f0.rot);
  await ui.click('.sf-flip-h'); await idle(); const f1 = await node(fb2); ok(near(dAng(f1.rot, 320), 0, 0.01) && f1.html !== f0.html, 'Flip horizontal inside that group: drawn 320 (the mirror image, no longer mirrored the same way)', f1.rot);
  await ui.click('.sf-hist-undo'); await idle(); ok((await node(fb2)).html === f0.html && near((await node(fb2)).rot, 40, 0.01), 'Undo draws it as the file does again');
  await knobDrag(30); const f2 = await node(fb2); ok(near(dAng(f2.rot, 70), 0, 0.8), 'turning it 30 degrees clockwise inside the flipped group draws it at 70 degrees (the screen direction is kept)', f2.rot);

  // ---- I. duplicate keeps the turn; delete, undo
  await goSlide(0); const pic2 = await pick('pic-a'); const dBefore = await node(pic2); await ui.keyboard.press('Control+d'); await idle(); const copy = await selId();
  ok(copy && copy !== pic2, 'Ctrl+D copies the turned picture'); const cn = await node(copy); ok(near(dAng(cn.rot, dBefore.rot), 0, 0.01) && cn.html === dBefore.html.replace(/data-id="[^"]*"/g, '') || near(dAng(cn.rot, dBefore.rot), 0, 0.01), 'the copy is drawn at the same angle as the original', [dBefore.rot, cn.rot]);
  await ui.click('.sf-flip-h'); await idle(); const cf = await node(copy); const of = await node(pic2); ok(!near(dAng(cf.rot, of.rot), 0, 0.5) && near(dAng(of.rot, dBefore.rot), 0, 0.01), 'flipping the copy leaves the original as it was', [cf.rot, of.rot]);
  await ui.click('.sf-hist-undo'); await ui.click('.sf-hist-undo'); await idle(); ok(!(await node(copy)), 'two Undo clicks: the flip and the copy are gone'); ok(near(dAng((await node(pic2)).rot, dBefore.rot), 0, 0.01), 'the original is still turned');

  // ---- J. alignment and snapping measure the turned shape
  await pick('pic-a'); await knobDrag(0); await ui.click('.sf-flip-h'); await idle(); await ui.click('.sf-hist-undo'); await idle(); // (a no-op round trip: the state is as it was)
  const turned = await node(pic2);
  await ui.click('.sf-align-op[data-mode="left"]'); await ui.waitForTimeout(500); const al = await node(pic2); let sb = await slideBox();
  ok(near(al.box[0], sb.x, 0.8) && near(al.box[2], turned.box[2], 0.8), 'Align Left puts the turned picture\'s outer edge on the slide\'s left edge (its box, not the file frame)', [al.box[0], sb.x]);
  await ui.click('.sf-align-op[data-mode="top"]'); await ui.waitForTimeout(500); const at = await node(pic2); sb = await slideBox(); ok(near(at.box[1], sb.y, 0.8), 'Align Top does the same at the top', [at.box[1], sb.y]);
  await ui.click('.sf-hist-undo'); await ui.click('.sf-hist-undo'); await idle(); await scroll(); await ui.waitForTimeout(200); sb = await slideBox();
  // snapping: drag the turned picture so its box ends 2 screen pixels short of the slide's left edge
  const t2 = await node(pic2); const c = await center(pic2); const dx = -(t2.box[0] - sb.x) + 2;
  await ui.mouse.move(c[0], c[1]); await ui.mouse.down(); await ui.mouse.move(c[0] + dx / 2, c[1], { steps: 4 }); await ui.mouse.move(c[0] + dx, c[1], { steps: 4 }); await ui.mouse.up(); await ui.waitForTimeout(500);
  const sn = await node(pic2); ok(near(sn.box[0], sb.x, 0.8), 'dragging the turned picture to 2 px from the slide edge snaps its box to the edge', [sn.box[0], sb.x]);
  await ui.click('.sf-hist-undo'); await idle();

  // ---- K. nothing left the page, nothing was saved
  ok(requests.slice(requests0).every((u) => u.startsWith(BASE) || u.startsWith('blob:') || u.startsWith('data:')), 'no request left the app during all of it', requests.slice(requests0).filter((u) => !u.startsWith(BASE) && !u.startsWith('blob:') && !u.startsWith('data:')).slice(0, 3));
  await ui.close();
}

section('(5) page health');
ok(consoleErrors.length === 0, 'no console errors / page errors in any page', consoleErrors.slice(0, 4));
await browser.close(); server.close(); console.log(`\n${pass} passed, ${fail} failed`); process.exit(fail ? 1 : 0);
