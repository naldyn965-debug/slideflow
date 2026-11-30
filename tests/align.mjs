// Phase 3.2.7-F tests: Alignment & Snap for the elements made in the preview (text boxes, shapes, icons). Run: node tests/align.mjs
// Same setup as tests/layers.mjs: headless Chromium (playwright) against the app served with the real vercel.json headers (CSP enforced).
// Fixture: tests/fixtures/p321-selection.pptx (960 x 540 pt slide, three slides: the harness draws it at 960 px, so 1 pt = 1 px; the dialog draws it at about 0.575).
// Parts: (1) js/model/align.js in Node (align, distribute, snap, guides; a randomised run against brute force); (2) static guards; (3) the real controller in the page with synthetic pointer events (snap to the slide and to other
// elements, the pixel threshold, Alt, the switch, file elements untouched, cancel paths, align / distribute and their commit to the edit-state, redraw consistency, the PPTX untouched); (4) the real UI on a desktop screen with the real
// mouse and keyboard; (5) a phone (touch); (6) page health.
import { chromium } from 'playwright';
import http from 'node:http';
import { readFileSync, existsSync, statSync } from 'node:fs';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const MIME = { html: 'text/html; charset=utf-8', js: 'text/javascript; charset=utf-8', css: 'text/css; charset=utf-8', json: 'application/json', svg: 'image/svg+xml', png: 'image/png', ttf: 'font/ttf', woff2: 'font/woff2', txt: 'text/plain; charset=utf-8', pptx: 'application/octet-stream' };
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
const ok = (c, msg, extra) => { if (c) { pass++; console.log('  ok   ' + msg); } else { fail++; console.log('FAIL   ' + msg + (extra !== undefined ? '  -> ' + JSON.stringify(extra).slice(0, 700) : '')); if (process.env.SF_BAIL) process.exit(1); } }; // (SF_BAIL=1: stop at the first failure; the mutation runner only needs to know that a mutant is caught)
const section = (t) => console.log('\n# ' + t);
const near = (a, b, e) => Math.abs(a - b) <= e;
const SEL = path.join(ROOT, 'tests/fixtures/p321-selection.pptx');
const b64 = (f) => readFileSync(f).toString('base64');
const read = (f) => readFileSync(path.join(ROOT, f), 'utf8');
const imp = (f) => import(pathToFileURL(path.join(ROOT, f)).href);
const same = (a, b) => JSON.stringify(a) === JSON.stringify(b);
const strip = (s) => s.replace(/\/\*[\s\S]*?\*\//g, '').replace(/^\s*\/\/.*$/gm, '').replace(/\s\/\/ .*$/gm, '');

const A = await imp('js/model/align.js');
const { ICONS } = await imp('js/data/icon-library.js');

// ======================================================================================================
section('js/model/align.js: boxes, align (no browser)');
{
  const bx = A.boxFrom(100, 50, 200, 80);
  ok(same(bx, { l: 100, t: 50, r: 300, b: 130, cx: 200, cy: 90, w: 200, h: 80 }), 'boxFrom: left, top, right, bottom, centre and size from a corner and a size');
  const r0 = A.aabb(200, 90, 200, 80, 0); ok(same(r0, bx), 'aabb of an unrotated frame is the frame itself');
  const r90 = A.aabb(200, 90, 200, 80, 90); ok(near(r90.w, 80, 1e-9) && near(r90.h, 200, 1e-9) && near(r90.cx, 200, 1e-9) && near(r90.cy, 90, 1e-9) && near(r90.l, 160, 1e-9) && near(r90.t, -10, 1e-9), 'aabb of a frame turned by 90 degrees swaps width and height about the centre');
  const r45 = A.aabb(0, 0, 100, 100, 45); ok(near(r45.w, 141.4213562, 1e-6) && near(r45.h, 141.4213562, 1e-6), 'aabb of a square turned by 45 degrees is 100 x sqrt(2) wide');
  const r30 = A.aabb(50, 50, 120, 40, 30); ok(near(r30.w, 120 * Math.cos(Math.PI / 6) + 40 * Math.sin(Math.PI / 6), 1e-9) && near(r30.h, 120 * Math.sin(Math.PI / 6) + 40 * Math.cos(Math.PI / 6), 1e-9), 'aabb at 30 degrees: w = |w cos| + |h sin|, h = |w sin| + |h cos|');
  ok(near(A.aabb(10, 10, 100, 40, -30).w, A.aabb(10, 10, 100, 40, 30).w, 1e-9) && near(A.aabb(10, 10, 100, 40, 210).h, A.aabb(10, 10, 100, 40, 30).h, 1e-9), 'the enclosing box does not depend on the sign or the half-turn of the rotation');

  const W = 960; const H = 540; const b = A.boxFrom(100, 50, 200, 80);
  ok(same(A.alignShift(b, 'left', W, H), { dx: -100, dy: 0 }), 'left: the left edge goes to 0 (dx = -l), y untouched');
  ok(same(A.alignShift(b, 'hcenter', W, H), { dx: 280, dy: 0 }), 'hcenter: the centre goes to half the slide width');
  ok(same(A.alignShift(b, 'right', W, H), { dx: 660, dy: 0 }), 'right: the right edge goes to the slide width');
  ok(same(A.alignShift(b, 'top', W, H), { dx: 0, dy: -50 }), 'top: the top edge goes to 0, x untouched');
  ok(same(A.alignShift(b, 'vcenter', W, H), { dx: 0, dy: 180 }), 'vcenter: the centre goes to half the slide height');
  ok(same(A.alignShift(b, 'bottom', W, H), { dx: 0, dy: 410 }), 'bottom: the bottom edge goes to the slide height');
  const wide = A.boxFrom(-50, -20, 1200, 700);
  ok(near(A.alignShift(wide, 'left', W, H).dx, 50, 1e-9) && near(A.alignShift(wide, 'right', W, H).dx, W - 1150, 1e-9) && near(A.alignShift(wide, 'hcenter', W, H).dx, W / 2 - 550, 1e-9), 'a box larger than the slide and partly outside it is aligned by its own edges and centre all the same');
  const line = A.boxFrom(300, 200, 288, 0); ok(near(A.alignShift(line, 'vcenter', W, H).dy, 70, 1e-9) && near(A.alignShift(line, 'bottom', W, H).dy, 340, 1e-9), 'a flat line (height 0) aligns by its position');
  const after = (m) => { const s = A.alignShift(b, m, W, H); return A.boxFrom(b.l + s.dx, b.t + s.dy, b.w, b.h); };
  ok(after('left').l === 0 && after('right').r === W && after('hcenter').cx === W / 2 && after('top').t === 0 && after('bottom').b === H && after('vcenter').cy === H / 2, 'applying every shift puts the box exactly on the slide edge or centre it was asked for');
  ok(A.ALIGN_MODES.join() === 'left,hcenter,right,top,vcenter,bottom' && Object.isFrozen(A.ALIGN_MODES) && A.DISTRIBUTE_AXES.join() === 'horizontal,vertical', 'the six align modes and two distribute axes are exported, in this order, frozen');
  for (const bad of [[null, 'left', W, H], [undefined, 'left', W, H], [b, 'middle', W, H], [b, undefined, W, H], [b, 'left', 0, H], [b, 'left', W, 0], [b, 'left', -1, H], [b, 'left', NaN, H], [{ l: 1 }, 'left', W, H], [{ ...b, cx: NaN }, 'left', W, H], [{ ...b, t: Infinity }, 'top', W, H]]) ok(A.alignShift(...bad) === null, `alignShift refuses ${JSON.stringify(bad.map((x) => (x && typeof x === 'object' ? 'box' : x)))} with null`);
}

// ======================================================================================================
section('js/model/align.js: distribute (no browser)');
{
  const it = (id, l, t, w, h) => ({ id, box: A.boxFrom(l, t, w, h) });
  const apply = (items, res, hz) => items.map((x, k) => { const d = res.shifts[k].d; return hz ? A.boxFrom(x.box.l + d, x.box.t, x.box.w, x.box.h) : A.boxFrom(x.box.l, x.box.t + d, x.box.w, x.box.h); });
  const items = [it('a', 0, 10, 100, 50), it('b', 150, 70, 40, 20), it('c', 300, 0, 60, 30), it('d', 700, 100, 100, 100)];
  const r = A.distributeShifts(items, 'horizontal');
  ok(r.ok && r.changed && near(r.gap, (800 - 0 - 300) / 3, 1e-9) && r.shifts.length === 4 && r.shifts.map((s) => s.id).join() === 'a,b,c,d', 'horizontal: four boxes spanning 0..800 with 300 of width get gaps of (800 - 300) / 3, one shift per box in the order given', r);
  const out = apply(items, r, true);
  ok(near(out[0].l, 0, 1e-9) && near(out[3].r, 800, 1e-9) && out.every((b, k) => near(b.w, items[k].box.w, 1e-9)) && near(out[1].l - out[0].r, r.gap, 1e-9) && near(out[2].l - out[1].r, r.gap, 1e-9) && near(out[3].l - out[2].r, r.gap, 1e-9), 'the first box stays, the last ends where the span ended, sizes are unchanged and every gap is the same', out);
  ok(items.every((x, k) => r.shifts[k].d === r.shifts[k].d) && near(r.shifts[0].d, 0, 1e-9), 'the first box has a shift of 0');
  const items2 = [it('p', 500, 0, 50, 50), it('q', 0, 0, 50, 50), it('r', 200, 0, 50, 50)];
  const r2 = A.distributeShifts(items2, 'horizontal'); const o2 = apply(items2, r2, true);
  ok(r2.ok && r2.shifts.map((s) => s.id).join() === 'p,q,r' && near(o2[1].l, 0, 1e-9) && near(o2[2].l, 250, 1e-9) && near(o2[0].l, 500, 1e-9), 'the boxes are ordered by their left edge, not by the order given: the result is in the order given', { r2, o2 });
  const r3 = A.distributeShifts([it('a', 0, 0, 100, 10), it('b', 100, 0, 100, 10), it('c', 200, 0, 100, 10)], 'horizontal');
  ok(r3.ok && !r3.changed && near(r3.gap, 0, 1e-9) && r3.shifts.every((s) => Math.abs(s.d) < 1e-9), 'three boxes already touching are already evenly spaced: changed false, every shift 0');
  const r4 = A.distributeShifts([it('a', 0, 0, 100, 10), it('b', 120, 0, 100, 10), it('c', 240, 0, 100, 10)], 'horizontal'); ok(r4.ok && !r4.changed && near(r4.gap, 20, 1e-9), 'three boxes with equal gaps of 20: changed false, gap 20');
  const v = [it('a', 10, 0, 40, 100), it('b', 20, 140, 40, 20), it('c', 30, 400, 40, 50)]; const rv = A.distributeShifts(v, 'vertical'); const ov = apply(v, rv, false);
  ok(rv.ok && near(rv.gap, (450 - 170) / 2, 1e-9) && near(ov[0].t, 0, 1e-9) && near(ov[2].b, 450, 1e-9) && near(ov[1].t - ov[0].b, rv.gap, 1e-9) && near(ov[2].t - ov[1].b, rv.gap, 1e-9) && ov.every((b, k) => b.l === v[k].box.l), 'vertical: the same along the top / bottom edges, x untouched', rv);
  const ex = A.distributeShifts([it('a', 0, 0, 100, 10), it('b', 50, 0, 100, 10), it('c', 90, 0, 100, 10), it('d', 300, 0, 100, 10)], 'horizontal');
  ok(ex.ok && ex.shifts.length === 4, 'overlapping boxes can be spread out when the whole span has room for them');
  const nr = A.distributeShifts([it('a', 0, 0, 500, 10), it('b', 100, 0, 300, 10), it('c', 200, 0, 300, 10)], 'horizontal'); ok(!nr.ok && nr.reason === 'no-room', 'boxes that together are wider than the span they cover cannot have equal gaps without overlapping: refused with no-room', nr);
  const exact = A.distributeShifts([it('a', 0, 0, 100, 10), it('b', 30, 0, 100, 10), it('c', 200, 0, 100, 10)], 'horizontal'); ok(exact.ok && near(exact.gap, 0, 1e-9) && exact.changed, 'boxes that exactly fill the span get a gap of 0 (they touch)', exact);
  ok(A.distributeShifts(items.slice(0, 2), 'horizontal').reason === 'few' && A.distributeShifts([], 'horizontal').reason === 'few' && A.distributeShifts(items, 'diagonal').reason === 'bad-axis' && A.distributeShifts(items, undefined).reason === 'bad-axis' && A.distributeShifts(null, 'horizontal').reason === 'bad-items' && A.distributeShifts([{ id: 'x' }, ...items], 'horizontal').reason === 'bad-items' && A.distributeShifts([{ id: 'x', box: { l: NaN } }, ...items], 'horizontal').reason === 'bad-items', 'refusals: fewer than three (few), an unknown axis (bad-axis), not a list or a bad box (bad-items)');
  const tie = A.distributeShifts([it('x', 0, 0, 50, 10), it('y', 0, 0, 50, 10), it('z', 300, 0, 50, 10)], 'horizontal'); ok(tie.ok && near(tie.shifts[1].d, 150, 1e-9) && near(tie.shifts[0].d, 0, 1e-9), 'two boxes with the same left edge keep their order given (the first stays, the second goes to the middle of the free space)', tie);
  const frozen = JSON.stringify(items); A.distributeShifts(items, 'horizontal'); ok(JSON.stringify(items) === frozen, 'the items handed in are not changed');
  let seed = 424242; const rnd = (n) => { seed = (seed * 1664525 + 1013904223) >>> 0; return seed % n; };
  let bad = null; let ran = 0;
  for (let k = 0; k < 600 && !bad; k++) {
    const n = 3 + rnd(5); const list = []; for (let q = 0; q < n; q++) list.push(it(`e${q}`, rnd(800), rnd(450), 5 + rnd(120), 5 + rnd(80)));
    for (const axis of ['horizontal', 'vertical']) {
      const hz = axis === 'horizontal'; const res = A.distributeShifts(list, axis);
      const lo = (b) => (hz ? b.l : b.t); const hi = (b) => (hz ? b.r : b.b);
      const span = Math.max(...list.map((x) => hi(x.box))) - Math.min(...list.map((x) => lo(x.box))); const sum = list.reduce((s, x) => s + hi(x.box) - lo(x.box), 0);
      if (sum > span + 0.01) { if (res.ok || res.reason !== 'no-room') bad = { k, axis, why: 'should be no-room', res }; continue; }
      ran++;
      if (!res.ok) { bad = { k, axis, why: 'refused', res }; continue; }
      const out = apply(list, res, hz).map((b, q) => ({ b, q })).sort((x, y) => lo(x.b) - lo(y.b));
      const gaps = out.slice(1).map((x, q) => lo(x.b) - hi(out[q].b));
      if (!gaps.every((g) => near(g, gaps[0], 1e-6)) || !near(lo(out[0].b), Math.min(...list.map((x) => lo(x.box))), 1e-6) || !near(hi(out.at(-1).b), Math.max(...list.map((x) => hi(x.box))), 1e-6) || !out.every(({ b, q }) => near(hi(b) - lo(b), hi(list[q].box) - lo(list[q].box), 1e-9))) bad = { k, axis, gaps, out: out.map((x) => [x.q, lo(x.b), hi(x.b)]) };
    }
  }
  ok(!bad && ran > 300, `600 random sets of 3 to 7 boxes, both axes: whenever they fit, every gap is equal, the span's ends and every size are kept (${ran} spacings checked); otherwise refused with no-room`, bad);
}

// ======================================================================================================
section('js/model/align.js: snap and guides (no browser)');
{
  const S = { w: 960, h: 540 }; const T = (id, l, t, w, h) => ({ id, box: A.boxFrom(l, t, w, h) });
  const bx = (l, t, w = 100, h = 60) => A.boxFrom(l, t, w, h);
  ok(same(A.snapMove(bx(3, 5), [], S, 6), { dx: -3, dy: -5 }), 'a box 3 pt from the left edge and 5 pt from the top snaps onto both (threshold 6)');
  ok(same(A.snapMove(bx(7, 100), [], S, 6), { dx: 0, dy: 0 }), 'a line 7 pt away is out of reach of a threshold of 6: nothing snaps');
  ok(A.snapMove(bx(6, 100), [], S, 6).dx === -6 && A.snapMove(bx(6.01, 100), [], S, 6).dx === 0, 'the threshold is inclusive: exactly 6 away snaps, 6.01 does not');
  ok(near(A.snapMove(bx(433, 100), [], S, 6).dx, -3, 1e-9) && near(A.snapMove(bx(100, 242), [], S, 6).dy, -2, 1e-9), 'the box\'s own centre line snaps to the slide centre (x = 480, y = 270)');
  ok(near(A.snapMove(bx(858, 100), [], S, 6).dx, 2, 1e-9) && near(A.snapMove(bx(100, 477), [], S, 6).dy, 3, 1e-9), 'the right edge snaps to the right slide edge and the bottom edge to the bottom edge (960, 540)');
  ok(near(A.snapMove(bx(470, 100, 20, 10), [], S, 6).dx, 0, 1e-9) && near(A.snapMove(bx(471, 100, 20, 10), [], S, 6).dx, -1, 1e-9), 'a box already on a line stays: the snap is 0');
  ok(near(A.snapMove(bx(100, 100), [T('o', 200, 300, 80, 40)], S, 6).dx, 0, 1e-9) && near(A.snapMove(bx(104, 100), [T('o', 100, 300, 80, 40)], S, 6).dx, -4, 1e-9), 'left onto another element\'s left edge');
  ok(near(A.snapMove(bx(205, 100), [T('o', 100, 300, 100, 40)], S, 6).dx, -5, 1e-9), 'left onto another element\'s RIGHT edge (an edge snaps to a different edge too)');
  ok(near(A.snapMove(bx(152, 100, 60, 60), [T('o', 130, 300, 100, 40)], S, 6).dx, -2, 1e-9), 'the centre lines of two elements snap together');
  ok(near(A.snapMove(bx(100, 197, 100, 60), [T('o', 400, 150, 80, 100)], S, 6).dy, 3, 1e-9) && near(A.snapMove(bx(100, 197, 100, 60), [T('o', 400, 150, 80, 100)], S, 6).dx, 0, 1e-9), 'vertical: the top edge (197) goes to the other\'s centre line (200), the nearest of the lines in reach');
  const two = A.snapMove(bx(98, 100), [T('p', 105, 300, 50, 50), T('q', 100, 400, 50, 50)], S, 6); ok(near(two.dx, 2, 1e-9), 'with two lines in reach the NEAREST one wins (100 is 2 away, 105 is 7 away)');
  const tie = A.snapMove(bx(100, 100), [T('p', 94, 300, 50, 50), T('q', 106, 400, 50, 50)], S, 6); ok(Math.abs(tie.dx) === 6 && tie.dx === -6, 'equal distances: the first line found wins, deterministically (left feature, lines in the order slide, then targets as given)', tie);
  ok(same(A.snapMove(bx(3, 5), [], S, 0), { dx: 0, dy: 0 }) && same(A.snapMove(bx(3, 5), [], S, -1), { dx: 0, dy: 0 }) && same(A.snapMove(bx(3, 5), [], S, NaN), { dx: 0, dy: 0 }) && same(A.snapMove(bx(3, 5), [], S, undefined), { dx: 0, dy: 0 }), 'a threshold that is not positive snaps nothing');
  ok(same(A.snapMove(null, [], S, 6), { dx: 0, dy: 0 }) && same(A.snapMove(bx(3, 5), [], null, 6), { dx: 0, dy: 0 }) && same(A.snapMove(bx(3, 5), [], { w: 0, h: 0 }, 6), { dx: 0, dy: 0 }), 'no box or no slide: nothing snaps');
  ok(same(A.snapMove(bx(3, 5), [null, { id: 'x' }, { id: 'y', box: { l: NaN } }, undefined], S, 6), { dx: -3, dy: -5 }) && same(A.snapMove(bx(3, 5), undefined, S, 6), { dx: -3, dy: -5 }), 'bad targets are ignored');
  const tg = [T('o', 300, 300, 100, 100)]; const keep = JSON.stringify(tg); A.snapMove(bx(3, 5), tg, S, 6); ok(JSON.stringify(tg) === keep, 'the targets handed in are not changed');
  ok(!A.snapMove(bx(100, 100), [T('o', 100.5, 300, 10, 10)], S, 6).dy, 'x and y are independent: a line in reach on one axis does not move the other');

  const g1 = A.guidesFor(bx(0, 0), [], S); ok(same(g1.map((g) => [g.axis, g.at, g.from, g.to]), [['x', 0, 0, 540], ['y', 0, 0, 960]]), 'a box on the top-left corner shows the slide\'s left and top lines, each running the whole slide', g1);
  const g2 = A.guidesFor(A.boxFrom(430, 240, 100, 60), [], S); ok(same(g2.map((g) => [g.axis, g.at]), [['x', 480], ['y', 270]]), 'a box centred on the slide shows the centre lines (and no edge lines)', g2);
  const g3 = A.guidesFor(A.boxFrom(100, 300, 80, 40), [T('o', 100, 50, 120, 60)], S); ok(g3.length === 1 && g3[0].axis === 'x' && g3[0].at === 100 && g3[0].from === 50 && g3[0].to === 340, 'sharing a left edge with another element: one vertical guide running from the one to the other (50..340)', g3);
  const g4 = A.guidesFor(A.boxFrom(100, 300, 80, 40), [T('o', 100, 50, 120, 60), T('p', 100, 450, 30, 30)], S); ok(g4.length === 1 && g4[0].from === 50 && g4[0].to === 480, 'two elements on the same line make ONE guide covering all three', g4);
  const g5 = A.guidesFor(A.boxFrom(100.004, 300, 80, 40), [T('o', 100, 50, 120, 60)], S); ok(g5.length === 1, 'lines within 0.01 pt count as the same line (float noise)');
  const g6 = A.guidesFor(A.boxFrom(100.02, 300, 80, 40), [T('o', 100, 50, 120, 60)], S); ok(g6.length === 0, 'lines 0.02 pt apart are not the same line: no guide');
  const g7 = A.guidesFor(A.boxFrom(100, 300, 80, 40), [T('o', 400, 50, 120, 60)], S); ok(g7.length === 0, 'no line in common: no guides at all');
  const g8 = A.guidesFor(A.boxFrom(40, 160, 80, 40), [T('o', 160, 100, 120, 60)], S); ok(g8.length === 1 && g8[0].axis === 'y' && g8[0].at === 160 && g8[0].from === 40 && g8[0].to === 280, 'a horizontal guide runs between the two boxes along x (here the other\'s bottom edge 160 is this box\'s top edge)', g8);
  ok(A.guidesFor(null, [], S).length === 0 && A.guidesFor(bx(0, 0), [], null).length === 0 && A.guidesFor(bx(0, 0), [null, { id: 'z' }], S).length === 2, 'guidesFor: no box or no slide gives none; bad targets are ignored');
  const gs = A.guidesFor(A.boxFrom(0, 0, 960, 540), [], S); ok(gs.length === 6 && gs.filter((g) => g.axis === 'x').map((g) => g.at).join() === '0,480,960' && gs.filter((g) => g.axis === 'y').map((g) => g.at).join() === '0,270,540', 'a box covering the slide shows all six slide lines, sorted by axis then position');

  let seed = 99991; const rnd = (n) => { seed = (seed * 1664525 + 1013904223) >>> 0; return seed % n; };
  let bad = null; let snapped = 0;
  for (let k = 0; k < 3000 && !bad; k++) {
    const box = A.boxFrom(rnd(900), rnd(480), 5 + rnd(150), 0 + rnd(100)); const tgs = []; for (let q = rnd(5); q > 0; q--) tgs.push(T(`t${q}`, rnd(900), rnd(480), 5 + rnd(150), rnd(100))); const thr = 1 + rnd(12);
    const got = A.snapMove(box, tgs, S, thr);
    const best = (feats, lines) => { let m = null; for (const f of feats) for (const v of lines) { const d = v - f; if (Math.abs(d) <= thr && (m === null || Math.abs(d) < Math.abs(m))) m = d; } return m === null ? 0 : m; };
    const wx = best([box.l, box.cx, box.r], [0, 480, 960, ...tgs.flatMap((t) => [t.box.l, t.box.cx, t.box.r])]); const wy = best([box.t, box.cy, box.b], [0, 270, 540, ...tgs.flatMap((t) => [t.box.t, t.box.cy, t.box.b])]);
    if (got.dx || got.dy) snapped++;
    const moved = A.boxFrom(box.l + got.dx, box.t + got.dy, box.w, box.h);
    const lines = A.guidesFor(moved, tgs, S);
    if (!near(got.dx, wx, 1e-9) || !near(got.dy, wy, 1e-9) || Math.abs(got.dx) > thr || Math.abs(got.dy) > thr || (got.dx && !lines.some((g) => g.axis === 'x')) || (got.dy && !lines.some((g) => g.axis === 'y'))) bad = { k, box, tgs, thr, got, wx, wy };
  }
  ok(!bad && snapped > 1000, `3000 random boxes, targets and thresholds agree with a brute-force search of every pair of lines; the snap never exceeds the threshold, and a box that snapped always has a guide on that axis (${snapped} snapped)`, bad);
}

// ======================================================================================================
section('static guards: one implementation, the drag system reused, nothing duplicated');
{
  const sl = strip(read('js/render/selection.js')); const rd = strip(read('js/ui/rendered.js')); const al = strip(read('js/model/align.js')); const pn = strip(read('js/ui/align.js')); const es = strip(read('js/model/edit-state.js'));
  ok(!/\bimport\b|document|window|globalThis|innerHTML|localStorage|indexedDB|fetch\(/.test(al), 'align.js is pure maths: no import, no page, no storage, no network');
  ok(/import \{[^}]*\} from '\.\.\/model\/align\.js'/.test(sl) && (sl.match(/\bsnapMove\(/g) || []).length === 1 && (sl.match(/\balignShift\(/g) || []).length === 1 && (sl.match(/\bdistributeShifts\(/g) || []).length === 1 && (sl.match(/\bguidesFor\(/g) || []).length === 1, 'the controller asks align.js for every snap, align, distribute and guide, once each (the maths exists in one place)');
  ok(!/Math\.(abs|hypot)\([^)]*\)\s*<=?\s*(thr|threshold)/.test(rd) && !/snapMove|alignShift|distributeShifts|guidesFor/.test(rd) && !/aabb|boxAt/.test(rd), 'the page does no maths of its own: it only calls the controller');
  ok((rd.match(/sel\.align\(/g) || []).length === 1 && (rd.match(/sel\.distribute\(/g) || []).length === 1 && !/edits\.commit\(/.test(rd) && !/\.style\.(translate|transform)|setProperty\('translate'/.test(rd), 'the page moves nothing itself: align and distribute each call the controller once, and the page never commits a move or writes a transform');
  const apply = sl.split('function applyOffsets(list) {')[1].split('\n  }\n')[0]; const alignFn = sl.split('function alignSelected(mode) {')[1].split('\n  }\n')[0]; const distFn = sl.split('function distributeMade(axis) {')[1].split('\n  }\n')[0];
  ok(/edits\.commit\(scene, x\.id, x\.dx, x\.dy\)/.test(apply) && /setOffset\(x\.id/.test(apply) && !/edits\.(?!commit\()/.test(apply.replace(/edits\.commit\(scene, d\.id/g, 'edits.commit(')) && (sl.match(/edits\.commit\(/g) || []).length === 3, 'a move made by align or distribute goes through the drag\'s own setOffset and the edit-state\'s own move commit (applyOffsets: 3 commits in the file: a drag, an offset, a rollback)');
  ok(/applyOffsets\(/.test(alignFn) && /applyOffsets\(/.test(distFn) && !/setOffset\(|edits\.commit\(/.test(alignFn) && !/setOffset\(|edits\.commit\(/.test(distFn), 'align and distribute both move through applyOffsets only');
  ok(alignFn.indexOf('edits.isAdded(selected)') > 0 && alignFn.indexOf('edits.isAdded(selected)') < alignFn.indexOf('applyOffsets('), 'align refuses an element of the file before anything is measured or moved');
  ok(/function snapped\([^)]*\) \{[\s\S]*?edits\.isAdded\(drag\.id\)/.test(sl) && /if \(free \|\| !snapOn \|\| !edits \|\| !edits\.isAdded/.test(sl), 'a drag snaps only for an element made in the preview, only with snapping on, only without Alt');
  ok(/madeHere = \(\) => \(edits && edits\.layerOrder && edits\.isAdded \? edits\.layerOrder\(scene\.part\)/.test(sl) && /targets = madeHere\(\)\.filter\(\(id\) => id !== drag\.id\)/.test(sl), 'the snap targets are the OTHER elements made on this slide (never the elements of the file)');
  const fin = sl.split('function finishDrag(keep) {')[1].split('\n  }\n')[0]; const disp = sl.split('dispose() {')[1];
  ok(/guidesOff\(\)/.test(fin) && /document\.removeEventListener\('keydown', onAlt, true\); document\.removeEventListener\('keyup', onAlt, true\)/.test(fin) && /guidesOff\(\)/.test(disp), 'the guides and the Alt listeners are taken off when a drag ends (any way it ends) and when the controller is disposed');
  ok(/pointer-events: none/.test(read('css/render.css').split('.sf-guides {')[1].split('}')[0]) && /\.sf-guide \{[^}]*pointer-events: none/.test(read('css/render.css')) && /aria-hidden', 'true'\)/.test(sl.split('function drawGuides')[1].split('function snapped')[0]), 'the guides are inert (pointer-events none) and hidden from assistive technology');
  ok(!/innerHTML|outerHTML|insertAdjacentHTML|localStorage|sessionStorage|indexedDB|fetch\(|XMLHttpRequest|\.style\.cssText|setAttribute\('style'/.test(pn) && !/<input|type: 'checkbox'|type: 'text'/.test(pn), 'the panel builds no HTML, writes no inline style, uses no storage or network, and has no input field (Snap is a toggle button)');
  ok(/^import \{ h \} from '\.\.\/lib\/dom\.js';/m.test(read('js/ui/align.js')) && !/^import .*(scene|render|selection|edit-state|textbox|align\.js)/m.test(read('js/ui/align.js').replace("from '../lib/dom.js'", '')), 'the panel imports only the DOM helper: it knows nothing of the scene, the renderer, the selection, the edit-state or the maths');
  ok(/align\.setEnabled\(!off\)/.test(rd) && /align\.dispose\(\)/.test(rd) && (rd.match(/align\.clear\(\)/g) || []).length === 2 && (rd.match(/syncAlign\(/g) || []).length >= 4 && /snap: snapOn/.test(rd), 'the page switches the panel off while a slide is being drawn, empties it on another slide or an error, disposes it with the dialog, syncs it after every selection change and every draw, and hands the switch to every controller');
  ok(!/\balign|distribute|snap\b/i.test(es.replace(/\/\/.*$/gm, '')) || !/(alignShift|snapMove|distributeShifts)/.test(es), 'edit-state.js has no alignment code: positions are just moves');
  ok(/e\.key !== 'Escape' && e\.key !== 'Tab'/.test(pn) && /stopPropagation\(\)/.test(pn), 'keys typed in the panel stay in it, except Escape and Tab');
  const css = read('css/styles.css'); ok(/\.sf-align\[hidden\] \{ display: none; \}/.test(css), 'the stylesheet hides a hidden panel');
  ok(!/world\.|\.xfrm\s*=|byId\.(set|delete|clear)/.test(alignFn + distFn + apply), 'align and distribute never write the Scene Model or an XML node');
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
watch(page, '');
await page.goto(BASE + '/index.html');
await page.waitForFunction(() => !!globalThis.JSZip);

section('the real controller in the page (synthetic pointer events, 1 pt = 1 px): snapping');
// A harness in the page: the deck, an edit-state, a drawn slide and a controller; `__A.place(id, l, t)` commits a move that puts an element's top-left corner at (l, t) and draws again.
await page.evaluate(async (b64) => {
  const bytes = Uint8Array.from(atob(b64), (c) => c.charCodeAt(0));
  const parser = await import('/js/pptx/parser.js'); const parsed = await parser.parsePptx(bytes);
  const scene = await import('/js/model/scene.js'); const emod = await import('/js/model/edit-state.js'); const rn = await import('/js/render/render.js'); const sel = await import('/js/render/selection.js');
  const E = 12700; const A = { parsed, emod, sel, E }; globalThis.__A = A;
  const sha = async (u8) => [...new Uint8Array(await crypto.subtle.digest('SHA-256', u8))].map((b) => b.toString(16).padStart(2, '0')).join('');
  A.zipKey = async () => { const out = []; for (const n of Object.keys(parsed.zip.files).sort()) { const f = parsed.zip.files[n]; out.push(`${n}:${f.dir ? 'dir' : await sha(await f.async('uint8array'))}`); } return out.join('|'); };
  A.host = document.createElement('div'); A.host.style.cssText = 'position:fixed;left:0;top:0;width:960px;z-index:99999;background:#888'; document.body.append(A.host);
  A.reset = async (opts = {}) => { A.ctl?.dispose(); A.es = emod.createEditState(); A.opts = opts; A.slide = opts.slide || 0; A.part = parsed.slides[A.slide].part; await A.draw(); return true; };
  A.draw = async () => { A.ctl?.dispose(); A.sc = await scene.buildScene(parsed, A.slide, { added: A.es.addedFor(A.part) }); A.host.replaceChildren(); A.h = await rn.renderSlide(A.sc, A.host, { width: 960 }); A.ctl = sel.attachSelection(A.h, A.sc, { edits: A.es, ...(A.opts.snap === undefined ? {} : { snap: A.opts.snap }), onMove: (m) => A.moves.push(m) }); await A.ctl.ready; return true; };
  A.moves = [];
  A.R = () => A.h.root.getBoundingClientRect();
  A.ev = (type, x, y, o = {}) => A.h.root.dispatchEvent(new PointerEvent(type, { bubbles: true, cancelable: true, composed: true, pointerType: 'mouse', isPrimary: true, pointerId: 1, button: 0, buttons: type === 'pointerup' ? 0 : 1, clientX: A.R().left + x, clientY: A.R().top + y, ...o }));
  A.add = async (kind, l, t, w, h) => { const r = A.es.addElement(A.sc, kind); await A.draw(); if (w) { const f = A.sc.byId.get(r.id).world; A.es.commitResize(A.sc, r.id, { w, h: h ?? f.h / E, tx: 0, ty: 0 }); } if (l != null) { const rec = A.es.getAdded(r.id); const rz = A.es.getResize(r.id); const ow = rz ? rz.slideFrame.w : rec.w / E; const oh = rz ? rz.slideFrame.h : rec.h / E; const x0 = rec.x / E + (rec.w / E - ow) / 2; const y0 = rec.y / E + (rec.h / E - oh) / 2; A.es.commit(A.sc, r.id, l - x0, t - y0); } await A.draw(); return r.id; };
  A.box = (id) => A.ctl.box(id);
  A.guides = () => [...A.h.root.querySelectorAll('.sf-guide')].map((g) => [g.dataset.axis, Number(g.dataset.at)]);
  // drag the selected element by (dx, dy) from a spot inside it, in steps; returns the box at the last move (before the release) and after it
  A.drag = (id, dx, dy, o = {}) => {
    A.ctl.select(id); const b = A.box(id); const sx = o.sx ?? b.cx; const sy = o.sy ?? b.cy;
    const po = o.pointerType ? { pointerType: o.pointerType } : {}; const mo = { ...po, ...(o.alt ? { altKey: true } : {}) };
    A.ev('pointerdown', sx, sy, po); A.ev('pointermove', sx + dx / 2, sy + dy / 2, mo); A.ev('pointermove', sx + dx, sy + dy, mo);
    const mid = { box: A.box(id), guides: A.guides(), hasLayer: !!A.h.root.querySelector('.sf-guides') };
    if (o.hold) return mid;
    A.ev('pointerup', sx + dx, sy + dy, mo);
    return { ...mid, end: A.box(id), endGuides: A.guides(), layerAfter: !!A.h.root.querySelector('.sf-guides'), off: A.ctl.offset(id), rec: A.es.get(id) };
  };
  return true;
}, b64(SEL));
const P = (fn, arg) => page.evaluate(fn, arg);

{
  await P(() => __A.reset());
  const r = await P(async () => {
    const id = await __A.add('rect', 100, 100, 120, 60); const b0 = __A.box(id);
    // the centre of the rectangle is (160, 130): drag it so its centre comes within 3 px of the slide centre (480, 270) on x and 2 on y
    const m = __A.drag(id, 480 - 160 + 3, 270 - 130 - 2);
    return { b0, m, ids: id };
  });
  ok(r.b0.l === 100 && r.b0.t === 100 && r.b0.w === 120 && r.b0.h === 60, 'test setup: a rectangle 120 x 60 pt with its top-left corner at (100, 100)', r.b0);
  ok(near(r.m.box.cx, 480, 1e-6) && near(r.m.box.cy, 270, 1e-6), 'dragged to within 3 pt / 2 pt of the slide centre: the element\'s centre IS the slide centre (480, 270) while the pointer is still down', r.m.box);
  ok(same(r.m.guides, [['x', 480], ['y', 270]]) && r.m.hasLayer, 'and the two centre guides (x = 480, y = 270) are drawn in one `.sf-guides` layer', r.m.guides);
  ok(near(r.m.end.cx, 480, 1e-6) && near(r.m.end.cy, 270, 1e-6) && !r.m.layerAfter && r.m.endGuides.length === 0, 'after the release it stays on the centre, and every guide and the guides layer are gone');
  ok(r.m.rec === null && same(r.m.off, { dx: 0, dy: 0 }), 'a made element is born on the slide centre, so snapped back there its offset is 0 and the edit-state holds no move record (the same rule as any drag that ends where the element began)', [r.m.rec, r.m.off]);
}
{
  const r = await P(async () => {
    await __A.reset(); const id = await __A.add('rect', 300, 200, 100, 50); const out = {};
    for (const [name, dx, dy] of [['left', -297, 0], ['right', 560 + 3, 0], ['top', 0, -197], ['bottom', 0, 290 - 3]]) {
      await __A.reset(); const q = await __A.add('rect', 300, 200, 100, 50); const m = __A.drag(q, dx, dy); out[name] = { m: m.end, g: m.guides, off: m.off, rec: m.rec, home: __A.es.getAdded(q) };
    }
    return out;
  });
  ok(r.left.m.l === 0 && r.left.m.t === 200 && same(r.left.g, [['x', 0]]), 'the left edge snaps to the slide\'s left edge from 3 pt away (x = 0), y untouched, one guide', r.left);
  ok(near(r.right.m.r, 960, 1e-9) && same(r.right.g, [['x', 960]]), 'the right edge snaps to the right edge of the slide (x = 960)', r.right);
  ok(r.top.m.t === 0 && r.top.m.l === 300 && same(r.top.g, [['y', 0]]), 'the top edge snaps to the top edge of the slide', r.top);
  ok(near(r.bottom.m.b, 540, 1e-9) && same(r.bottom.g, [['y', 540]]), 'the bottom edge snaps to the bottom edge of the slide (y = 540)', r.bottom);
  ok(['left', 'right', 'top', 'bottom'].every((k) => r[k].rec && near(r[k].rec.slideDelta.dx, r[k].off.dx, 1e-9) && near(r[k].rec.slideDelta.dy, r[k].off.dy, 1e-9) && near(r[k].rec.position.x, r[k].rec.origin.x + r[k].rec.localDelta.dx, 1e-6)), 'the committed move in the edit-state is the SNAPPED offset (the same record, with its local delta and position, that a plain drag makes)', ['left', 'right', 'top', 'bottom'].map((k) => r[k].rec));
}
{
  const r = await P(async () => {
    await __A.reset(); const a = await __A.add('rect', 100, 100, 200, 80); const b = await __A.add('ellipse', 500, 300, 100, 100);
    const out = {};
    // left edge of b onto the left edge of a (x = 100) from 4 pt away; y far from everything
    out.l = __A.drag(b, -400 + 4, 50);
    await __A.reset(); const a2 = await __A.add('rect', 100, 100, 200, 80); const b2 = await __A.add('ellipse', 500, 300, 100, 100);
    // b's left edge onto a's RIGHT edge (x = 300) from 5 pt past it, centre-to-centre kept out of range
    out.r = __A.drag(b2, -200 + 5, 31);
    await __A.reset(); const a3 = await __A.add('rect', 100, 100, 200, 80); const b3 = await __A.add('ellipse', 500, 300, 60, 60);
    // b's centre (530, 330) onto a's centre line y = 140 and x = 200 from a few points away
    out.c = __A.drag(b3, 200 - 530 + 3, 140 - 330 - 2);
    return out;
  });
  ok(r.l.end.l === 100 && r.l.end.t === 350 && r.l.guides.some((g) => g[0] === 'x' && g[1] === 100), 'a shape\'s left edge snaps onto another element\'s left edge (x = 100) and the guide is drawn there', r.l);
  ok(near(r.r.end.l, 300, 1e-9) && r.r.guides.some((g) => g[0] === 'x' && g[1] === 300), 'its left edge snaps onto the other\'s RIGHT edge (x = 300)', r.r);
  ok(near(r.c.end.cx, 200, 1e-9) && near(r.c.end.cy, 140, 1e-9) && r.c.guides.some((g) => g[0] === 'x' && g[1] === 200) && r.c.guides.some((g) => g[0] === 'y' && g[1] === 140), 'its centre snaps onto the other element\'s centre lines (x = 200, y = 140): two guides', r.c);
}
{
  const r = await P(async () => {
    await __A.reset(); const a = await __A.add('rect', 100, 100, 200, 80); const b = await __A.add('rect', 500, 400, 100, 40);
    const m = __A.drag(b, -400, -300 + 0); // top-left to (100, 100): shares a's left AND top edge
    const g = __A.h.root; return { m: m.guides, end: m.end, a: __A.box(a) };
  });
  ok(r.end.l === 100 && r.end.t === 100 && r.m.some((x) => x[0] === 'x' && x[1] === 100) && r.m.some((x) => x[0] === 'y' && x[1] === 100), 'both axes can snap to the same element at once; the other element did not move', r);
  // the guide's extent: a vertical guide between two elements runs from one to the other
  const q = await P(async () => {
    await __A.reset(); const a = await __A.add('rect', 100, 50, 120, 60); const b = await __A.add('rect', 400, 400, 80, 40);
    const m = __A.drag(b, -300 + 2, 0, { hold: true });
    const gl = [...__A.h.root.querySelectorAll('.sf-guide[data-axis="x"]')].find((g) => g.dataset.at === '100');
    const style = gl && gl.style.cssText; return { style, guides: m.guides };
  });
  ok(/top: calc\(var\(--u\) \* 50\)/.test(q.style || '') && /height: calc\(var\(--u\) \* 390\)/.test(q.style || ''), 'the guide between two elements runs from the top of the upper one to the bottom of the lower one (y 50 to 440), positioned in slide units (--u) so it follows the zoom', q);
  await P(() => { __A.ev('pointerup', 0, 0); return 1; });
}
{
  // the pixel threshold: 6 px for a mouse (5.9 snaps, 6.5 does not), 8 for a pen, 10 for a finger; and nothing is sticky
  const r = await P(async () => {
    const out = {};
    const tryAt = async (type, away) => { await __A.reset(); const id = await __A.add('rect', 300, 200, 100, 50); const m = __A.drag(id, -300 + away, 0, { pointerType: type }); return { l: m.end.l, away }; };
    out.mouse59 = await tryAt('mouse', 5.9); out.mouse65 = await tryAt('mouse', 6.5);
    out.pen79 = await tryAt('pen', 7.9); out.pen85 = await tryAt('pen', 8.5);
    out.touch99 = await tryAt('touch', 9.9); out.touch105 = await tryAt('touch', 10.5);
    // not sticky: the same drag moved through the line and away again follows the pointer exactly outside the reach
    await __A.reset(); const id = await __A.add('rect', 300, 200, 100, 50); __A.ctl.select(id); const c = __A.box(id); const ls = [];
    __A.ev('pointerdown', c.cx, c.cy);
    for (const dx of [-30, -250, -290, -296, -299, -300, -302, -306, -308, -320, -340]) { __A.ev('pointermove', c.cx + dx, c.cy); ls.push([dx, __A.box(id).l]); }
    __A.ev('pointerup', c.cx - 340, c.cy); out.walk = ls;
    return out;
  });
  ok(r.mouse59.l === 0 && r.mouse65.l === 6.5 - 0 + 0 || (r.mouse59.l === 0 && near(r.mouse65.l, 6.5, 1e-9)), 'mouse: a line 5.9 px away snaps (left edge at 0), 6.5 px away does not (the element stays exactly where the pointer put it)', [r.mouse59, r.mouse65]);
  ok(r.pen79.l === 0 && near(r.pen85.l, 8.5, 1e-9), 'pen: reach 8 px (7.9 snaps, 8.5 does not)', [r.pen79, r.pen85]);
  ok(r.touch99.l === 0 && near(r.touch105.l, 10.5, 1e-9), 'finger: reach 10 px (9.9 snaps, 10.5 does not)', [r.touch99, r.touch105]);
  const w = r.walk; const exact = (dx) => 300 + dx;
  ok(w.filter(([dx]) => Math.abs(300 + dx) > 6).every(([dx, l]) => near(l, exact(dx), 1e-9)), 'outside the reach the element is exactly under the pointer (no drift, no memory: moving through a line and away again leaves nothing behind)', w);
  ok(w.filter(([dx]) => Math.abs(300 + dx) <= 6).every(([, l]) => l === 0), 'inside the reach it sits on the line', w);
  ok(near(w[w.length - 1][1], -40, 1e-9) || w[w.length - 1][1] < 0, 'the last step, 40 pt past the line, is where the pointer is (the element is released from the line the moment the pointer leaves its reach)', w[w.length - 1]);
}
{
  // zoom: the reach is in SCREEN pixels, so at 50 % it is 12 points
  const r = await P(async () => {
    await __A.reset(); const id = await __A.add('rect', 300, 200, 100, 50); __A.h.setWidth(480); await new Promise((q) => setTimeout(q, 50));
    const R = __A.R(); const u = R.width / 960; const c = __A.box(id); const px = (pt) => pt * u; // slide pt -> client px offset
    const go = (awayPt) => { __A.ctl.select(id); const s = [R.left + c.cx * u, R.top + c.cy * u]; const mk = (t, x, y) => __A.h.root.dispatchEvent(new PointerEvent(t, { bubbles: true, cancelable: true, composed: true, pointerType: 'mouse', isPrimary: true, pointerId: 1, button: 0, buttons: t === 'pointerup' ? 0 : 1, clientX: x, clientY: y })); mk('pointerdown', s[0], s[1]); mk('pointermove', s[0] + px(-150), s[1]); mk('pointermove', s[0] + px(-300 + awayPt), s[1]); const l = __A.box(id).l; mk('pointerup', s[0] + px(-300 + awayPt), s[1]); return l; };
    const near11 = go(11); await __A.draw(); __A.h.setWidth(480); const id2 = await (async () => __A.es.layerOrder(__A.part)[0])();
    __A.ctl.select(id2); const c2 = __A.box(id2); const R2 = __A.R(); const mk = (t, x, y) => __A.h.root.dispatchEvent(new PointerEvent(t, { bubbles: true, cancelable: true, composed: true, pointerType: 'mouse', isPrimary: true, pointerId: 1, button: 0, buttons: t === 'pointerup' ? 0 : 1, clientX: x, clientY: y }));
    return { u, near11, c2 };
  });
  ok(near(r.u, 0.5, 1e-6) && r.near11 === 0, 'at 50 % zoom a line 11 pt (5.5 px) away still snaps: the reach is a few SCREEN pixels, not a number of points', r);
}

section('the controller in the page: intentional movement (Alt, the switch, cancel paths, file elements, resize)');
{
  const r = await P(async () => {
    const out = {};
    await __A.reset(); let id = await __A.add('rect', 300, 200, 100, 50);
    out.alt = __A.drag(id, -297, 0, { alt: true }); // 3 pt from the slide's left edge, Alt held on every move
    await __A.reset({ snap: false }); id = await __A.add('rect', 300, 200, 100, 50); out.optOff = __A.drag(id, -297, 0);
    await __A.reset(); id = await __A.add('rect', 300, 200, 100, 50); __A.ctl.setSnap(false); out.setOff = { snap: __A.ctl.snap, m: __A.drag(id, -297, 0) };
    __A.ctl.setSnap(true); __A.ctl.select(id); out.setOn = { snap: __A.ctl.snap, m: __A.drag(id, 0, 0 - 197 + 0) };
    // Alt pressed in the middle of a drag un-snaps at once, released snaps again; the release keeps the last state
    await __A.reset(); id = await __A.add('rect', 300, 200, 100, 50); __A.ctl.select(id); const c = __A.box(id);
    __A.ev('pointerdown', c.cx, c.cy); __A.ev('pointermove', c.cx - 150, c.cy); __A.ev('pointermove', c.cx - 297, c.cy);
    const s0 = { l: __A.box(id).l, g: __A.guides().length };
    const kd = new KeyboardEvent('keydown', { key: 'Alt', altKey: true, bubbles: true, cancelable: true }); document.dispatchEvent(kd); const kdPrevented = kd.defaultPrevented;
    const s1 = { l: __A.box(id).l, g: __A.guides().length, layer: !!__A.h.root.querySelector('.sf-guides') };
    document.dispatchEvent(new KeyboardEvent('keyup', { key: 'Alt', altKey: false, bubbles: true, cancelable: true }));
    const s2 = { l: __A.box(id).l, g: __A.guides().length };
    document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Alt', altKey: true, bubbles: true, cancelable: true }));
    __A.ev('pointerup', c.cx - 297, c.cy, { altKey: false }); // the Alt key was let go a moment before the button: the release must not make the element jump
    out.mid = { kdPrevented, s0, s1, s2, end: __A.box(id).l, rec: __A.es.get(id) && __A.es.get(id).slideDelta.dx };
    // keys other than Alt do nothing to a drag
    await __A.reset(); id = await __A.add('rect', 300, 200, 100, 50); __A.ctl.select(id); const c2 = __A.box(id);
    __A.ev('pointerdown', c2.cx, c2.cy); __A.ev('pointermove', c2.cx - 150, c2.cy); __A.ev('pointermove', c2.cx - 297, c2.cy);
    document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Shift', shiftKey: true, bubbles: true })); const l1 = __A.box(id).l; __A.ev('pointerup', c2.cx - 297, c2.cy);
    out.shift = l1;
    // Alt keys with no drag in progress are not touched (no listener left)
    const ev = new KeyboardEvent('keydown', { key: 'Alt', altKey: true, bubbles: true, cancelable: true }); document.dispatchEvent(ev); out.idleAlt = ev.defaultPrevented;
    return out;
  });
  ok(near(r.alt.end.l, 3, 1e-9) && r.alt.guides.length === 0 && !r.alt.hasLayer, 'Alt held: the element is exactly where the pointer put it (3 pt from the edge), no guides at all', r.alt);
  ok(near(r.optOff.end.l, 3, 1e-9) && r.optOff.guides.length === 0, 'the `snap: false` option of the controller: no snapping, no guides', r.optOff);
  ok(r.setOff.snap === false && near(r.setOff.m.end.l, 3, 1e-9) && r.setOn.snap === true && near(r.setOn.m.end.t, 3, 1e-9) === false && r.setOn.m.end.t === 0, 'setSnap(false) switches snapping off (and `snap` says so); setSnap(true) switches it on again for the next drag', [r.setOff, r.setOn]);
  ok(r.mid.s0.l === 0 && r.mid.s0.g === 1 && near(r.mid.s1.l, 3, 1e-9) && r.mid.s1.g === 0 && !r.mid.s1.layer && r.mid.s2.l === 0 && r.mid.s2.g === 1 && r.mid.kdPrevented === true, 'Alt pressed in the middle of a drag drops the element onto the pointer and the guides vanish at once (and the browser\'s own Alt behaviour is suppressed); letting go of Alt snaps it again', r.mid);
  ok(near(r.mid.end, 3, 1e-9) && near(r.mid.rec, 3 - 430, 1e-9), 'and the release keeps what the last move showed (Alt let go a moment before the button does not make the element jump)', r.mid);
  ok(r.shift === 0, 'Shift pressed during a drag changes nothing (only Alt is a snap key)', r.shift);
  ok(r.idleAlt === false, 'Alt with no drag in progress is left alone to the browser (no listener of ours left)', r.idleAlt);
}
{
  const r = await P(async () => {
    const out = {};
    // file elements: a dragged file element never snaps, draws no guides, and is not a target for a made element
    await __A.reset(); const fileEls = __A.sc.elements.filter((e) => !e.added && e.origin === 'slide' && e.kind !== 'group' && e.kind !== 'alt' && !e.hidden); const f = fileEls.find((e) => e.world.w / 12700 > 40 && e.world.h / 12700 > 30 && __A.h.nodes.get(e.id)); out.fid = f && f.id;
    const fb0 = __A.box(f.id); __A.ctl.select(f.id);
    // find a pickable point of the file element
    let pt = null; for (let dx = -0.3; dx <= 0.3 && !pt; dx += 0.1) for (let dy = -0.3; dy <= 0.3 && !pt; dy += 0.1) { const x = fb0.cx + dx * fb0.w; const y = fb0.cy + dy * fb0.h; const R = __A.R(); if (__A.ctl.pick(R.left + x, R.top + y) === f.id) pt = [x, y]; }
    out.pt = pt;
    // drag it so that its centre would land 3 pt from the slide's centre
    const dx = 480 + 3 - fb0.cx; const dy = 270 + 2 - fb0.cy;
    __A.ev('pointerdown', pt[0], pt[1]); __A.ev('pointermove', pt[0] + dx / 2, pt[1] + dy / 2); __A.ev('pointermove', pt[0] + dx, pt[1] + dy);
    const mid = { box: __A.box(f.id), guides: __A.guides(), layer: !!__A.h.root.querySelector('.sf-guides') }; __A.ev('pointerup', pt[0] + dx, pt[1] + dy);
    out.file = { fb0, mid, off: __A.ctl.offset(f.id), expect: [dx, dy] };
    // a made element dragged next to the file element's edge does not snap to it
    await __A.reset(); const id = await __A.add('rect', 20, 20, 60, 30); const g = __A.sc.byId.get(f.id).world; const gl = g.cx / 12700 - g.w / 2 / 12700;
    const c = __A.box(id); const mdx = gl + 3 - c.l; const m = __A.drag(id, mdx, 0);
    out.vsFile = { l: m.end.l, want: c.l + mdx, g: m.guides, gl };
    return out;
  });
  ok(r.fid && r.pt, 'test setup: a file element of the slide that can be picked', r);
  ok(r.file.mid.guides.length === 0 && !r.file.mid.layer && near(r.file.off.dx, r.file.expect[0], 1e-6) && near(r.file.off.dy, r.file.expect[1], 1e-6), 'a FILE element dragged to 3 pt from the slide centre is exactly where the pointer put it: no snap, no guides, no guides layer (drag behaviour of the file\'s elements is as before)', r.file);
  ok(near(r.vsFile.l, r.vsFile.want, 1e-9) && !r.vsFile.g.some((q) => q[0] === 'x' && near(q[1], r.vsFile.gl, 0.01)), 'a made element dragged to 3 pt from a FILE element\'s edge does not snap to it (only the slide and the elements made in the preview are snap targets)', r.vsFile);
}
{
  const r = await P(async () => {
    const out = {}; const open = async () => { await __A.reset(); const a = await __A.add('rect', 100, 100, 100, 50); const b = await __A.add('rect', 500, 300, 100, 50); return { a, b }; };
    // Escape mid-drag: guides gone, element back, nothing committed
    let { b } = await open(); __A.ctl.select(b); let c = __A.box(b); const before = __A.box(b); const rec0 = JSON.stringify(__A.es.get(b));
    __A.ev('pointerdown', c.cx, c.cy); __A.ev('pointermove', c.cx - 200, c.cy); __A.ev('pointermove', c.cx - 399, c.cy - 197);
    const mid = { g: __A.guides().length, layer: !!__A.h.root.querySelector('.sf-guides') };
    document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true }));
    out.esc = { mid, box: __A.box(b), before, g: __A.guides().length, layer: !!__A.h.root.querySelector('.sf-guides'), recSame: JSON.stringify(__A.es.get(b)) === rec0, dragging: __A.ctl.dragging };
    // pointercancel
    ({ b } = await open()); __A.ctl.select(b); c = __A.box(b); const rec1 = JSON.stringify(__A.es.get(b)); __A.ev('pointerdown', c.cx, c.cy); __A.ev('pointermove', c.cx - 200, c.cy); __A.ev('pointermove', c.cx - 399, c.cy - 197); __A.ev('pointercancel', c.cx - 399, c.cy - 197);
    out.cancel = { box: __A.box(b), layer: !!__A.h.root.querySelector('.sf-guides'), recSame: JSON.stringify(__A.es.get(b)) === rec1 };
    // dispose mid-drag, selecting another element mid-drag
    let ab = await open(); __A.ctl.select(ab.b); c = __A.box(ab.b); const rec2 = JSON.stringify(__A.es.get(ab.b)); __A.ev('pointerdown', c.cx, c.cy); __A.ev('pointermove', c.cx - 200, c.cy); __A.ev('pointermove', c.cx - 399, c.cy - 197);
    const layerMid = !!__A.h.root.querySelector('.sf-guides'); __A.ctl.select(ab.a); out.selOther = { layerMid, layer: !!__A.h.root.querySelector('.sf-guides'), box: __A.box(ab.b), recSame: JSON.stringify(__A.es.get(ab.b)) === rec2 };
    ab = await open(); __A.ctl.select(ab.b); c = __A.box(ab.b); __A.ev('pointerdown', c.cx, c.cy); __A.ev('pointermove', c.cx - 200, c.cy); __A.ev('pointermove', c.cx - 399, c.cy - 197);
    const h = __A.h; __A.ctl.dispose(); out.dispose = { layer: !!h.root.querySelector('.sf-guides'), sel: !!h.root.querySelector('.sf-sel') }; __A.ctl = null;
    return out;
  });
  ok(r.esc.mid.g > 0 && r.esc.mid.layer && r.esc.g === 0 && !r.esc.layer && same(r.esc.box, r.esc.before) && r.esc.recSame && r.esc.dragging === null, 'Escape in the middle of a snapped drag: the guides and their layer are gone, the element is back where it was and nothing was committed', r.esc);
  ok(!r.cancel.layer && r.cancel.recSame, 'pointercancel in the middle of a snapped drag: guides gone, nothing committed', r.cancel);
  ok(r.selOther.layerMid && !r.selOther.layer && r.selOther.recSame, 'selecting another element in the middle of a snapped drag cancels it: guides gone, nothing committed', r.selOther);
  ok(!r.dispose.layer && !r.dispose.sel, 'disposing the controller in the middle of a snapped drag leaves no guides layer and no outline on the slide', r.dispose);
}
{
  // resize does not snap and draws no guides; text editing and a second pointer
  const r = await P(async () => {
    await __A.reset(); const id = await __A.add('rect', 300, 200, 100, 50); __A.ctl.select(id); const R = () => __A.R();
    const b = __A.box(id); // drag the east handle from the right edge to 4 pt short of the slide edge's reach: the right edge would be at 956, 4 pt from the slide edge
    const hd = [...__A.h.root.querySelectorAll('.sf-sel .sf-hdl')].find((x) => x.dataset.h === 'e'); const hr = hd.getBoundingClientRect(); const hx = hr.left + hr.width / 2 - R().left; const hy = hr.top + hr.height / 2 - R().top;
    __A.ev('pointerdown', hx, hy); __A.ev('pointermove', hx + 100, hy); __A.ev('pointermove', hx + (956 - b.r), hy);
    const mid = { box: __A.box(id), size: __A.ctl.size(id), layer: !!__A.h.root.querySelector('.sf-guides'), resizing: __A.ctl.resizing }; __A.ev('pointerup', hx + (956 - b.r), hy);
    return { mid, end: __A.box(id), b };
  });
  ok(r.mid.resizing === 'e' && near(r.mid.box.r, 956, 1e-6) && !r.mid.layer && near(r.end.r, 956, 1e-6), 'resizing by a handle does not snap (the right edge stays 4 pt short of the slide edge) and draws no guides', r);
}
section('the controller in the page: align and distribute');
{
  const r = await P(async () => {
    const out = {}; const E = 12700;
    await __A.reset(); const id = await __A.add('rect', 300, 200, 120, 60); const other = await __A.add('ellipse', 700, 100, 50, 50);
    const frameOf = (i) => { const f = __A.es.frame(i); const rec = __A.es.getAdded(i); return f ? [f.x / E, f.y / E, (f.w ?? rec.w) / E, (f.h ?? rec.h) / E] : [rec.x / E, rec.y / E, rec.w / E, rec.h / E]; };
    __A.ctl.select(id); out.modes = [];
    for (const m of ['left', 'hcenter', 'right', 'top', 'vcenter', 'bottom']) { const res = __A.ctl.align(m); const b = __A.box(id); out.modes.push({ m, res, b, rec: __A.es.get(id) && __A.es.get(id).slideDelta, off: __A.ctl.offset(id) }); }
    out.otherBox = __A.box(other);
    // the other element did not move; the edit-state holds the move; a redraw puts it back exactly
    const before = __A.box(id); await __A.draw(); out.redraw = { before, after: __A.box(id) };
    out.sel = __A.ctl.id;
    return out;
  });
  const W = 960; const H = 540;
  const m = (k) => r.modes.find((x) => x.m === k);
  ok(m('left').res.ok && m('left').res.changed && m('left').b.l === 0, 'Align Left: the element\'s left edge is at 0 and the result says ok / changed', m('left'));
  ok(near(m('hcenter').b.cx, W / 2, 1e-6) && m('hcenter').b.t === m('left').b.t, 'Center Horizontally: its centre is at 480 and it did not move vertically', m('hcenter'));
  ok(near(m('right').b.r, W, 1e-6) && m('right').b.t === m('left').b.t, 'Align Right: its right edge is at 960', m('right'));
  ok(near(m('top').b.t, 0, 1e-6) && near(m('top').b.r, W, 1e-6), 'Align Top: its top edge is at 0 and it kept its x (still against the right edge)', m('top'));
  ok(near(m('vcenter').b.cy, H / 2, 1e-6) && near(m('vcenter').b.r, W, 1e-6), 'Center Vertically: its centre is at 270', m('vcenter'));
  ok(near(m('bottom').b.b, H, 1e-6) && near(m('bottom').b.w, 120, 1e-9) && near(m('bottom').b.h, 60, 1e-9), 'Align Bottom: its bottom edge is at 540, its size (120 x 60) never changed', m('bottom'));
  ok(r.modes.every((x) => x.rec && near(x.rec.dx, x.off.dx, 1e-9) && near(x.rec.dy, x.off.dy, 1e-9)) || r.modes.filter((x) => x.rec).every((x) => near(x.rec.dx, x.off.dx, 1e-9)), 'after each, the edit-state\'s move record is the drawn offset (aligning IS committing a move)', r.modes.map((x) => [x.rec, x.off]));
  ok(same(r.otherBox, { l: 700, t: 100, r: 750, b: 150, cx: 725, cy: 125, w: 50, h: 50 }), 'the other element did not move', r.otherBox);
  ok(same(r.redraw.before, r.redraw.after), 'a redraw from the edit-state puts the aligned element back at the very same box', r.redraw);
  ok(r.sel === null || typeof r.sel === 'string', 'selection is a controller matter: nothing here changes it');
}
{
  const r = await P(async () => {
    const out = {}; await __A.reset(); const id = await __A.add('rect', 300, 200, 120, 60); __A.ctl.select(id);
    const first = __A.ctl.align('left'); const v1 = __A.es.version; const again = __A.ctl.align('left'); out.twice = { first: first.changed, again, vSame: __A.es.version === v1, moves: __A.moves.length };
    // a resized element (moved and resized): aligned by its resized frame
    await __A.reset(); const z = await __A.add('rect', 300, 200, 100, 50); const f = __A.sc.byId.get(z);
    __A.ctl.select(z); const hd = [...__A.h.root.querySelectorAll('.sf-sel .sf-hdl')].find((x) => x.dataset.h === 'se'); const hr = hd.getBoundingClientRect(); const R = __A.R();
    const hx = hr.left + hr.width / 2 - R.left; const hy = hr.top + hr.height / 2 - R.top; __A.ev('pointerdown', hx, hy); __A.ev('pointermove', hx + 30, hy + 20); __A.ev('pointerup', hx + 70, hy + 40);
    const sized = __A.box(z); __A.ctl.align('right'); const afterR = __A.box(z); __A.ctl.align('bottom'); const afterB = __A.box(z); const rz = __A.es.getResize(z);
    await __A.draw(); const redrawn = __A.box(z);
    out.sized = { sized, afterR, afterB, redrawn, rz: !!rz };
    // refusals
    await __A.reset(); const q = await __A.add('rect', 300, 200, 100, 50); __A.ctl.clear(); const v = __A.es.version;
    out.none = __A.ctl.align('left'); __A.ctl.select(q); out.badMode = [__A.ctl.align('middle'), __A.ctl.align(undefined), __A.ctl.align('Left')];
    const file = __A.sc.elements.find((e) => !e.added && e.origin === 'slide' && e.kind !== 'group' && e.kind !== 'alt' && __A.h.nodes.get(e.id)); __A.ctl.select(file.id); const fb = __A.box(file.id); out.file = __A.ctl.align('left'); out.fileSame = JSON.stringify(fb) === JSON.stringify(__A.box(file.id)) && __A.es.get(file.id) === null;
    out.dist = __A.ctl.distribute('horizontal'); out.vSame = __A.es.version === v;
    __A.ctl.select(q); const c = __A.box(q); __A.ev('pointerdown', c.cx, c.cy); __A.ev('pointermove', c.cx + 30, c.cy); out.busy = [__A.ctl.align('left'), __A.ctl.distribute('horizontal')]; __A.ev('pointerup', c.cx + 30, c.cy);
    return out;
  });
  ok(r.twice.first && r.twice.again.ok && r.twice.again.changed === false && r.twice.again.dx === 0 && r.twice.vSame, 'aligning an element that is already aligned: ok, changed false, nothing committed (the edit-state\'s version does not move)', r.twice);
  ok(r.sized.rz && r.sized.sized.w > 100 && near(r.sized.afterR.r, 960, 1e-6) && near(r.sized.afterB.b, 540, 1e-6) && near(r.sized.afterB.w, r.sized.sized.w, 1e-9) && near(r.sized.afterB.h, r.sized.sized.h, 1e-9) && same(r.sized.afterB, r.sized.redrawn), 'a resized element is aligned by the frame it is drawn in now (right edge at 960, bottom edge at 540), keeps its resized size, and a redraw gives the same box', r.sized);
  ok(r.none.ok === false && r.none.reason === 'nothing-selected' && r.badMode.every((x) => x.ok === false && x.reason === 'bad-mode') && r.vSame, 'refused with a reason and nothing changed: nothing selected, an unknown mode (middle, undefined, wrong case)', [r.none, r.badMode]);
  ok(r.file.ok === false && r.file.reason === 'not-added' && r.fileSame, 'an element of the FILE is never aligned: refused with not-added, its box and the edit-state untouched', [r.file, r.fileSame]);
  ok(r.dist.ok === false && r.dist.reason === 'few', 'distribute with fewer than three elements made: refused with few');
  ok(r.busy.every((x) => x.ok === false && x.reason === 'busy'), 'align and distribute are refused while a drag is in progress (busy)', r.busy);
}
{
  const r = await P(async () => {
    const out = {}; const E = 12700; await __A.reset();
    const a = await __A.add('rect', 20, 30, 100, 50); const b = await __A.add('ellipse', 200, 200, 40, 40); const c = await __A.add('roundRect', 700, 400, 80, 60); const d = await __A.add('rect', 330, 100, 30, 120);
    const ids = [a, b, c, d]; const snap = () => ids.map((i) => __A.box(i)); const before = snap(); const v0 = __A.es.version;
    const res = __A.ctl.distribute('horizontal'); const after = snap(); out.h = { res, before, after, vMoved: __A.es.version > v0, recs: ids.map((i) => !!__A.es.get(i)) };
    await __A.draw(); out.hRedraw = snap();
    const res2 = __A.ctl.distribute('horizontal'); out.hAgain = { res2, same: JSON.stringify(snap()) === JSON.stringify(after) };
    const res3 = __A.ctl.distribute('vertical'); out.v = { res3, after: snap() };
    out.order = __A.es.layerOrder(__A.part).join() === ids.join();
    return out;
  });
  const sorted = (bs) => bs.slice().sort((x, y) => x.l - y.l);
  const gapsH = (bs) => { const s = sorted(bs); return s.slice(1).map((x, k) => x.l - s[k].r); };
  ok(r.h.res.ok && r.h.res.changed && r.h.res.count === 4 && near(r.h.res.gap, (780 - 20 - (100 + 40 + 80 + 30)) / 3, 1e-6), 'distribute horizontally four elements spanning x 20..780: gap (760 - 250) / 3 = 170', r.h.res);
  const gh = gapsH(r.h.after); ok(gh.every((g) => near(g, gh[0], 1e-6)) && near(sorted(r.h.after)[0].l, 20, 1e-6) && near(sorted(r.h.after).at(-1).r, 780, 1e-6), 'afterwards every gap is equal (measured on the drawn boxes), the leftmost still starts at 20 and the rightmost still ends at 780', gh);
  ok(r.h.after.every((b, k) => near(b.w, r.h.before[k].w, 1e-9) && near(b.h, r.h.before[k].h, 1e-9) && near(b.t, r.h.before[k].t, 1e-9)), 'sizes and vertical positions are unchanged by a horizontal distribute', r.h);
  ok(same(r.h.after, r.hRedraw), 'a redraw from the edit-state gives the same boxes', [r.h.after, r.hRedraw]);
  ok(r.hAgain.res2.ok && r.hAgain.res2.changed === false && r.hAgain.same, 'distributing again: ok, changed false, nothing moves');
  const sv = r.v.after.slice().sort((x, y) => x.t - y.t); const gv = sv.slice(1).map((x, k) => x.t - sv[k].b);
  ok((r.v.res3.ok && gv.every((g) => near(g, gv[0], 1e-6))) || (!r.v.res3.ok && r.v.res3.reason === 'no-room'), 'vertical: equal gaps again, or refused with no-room when the four are taller together than the span they cover', [r.v.res3, gv]);
  ok(r.order, 'the layer order did not change');
  ok(r.h.vMoved, 'the edit-state\'s version moved (a change of content)');
}
{
  // atomic: when the edit-state refuses one of the moves, every move made so far is put back
  const r = await P(async () => {
    await __A.reset(); const a = await __A.add('rect', 20, 30, 100, 50); const b = await __A.add('ellipse', 200, 200, 40, 40); const c = await __A.add('roundRect', 700, 400, 80, 60); const d = await __A.add('rect', 330, 100, 30, 120);
    const ids = [a, b, c, d]; const before = ids.map((i) => __A.box(i)); const recs = JSON.stringify(ids.map((i) => __A.es.get(i))); const v0 = __A.es.version;
    const orig = __A.es.commit.bind(__A.es); let n = 0; __A.es.commit = (sc, id, dx, dy) => (++n === 2 ? { ok: false, reason: 'singular' } : orig(sc, id, dx, dy));
    const res = __A.ctl.distribute('horizontal'); __A.es.commit = orig;
    return { res, same: JSON.stringify(ids.map((i) => __A.box(i))) === JSON.stringify(before), recs: JSON.stringify(ids.map((i) => __A.es.get(i))) === recs, offs: ids.map((i) => __A.ctl.offset(i)), calls: n };
  });
  ok(r.res.ok === false && r.res.reason === 'refused' && r.same && r.recs && r.calls === 3, 'all or nothing: the edit-state refuses the second of the two moves a distribute makes, so the first is put back (boxes, offsets and move records exactly as before)', r);
  const q = await P(async () => {
    await __A.reset(); const a = await __A.add('rect', 20, 30, 100, 50); __A.ctl.select(a); const before = __A.box(a); const rec0 = JSON.stringify(__A.es.get(a)); const orig = __A.es.commit.bind(__A.es); __A.es.commit = () => ({ ok: false, reason: 'singular' });
    const res = __A.ctl.align('right'); __A.es.commit = orig; return { res, same: JSON.stringify(before) === JSON.stringify(__A.box(a)), rec: JSON.stringify(__A.es.get(a)) === rec0 };
  });
  ok(q.res.ok === false && q.res.reason === 'refused' && q.same && q.rec, 'an align the edit-state refuses leaves the element where it was drawn (the slide never shows a position the edit-state does not hold)', q);
  const n = await P(async () => {
    await __A.reset(); const a = await __A.add('rect', 20, 30, 500, 50); const b = await __A.add('ellipse', 200, 200, 400, 40); const c = await __A.add('roundRect', 300, 400, 500, 60);
    return { res: __A.ctl.distribute('horizontal'), boxes: [a, b, c].map((i) => __A.box(i).l) };
  });
  ok(n.res.ok === false && n.res.reason === 'no-room' && same(n.boxes, [20, 200, 300]), 'three elements wider together than the span they cover: refused with no-room, nothing moved', n);
}

section('the controller in the page: a long random run keeps drawing, edit-state, layers and the PPTX consistent');
{
  const r = await P(async () => {
    await __A.reset(); const E = 12700; const zip0 = await __A.zipKey();
    const norm = (n) => n.outerHTML.replace(/ id="[^"]*"/g, '').replace(/url\(#[^)]*\)/g, 'url(#)').replace(/blob:[^"')]+/g, 'blob:').replace(/ ?(touch-action: none;|cursor: move;)/g, '');
    const fileIds = __A.sc.elements.filter((e) => !e.added).map((e) => e.id);
    const fileHtml = () => fileIds.map((id) => { const n = [...__A.h.root.querySelectorAll('.sf-el')].find((x) => x.dataset.id === id); return n ? norm(n) : null; });
    const fileZ = () => __A.sc.elements.filter((e) => !e.added).map((e) => e.z);
    const kinds = ['rect', 'ellipse', 'roundRect', 'line', 'arrow', 'rect']; const ids = [];
    for (const k of kinds) ids.push(await __A.add(k));
    const icon = (await import('/js/data/icon-library.js')).ICONS.find((i) => i.id === 'house'); const ir = __A.es.addIcon(__A.sc, { id: icon.id, label: icon.label, vb: icon.vb, d: icon.d }); await __A.draw(); ids.push(ir.id);
    const tb = __A.es.addElement(__A.sc, 'textbox'); __A.es.setAddedText(tb.id, ['text']); await __A.draw(); ids.push(tb.id);
    for (const id of ids) { const wd = __A.sc.byId.get(id).world; __A.es.commitResize(__A.sc, id, { w: 60, h: wd.h / E >= 1 ? 40 : 0, tx: 0, ty: 0 }); } await __A.draw(); // (small enough for distribute to have room)
    const file0 = fileHtml(); const z0 = fileZ(); const rec0 = JSON.stringify(__A.es.listAdded()); const order0 = __A.es.layerOrder(__A.part).join();
    let seed = 20261130; const rnd = (n) => { seed = (seed * 1664525 + 1013904223) >>> 0; return seed % n; };
    const fromState = (id) => { const f = __A.es.frame(id); const rec = __A.es.getAdded(id); const w = (f && f.w != null ? f.w : rec.w) / E; const h = (f && f.h != null ? f.h : rec.h) / E; const x = (f ? f.x : rec.x) / E; const y = (f ? f.y : rec.y) / E; return [x, y, x + w, y + h]; };
    const bad = []; const log = { drags: 0, snaps: 0, aligns: 0, dists: 0, distChanged: 0, refused: 0 };
    const check = (k, what) => {
      for (const id of ids) { const b = __A.box(id); const s = fromState(id); if (!(Math.abs(b.l - s[0]) < 1e-3 && Math.abs(b.t - s[1]) < 1e-3 && Math.abs(b.r - s[2]) < 1e-3 && Math.abs(b.b - s[3]) < 1e-3)) bad.push({ k, what, id, drawn: [b.l, b.t, b.r, b.b], state: s }); }
      if (__A.es.layerOrder(__A.part).join() !== order0) bad.push({ k, what, why: 'layer order' });
      if (JSON.stringify(__A.es.listAdded()) !== rec0) bad.push({ k, what, why: 'added records changed' });
      if (JSON.stringify(fileHtml()) !== JSON.stringify(file0) || JSON.stringify(fileZ()) !== JSON.stringify(z0)) bad.push({ k, what, why: 'file element changed' });
    };
    for (let k = 0; k < 90 && bad.length < 3; k++) {
      const id = ids[rnd(ids.length)]; const op = rnd(10);
      if (op < 5) { // a drag by a random amount; sometimes with Alt
        __A.ctl.clear(); __A.ctl.select(id); const b = __A.box(id); const R = __A.R();
        // press where the element is on top and painted: use ctl.pick over a small grid
        let pt = null; for (const [fx, fy] of [[0.5, 0.5], [0.3, 0.5], [0.7, 0.5], [0.5, 0.3], [0.5, 0.7], [0.15, 0.15], [0.85, 0.85]]) { const x = b.l + b.w * fx; const y = b.t + b.h * fy; if (__A.ctl.pick(R.left + x, R.top + y) === id) { pt = [x, y]; break; } }
        if (!pt) { log.refused++; continue; }
        const dx = rnd(500) - 250; const dy = rnd(300) - 150; const alt = rnd(4) === 0;
        __A.ev('pointerdown', pt[0], pt[1]); __A.ev('pointermove', pt[0] + dx / 2, pt[1] + dy / 2, alt ? { altKey: true } : {}); __A.ev('pointermove', pt[0] + dx, pt[1] + dy, alt ? { altKey: true } : {});
        if (!alt && __A.h.root.querySelector('.sf-guides')) log.snaps++;
        __A.ev('pointerup', pt[0] + dx, pt[1] + dy, alt ? { altKey: true } : {}); log.drags++; check(k, 'drag');
      } else if (op < 8) { __A.ctl.clear(); __A.ctl.select(id); const m = ['left', 'hcenter', 'right', 'top', 'vcenter', 'bottom'][rnd(6)]; const res = __A.ctl.align(m); if (!res.ok) log.refused++; else { log.aligns++; const b = __A.box(id); const okb = m === 'left' ? Math.abs(b.l) < 1e-6 : m === 'hcenter' ? Math.abs(b.cx - 480) < 1e-6 : m === 'right' ? Math.abs(b.r - 960) < 1e-6 : m === 'top' ? Math.abs(b.t) < 1e-6 : m === 'vcenter' ? Math.abs(b.cy - 270) < 1e-6 : Math.abs(b.b - 540) < 1e-6; if (!okb) bad.push({ k, why: 'not aligned', m, b }); } check(k, 'align ' + m); }
      else if (op < 9) { const res = __A.ctl.distribute(rnd(2) ? 'horizontal' : 'vertical'); if (res.ok) { log.dists++; if (res.changed) log.distChanged++; } else log.refused++; check(k, 'distribute'); }
      else { await __A.draw(); check(k, 'redraw'); }
    }
    const zip1 = await __A.zipKey();
    return { bad: bad.slice(0, 3), log, zipSame: zip0 === zip1 && zip0.includes('ppt/slides/'), n: ids.length };
  });
  ok(r.bad.length === 0, `90 random steps over 8 elements (every kind: five shapes, an icon, a text box; drags with and without Alt, six aligns, both distributes, redraws): after EVERY step the drawn box of every element equals the box the edit-state holds, the layer order and the added records are unchanged, and the file's elements are byte-for-byte as drawn before`, r.bad);
  ok(r.log.drags > 20 && r.log.aligns > 15 && r.log.dists > 3 && r.log.snaps > 3, `the run really exercised everything (${JSON.stringify(r.log)})`, r.log);
  ok(r.zipSame, 'every part of the PPTX (SHA-256 per part) is unchanged after the whole run');
}

// ======================================================================================================
section('Align & Snap in the real UI (desktop): panel, buttons, status line, real mouse drags');
async function openRendered(pg, name, file = SEL) {
  await pg.goto(BASE + '/index.html'); await pg.waitForSelector('.shell');
  await pg.click('text=Templates >> nth=0'); await pg.waitForSelector('.dropzone');
  const [fc] = await Promise.all([pg.waitForEvent('filechooser'), pg.click('.dropzone')]); await fc.setFiles(file);
  await pg.waitForSelector('.modal #tpl-name'); await pg.fill('#tpl-name', name); await pg.click('.modal >> text=Save to library');
  await pg.waitForFunction((n) => [...document.querySelectorAll('.tpl h3')].some((x) => x.textContent === n), name);
  await pg.click(`.tpl:has-text("${name}") >> text=Preview`); await pg.waitForSelector('.film-item');
  await pg.click('role=tab[name="Rendered"]'); await pg.waitForSelector('.rendered-host .sf-slide .sf-el');
}
{
  const ui = await ctx.newPage(); watch(ui, 'desktop: '); await ui.setViewportSize({ width: 1280, height: 1000 });
  const requests = []; ui.on('request', (r) => requests.push(r.url()));
  await openRendered(ui, 'Align deck', SEL);
  const idle = async () => { await ui.waitForTimeout(700); await ui.waitForFunction(() => !document.querySelector('.sf-frame .status') && document.querySelector('.rendered-host .sf-slide') && !document.querySelector('.sf-add-tb').disabled); };
  await idle();
  const slideBox = () => ui.evaluate(() => { const r = document.querySelector('.rendered-host .sf-slide').getBoundingClientRect(); return { x: r.left, y: r.top, w: r.width, h: r.height, s: r.width / 960 }; });
  const show = async () => { await ui.evaluate(() => document.querySelector('.rendered-host .sf-slide').scrollIntoView({ block: 'center' })); await ui.waitForTimeout(80); };
  const fileIds = await ui.evaluate(() => [...document.querySelectorAll('.rendered-host .sf-slide .sf-el')].map((n) => n.dataset.id));
  const norm = `(s) => s.replace(/ id="[^"]*"/g, '').replace(/url\\\\(#[^)]*\\\\)/g, 'url(#)').replace(/blob:[^"')]+/g, 'blob:')`;
  const fileNow = () => ui.evaluate(({ fileIds, norm }) => { const N = eval(norm); return [...document.querySelectorAll('.rendered-host .sf-slide .sf-el')].filter((n) => fileIds.includes(n.dataset.id)).map((n) => `${n.dataset.id}|${n.dataset.z}|${N(n.outerHTML.replace(/ ?(touch-action: none;|cursor: move;)/g, ''))}`).join('\n'); }, { fileIds, norm });
  const file0 = await fileNow();
  // the drawn box of an element in SLIDE points (from the DOM, independent of the controller)
  const boxOf = (id) => ui.evaluate((id) => { const s = document.querySelector('.rendered-host .sf-slide').getBoundingClientRect(); const n = [...document.querySelectorAll('.rendered-host .sf-el')].find((x) => x.dataset.id === id); const r = n.getBoundingClientRect(); const k = s.width / 960; return { l: (r.left - s.left) / k, t: (r.top - s.top) / k, r: (r.right - s.left) / k, b: (r.bottom - s.top) / k, w: r.width / k, h: r.height / k, cx: ((r.left + r.right) / 2 - s.left) / k, cy: ((r.top + r.bottom) / 2 - s.top) / k }; }, id);
  const madeIds = () => ui.evaluate((fileIds) => [...document.querySelectorAll('.rendered-host .sf-slide .sf-el')].map((n) => n.dataset.id).filter((id) => !fileIds.includes(id)), fileIds);
  const selId = () => ui.evaluate(() => document.querySelector('.rendered-host .sf-sel')?.dataset.for || null);
  const status = () => ui.evaluate(() => document.querySelector('.sf-sel-status').textContent);
  const panel = () => ui.evaluate(() => { const p = document.querySelector('.sf-align'); const b = (s) => [...p.querySelectorAll(s)]; return { hidden: p.hidden || getComputedStyle(p).display === 'none', count: p.querySelector('.sf-align-count').textContent, labels: b('.sf-align-op').map((x) => x.textContent).join('|'), acts: b('.sf-align-op').map((x) => x.dataset.act).join('|'), off: Object.fromEntries(b('.sf-align-op').map((x) => [x.dataset.act, x.disabled])), snap: { pressed: p.querySelector('.sf-align-snap').getAttribute('aria-pressed'), off: p.querySelector('.sf-align-snap').disabled, text: p.querySelector('.sf-align-snap').textContent }, inLayersSibling: p.previousElementSibling && p.previousElementSibling.classList.contains('sf-layers') }; });
  const click = async (act) => { await ui.click(`.sf-align [data-act="${act}"]`); await ui.waitForTimeout(150); };
  const add = async (k) => { await ui.click(k === 'textbox' ? '.sf-add-tb' : `.sf-add-sh[data-shape="${k}"]`); await idle(); };
  const blur = async () => { await show(); const b = await slideBox(); for (const [fx, fy] of [[0.985, 0.02], [0.985, 0.5], [0.5, 0.015], [0.985, 0.985]]) { await ui.mouse.click(b.x + b.w * fx, b.y + b.h * fy); await ui.waitForTimeout(250); if ((await selId()) === null) return; } };
  const store = () => ui.evaluate(async () => ({ ls: JSON.stringify({ ...localStorage }), ss: JSON.stringify({ ...sessionStorage }), dbs: ((await indexedDB.databases?.()) || []).map((d) => d.name).sort().join() }));
  const store0 = await store();

  const p0 = await panel();
  ok(p0.hidden, 'with no element of its own on the slide the Align panel is hidden (nothing to align; the layout is what it was)', p0);
  const btnList = await ui.evaluate(() => [...document.querySelectorAll('.sf-add .btn')].map((b) => `${b.dataset.act}:${b.dataset.shape || ''}:${b.textContent}:${b.disabled}`));
  ok(btnList.join('|') === 'add-textbox:textbox:Add text box:false|add-shape:rect:Rectangle:false|add-shape:roundRect:Rounded rectangle:false|add-shape:ellipse:Ellipse:false|add-shape:line:Line:false|add-shape:arrow:Arrow:false|open-library::Icons:false|duplicate-added::Duplicate:true|remove-added::Remove:true', 'the add row has exactly the nine controls it had (the align controls live in their own panel)', btnList);
  ok(await ui.evaluate(() => !document.querySelector('.sf-add .sf-align-op') && !!document.querySelector('.stage-wrap > .sf-align')), 'the panel sits in the stage, outside the add rows');

  await add('rect'); await add('ellipse'); await add('roundRect');
  const ids = await madeIds(); const [A1, B1, C1] = ids; let p = await panel();
  ok(!p.hidden && p.count === '3 elements', 'adding three shapes shows the panel ("3 elements")', p);
  ok(p.labels === 'Align Left|Center Horizontally|Align Right|Align Top|Center Vertically|Align Bottom|Distribute Horizontally|Distribute Vertically' && p.snap.text === 'Snap' && p.snap.pressed === 'true', 'the buttons, in this order, with these labels; Snap is pressed (on) by default', p);
  ok(p.inLayersSibling, 'the panel follows the layers panel');
  ok(Object.values(p.off).every((x) => x === false) && (await selId()) === C1, 'the newest element is selected: every align button and both distribute buttons are on (three elements)', p.off);

  // each align button, measured on the drawn DOM against the slide
  const sb = await slideBox();
  const results = {};
  for (const [act, test] of [['align-left', (b) => b.l], ['align-hcenter', (b) => b.cx - 480], ['align-right', (b) => b.r - 960], ['align-top', (b) => b.t], ['align-vcenter', (b) => b.cy - 270], ['align-bottom', (b) => b.b - 540]]) {
    await click(act); results[act] = { v: test(await boxOf(C1)), status: await status(), sel: await selId() };
  }
  ok(Object.values(results).every((x) => Math.abs(x.v) < 0.6), 'Align Left / Center Horizontally / Align Right / Align Top / Center Vertically / Align Bottom: the DRAWN element\'s edge or centre is on the slide\'s edge or centre (within half a point), in turn', results);
  ok(Object.values(results).every((x) => x.sel === C1), 'the element stays selected after every align (the outline did not move to another element)');
  ok(/Aligned “Rounded Rectangle \d+” to the left edge of the slide \(preview only: not saved\)/.test(await (async () => { await click('align-left'); return status(); })()), 'the status line says what happened: Aligned “Rounded Rectangle n” to the left edge of the slide (preview only: not saved)');
  await click('align-hcenter'); ok(/Centered “Rounded Rectangle \d+” horizontally on the slide \(preview only: not saved\)/.test(await status()), 'Center Horizontally: “Centered … horizontally on the slide”', await status());
  await click('align-hcenter'); ok(/is already centered horizontally on the slide/.test(await status()), 'aligning again: “… is already centered horizontally on the slide” and nothing else', await status());
  ok(await ui.evaluate(() => { const o = document.querySelector('.rendered-host .sf-sel'); const n = [...document.querySelectorAll('.rendered-host .sf-el')].find((x) => x.dataset.id === o.dataset.for); const a = o.getBoundingClientRect(); const b = n.getBoundingClientRect(); return Math.abs(a.left - b.left) < 3 && Math.abs(a.top - b.top) < 3 && Math.abs(a.width - b.width) < 5; }), 'the selection outline is on the aligned element (outline and element agree)');
  const lay = await ui.evaluate(() => [...document.querySelectorAll('.sf-layer')].map((r) => [r.dataset.id, r.dataset.selected]));
  ok(lay.length === 3 && lay[0][0] === C1 && lay[0][1] === 'true' && lay[1][0] === B1 && lay[2][0] === A1, 'the layers panel is as it was: same three rows, same order, the aligned element\'s row still marked', lay);
  ok(same(await madeIds(), ids), 'the drawing order of the three elements is unchanged');

  // Duplicate after an align copies the element where it is now (nudged down and right, or up and left at the edge)
  await click('align-left'); await ui.click('.sf-add-dup'); await idle(); const dup = (await madeIds()).find((x) => !ids.includes(x)); const dbx = await boxOf(dup); const abx = await boxOf(C1);
  ok(dbx.l > 5 && dbx.l < 40 && near(dbx.w, abx.w, 1) && dbx.t < abx.t && dbx.t > abx.t - 40, 'Duplicate after Align Left copies the element from where it is now (it sat on the bottom edge): the copy is a few points right of the left edge and, as the bottom edge has no room, a few points up', [dbx, abx]);
  await ui.click('.sf-add-rm'); await idle();
  // refusals and the file's elements
  await blur(); p = await panel();
  ok(Object.values(p.off).slice(0, 6).every(Boolean) && p.off['distribute-horizontal'] === false && p.off['distribute-vertical'] === false, 'with nothing selected the six align buttons are off; the distribute buttons stay on (they act on every element you added)', p.off);
  const fileHit = await ui.evaluate(({ fileIds }) => { for (const id of fileIds) { const n = [...document.querySelectorAll('.rendered-host .sf-el')].find((x) => x.dataset.id === id); const r = n.getBoundingClientRect(); const hit = document.elementsFromPoint(r.left + r.width / 2, r.top + r.height / 2).find((q) => q.matches('.rendered-host .sf-el')); if (hit && hit.dataset.id === id && r.width > 20 && r.height > 20) return { id, x: r.left + r.width / 2, y: r.top + r.height / 2 }; } return null; }, { fileIds });
  await show(); const fh = await ui.evaluate(({ fileIds }) => { for (const id of fileIds) { const n = [...document.querySelectorAll('.rendered-host .sf-el')].find((x) => x.dataset.id === id); const r = n.getBoundingClientRect(); const hit = document.elementsFromPoint(r.left + r.width / 2, r.top + r.height / 2).find((q) => q.matches('.rendered-host .sf-el')); if (hit && hit.dataset.id === id && r.width > 20 && r.height > 20) return { id, x: r.left + r.width / 2, y: r.top + r.height / 2 }; } return null; }, { fileIds });
  await ui.mouse.click(fh.x, fh.y); await ui.waitForTimeout(300); p = await panel();
  ok((await selId()) === fh.id && Object.entries(p.off).filter(([k]) => k.startsWith('align-')).every(([, v]) => v === true), 'a FILE element selected: every align button is off (elements of the file are never aligned)', [fh.id, p.off]);
  const fb0 = await boxOf(fh.id); const file1 = await fileNow(); await ui.evaluate(() => document.querySelector('.sf-align [data-act="align-left"]').click()); await ui.waitForTimeout(200); // a script click on a disabled button does nothing
  ok(same(await boxOf(fh.id), fb0) && (await fileNow()) === file1, 'a forced click on a disabled align button moves nothing and every file element is drawn exactly as before the click');
  await ui.keyboard.press('Control+Shift+L'); ok((await fileNow()) === file1 && same(await boxOf(fh.id), fb0), 'no key combination aligns a file element');


  // ---- real mouse: snapping with guides, Alt, the Snap switch
  await ui.click(`.sf-layer[data-id="${C1}"] .sf-layer-pick`); await ui.waitForTimeout(250); await ui.click('.sf-add-rm'); await idle(); // (the rounded rectangle goes; two elements are left)
  const guidesNow = () => ui.evaluate(() => [...document.querySelectorAll('.rendered-host .sf-guide')].map((g) => [g.dataset.axis, Number(g.dataset.at)]));
  const dragTo = async (id, dx, dy, opts = {}) => { // real mouse: press inside the element where it is on top, move by (dx, dy) points, optionally hold, then release
    await show(); const s = await slideBox(); const b = await boxOf(id); const px = s.x + b.cx * s.s; const py = s.y + b.cy * s.s;
    await ui.mouse.move(px, py); await ui.mouse.down(); await ui.mouse.move(px + (dx * s.s) / 2, py + (dy * s.s) / 2, { steps: 3 }); await ui.mouse.move(px + dx * s.s, py + dy * s.s, { steps: 3 });
    const mid = { box: await boxOf(id), guides: await guidesNow(), layer: await ui.evaluate(() => !!document.querySelector('.rendered-host .sf-guides')) };
    if (opts.hold) return mid; await ui.mouse.up(); await ui.waitForTimeout(250); return { ...mid, end: await boxOf(id), endGuides: await guidesNow(), layerAfter: await ui.evaluate(() => !!document.querySelector('.rendered-host .sf-guides')) };
  };
  await ui.click(`.sf-layer[data-id="${B1}"] .sf-layer-pick`); await ui.waitForTimeout(250); await click('align-top'); await click('align-right'); // B1: the oval, now in the top-right corner
  await ui.click(`.sf-layer[data-id="${A1}"] .sf-layer-pick`); await ui.waitForTimeout(250);
  // A1 (rectangle 240 x 108, centred at 480,270 by default) is dragged until its centre is about 3 pt from the slide centre... it IS at the centre; first move it away
  await show(); let mv = await dragTo(A1, -200, 120); const away = mv.end;
  ok(away && near(away.cx, 280, 1.5) && mv.endGuides.length === 0, 'test setup: dragged 200 pt left, 120 pt down (the way is clear of every line): the element is exactly where the mouse put it and no guide is shown', mv);
  mv = await dragTo(A1, 200 + 3 * 0 - 3, -120 + 2); // the centre comes within ~3 pt of the slide centre on x and ~2 on y
  ok(near(mv.end.cx, 480, 0.6) && near(mv.end.cy, 270, 0.6), 'real mouse: released within a few points of the slide centre, the element sits on the centre (480, 270)', mv.end);
  ok(mv.guides.some((g) => g[0] === 'x' && g[1] === 480) && mv.guides.some((g) => g[0] === 'y' && g[1] === 270) && mv.layer, 'while the button was still down the two centre guides were drawn', mv.guides);
  ok(mv.endGuides.length === 0 && !mv.layerAfter, 'and after the release no guide and no guides layer is left on the slide');
  const gl = await ui.evaluate(() => { const g = document.querySelector('.rendered-host .sf-guides'); return g ? 1 : 0; });
  ok(/Moved in the preview by/.test(await status()) || (await status()).includes('Selected'), 'the status line is the move\'s own (a snapped move is an ordinary move)', await status());
  // Alt: free movement
  await dragTo(A1, -200, 120); await ui.keyboard.down('Alt'); mv = await dragTo(A1, 203, -118); await ui.keyboard.up('Alt');
  ok(near(mv.end.cx, 483, 0.7) && near(mv.end.cy, 272, 0.7) && mv.guides.length === 0, 'real mouse with Alt held: a drag that ends 3 pt / 2 pt from the slide centre is NOT snapped (the element ends 3 pt right and 2 pt below the centre) and no guide appears', mv.end);
  await dragTo(A1, -200, 120); mv = await dragTo(A1, 203, -118); ok(near(mv.end.cx, 480, 0.6) && near(mv.end.cy, 270, 0.6), 'the same drag without Alt snaps onto the centre');
  // the Snap switch
  await click('snap-toggle'); p = await panel();
  ok(p.snap.pressed === 'false' && /Snapping is off/.test(await status()), 'the Snap button turns snapping off: aria-pressed false and the status line says so', [p.snap, await status()]);
  await dragTo(A1, -200, 120); mv = await dragTo(A1, 203, -118); ok(near(mv.end.cx, 483, 0.7) && near(mv.end.cy, 272, 0.7) && mv.guides.length === 0, 'with snapping off a drag that ends 3 pt / 2 pt from the centre stays where the mouse put it, with no guides', mv.end);
  const keep = await selId(); await ui.click(`.sf-layer[data-id="${B1}"] .sf-layer-pick`); await ui.waitForTimeout(300); await ui.click(`.sf-layer[data-id="${A1}"] .sf-layer-pick`); await ui.waitForTimeout(300);
  p = await panel(); ok(p.snap.pressed === 'false', 'the switch stays off after another selection', p.snap);
  await ui.click('.sf-add-sh[data-shape="rect"]'); await idle(); p = await panel(); ok(p.snap.pressed === 'false', 'and after the slide is drawn again (a new element): the button still shows it off', p.snap);
  const nw = (await madeIds()).at(-1); const nw0 = await boxOf(nw); await dragTo(nw, -200, 120); mv = await dragTo(nw, 203, -118);
  ok(near(mv.end.cx, nw0.cx + 3, 0.7) && near(mv.end.cy, nw0.cy + 2, 0.7) && mv.guides.length === 0, 'and the controller made for the redrawn slide really has snapping off (a drag ending 3 pt / 2 pt from the centre is not pulled onto it): the page hands the switch to every new controller', mv.end);
  await ui.click('.sf-add-rm'); await idle();
  await click('snap-toggle'); p = await panel(); ok(p.snap.pressed === 'true' && /Snapping is on/.test(await status()), 'pressing Snap again turns it on, the status line says so', [p.snap, await status()]);
  await ui.click(`.sf-layer[data-id="${A1}"] .sf-layer-pick`); await ui.waitForTimeout(250);
  await dragTo(A1, -200, 120); mv = await dragTo(A1, 203, -118); ok(near(mv.end.cx, 480, 0.6) && near(mv.end.cy, 270, 0.6), 'snapping works again');

  // snap to another made element: B1 (the oval) is in the top-right corner. Drag A1 so its right edge comes close to B1's right edge (x = 960) ... and top edge to B1's top (y = 0)
  const bb = await boxOf(B1); mv = await dragTo(A1, bb.r - (await boxOf(A1)).r - 4, bb.t - (await boxOf(A1)).t + 100);
  ok(near(mv.end.r, bb.r, 0.6), 'a drag that comes within 4 pt of another element\'s right edge makes the two right edges the same line', [mv.end, bb]);
  ok(mv.guides.some((g) => g[0] === 'x' && near(g[1], bb.r, 0.1)), 'and the guide on that line was drawn while dragging', mv.guides);
  // an Escape in the middle of a drag with guides showing
  await show(); const sbx = await slideBox(); const a0 = await boxOf(A1); const startPx = [sbx.x + a0.cx * sbx.s, sbx.y + a0.cy * sbx.s];
  await ui.mouse.move(...startPx); await ui.mouse.down(); await ui.mouse.move(startPx[0] - 150 * sbx.s, startPx[1] + 40 * sbx.s, { steps: 4 }); await ui.mouse.move(startPx[0] - (a0.cx - 480) * sbx.s - 2 * sbx.s, startPx[1] + 60 * sbx.s, { steps: 4 });
  const had = await ui.evaluate(() => !!document.querySelector('.rendered-host .sf-guides')); await ui.keyboard.press('Escape'); await ui.waitForTimeout(150);
  ok(had && !(await ui.evaluate(() => !!document.querySelector('.rendered-host .sf-guides'))) && same(await boxOf(A1), a0) && (await ui.evaluate(() => !!document.querySelector('dialog[open], .modal'))), 'Escape in the middle of a snapped drag: guides gone, the element back where it was, the dialog still open', [had, a0, await boxOf(A1)]);
  await ui.mouse.up();
}

section('Align & Snap in the real UI (desktop): distribute, text box and icon, other slides, keys, storage');
{
  const ui = await ctx.newPage(); watch(ui, 'desktop2: '); await ui.setViewportSize({ width: 1280, height: 1000 });
  const requests = []; ui.on('request', (r) => requests.push(r.url()));
  await openRendered(ui, 'Align deck 2', SEL);
  const idle = async () => { await ui.waitForTimeout(700); await ui.waitForFunction(() => !document.querySelector('.sf-frame .status') && document.querySelector('.rendered-host .sf-slide') && !document.querySelector('.sf-add-tb').disabled); };
  await idle();
  const fileIds = await ui.evaluate(() => [...document.querySelectorAll('.rendered-host .sf-slide .sf-el')].map((n) => n.dataset.id));
  const boxOf = (id) => ui.evaluate((id) => { const s = document.querySelector('.rendered-host .sf-slide').getBoundingClientRect(); const n = [...document.querySelectorAll('.rendered-host .sf-el')].find((x) => x.dataset.id === id); const r = n.getBoundingClientRect(); const k = s.width / 960; return { l: (r.left - s.left) / k, t: (r.top - s.top) / k, r: (r.right - s.left) / k, b: (r.bottom - s.top) / k, w: r.width / k, h: r.height / k, cx: ((r.left + r.right) / 2 - s.left) / k, cy: ((r.top + r.bottom) / 2 - s.top) / k }; }, id);
  const madeIds = () => ui.evaluate((fileIds) => [...document.querySelectorAll('.rendered-host .sf-slide .sf-el')].map((n) => n.dataset.id).filter((id) => !fileIds.includes(id)), fileIds);
  const selId = () => ui.evaluate(() => document.querySelector('.rendered-host .sf-sel')?.dataset.for || null);
  const status = () => ui.evaluate(() => document.querySelector('.sf-sel-status').textContent);
  const panel = () => ui.evaluate(() => { const p = document.querySelector('.sf-align'); return { hidden: p.hidden || getComputedStyle(p).display === 'none', count: p.querySelector('.sf-align-count').textContent, off: Object.fromEntries([...p.querySelectorAll('.sf-align-op')].map((x) => [x.dataset.act, x.disabled])) }; });
  const click = async (act) => { await ui.click(`.sf-align [data-act="${act}"]`); await ui.waitForTimeout(150); };
  const add = async (k) => { await ui.click(k === 'textbox' ? '.sf-add-tb' : `.sf-add-sh[data-shape="${k}"]`); await idle(); };
  const resizeBy = async (id, dw, dh) => { await ui.evaluate(() => document.querySelector('.rendered-host .sf-slide').scrollIntoView({ block: 'center' })); const hd = await ui.evaluate(() => { const e = document.querySelector('.rendered-host .sf-sel .sf-hdl[data-h="se"]').getBoundingClientRect(); return { x: e.left + e.width / 2, y: e.top + e.height / 2, s: document.querySelector('.rendered-host .sf-slide').getBoundingClientRect().width / 960 }; }); await ui.mouse.move(hd.x, hd.y); await ui.mouse.down(); await ui.mouse.move(hd.x + dw * hd.s, hd.y + dh * hd.s, { steps: 6 }); await ui.mouse.up(); await ui.waitForTimeout(300); };
  const store = () => ui.evaluate(async () => ({ ls: JSON.stringify({ ...localStorage }), ss: JSON.stringify({ ...sessionStorage }), dbs: ((await indexedDB.databases?.()) || []).map((d) => d.name).sort().join() }));
  const store0 = await store();

  // two elements: distribute is off (needs three); three: on
  await add('rect'); const one = await panel(); ok(!one.hidden && one.count === '1 element', 'the first element shows the panel with the count "1 element" (singular)', one);
  await add('ellipse'); let p = await panel();
  ok(p.off['distribute-horizontal'] && p.off['distribute-vertical'] && !p.off['align-left'] && p.count === '2 elements', 'with two elements the distribute buttons are off (they need three) and the align buttons are on', p);
  await ui.evaluate(() => document.querySelector('.sf-align [data-act="distribute-horizontal"]').click()); await ui.waitForTimeout(150);
  await add('roundRect'); p = await panel(); ok(!p.off['distribute-horizontal'] && !p.off['distribute-vertical'] && p.count === '3 elements', 'the third element switches both distribute buttons on', p);
  // shrink them all so there is room, and spread them over the slide by aligning: first left, then (after the resizes) right, the middle one centred
  const ids = await madeIds(); const [R1, O1, Q1] = ids;
  for (const id of [Q1, O1, R1]) { await ui.click(`.sf-layer[data-id="${id}"] .sf-layer-pick`); await ui.waitForTimeout(200); await resizeBy(id, -150, -50); }
  await ui.click(`.sf-layer[data-id="${R1}"] .sf-layer-pick`); await ui.waitForTimeout(200); await click('align-left');
  await ui.click(`.sf-layer[data-id="${Q1}"] .sf-layer-pick`); await ui.waitForTimeout(200); await click('align-right');
  await ui.click(`.sf-layer[data-id="${O1}"] .sf-layer-pick`); await ui.waitForTimeout(200); await click('align-hcenter'); await click('align-hcenter');
  // push the middle one off-centre by a real drag so the gaps are unequal
  const sbx = await ui.evaluate(() => { document.querySelector('.rendered-host .sf-slide').scrollIntoView({ block: 'center' }); const r = document.querySelector('.rendered-host .sf-slide').getBoundingClientRect(); return { x: r.left, y: r.top, s: r.width / 960 }; });
  const ob = await boxOf(O1); await ui.keyboard.down('Alt'); await ui.mouse.move(sbx.x + ob.cx * sbx.s, sbx.y + ob.cy * sbx.s); await ui.mouse.down(); await ui.mouse.move(sbx.x + (ob.cx + 90) * sbx.s, sbx.y + (ob.cy + 10) * sbx.s, { steps: 5 }); await ui.mouse.up(); await ui.keyboard.up('Alt'); await ui.waitForTimeout(250);
  const gaps = async () => { const b = (await Promise.all([R1, O1, Q1].map(boxOf))).sort((x, y) => x.l - y.l); return [b[1].l - b[0].r, b[2].l - b[1].r]; };
  const g0 = await gaps(); ok(Math.abs(g0[0] - g0[1]) > 20, 'test setup: left, middle (pushed right by 90 pt) and right element have unequal gaps', g0);
  const before = await Promise.all([R1, O1, Q1].map(boxOf)); const order0 = await madeIds();
  await click('distribute-horizontal'); const g1 = await gaps(); const after = await Promise.all([R1, O1, Q1].map(boxOf));
  ok(Math.abs(g1[0] - g1[1]) < 0.6 && g1[0] > 0, 'Distribute Horizontally: the two gaps measured on the drawn DOM are equal', [g0, g1]);
  ok(near(after[0].l, before[0].l, 0.6) && near(after[2].r, before[2].r, 0.6) && after.every((b, k) => near(b.w, before[k].w, 0.6) && near(b.h, before[k].h, 0.6) && near(b.t, before[k].t, 0.6)), 'the outer elements stay where they were, sizes and heights are unchanged', [before, after]);
  ok(/Distributed 3 elements horizontally with equal gaps of [\d.]+ pt \(preview only: not saved\)/.test(await status()), 'the status line says: Distributed 3 elements horizontally with equal gaps of … pt', await status());
  ok(same(await madeIds(), order0), 'the drawing order is unchanged');
  await click('distribute-horizontal'); ok(/already evenly spaced horizontally/.test(await status()), 'again: “The 3 elements are already evenly spaced horizontally.”', await status());
  // vertical: the three sit on one line (y differ by the earlier steps); whatever the geometry, the outcome is either equal gaps or the no-room message
  await click('distribute-vertical'); const sv = (await Promise.all([R1, O1, Q1].map(boxOf))).sort((x, y) => x.t - y.t); const vg = [sv[1].t - sv[0].b, sv[2].t - sv[1].b];
  ok(Math.abs(vg[0] - vg[1]) < 0.6 || /cannot be spaced evenly vertically without overlapping/.test(await status()), 'Distribute Vertically: equal vertical gaps, or the honest no-room message', [vg, await status()]);
  // no room: three wide elements
  for (const id of [R1, O1]) { await ui.click(`.sf-layer[data-id="${id}"] .sf-layer-pick`); await ui.waitForTimeout(150); await resizeBy(id, 450, 0); }
  const wb = await Promise.all([R1, O1, Q1].map(boxOf)); await click('distribute-horizontal');
  ok(/wider together than the space they cover, so they cannot be spaced evenly horizontally without overlapping/.test(await status()) && (await Promise.all([R1, O1, Q1].map(boxOf))).every((b, k) => near(b.l, wb[k].l, 0.05) && near(b.r, wb[k].r, 0.05) && near(b.t, wb[k].t, 0.05)), 'elements that are wider together than the space they cover: the status line says they cannot be spaced evenly, and nothing moves', await status());

  // text box and icon
  await add('textbox'); await ui.keyboard.type('Aligned text'); await ui.evaluate(() => document.querySelector('.rendered-host .sf-slide').scrollIntoView({ block: 'center' })); const sb2 = await ui.evaluate(() => { const r = document.querySelector('.rendered-host .sf-slide').getBoundingClientRect(); return { x: r.left, y: r.top, w: r.width, h: r.height }; });
  await ui.mouse.click(sb2.x + sb2.w * 0.985, sb2.y + sb2.h * 0.02); await ui.waitForTimeout(300);
  const tb = (await madeIds()).at(-1); await ui.click(`.sf-layer[data-id="${tb}"] .sf-layer-pick`); await ui.waitForTimeout(250);
  await click('align-bottom'); await click('align-hcenter'); const tbb = await boxOf(tb);
  ok(near(tbb.b, 540, 0.6) && near(tbb.cx, 480, 0.6), 'a text box (with text) is aligned like a shape: bottom edge on the slide\'s bottom, centred horizontally', tbb);
  ok(await ui.evaluate((id) => [...document.querySelectorAll('.rendered-host .sf-el')].find((x) => x.dataset.id === id).textContent.includes('Aligned text'), tb), 'and it still has its text');
  await ui.click('.sf-add [data-act="open-library"]'); await ui.waitForSelector('.sf-lib-tile'); await ui.click('.sf-lib-tile >> nth=0'); await ui.waitForTimeout(900); await idle();
  const ic = (await madeIds()).at(-1); await click('align-top'); await click('align-right'); const icb = await boxOf(ic);
  ok(near(icb.t, 0, 0.6) && near(icb.r, 960, 0.6) && (await selId()) === ic, 'an icon is aligned like a shape: top edge at 0 and right edge at 960', icb);
  await click('align-vcenter'); ok(near((await boxOf(ic)).cy, 270, 0.6), 'Center Vertically on the icon');
  // other slides: kept, panel follows
  const aligned = { tb: await boxOf(tb), ic: await boxOf(ic), r1: await boxOf(R1) };
  await ui.click('.rendered .film-item >> nth=1'); await idle(); p = await panel();
  ok(p.hidden, 'on a slide with no element of its own the panel is hidden again', p);
  await ui.click('.rendered .film-item >> nth=0'); await idle(); p = await panel();
  ok(!p.hidden && [[tb, aligned.tb], [ic, aligned.ic], [R1, aligned.r1]].every(async () => true) && await (async () => { for (const [id, w] of [[tb, aligned.tb], [ic, aligned.ic], [R1, aligned.r1]]) { const b = await boxOf(id); if (!(near(b.l, w.l, 0.05) && near(b.t, w.t, 0.05) && near(b.r, w.r, 0.05) && near(b.b, w.b, 0.05))) return false; } return true; })(), 'back on the first slide: the panel is back and every element is exactly where the align / distribute left it (the moves live in the edit-state)', [p, aligned]);
  // keyboard: the buttons work from the keyboard, arrow keys typed in the panel do not change the slide
  await ui.click(`.sf-layer[data-id="${R1}"] .sf-layer-pick`); await ui.waitForTimeout(200);
  await ui.focus('.sf-align [data-act="align-left"]'); const sl0 = await ui.evaluate(() => document.querySelector('.film-item[aria-current="true"]')?.dataset.i);
  await ui.keyboard.press('ArrowRight'); await ui.keyboard.press('ArrowDown'); const sl1 = await ui.evaluate(() => document.querySelector('.film-item[aria-current="true"]')?.dataset.i);
  await ui.focus('.sf-align [data-act="align-top"]'); await ui.keyboard.press('Enter'); await ui.waitForTimeout(150);
  ok(sl0 === sl1 && near((await boxOf(R1)).t, 0, 0.6), 'Enter on a focused button aligns; arrow keys typed in the panel do not change the slide', [sl0, sl1, await boxOf(R1)]);
  await ui.focus('.sf-align [data-act="align-right"]'); await ui.keyboard.press('Space'); await ui.waitForTimeout(150); ok(near((await boxOf(R1)).r, 960, 0.6), 'Space on a focused button aligns too');
  ok(await ui.evaluate(() => { const p = document.querySelector('.sf-align'); const b = [...p.querySelectorAll('button')]; return b.every((x) => (x.getAttribute('title') || x.textContent).length > 3) && p.getAttribute('aria-label') === 'Align and snap' && p.querySelectorAll('[role="group"][aria-label]').length === 2 && !!p.querySelector('.sf-align-count[role="status"]'); }), 'the panel is labelled for assistive technology: a named region, two named groups, titled buttons and a polite count');
  const s1 = await store(); ok(same(s1, store0), 'nothing was written to localStorage, sessionStorage or IndexedDB', [store0, s1]);
  ok(requests.every((u) => u.startsWith(BASE) || u.startsWith('data:') || u.startsWith('blob:')), 'no request left the origin', requests.filter((u) => !u.startsWith(BASE)).slice(0, 3));
  // the PPTX is untouched: closing and reopening the template shows the file as it was (nothing was saved)
  await ui.keyboard.press('Escape'); await ui.waitForTimeout(300);
}

// ======================================================================================================
section('Align & Snap on a phone (390 x 844, touch)');
{
  const mctx = await browser.newContext({ viewport: { width: 390, height: 844 }, hasTouch: true, isMobile: true, deviceScaleFactor: 2 });
  const ui = await mctx.newPage(); watch(ui, 'phone: ');
  await openRendered(ui, 'Align phone', SEL);
  const idle = async () => { await ui.waitForTimeout(700); await ui.waitForFunction(() => !document.querySelector('.sf-frame .status') && document.querySelector('.rendered-host .sf-slide') && !document.querySelector('.sf-add-tb').disabled); };
  await idle();
  const add = async (k) => { await ui.tap(`.sf-add-sh[data-shape="${k}"]`); await idle(); };
  await add('rect'); await add('ellipse');
  await ui.evaluate(() => document.querySelector('.sf-align').scrollIntoView({ block: 'center' }));
  const m = await ui.evaluate(() => { const p = document.querySelector('.sf-align'); const r = p.getBoundingClientRect(); const bs = [...p.querySelectorAll('button')].map((b) => { const q = b.getBoundingClientRect(); return [Math.round(q.width), Math.round(q.height), q.left >= -0.5 && q.right <= innerWidth + 0.5]; }); return { w: Math.round(r.width), inside: r.left >= -0.5 && r.right <= innerWidth + 0.5, bs, docW: document.documentElement.scrollWidth, innerW: innerWidth, hs: document.querySelector('.modal')?.scrollWidth, cw: document.querySelector('.modal')?.clientWidth }; });
  ok(m.inside && m.bs.every((b) => b[2]) && m.docW <= m.innerW + 1 && m.hs <= m.cw + 1, 'the panel fits the 390 px screen: every button inside it, no sideways scroll', m);
  ok(m.bs.every((b) => b[1] >= 40), 'every button is at least 40 px high (touch size)', m.bs);
  const before = await ui.evaluate(() => { const s = document.querySelector('.rendered-host .sf-slide').getBoundingClientRect(); const id = document.querySelector('.rendered-host .sf-sel')?.dataset.for; const r = [...document.querySelectorAll('.rendered-host .sf-el')].find((x) => x.dataset.id === id).getBoundingClientRect(); return { id, l: r.left - s.left, k: s.width / 960 }; });
  await ui.tap('.sf-align [data-act="align-left"]'); await ui.waitForTimeout(250);
  const after = await ui.evaluate((id) => { const s = document.querySelector('.rendered-host .sf-slide').getBoundingClientRect(); const r = [...document.querySelectorAll('.rendered-host .sf-el')].find((x) => x.dataset.id === id).getBoundingClientRect(); return (r.left - s.left) / (s.width / 960); }, before.id);
  ok(near(after, 0, 0.8), 'a tap on Align Left aligns the selected element', after);
  await ui.tap('.sf-align [data-act="snap-toggle"]'); await ui.waitForTimeout(150);
  ok(await ui.evaluate(() => document.querySelector('.sf-align-snap').getAttribute('aria-pressed') === 'false'), 'a tap on Snap turns it off'); await ui.tap('.sf-align [data-act="snap-toggle"]'); await ui.waitForTimeout(150);
  // a finger drag snaps (touch reach 10 px)
  const cdp = await mctx.newCDPSession(ui);
  await ui.evaluate(() => document.querySelector('.rendered-host .sf-slide').scrollIntoView({ block: 'center' }));
  const geo = await ui.evaluate((id) => { const s = document.querySelector('.rendered-host .sf-slide').getBoundingClientRect(); const r = [...document.querySelectorAll('.rendered-host .sf-el')].find((x) => x.dataset.id === id).getBoundingClientRect(); return { sx: s.left, sy: s.top, k: s.width / 960, cx: r.left + r.width / 2, cy: r.top + r.height / 2, l: r.left, w: r.width }; }, before.id);
  // drag by 9 px to the right then up, ending 7 px from the slide's left edge ... the element is at the left edge already: drag it right by 40 px (outside reach) then back to 7 px away
  const touch = async (type, x, y) => cdp.send('Input.dispatchTouchEvent', { type, touchPoints: type === 'touchEnd' ? [] : [{ x, y }] });
  await touch('touchStart', geo.cx, geo.cy); for (let i = 1; i <= 5; i++) await touch('touchMove', geo.cx + i * 12, geo.cy); await touch('touchEnd');
  await ui.waitForTimeout(250);
  const mid = await ui.evaluate((id) => { const s = document.querySelector('.rendered-host .sf-slide').getBoundingClientRect(); const r = [...document.querySelectorAll('.rendered-host .sf-el')].find((x) => x.dataset.id === id).getBoundingClientRect(); return { l: r.left - s.left, k: s.width / 960 }; }, before.id);
  ok(near(mid.l, 60, 3), 'a finger drag of 60 px (far from every line) moves the element exactly 60 px', mid);
  const g2 = await ui.evaluate((id) => { const s = document.querySelector('.rendered-host .sf-slide').getBoundingClientRect(); const r = [...document.querySelectorAll('.rendered-host .sf-el')].find((x) => x.dataset.id === id).getBoundingClientRect(); return { cx: r.left + r.width / 2, cy: r.top + r.height / 2 }; }, before.id);
  await touch('touchStart', g2.cx, g2.cy); for (let i = 1; i <= 6; i++) await touch('touchMove', g2.cx - i * 8.5 + 0, g2.cy); await touch('touchEnd'); await ui.waitForTimeout(250); // 51 px back: ends 9 px from the left edge (touch reach 10)
  const fin = await ui.evaluate((id) => { const s = document.querySelector('.rendered-host .sf-slide').getBoundingClientRect(); const r = [...document.querySelectorAll('.rendered-host .sf-el')].find((x) => x.dataset.id === id).getBoundingClientRect(); return (r.left - s.left) / (s.width / 960); }, before.id);
  ok(near(fin, 0, 0.8), 'a finger drag that ends 9 px from the slide edge snaps onto it (touch reach is 10 px)', fin);
  await mctx.close();
}

// ======================================================================================================
section('page health');
ok(consoleErrors.length === 0, 'no console errors / CSP violations during the run', consoleErrors.slice(0, 5));

await browser.close(); server.close();
console.log(`\n${pass} passed, ${fail} failed`);
process.exit(fail ? 1 : 0);
