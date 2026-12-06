// Layers panel, drag and drop of pictures (all devices). Run: node tests/layers-drag.mjs
// Root cause under test: a picture that sits ALONE in a wrapper group (what design-tool exports do for every picture) could not be dropped anywhere: the panel treated the group as the picture's whole level, dimmed every other row
// ("not here") and the drop was refused, while the four buttons moved the picture through its wrapper (arrangeUnit). The drag now acts on the same unit as the buttons.
// What is tested, with REAL input (Playwright mouse; Chromium touch through Input.dispatchTouchEvent): moving wrapped pictures (p:sp + blipFill and a real p:pic) among their siblings, a wrapper chain, a wrapper inside a group with other
// children, invalid targets (feedback, nothing moved), cancellation, auto-scroll of a long list, group collapse / expand with the drag, the insertion line's place, and that the panel order is the order the slide is DRAWN in.
// Fixture: tests/fixtures/n3-wrapped.pptx. Slide 1 rows from the top: pf-root, s-top, W-B (+ pf-b), s-mid, W-A (+ pf-a), s-bg. Slide 2: s-over, ... see make_fixture_n3wrap.py.
import { chromium } from 'playwright';
import http from 'node:http';
import { readFileSync, existsSync, statSync } from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const MIME = { html: 'text/html; charset=utf-8', js: 'text/javascript; charset=utf-8', css: 'text/css; charset=utf-8', json: 'application/json', svg: 'image/svg+xml', png: 'image/png', ttf: 'font/ttf', woff2: 'font/woff2' };
const vercel = JSON.parse(readFileSync(path.join(ROOT, 'vercel.json'), 'utf8'));
const headers = Object.fromEntries((vercel.headers?.[0]?.headers || []).map((h) => [h.key, h.value]));
const server = http.createServer((req, res) => {
  const u = decodeURIComponent(req.url.split('?')[0]); const f = path.join(ROOT, u === '/' ? 'index.html' : u);
  if (!f.startsWith(ROOT) || !existsSync(f) || statSync(f).isDirectory()) { res.writeHead(404); res.end('nf'); return; }
  res.writeHead(200, { ...headers, 'Content-Type': MIME[f.split('.').pop()] || 'application/octet-stream' }); res.end(readFileSync(f));
});
await new Promise((r) => server.listen(0, r));
const BASE = `http://localhost:${server.address().port}`;
let pass = 0; let fail = 0;
const ok = (c, msg, extra) => { if (c) { pass++; console.log('  ok   ' + msg); } else { fail++; console.log('FAIL   ' + msg + (extra !== undefined ? '  -> ' + JSON.stringify(extra).slice(0, 700) : '')); } };
const section = (t) => console.log('\n# ' + t);
const same = (a, b) => JSON.stringify(a) === JSON.stringify(b);
const FIX = path.join(ROOT, 'tests/fixtures/n3-wrapped.pptx');
const IPHONE = 'Mozilla/5.0 (iPhone; CPU iPhone OS 17_5 like Mac OS X) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/17.5 Mobile/15E148 Safari/604.1';
const browser = await chromium.launch(); const errors = [];

/** A fresh app with the fixture open on the Rendered tab, on slide `slide` (0-based). `touch`: phone-sized touch context. `height`: viewport height of the desktop context. */
async function open({ touch = false, slide = 0, height = 1000 } = {}) {
  const ctx = await browser.newContext(touch ? { viewport: { width: 390, height: 844 }, deviceScaleFactor: 3, isMobile: true, hasTouch: true, userAgent: IPHONE } : { viewport: { width: 1280, height } });
  const ui = await ctx.newPage(); ui.on('pageerror', (e) => errors.push('pageerror: ' + e.message)); ui.on('console', (m) => { if (m.type() === 'error' && !/Failed to load resource/.test(m.text())) errors.push('console: ' + m.text()); });
  await ui.goto(BASE + '/index.html'); await ui.waitForSelector('.shell');
  const tap = (sel) => (touch ? ui.tap(sel) : ui.click(sel));
  await tap('text=Templates >> nth=0'); await ui.waitForSelector('.dropzone');
  const [fc] = await Promise.all([ui.waitForEvent('filechooser'), tap('.dropzone')]); await fc.setFiles(FIX);
  await ui.waitForSelector('.modal #tpl-name'); await ui.fill('#tpl-name', 'drg'); await tap('.modal >> text=Save to library');
  await ui.waitForFunction(() => [...document.querySelectorAll('.tpl h3')].some((x) => x.textContent === 'drg'));
  await tap('.tpl:has-text("drg") >> text=Preview'); await ui.waitForSelector('.film-item'); await tap('role=tab[name="Rendered"]'); await ui.waitForSelector('.rendered-host .sf-slide .sf-el');
  await ui.waitForTimeout(700); await ui.waitForFunction(() => !document.querySelector('.sf-add-tb').disabled);
  if (slide) { await tap(`.rendered .film-item >> nth=${slide}`); await ui.waitForTimeout(700); await ui.waitForFunction(() => !document.querySelector('.sf-add-tb').disabled); }
  await ui.evaluate(() => { const l = document.querySelector('.sf-layer-list'); l.style.scrollBehavior = 'auto'; l.scrollIntoView({ block: 'center' }); l.scrollTop = 0; });
  const cdp = touch ? await ctx.newCDPSession(ui) : null;
  const o = { ui, ctx, cdp, touch };
  o.rows = () => ui.evaluate(() => [...document.querySelectorAll('.sf-layer')].map((r) => r.querySelector('.sf-layer-name').textContent));
  o.tree = () => ui.evaluate(() => [...document.querySelectorAll('.sf-layer')].map((r) => `${'.'.repeat(+r.dataset.depth)}${r.querySelector('.sf-layer-name').textContent}`));
  /** The slide as it is DRAWN, lowest first, nested: names in document order of the drawn elements (a group before what is inside it), only the ones the panel lists. */
  o.drawn = () => ui.evaluate(() => { const nm = new Map([...document.querySelectorAll('.sf-layer')].map((r) => [r.dataset.id, r.querySelector('.sf-layer-name').textContent])); return [...document.querySelectorAll('.rendered-host .sf-slide .sf-el')].map((n) => nm.get(n.dataset.id)).filter(Boolean); });
  /** What the panel says the stacking is, in the same shape as `drawn`: lowest first, a group before its children (children lowest first). */
  o.panelOrder = () => ui.evaluate(() => {
    const rs = [...document.querySelectorAll('.sf-layer')].map((r) => ({ n: r.querySelector('.sf-layer-name').textContent, d: +r.dataset.depth })); // topmost first
    const out = []; const walk = (from, to, depth) => { const kids = []; for (let i = from; i < to; i++) if (rs[i].d === depth) kids.push(i); for (let k = kids.length - 1; k >= 0; k--) { const i = kids[k]; const end = k + 1 < kids.length ? kids[k + 1] : to; out.push(rs[i].n); walk(i + 1, end, depth + 1); } };
    walk(0, rs.length, 0); return out;
  });
  o.box = (name, part = '.sf-layer-grip') => ui.evaluate(([n, p]) => { const r = [...document.querySelectorAll('.sf-layer')].find((x) => x.querySelector('.sf-layer-name').textContent === n).querySelector(p).getBoundingClientRect(); return { x: r.left + r.width / 2, y: r.top + r.height / 2, top: r.top, bottom: r.bottom, h: r.height }; }, [name, part]);
  o.rowBox = (name) => ui.evaluate((n) => { const r = [...document.querySelectorAll('.sf-layer')].find((x) => x.querySelector('.sf-layer-name').textContent === n).getBoundingClientRect(); return { top: r.top, bottom: r.bottom, h: r.height }; }, name);
  o.state = () => ui.evaluate(() => { const l = document.querySelector('.sf-layer-list'); const rs = [...l.children]; return { dragging: l.dataset.dragging || null, dropOk: l.dataset.dropOk ?? null, dragRows: rs.filter((r) => r.dataset.dragging).map((r) => r.querySelector('.sf-layer-name').textContent), lines: rs.filter((r) => r.dataset.drop).map((r) => r.querySelector('.sf-layer-name').textContent + ':' + r.dataset.drop), dim: rs.filter((r) => r.dataset.noDrop).length, status: document.querySelector('.sf-layers-status')?.textContent ?? null }; });
  o.note = () => ui.evaluate(() => document.querySelector('.sf-sel-status')?.textContent || '');
  o.selected = () => ui.evaluate(() => [...document.querySelectorAll('.sf-layer[data-selected="true"]')].map((r) => r.querySelector('.sf-layer-name').textContent));
  const send = (type, pts) => cdp.send('Input.dispatchTouchEvent', { type, touchPoints: pts.map((p, i) => ({ x: p.x, y: p.y, id: i })) });
  o.press = async (name) => { await ui.evaluate((n) => { const l = document.querySelector('.sf-layer-list'); const r = [...document.querySelectorAll('.sf-layer')].find((x) => x.querySelector('.sf-layer-name').textContent === n).getBoundingClientRect(); const b = l.getBoundingClientRect(); if (r.top < b.top) l.scrollTop -= b.top - r.top; else if (r.bottom > b.bottom) l.scrollTop += r.bottom - b.bottom; }, name); /* (a person can only press a row that is in view in the list) */ const p = await o.box(name); if (touch) await send('touchStart', [p]); else { await ui.mouse.move(p.x, p.y); await ui.mouse.down(); } o.at = p; return p; };
  o.moveTo = async (y, steps = 10) => { const p = o.at; for (let k = 1; k <= steps; k++) { const q = { x: p.x, y: p.y + ((y - p.y) * k) / steps }; if (touch) await send('touchMove', [q]); else await ui.mouse.move(q.x, q.y); await ui.waitForTimeout(16); } o.at = { x: p.x, y }; };
  o.release = async () => { if (touch) await send('touchEnd', []); else await ui.mouse.up(); await ui.waitForTimeout(400); };
  o.cancel = async () => { await send('touchCancel', []); await ui.waitForTimeout(350); };
  /** the y that lands in the gap ABOVE (`above`) or BELOW the sibling block that starts at row `first` and ends at row `last` (a lone row: the same name) */
  o.gapY = async (first, last, side) => { if (side === 'above') { const b = await o.rowBox(first); return b.top + b.h * 0.25; } const b = await o.rowBox(last); return b.bottom - b.h * 0.25; };
  /** like `drag`, for a target that is not in view inside the list: hold the finger / button at the list's bottom (or top) edge until the list has scrolled it into view */
  o.dragFar = async (from, first, last, side, edge = 'bottom') => {
    await o.press(from); const lb = await ui.evaluate(() => { const r = document.querySelector('.sf-layer-list').getBoundingClientRect(); return { top: r.top, bottom: r.bottom }; });
    await o.moveTo(edge === 'bottom' ? lb.bottom - 5 : lb.top + 5);
    for (let k = 0; k < 60; k++) { const vis = await ui.evaluate(([n]) => { const l = document.querySelector('.sf-layer-list').getBoundingClientRect(); const r = [...document.querySelectorAll('.sf-layer')].find((x) => x.querySelector('.sf-layer-name').textContent === n).getBoundingClientRect(); return r.top >= l.top && r.bottom <= l.bottom; }, [side === 'above' ? first : last]); if (vis) break; await ui.waitForTimeout(50); }
    const y = await o.gapY(first, last, side); const lbb = await ui.evaluate(() => document.querySelector('.sf-layer-list').getBoundingClientRect().bottom);
    await o.moveTo(Math.min(y, lbb - 3), 4); const mid = await o.state(); await o.release(); return mid;
  };
  /** drag the grip of `from` into the gap above / below a sibling block and release */
  o.drag = async (from, first, last, side) => { const y = await o.gapY(first, last, side); await o.press(from); await o.moveTo(y); const mid = await o.state(); await o.release(); return mid; };
  return o;
}
const modes = [['mouse', false], ['touch', true]];

// ---------------------------------------------------------------- 1. the reported failure: a wrapped picture dropped among its level
for (const [label, touch] of modes) {
  section(`1. ${label}: a picture alone in a wrapper group (pf-b in W-B) is dropped at the intended place`);
  const o = await open({ touch });
  ok(same(await o.tree(), ['pf-root', 's-top', 'W-B', '.pf-b', 's-mid', 'W-A', '.pf-a', 's-bg']), 'setup: the rows of slide 1', await o.tree());
  const mid = await o.drag('pf-b', 'pf-root', 'pf-root', 'above');
  ok(mid.dropOk === 'true' && mid.dim === 0 && mid.lines.length === 1 && mid.lines[0] === 'pf-root:before', 'while dragging pf-b: the target is valid, no row is "not here", ONE line above pf-root', mid);
  ok(same(mid.dragRows, ['W-B', 'pf-b']), 'the whole unit is dimmed while it is dragged: the wrapper and the picture in it', mid.dragRows);
  ok(same(await o.tree(), ['W-B', '.pf-b', 'pf-root', 's-top', 's-mid', 'W-A', '.pf-a', 's-bg']), 'released above pf-root: the picture\'s wrapper is on top, the picture still inside it', await o.tree());
  ok(same(await o.drawn(), await o.panelOrder()), 'the slide is DRAWN in the order the panel shows', [await o.drawn(), await o.panelOrder()]);
  ok(same(await o.selected(), ['pf-b']), 'the picture stays the selected layer', await o.selected());
  ok(/^Moved “pf-b” to layer 1 of 6 from the top.*together with its group/.test(await o.note()), 'the status line says where it went and that its group moved with it', await o.note());
  await o.drag('pf-b', 's-mid', 's-mid', 'below'); // a gap in the middle
  ok(same(await o.tree(), ['pf-root', 's-top', 's-mid', 'W-B', '.pf-b', 'W-A', '.pf-a', 's-bg']), 'dropped under s-mid: it lands between s-mid and W-A', await o.tree());
  await o.drag('pf-b', 's-bg', 's-bg', 'below'); // the very end
  ok(same(await o.tree(), ['pf-root', 's-top', 's-mid', 'W-A', '.pf-a', 's-bg', 'W-B', '.pf-b']), 'dropped under the last row: it goes behind everything', await o.tree());
  ok(same(await o.drawn(), await o.panelOrder()), 'drawn order = panel order again', [await o.drawn(), await o.panelOrder()]);
  await o.drag('pf-a', 'pf-root', 'pf-root', 'above'); // the other wrapped picture, from the bottom half of the list to the top
  ok(same(await o.tree(), ['W-A', '.pf-a', 'pf-root', 's-top', 's-mid', 's-bg', 'W-B', '.pf-b']), 'the other wrapped picture (pf-a) moves to the top too', await o.tree());
  await o.drag('pf-root', 'W-A', 'pf-a', 'below'); // a plain row dropped under the wrapper block above it: where it already is
  ok(same(await o.tree(), ['W-A', '.pf-a', 'pf-root', 's-top', 's-mid', 's-bg', 'W-B', '.pf-b']), 'a row dropped where it already is changes nothing', await o.tree());
  ok(same(await o.drawn(), await o.panelOrder()), 'drawn order = panel order after all the drops', [await o.drawn(), await o.panelOrder()]);
  await o.ctx.close();
}

// ---------------------------------------------------------------- 2. every gap, every row: no wrapped picture is left behind
section('2. mouse: every wrapped picture to every gap of its level (the result is exactly the intended order)');
{
  const o = await open({});
  let bad = 0; let n = 0; const examples = [];
  for (const who of ['pf-b', 'pf-a', 'pf-b', 'pf-a', 'pf-b', 'pf-a']) {
    const tree = await o.tree(); const lvl = tree.filter((t) => !t.startsWith('.')); const unit = who === 'pf-a' ? 'W-A' : 'W-B';
    for (let g = 0; g <= lvl.length; g++) {
      const cur = (await o.tree()).filter((t) => !t.startsWith('.')); const at = cur.indexOf(unit);
      const lastOf = (name) => (name === 'W-A' ? 'pf-a' : name === 'W-B' ? 'pf-b' : name);
      if (g === at || g === at + 1) continue;
      const want = cur.slice(); want.splice(at, 1); want.splice(g > at ? g - 1 : g, 0, unit);
      if (g < cur.length) await o.drag(who, cur[g], cur[g], 'above'); else await o.drag(who, cur[cur.length - 1], lastOf(cur[cur.length - 1]), 'below');
      const got = (await o.tree()).filter((t) => !t.startsWith('.')); n++;
      if (!same(got, want)) { bad++; if (examples.length < 3) examples.push({ who, g, want, got }); }
    }
  }
  ok(n > 30 && bad === 0, `${n} drops of the two wrapped pictures to every gap: all land exactly where intended`, { n, bad, examples });
  ok(same(await o.drawn(), await o.panelOrder()), 'drawn order = panel order after them all');
  await o.ctx.close();
}

// ---------------------------------------------------------------- 3. a real picture (p:pic) alone in a wrapper, and a wrapper chain
for (const [label, touch] of modes) {
  section(`3. ${label}: slide 2, a p:pic in a wrapper, and a picture two wrappers deep`);
  const o = await open({ touch, slide: 1 });
  const t0 = await o.tree(); ok(t0.includes('W-pic') && t0.includes('.i-sole') && t0.includes('G-outer') && t0.includes('..pf-deep'), 'setup: the rows of slide 2', t0);
  const lvl0 = t0.filter((t) => !t.startsWith('.'));
  const top = lvl0[0]; const lastTop = lvl0[lvl0.length - 1];
  await o.drag('i-sole', top, top, 'above');
  const t1 = await o.tree(); ok(t1[0] === 'W-pic' && t1[1] === '.i-sole' && same(t1.filter((t) => !t.startsWith('.')), ['W-pic', ...lvl0.filter((x) => x !== 'W-pic')]), 'i-sole (a real p:pic) moves to the top of the slide through its wrapper', t1);
  await o.dragFar('pf-deep', lastTop, lastTop, 'below'); // the target is at the far end of a long list: the drag scrolls it into view
  const t2 = await o.tree(); ok(t2.indexOf('G-outer') > t2.indexOf('W-pic') || t2.indexOf('G-outer') === t2.length - 3, 'pf-deep (two wrappers deep) moves its OUTER wrapper to the end of the slide level', t2);
  ok(t2.slice(-3).join() === ['G-outer', '.G-inner', '..pf-deep'].join(), 'the chain stays together at the bottom', t2);
  ok(same(await o.drawn(), await o.panelOrder()), 'drawn order = panel order', [await o.drawn(), await o.panelOrder()]);
  await o.ctx.close();
}

// ---------------------------------------------------------------- 4. a wrapper inside a group that has other children; a layer never leaves its group
for (const [label, touch] of modes) {
  section(`4. ${label}: slide 3, pf-in (wrapped) moves inside G-mix only`);
  const o = await open({ touch, slide: 2 });
  const t0 = await o.tree(); ok(t0.includes('G-mix') && t0.includes('.W-in') && t0.includes('..pf-in'), 'setup: the rows of slide 3', t0);
  const kids = t0.filter((t) => /^\.[^.]/.test(t)).map((t) => t.slice(1)); // G-mix's children, from the top
  await o.drag('pf-in', kids[0], kids[0], 'above');
  const t1 = await o.tree(); const k1 = t1.filter((t) => /^\.[^.]/.test(t)).map((t) => t.slice(1));
  ok(k1[0] === 'W-in' && t1.indexOf('..pf-in') === t1.indexOf('.W-in') + 1, 'pf-in moves its wrapper to the top of G-mix, the picture still inside the wrapper', t1);
  ok(t1.filter((t) => !t.startsWith('.')).join() === t0.filter((t) => !t.startsWith('.')).join(), 'the slide level is untouched: G-mix did not move and nothing left or entered it', t1);
  // an invalid target: a row outside G-mix
  const outside = t0.find((t) => !t.startsWith('.') && t !== 'G-mix'); const ob = await o.rowBox(outside);
  await o.press('pf-in'); await o.moveTo(ob.top + ob.h / 2); const bad = await o.state();
  ok(bad.dropOk === 'false' && bad.lines.length === 0 && bad.dim > 0, 'over a row outside G-mix: the list says "not here", no line, those rows are dimmed', bad);
  ok(/not here/i.test(bad.status || ''), 'the panel says why while dragging ("Not here …")', bad.status);
  await o.release(); const t2 = await o.tree(); ok(same(t2, t1), 'released there: nothing moved', t2);
  ok(/own level|cannot leave|not here/i.test(await o.note()), 'and the status line says that a layer stays on its own level', await o.note());
  const e = await o.state(); ok(e.dragging === null && e.dim === 0 && e.lines.length === 0 && /^Top of the list/.test(e.status), 'all the feedback is gone afterwards (the status line is back to its idle hint)', e);
  ok(same(await o.drawn(), await o.panelOrder()), 'drawn order = panel order', [await o.drawn(), await o.panelOrder()]);
  await o.ctx.close();
}

// ---------------------------------------------------------------- 5. cancellation, a tap, a hidden picture, alternate content
section('5. cancellation and layers that cannot be moved');
{
  const o = await open({});
  const t0 = await o.tree(); const sb = await o.rowBox('s-mid');
  await o.press('pf-b'); await o.moveTo(sb.top + 3); ok((await o.state()).lines.length === 1, 'a drag in progress shows its line');
  await o.ui.keyboard.press('Escape'); await o.ui.waitForTimeout(100); const esc = await o.state();
  ok(esc.dragging === null && esc.lines.length === 0 && esc.dim === 0 && esc.dragRows.length === 0, 'Escape in mid-drag removes all the feedback', esc);
  await o.ui.mouse.up(); await o.ui.waitForTimeout(300); ok(same(await o.tree(), t0), 'and nothing moved when the button was released afterwards', await o.tree());
  const p = await o.box('s-top'); await o.ui.mouse.move(p.x, p.y); await o.ui.mouse.down(); await o.ui.mouse.up(); await o.ui.waitForTimeout(200);
  ok(same(await o.tree(), t0) && (await o.state()).dragging === null, 'a press on the handle without moving is not a drag');
  await o.ctx.close();
  const t = await open({ touch: true });
  const tb = await t.rowBox('s-mid'); await t.press('pf-b'); await t.moveTo(tb.top + 3); await t.cancel();
  const c = await t.state(); ok(same(await t.tree(), t0) && c.dragging === null && c.lines.length === 0 && c.dim === 0, 'touchcancel in mid-drag: nothing moved, all feedback removed', [await t.tree(), c]);
  await t.ctx.close();
  const h = await open({ slide: 4 }); const th = await h.tree();
  ok(await h.ui.evaluate(() => [...document.querySelectorAll('.sf-layer')].some((r) => r.dataset.movable === 'false')), 'slide 5: the hidden picture\'s row is marked as one that cannot be moved', th);
  const off = await h.ui.evaluate(() => { const r = [...document.querySelectorAll('.sf-layer')].find((x) => x.dataset.movable === 'false'); return r ? r.querySelector('.sf-layer-name').textContent : null; });
  if (off) { await h.press(off); await h.moveTo((await h.box(off)).y + 40); await h.release(); ok(same(await h.tree(), th) && (await h.state()).dragging === null, 'dragging it does nothing and starts no drag', await h.tree()); ok(/cannot be moved|hidden|not drawn/i.test(await h.note()), 'and the status line says why it cannot be moved', await h.note()); }
  await h.ctx.close();
}

// ---------------------------------------------------------------- 6. a long list: the list scrolls while dragging, the page does not
section('6. a list taller than its box: held at the edge it scrolls, the drop still lands');
{
  const o = await open({ height: 560 });
  const lst = await o.ui.evaluate(() => { const l = document.querySelector('.sf-layer-list'); return { sh: l.scrollHeight, ch: l.clientHeight }; });
  ok(lst.sh > lst.ch, 'setup: the list is taller than its box (it scrolls)', lst);
  const page0 = await o.ui.evaluate(() => scrollY); const lb = await o.ui.evaluate(() => { const r = document.querySelector('.sf-layer-list').getBoundingClientRect(); return { top: r.top, bottom: r.bottom }; });
  await o.press('pf-root'); await o.moveTo(lb.bottom - 6); await o.ui.waitForTimeout(900);
  const sc = await o.ui.evaluate(() => document.querySelector('.sf-layer-list').scrollTop); ok(sc > 0, 'held near the bottom edge: the list scrolls', sc);
  await o.ui.waitForTimeout(600); const lastBox = await o.rowBox('s-bg'); const lb2 = await o.ui.evaluate(() => { const r = document.querySelector('.sf-layer-list').getBoundingClientRect(); return r.bottom; });
  await o.moveTo(Math.min(lastBox.bottom - 4, lb2 - 3), 3); const st = await o.state(); ok(st.dropOk === 'true' && st.lines.length === 1, 'a valid line is drawn at the end of the list', st);
  ok((await o.ui.evaluate(() => scrollY)) === page0, 'the page did not scroll during the drag', page0);
  await o.release(); const tr = await o.tree(); ok(tr[tr.length - 1] === 'pf-root', 'released at the end: pf-root is the last (lowest) layer', tr);
  ok(same(await o.drawn(), await o.panelOrder()), 'drawn order = panel order', [await o.drawn(), await o.panelOrder()]);
  await o.ctx.close();
}

// ---------------------------------------------------------------- 7. groups: collapse / expand, with the drag
section('7. groups collapse and expand; the drag still lands right with a group collapsed');
{
  const o = await open({});
  const tog = (n) => o.ui.evaluate((n) => { const r = [...document.querySelectorAll('.sf-layer')].find((x) => x.querySelector('.sf-layer-name').textContent === n); const b = r && r.querySelector('.sf-layer-toggle[data-act="layer-toggle"]'); return b ? b.getAttribute('aria-expanded') : null; }, n);
  ok((await tog('W-B')) === 'true' && (await tog('s-top')) === null, 'a group row has an expand / collapse button (expanded); a plain row has none');
  await o.ui.evaluate(() => [...document.querySelectorAll('.sf-layer')].find((x) => x.querySelector('.sf-layer-name').textContent === 'W-B').querySelector('.sf-layer-toggle').click()); await o.ui.waitForTimeout(100);
  ok(same(await o.tree(), ['pf-root', 's-top', 'W-B', 's-mid', 'W-A', '.pf-a', 's-bg']) && (await tog('W-B')) === 'false', 'collapsing W-B hides the picture inside it, aria-expanded is false', await o.tree());
  ok((await o.ui.evaluate(() => document.querySelector('.sf-layers-count').textContent)) === '8 layers', 'the count still counts every layer');
  await o.drag('pf-root', 'W-B', 'W-B', 'below'); // under the COLLAPSED block
  ok(same(await o.tree(), ['s-top', 'W-B', 'pf-root', 's-mid', 'W-A', '.pf-a', 's-bg']), 'a row dropped under the collapsed group lands under it (the hidden picture does not break the geometry)', await o.tree());
  ok(same(await o.drawn(), await o.panelOrder()), 'drawn order = panel order (the hidden row is still in it)', [await o.drawn(), await o.panelOrder()]);
  await o.ui.evaluate(() => [...document.querySelectorAll('.sf-layer')].find((x) => x.querySelector('.sf-layer-name').textContent === 'W-B').querySelector('.sf-layer-toggle').click()); await o.ui.waitForTimeout(100);
  ok(same(await o.tree(), ['s-top', 'W-B', '.pf-b', 'pf-root', 's-mid', 'W-A', '.pf-a', 's-bg']), 'expanding it brings the picture back', await o.tree());
  // keyboard: Left collapses, Right expands (on the row of a group)
  await o.ui.focus('.sf-layer[data-id] .sf-layer-pick >> nth=1'); await o.ui.keyboard.press('ArrowLeft'); await o.ui.waitForTimeout(80);
  ok((await o.rows()).length === 7, 'ArrowLeft on a group row collapses it', await o.rows());
  await o.ui.keyboard.press('ArrowRight'); await o.ui.waitForTimeout(80); ok((await o.rows()).length === 8, 'ArrowRight expands it again', await o.rows());
  await o.ctx.close();
}

// ---------------------------------------------------------------- 8. states, indicator and layout
section('8. the states and the insertion line are distinct and readable');
{
  const o = await open({});
  const cs = (sel, pseudo, props) => o.ui.evaluate(([sel, pseudo, props]) => { const e = document.querySelector(sel); const s = getComputedStyle(e, pseudo || null); return Object.fromEntries(props.map((p) => [p, s[p]])); }, [sel, pseudo, props]);
  const rowSel = (n) => `.sf-layer[data-id="${n}"]`;
  const ids = await o.ui.evaluate(() => Object.fromEntries([...document.querySelectorAll('.sf-layer')].map((r) => [r.querySelector('.sf-layer-name').textContent, r.dataset.id])));
  const plain = await cs(`.sf-layer[data-id="${ids['s-top']}"]`, null, ['backgroundColor', 'minHeight']);
  await o.ui.hover(`.sf-layer[data-id="${ids['s-top']}"] .sf-layer-pick`); const hov = await cs(`.sf-layer[data-id="${ids['s-top']}"]`, null, ['backgroundColor']);
  ok(hov.backgroundColor !== plain.backgroundColor, 'a hovered row (the whole row, handle included) has its own background', [plain, hov]);
  await o.ui.click(`.sf-layer[data-id="${ids['s-mid']}"] .sf-layer-pick`); await o.ui.waitForTimeout(300);
  const sel = await cs(`.sf-layer[data-id="${ids['s-mid']}"]`, null, ['backgroundColor', 'borderInlineStartColor']); plain.edge = (await cs(`.sf-layer[data-id="${ids['s-top']}"]`, null, ['borderInlineStartColor'])).borderInlineStartColor;
  ok(sel.backgroundColor !== plain.backgroundColor && sel.backgroundColor !== hov.backgroundColor && sel.borderInlineStartColor !== plain.edge, 'the selected row is distinct from plain and hovered (tint and an edge mark)', sel);
  ok(parseFloat(plain.minHeight) >= 32 && parseFloat(plain.minHeight) <= 40, 'rows are compact on a pointer device (32-40 px)', plain);
  const nest = await o.ui.evaluate(() => { const g = [...document.querySelectorAll('.sf-layer')]; const a = g.find((r) => r.dataset.depth === '0').querySelector('.sf-layer-name').getBoundingClientRect().left; const b = g.find((r) => r.dataset.depth === '1').querySelector('.sf-layer-name').getBoundingClientRect().left; const ga = g[0].querySelector('.sf-layer-grip').getBoundingClientRect().left; const gb = g.find((r) => r.dataset.depth === '1').querySelector('.sf-layer-grip').getBoundingClientRect().left; return { a, b, ga, gb }; });
  ok(nest.b - nest.a >= 12 && nest.ga === nest.gb, 'a nested row\'s name is indented while the handles stay in one column', nest);
  const geo = () => o.ui.evaluate(() => ({ panel: Math.round(document.querySelector('.sf-layers').getBoundingClientRect().height), page: document.documentElement.scrollHeight, modal: document.querySelector('.modal, .rendered')?.scrollHeight }));
  const g0 = await geo(); const p = await o.press('s-top'); const t = await o.rowBox('s-mid'); await o.moveTo(t.top + 3); await o.ui.waitForTimeout(60);
  ok(same(await geo(), g0), 'the panel, the page and the dialog keep their height during a drag (nothing around the list moves)', [g0, await geo()]);
  const line = await o.ui.evaluate(() => { const r = [...document.querySelectorAll('.sf-layer')].find((x) => x.dataset.drop); const s = getComputedStyle(r, r.dataset.drop === 'before' ? '::before' : '::after'); return { content: s.content, h: parseFloat(s.height), bg: s.backgroundColor }; });
  ok(line.content !== 'none' && line.h >= 2 && line.bg !== 'rgba(0, 0, 0, 0)', 'the insertion line is a visible accent bar (>= 2 px)', line);
  const dr = await cs(rowSel(ids['s-top']), null, ['opacity']); ok(parseFloat(dr.opacity) < 1, 'the dragged row is dimmed', dr);
  await o.ui.keyboard.press('Escape'); await o.ui.mouse.up();
  await o.ctx.close();
  const m = await open({ touch: true });
  const mh = await m.ui.evaluate(() => ({ row: document.querySelector('.sf-layer').getBoundingClientRect().height, grip: document.querySelector('.sf-layer-grip').getBoundingClientRect().width, scroll: document.documentElement.scrollWidth <= innerWidth, panel: document.querySelector('.sf-layers').getBoundingClientRect().right <= innerWidth + 0.5 }));
  ok(mh.row >= 44 && mh.grip >= 40 && mh.scroll && mh.panel, 'phone: rows and handles are at least 44 / 40 px, the panel fits the screen width without sideways scrolling', mh);
  await m.ctx.close();
}

// ---------------------------------------------------------------- 9. static guards
section('9. what the code does');
{
  const lj = readFileSync(path.join(ROOT, 'js/ui/layers.js'), 'utf8'); const rj = readFileSync(path.join(ROOT, 'js/ui/rendered.js'), 'utf8');
  ok(/arrangeUnit\(scene, r\.id\)/.test(rj) && /unit:/.test(rj), 'rendered.js tells the panel each row\'s arrange unit (the same one the four buttons use)');
  ok(/placeElement\(scene, (target|unit)/.test(rj), 'a drop moves the arrange unit, not the picture row on its own');
  ok(/innerHTML|\.style\.|setAttribute\('style'/.test(lj.split('\n').filter((l) => !/^\s*\/\//.test(l)).join('\n')) === false, 'layers.js uses no innerHTML and no inline style (the CSP forbids both)');
}

ok(errors.length === 0, 'no page errors, no console errors', errors);
await browser.close(); server.close();
console.log(`\n${pass} passed, ${fail} failed`);
process.exit(fail ? 1 : 0);
