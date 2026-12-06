// Layers panel, touch dragging from the dotted handle (iOS Safari). Run: node tests/layers-touch.mjs
// What is tested: REAL touch input (Chromium with mobile emulation + hasTouch; touches are sent with the DevTools protocol, Input.dispatchTouchEvent, so the browser's own touch handling, touch-action and
// scrolling run) on the grip of a Layers row: drag feedback, a valid drop, an invalid target, cancellation (touchcancel), a finger scroll that starts on a name, taps, the group rule, and that the page / list / dialog do not move
// during the drag. The same drag is repeated with `touch-action: none` neutralised on the grip (an engine that does not apply it inside the scrolling list: the case the touchstart / touchmove guard in js/ui/layers.js is for),
// and with a desktop mouse. NOT tested: iOS Safari itself or any WebKit (none is installed where this was written); this is the closest available simulation, not a proof for iOS.
// Fixture: tests/fixtures/n3-wrapped.pptx, slide 1, rows from the top: pf-root, s-top, W-B (+ pf-b inside), s-mid, W-A (+ pf-a), s-bg.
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
const START = ['pf-root', 's-top', 'W-B', 'pf-b', 's-mid', 'W-A', 'pf-a', 's-bg'];
const IPHONE = 'Mozilla/5.0 (iPhone; CPU iPhone OS 17_5 like Mac OS X) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/17.5 Mobile/15E148 Safari/604.1';
const browser = await chromium.launch(); const errors = [];

/** A fresh app with the fixture open on the Rendered tab. `touch`: a phone-sized touch context; else a desktop one. `noTouchAction`: neutralise the grip's touch-action. */
async function open({ touch, noTouchAction }) {
  const ctx = await browser.newContext(touch ? { viewport: { width: 390, height: 844 }, deviceScaleFactor: 3, isMobile: true, hasTouch: true, userAgent: IPHONE } : { viewport: { width: 1280, height: 1000 } });
  const ui = await ctx.newPage(); ui.on('pageerror', (e) => errors.push('pageerror: ' + e.message)); ui.on('console', (m) => { if (m.type() === 'error' && !/Failed to load resource/.test(m.text())) errors.push('console: ' + m.text()); });
  await ui.goto(BASE + '/index.html'); await ui.waitForSelector('.shell');
  const tap = (sel) => (touch ? ui.tap(sel) : ui.click(sel));
  await tap('text=Templates >> nth=0'); await ui.waitForSelector('.dropzone');
  const [fc] = await Promise.all([ui.waitForEvent('filechooser'), tap('.dropzone')]); await fc.setFiles(FIX);
  await ui.waitForSelector('.modal #tpl-name'); await ui.fill('#tpl-name', 'tch'); await tap('.modal >> text=Save to library');
  await ui.waitForFunction(() => [...document.querySelectorAll('.tpl h3')].some((x) => x.textContent === 'tch'));
  await tap('.tpl:has-text("tch") >> text=Preview'); await ui.waitForSelector('.film-item'); await tap('role=tab[name="Rendered"]'); await ui.waitForSelector('.rendered-host .sf-slide .sf-el');
  await ui.waitForTimeout(700); await ui.waitForFunction(() => !document.querySelector('.sf-add-tb').disabled);
  if (noTouchAction) await ui.evaluate(() => { const s = new CSSStyleSheet(); s.replaceSync('.sf-layer-grip { touch-action: auto !important; }'); document.adoptedStyleSheets = [...document.adoptedStyleSheets, s]; });
  await ui.evaluate(() => { const l = document.querySelector('.sf-layer-list'); l.style.scrollBehavior = 'auto'; l.scrollIntoView({ block: 'center' }); l.scrollTop = 0; const md = document.querySelector('.modal'); if (md) md.scrollTop = Math.max(0, md.scrollTop - 150); /* (the taller list leaves the dialog scrolled to its very end, where the page's own one-line status change below it - 3 lines to 2, the same in the original - clamps the scroll position: keep the dialog away from its end so this suite measures what it means to measure) */ window.__ev = []; for (const t of ['pointerdown', 'pointercancel', 'touchstart']) window.addEventListener(t, (e) => window.__ev.push(t + (e.defaultPrevented ? ':prevented' : '') + ':' + (e.target.closest?.('.sf-layer-grip') ? 'grip' : e.target.closest?.('.sf-layer-pick') ? 'pick' : 'other')), t === 'pointercancel'); });
  const cdp = touch ? await ctx.newCDPSession(ui) : null;
  const o = { ui, ctx, cdp, touch };
  o.rows = () => ui.evaluate(() => [...document.querySelectorAll('.sf-layer')].map((r) => r.querySelector('.sf-layer-name').textContent));
  o.drawn = () => ui.evaluate(() => { const nm = new Map([...document.querySelectorAll('.sf-layer')].map((r) => [r.dataset.id, r.querySelector('.sf-layer-name').textContent])); return [...document.querySelectorAll('.rendered-host .sf-slide > .sf-el')].filter((n) => n.dataset.kind !== 'group').map((n) => nm.get(n.dataset.id)).filter(Boolean); });
  o.box = (name, part = '.sf-layer-grip') => ui.evaluate(([n, p]) => { const r = [...document.querySelectorAll('.sf-layer')].find((x) => x.querySelector('.sf-layer-name').textContent === n).querySelector(p).getBoundingClientRect(); return { x: r.left + r.width / 2, y: r.top + r.height / 2, top: r.top, h: r.height, left: r.left, w: r.width }; }, [name, part]);
  o.rowBox = (name) => ui.evaluate((n) => { const r = [...document.querySelectorAll('.sf-layer')].find((x) => x.querySelector('.sf-layer-name').textContent === n).getBoundingClientRect(); return { top: r.top, h: r.height }; }, name);
  o.scrolls = () => ui.evaluate(() => ({ page: scrollY + scrollX, vv: visualViewport ? visualViewport.offsetTop + visualViewport.offsetLeft : 0, list: document.querySelector('.sf-layer-list').scrollTop, modal: document.querySelector('.modal')?.scrollTop ?? 0 }));
  o.state = () => ui.evaluate(() => { const l = document.querySelector('.sf-layer-list'); const rs = [...l.children]; return { dragging: l.dataset.dragging || null, dropOk: l.dataset.dropOk ?? null, dragRows: rs.filter((r) => r.dataset.dragging).map((r) => r.querySelector('.sf-layer-name').textContent), lines: rs.filter((r) => r.dataset.drop).map((r) => r.querySelector('.sf-layer-name').textContent + ':' + r.dataset.drop), dim: rs.filter((r) => r.dataset.noDrop).length }; });
  const send = (type, pts) => cdp.send('Input.dispatchTouchEvent', { type, touchPoints: pts.map((p, i) => ({ x: p.x, y: p.y, id: i })) });
  /** press the grip of `name`, move to (x, y) in small steps; leaves the finger down */
  o.press = async (name) => { const p = await o.box(name); if (touch) await send('touchStart', [p]); else { await ui.mouse.move(p.x, p.y); await ui.mouse.down(); } o.at = p; return p; };
  o.moveTo = async (y, steps = 10) => { const p = o.at; for (let k = 1; k <= steps; k++) { const q = { x: p.x, y: p.y + ((y - p.y) * k) / steps }; if (touch) await send('touchMove', [q]); else await ui.mouse.move(q.x, q.y); await ui.waitForTimeout(16); } o.at = { x: p.x, y }; };
  o.release = async () => { if (touch) await send('touchEnd', []); else await ui.mouse.up(); await ui.waitForTimeout(350); };
  o.cancel = async () => { await send('touchCancel', []); await ui.waitForTimeout(350); };
  o.events = () => ui.evaluate(() => window.__ev);
  return o;
}
const settle = (o) => o.ui.waitForTimeout(250);

// ---------------------------------------------------------------- 1. touch: feedback, valid drop, no movement of the page
section('1. Touch drag from the grip: feedback, a valid drop, nothing else moves');
{
  const o = await open({ touch: true });
  ok(same(await o.rows(), START), 'the panel lists the rows of slide 1 in the file\'s order', await o.rows());
  const st0 = await o.scrolls(); const tg = await o.box('s-top');
  await o.press('pf-root'); await o.moveTo(tg.y + tg.h * 0.3); // lower half of s-top, mid-list: the gap under s-top
  const mid = await o.state(); const stMid = await o.scrolls();
  ok(mid.dragging === 'true' && mid.dropOk === 'true' && same(mid.dragRows, ['pf-root']), 'while the finger is down: the list is marked as dragging, the dragged row is dimmed, the target is valid', mid);
  ok(mid.lines.length === 1 && mid.lines[0] === 'W-B:before' && mid.dim === 0, 'exactly one drop line is drawn: in the gap under s-top (above the block of W-B); no row is marked as "not here"', mid);
  ok(same(stMid, st0), 'during the drag the page, the visual viewport, the list and the dialog do not scroll or bounce', [st0, stMid]);
  await o.release(); const st1 = await o.scrolls();
  ok(same(await o.rows(), ['s-top', 'pf-root', 'W-B', 'pf-b', 's-mid', 'W-A', 'pf-a', 's-bg']), 'releasing drops the row: pf-root is now under s-top', await o.rows());
  ok(same(await o.drawn(), ['s-bg', 'pf-a', 's-mid', 'pf-b', 'pf-root', 's-top']), 'the slide is drawn in the new order (pf-root below s-top, above pf-b)', await o.drawn());
  const end = await o.state(); ok(end.dragging === null && end.dropOk === null && end.lines.length === 0 && end.dim === 0 && end.dragRows.length === 0, 'the feedback is gone after the drop', end);
  ok(st1.page === st0.page && st1.vv === st0.vv && st1.modal === st0.modal, 'the page, viewport and dialog are where they were after the drop', [st0, st1]);
  const ev = await o.events(); ok(!ev.some((e) => e.startsWith('pointercancel')), 'no pointercancel during the whole gesture', ev);
  ok(ev.some((e) => e === 'touchstart:prevented:grip'), 'the touchstart on the grip is cancelled (the browser does not take the gesture for scrolling)', ev);
  await o.ctx.close();
}

// ---------------------------------------------------------------- 2. invalid target, cancellation, the group rule
section('2. Touch: an invalid target, cancellation (touchcancel), a layer never leaves its group');
{
  const o = await open({ touch: true });
  const t = await o.rowBox('s-top'); await o.press('pf-b'); await o.moveTo(t.top + t.h * 0.25); // pf-b is the only child of W-B: it is dragged as W-B, which IS a sibling of s-top (the old file asserted the defect here; invalid targets are tested in layers-drag.mjs, slide 3)
  const ok1 = await o.state();
  ok(ok1.dragging === 'true' && ok1.dropOk === 'true' && ok1.lines.length === 1 && ok1.lines[0] === 's-top:before' && ok1.dim === 0, 'over s-top: the wrapped picture is dragged as its wrapper, a valid line above s-top, no row is "not here"', ok1);
  await o.cancel(); ok(same(await o.rows(), START), 'cancelled: nothing changes', await o.rows());
  const e1 = await o.state(); ok(e1.dragging === null && e1.dim === 0 && e1.lines.length === 0, 'the feedback is gone', e1);
  const pb = await o.box('pf-b'); await o.press('s-top'); await o.moveTo(pb.y + pb.h * 0.35);
  ok((await o.state()).lines.length === 1, 'a second drag starts normally (s-top over the group block shows a line)');
  await o.cancel(); const c = await o.state();
  ok(same(await o.rows(), START) && c.dragging === null && c.lines.length === 0 && c.dim === 0 && c.dragRows.length === 0, 'touchcancel in mid-drag: nothing moved, all feedback removed', [await o.rows(), c]);
  await o.press('s-top'); await o.moveTo((await o.box('s-top')).y + 2, 2); await o.release();
  ok(same(await o.rows(), START) && (await o.state()).dragging === null, 'a press on the grip that travels less than 4 px is a tap, not a drag', await o.rows());
  await o.ctx.close();
}

// ---------------------------------------------------------------- 3. the rest of the list still scrolls and taps still work
section('3. Touch: a finger scroll that starts on a name still scrolls the list; taps select and press buttons');
{
  const o = await open({ touch: true });
  const n = await o.box('pf-root', '.sf-layer-pick'); const s0 = await o.scrolls();
  await o.ui.evaluate(() => { window.__ev.length = 0; });
  await o.cdp.send('Input.dispatchTouchEvent', { type: 'touchStart', touchPoints: [{ x: n.x, y: n.y + 60, id: 0 }] });
  for (let k = 1; k <= 12; k++) { await o.cdp.send('Input.dispatchTouchEvent', { type: 'touchMove', touchPoints: [{ x: n.x, y: n.y + 60 - k * 8, id: 0 }] }); await o.ui.waitForTimeout(16); }
  await o.cdp.send('Input.dispatchTouchEvent', { type: 'touchEnd', touchPoints: [] }); await o.ui.waitForTimeout(400);
  const s1 = await o.scrolls(); const st = await o.state(); const ev = await o.events();
  ok(s1.list > s0.list && st.dragging === null && same(await o.rows(), START), 'swiping up on a name scrolls the list; no drag starts; nothing is reordered', [s0, s1, st]);
  ok(!ev.some((e) => e.startsWith('touchstart:prevented')), 'the touchstart on a name is NOT cancelled', ev);
  await o.ui.evaluate(() => { document.querySelector('.sf-layer-list').scrollTop = 0; });
  await o.ui.tap('.sf-layer[data-id] >> nth=7 >> .sf-layer-pick').catch(() => {}); // (s-bg is out of view; the tap below uses a visible row)
  await o.ui.evaluate(() => { document.querySelector('.sf-layer-list').scrollTop = 0; });
  await o.ui.tap('.sf-layer >> nth=1 >> .sf-layer-pick'); await o.ui.waitForTimeout(500);
  ok(await o.ui.evaluate(() => document.querySelector('.sf-layer[data-selected="true"] .sf-layer-name')?.textContent) === 's-top', 'a tap on a name selects that layer', await o.ui.evaluate(() => document.querySelector('.sf-layer[data-selected="true"] .sf-layer-name')?.textContent));
  await o.ui.tap('.sf-layer-op[data-op="back"]'); await o.ui.waitForTimeout(700);
  ok((await o.rows()).at(-1) === 's-top' || same(await o.drawn(), ['s-top', 's-bg', 'pf-a', 's-mid', 'pf-b', 'pf-root']), 'a tap on "Send to back" still works (the buttons are not affected by the guard)', await o.rows());
  await o.ui.evaluate(() => { document.querySelector('.sf-layer-list').scrollTop = 0; });
  // the wrapped-picture fix: select the picture alone in a group by a tap, bring it to the front
  await o.ui.evaluate(() => { const r = [...document.querySelectorAll('.sf-layer')].find((x) => x.querySelector('.sf-layer-name').textContent === 'pf-a'); r.scrollIntoView({ block: 'nearest' }); });
  await o.ui.tap('.sf-layer:has(.sf-layer-name:text-is("pf-a")) .sf-layer-pick'); await o.ui.waitForTimeout(500);
  await o.ui.tap('.sf-layer-op[data-op="front"]'); await o.ui.waitForTimeout(700);
  ok((await o.drawn()).at(-1) === 'pf-a', 'the wrapped-picture fix is intact on touch: pf-a (alone in its group) goes to the front with the button', await o.drawn());
  await o.ctx.close();
}

// ---------------------------------------------------------------- 4. the same drag when the engine does not apply touch-action: none
section('4. Touch drag with touch-action neutralised on the grip (the browser would claim the finger for scrolling)');
{
  const o = await open({ touch: true, noTouchAction: true });
  ok(await o.ui.evaluate(() => getComputedStyle(document.querySelector('.sf-layer-grip')).touchAction) === 'auto', 'precondition: the grip\'s touch-action is auto');
  const st0 = await o.scrolls(); const tg = await o.box('s-top');
  await o.press('pf-root'); await o.moveTo(tg.y + tg.h * 0.3); const mid = await o.state(); const stMid = await o.scrolls();
  ok(mid.dragging === 'true' && mid.dropOk === 'true' && mid.lines.length === 1, 'the drag starts and shows its line', mid);
  ok(same(stMid, st0), 'the page, viewport, list and dialog do not move while dragging', [st0, stMid]);
  await o.release();
  ok(same(await o.rows(), ['s-top', 'pf-root', 'W-B', 'pf-b', 's-mid', 'W-A', 'pf-a', 's-bg']), 'the drop reorders the rows', await o.rows());
  const ev = await o.events(); ok(!ev.some((e) => e.startsWith('pointercancel')), 'no pointercancel (without the guard the browser cancels the pointer after the first move)', ev);
  await o.ctx.close();
}

// ---------------------------------------------------------------- 5. desktop mouse is unchanged
section('5. Desktop mouse drag from the grip (unchanged)');
{
  const o = await open({ touch: false });
  const tg = await o.box('s-top'); await o.press('pf-root'); await o.moveTo(tg.y + tg.h * 0.3); const mid = await o.state();
  ok(mid.dragging === 'true' && mid.dropOk === 'true' && mid.lines.length === 1 && mid.lines[0] === 'W-B:before', 'mouse: the same feedback and the same line', mid);
  await o.release(); ok(same(await o.rows(), ['s-top', 'pf-root', 'W-B', 'pf-b', 's-mid', 'W-A', 'pf-a', 's-bg']) && same(await o.drawn(), ['s-bg', 'pf-a', 's-mid', 'pf-b', 'pf-root', 's-top']), 'mouse: the same drop, the same drawn order as with the finger', [await o.rows(), await o.drawn()]);
  const t = await o.rowBox('s-top'); await o.press('pf-b'); await o.moveTo(t.top + t.h * 0.25); const okm = await o.state(); await o.release();
  ok(okm.dropOk === 'true' && okm.lines.length === 1 && okm.dim === 0 && same(await o.rows(), ['W-B', 'pf-b', 's-top', 'pf-root', 's-mid', 'W-A', 'pf-a', 's-bg']), 'mouse: pf-b over s-top moves its wrapper above s-top (the same drop with the finger)', [okm, await o.rows()]);
  const ev = await o.events(); ok(!ev.some((e) => e.startsWith('touchstart')), 'no touch events on desktop', ev);
  await o.ctx.close();
}

// ---------------------------------------------------------------- 6. static: the guard is registered once, non-passive, on the list
section('6. The guard in js/ui/layers.js');
{
  const code = readFileSync(path.join(ROOT, 'js/ui/layers.js'), 'utf8');
  ok((code.match(/list\.addEventListener\('touchstart'/g) || []).length === 1 && (code.match(/list\.addEventListener\('touchmove'/g) || []).length === 1, 'one touchstart and one touchmove listener, on the list, registered once at creation');
  ok(/list\.addEventListener\('touchstart'[^\n]*\{ passive: false \}\);/.test(code) && /list\.addEventListener\('touchmove'[^\n]*\{ passive: false \}\);/.test(code), 'both are non-passive (a passive listener cannot cancel the scroll)');
  ok(/g\.dataset\.off !== 'true'/.test(code) && /if \(drag && e\.cancelable\) e\.preventDefault\(\)/.test(code), 'a grip that is off is not cancelled, and touchmove is cancelled only while a drag is active');
}

section('7. Page health');
ok(errors.length === 0, 'no page errors, no console errors', errors.slice(0, 5));
await browser.close(); server.close();
console.log(`\n${pass} passed, ${fail} failed`);
process.exit(fail ? 1 : 0);
