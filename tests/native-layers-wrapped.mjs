// Native N3, wrapped pictures: ORIGINAL pictures that sit ALONE in a wrapper group (the way design-tool exports write every picture) can be moved with the four arrange buttons. Run: node tests/native-layers-wrapped.mjs
// The defect it pins (reported on a real deck): a picture-filled shape inside a group that holds only that shape had nothing to pass (a child never leaves its group), the group cannot be selected on the slide, so the buttons
// were off or did nothing for EVERY such picture while pictures at the slide's own level worked. The fix: the buttons arrange such a picture through its wrapper group (arrangeUnit); the rule that a child never
// leaves its group, the model's reorderElement / layerInfo and the drag-and-drop are untouched, and are pinned here too.
// "Rendered" means PIXELS: every element of tests/fixtures/n3-wrapped.pptx (made by tests/make_fixture_n3wrap.py) is an opaque, unrotated rectangle of ONE flat colour, so the colour of a pixel of a real screenshot names the
// element on top there. Expected colours and orders are typed by hand from the fixture's geometry (see the table in the generator), not computed from the code under test.
// Same setup as the other N3 tests: headless Chromium (playwright) against the app served with the real vercel.json headers (CSP enforced).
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
const FIX = path.join(ROOT, 'tests/fixtures/n3-wrapped.pptx');
const same = (a, b) => JSON.stringify(a) === JSON.stringify(b);

// the flat colour of every element of the fixture (r, g, b)
const COL = {
  's-bg': [0xC0, 0, 0], 'pf-a': [30, 160, 60], 's-mid': [0x2E, 0x75, 0xB6], 'pf-b': [120, 60, 200], 's-top': [0xED, 0x7D, 0x31], 'pf-root': [0, 200, 220],
  's-under': [0x2E, 0x75, 0xB6], 'pf-deep': [30, 160, 60], 's-over': [0xED, 0x7D, 0x31], 'pf-m1': [120, 60, 200], 's-m2': [0xC0, 0, 0], 'i-sole': [255, 0, 160], 's-last': [0x1F, 0x38, 0x64],
  's-base': [0x2E, 0x75, 0xB6], 's-x': [0xC0, 0, 0], 'pf-in': [30, 160, 60], 's-y': [0xED, 0x7D, 0x31], 's-after': [0x1F, 0x38, 0x64],
};
const near = (a, b) => !!a && !!b && Math.abs(a[0] - b[0]) + Math.abs(a[1] - b[1]) + Math.abs(a[2] - b[2]) < 12;
const colourName = (c, names) => names.find((n) => near(c, COL[n])) || JSON.stringify(c);
// slides' leaves, low -> high (the file's order; group boxes are not leaves)
const S1 = ['s-bg', 'pf-a', 's-mid', 'pf-b', 's-top', 'pf-root'];
const S2 = ['s-under', 'pf-deep', 's-over', 'pf-m1', 's-m2', 'i-sole', 's-last'];
const S3 = ['s-base', 's-x', 'pf-in', 's-y', 's-after'];

const browser = await chromium.launch();
const errors = [];
const page = await browser.newPage({ viewport: { width: 1280, height: 1000 } });
page.on('pageerror', (e) => errors.push('pageerror: ' + e.message));
page.on('console', (m) => { if (m.type() === 'error' && !/Failed to load resource/.test(m.text())) errors.push('console: ' + m.text()); });
await page.goto(BASE + '/index.html');
await page.waitForSelector('.shell');

// ---------------------------------------------------------------- the page-side kit: real parser / scene / edit-state / renderer
await page.evaluate(async (data) => {
  const parser = await import('/js/pptx/parser.js'); const sceneM = await import('/js/model/scene.js'); const { resolveScene } = await import('/js/model/resolve.js');
  const { createEditState } = await import('/js/model/edit-state.js'); const NL = await import('/js/model/native-layers.js'); const { renderSlide } = await import('/js/render/render.js');
  const P = await parser.parsePptx(Uint8Array.from(atob(data), (c) => c.charCodeAt(0)));
  const W = { P, NL };
  W.open = async (i) => { const sc = await sceneM.buildScene(P, i); await resolveScene(sc); const es = createEditState(); return { sc, es, id: (name) => sc.all.find((e) => e.origin === 'slide' && e.name === name)?.id, name: (id) => sc.byId.get(id)?.name }; };
  W.leaves = async (c) => { const host = document.createElement('div'); host.style.cssText = 'position:absolute;left:0;top:0;width:960px'; document.body.append(host); const h = await renderSlide(c.sc, host, { z: c.es.layerZ(c.sc) });
    const d = [...host.querySelectorAll('.sf-slide > .sf-el')].map((n) => n.dataset.id).filter((id) => c.sc.byId.get(id)?.origin === 'slide' && c.sc.byId.get(id).kind !== 'group').map((id) => c.name(id)); h.dispose(); host.remove(); return d; };
  W.arrange = (c, name, mv) => { const unit = c.es.arrangeUnit(c.sc, c.id(name)); const r = c.es.reorderElement(c.sc, unit, mv); return { ...r, unit: r.ok ? unit : undefined }; };
  W.strip = (r) => (r && typeof r === 'object' ? { ok: r.ok, changed: r.changed, reason: r.reason, parentId: r.parentId, unit: r.unit, id: r.id, passed: r.passed } : r);
  window.W = W;
}, readFileSync(FIX).toString('base64'));

// ---------------------------------------------------------------- 1. which picture is moved by the buttons
section('1. The unit the four buttons move for a selected element');
const units = await page.evaluate(async () => {
  const out = {}; const q = async (i, names) => { const c = await window.W.open(i); for (const n of names) out[n] = c.name(c.es.arrangeUnit(c.sc, c.id(n))); };
  await q(0, ['pf-a', 'pf-b', 'pf-root', 's-mid']); await q(1, ['pf-deep', 'pf-m1', 'i-sole', 's-m2']); await q(2, ['pf-in', 's-x']); await q(3, ['pf-alt']); await q(4, ['pf-h']); await q(5, ['pf-c']);
  { const c = await window.W.open(4); out.pureHidden = c.name(window.W.NL.arrangeUnit(c.sc, c.id('pf-h'))); const d = await window.W.open(5); out.pureChoice = d.name(window.W.NL.arrangeUnit(d.sc, d.id('pf-c'))); }
  return out;
});
ok(units['pf-a'] === 'W-A' && units['pf-b'] === 'W-B', 'a picture-filled shape that is the ONLY child of a group is arranged through that group (slide 1: pf-a -> W-A, pf-b -> W-B)', units);
ok(units['pf-root'] === 'pf-root' && units['s-mid'] === 's-mid', 'an element at the slide\'s own level stands for itself', units);
ok(units['pf-deep'] === 'G-outer', 'a wrapper inside a wrapper: the OUTERMOST group that holds only it (pf-deep -> G-outer, not G-inner)', units);
ok(units['i-sole'] === 'W-pic', 'a wrapped <p:pic> is the same (i-sole -> W-pic)', units);
ok(units['pf-m1'] === 'pf-m1' && units['s-m2'] === 's-m2', 'a group with two children: its children stand for themselves (they stay inside it)', units);
ok(units['pf-in'] === 'W-in' && units['s-x'] === 's-x', 'a wrapper inside a group that has other children stops at that group (pf-in -> W-in, not G-mix)', units);
ok(units['pf-alt'] === 'pf-alt', 'inside alternate content the element is refused on its own (unsupported), so it is returned as it is and keeps its own reason', units);

ok(units['pf-h'] === 'pf-h' && units.pureHidden === 'W-h', 'a hidden picture alone in a wrapper: the structure says W-h, but the edit-state returns the picture itself (it is refused on its own)', units);
ok(units.pureChoice === 'pf-c' && units['pf-c'] === 'pf-c', 'alternate content with ONE branch: a parent that is not a group is never climbed into (pf-c stays itself)', units);

// ---------------------------------------------------------------- 2. the model rule is untouched; the buttons' API moves the group
section('2. The model rule is untouched; reorderElement on the unit moves the wrapper group with its picture');
const m1 = await page.evaluate(async () => {
  const W = window.W; const out = {}; const c = await W.open(0); const id = c.id('pf-a');
  out.rule = W.strip(c.es.reorderElement(c.sc, id, 'forward')); const li = c.es.layerInfo(c.sc, id); out.info = { ok: li.ok, f: li.canForward, b: li.canBackward }; out.noStack = c.es.listStacks().length;
  out.base = await W.leaves(c);
  for (const [k, mv, pick] of [['front', 'front', 'pf-a'], ['forward', 'forward', 'pf-a'], ['back', 'back', 'pf-b'], ['backward', 'backward', 'pf-b']]) {
    const d = await W.open(0); const r = W.arrange(d, pick, mv); out[k] = { r: W.strip(r), unit: r.unit && d.name(r.unit), parent: r.parentId, leaves: await W.leaves(d), stacks: d.es.listStacks().map((s) => [s.parentId, s.order.map((x) => d.name(x))]) };
  }
  return out;
});
ok(m1.rule.ok && m1.rule.changed === false && m1.info.ok && !m1.info.f && !m1.info.b && m1.noStack === 0, 'reorderElement / layerInfo on the wrapped picture itself are unchanged: a child never leaves its group, nothing to pass', m1);
ok(same(m1.base, S1), 'the slide is drawn in the file\'s order to begin with', m1.base);
ok(m1.front.r.ok && m1.front.r.changed && m1.front.unit === 'W-A' && m1.front.r.id !== undefined && m1.front.parent === null && same(m1.front.leaves, ['s-bg', 's-mid', 'pf-b', 's-top', 'pf-root', 'pf-a']), 'Bring to front on pf-a: W-A goes to the top of the slide, its picture with it', m1.front);
ok(m1.forward.r.changed && same(m1.forward.leaves, ['s-bg', 's-mid', 'pf-a', 'pf-b', 's-top', 'pf-root']), 'Bring forward on pf-a: passes s-mid (the next unit above), one step', m1.forward);
ok(m1.back.r.changed && m1.back.unit === 'W-B' && same(m1.back.leaves, ['pf-b', 's-bg', 'pf-a', 's-mid', 's-top', 'pf-root']), 'Send to back on pf-b: W-B goes below everything', m1.back);
ok(m1.backward.r.changed && same(m1.backward.leaves, ['s-bg', 'pf-a', 'pf-b', 's-mid', 's-top', 'pf-root']), 'Send backward on pf-b: passes s-mid, one step', m1.backward);
const stk = m1.front.stacks; ok(stk.length === 1 && stk[0][0] === null && stk[0][1].join() === 's-bg,s-mid,W-B,s-top,pf-root,W-A', 'only the slide\'s own level got a record (the group\'s inside is not touched)', stk);

// ---------------------------------------------------------------- 3. nested wrappers, a wrapped p:pic, groups with other children, alternate content
section('3. Nested wrappers, a wrapped <p:pic>, a group with other children, alternate content');
const m2 = await page.evaluate(async () => {
  const W = window.W; const out = {};
  let c = await W.open(1); let r = W.arrange(c, 'pf-deep', 'front'); out.deep = { r: W.strip(r), unit: c.name(r.unit), leaves: await W.leaves(c), stacks: c.es.listStacks().map((s) => [s.parentId, s.order.map((x) => c.name(x))]) };
  c = await W.open(1); r = W.arrange(c, 'i-sole', 'front'); out.pic = { r: W.strip(r), unit: c.name(r.unit), leaves: await W.leaves(c) };
  c = await W.open(1); r = W.arrange(c, 'pf-m1', 'forward'); out.multi = { r: W.strip(r), parent: c.name(r.parentId), leaves: await W.leaves(c) };
  c = await W.open(2); r = W.arrange(c, 'pf-in', 'front'); out.mixF = { r: W.strip(r), parent: c.name(r.parentId), unit: c.name(r.unit), leaves: await W.leaves(c) };
  r = W.arrange(c, 'pf-in', 'front'); out.mixF2 = W.strip(r);
  c = await W.open(2); r = W.arrange(c, 'pf-in', 'back'); out.mixB = { r: W.strip(r), leaves: await W.leaves(c) };
  c = await W.open(3); r = W.arrange(c, 'pf-alt', 'front'); out.alt = W.strip(r); out.altStacks = c.es.listStacks().length;
  return out;
});
ok(m2.deep.r.ok && m2.deep.unit === 'G-outer' && same(m2.deep.leaves, ['s-under', 's-over', 'pf-m1', 's-m2', 'i-sole', 's-last', 'pf-deep']) && m2.deep.stacks.length === 1 && m2.deep.stacks[0][0] === null, 'nested wrappers: Bring to front on pf-deep moves G-outer (the slide level) with its picture', m2.deep);
ok(m2.pic.r.ok && m2.pic.unit === 'W-pic' && same(m2.pic.leaves, ['s-under', 'pf-deep', 's-over', 'pf-m1', 's-m2', 's-last', 'i-sole']), 'a wrapped <p:pic>: Bring to front on i-sole moves W-pic above s-last', m2.pic);
ok(m2.multi.r.ok && m2.multi.r.changed && m2.multi.parent === 'M' && same(m2.multi.leaves, ['s-under', 'pf-deep', 's-over', 's-m2', 'pf-m1', 'i-sole', 's-last']), 'a group with two children: pf-m1 moves inside M (it passes s-m2) and stays in M, as before the fix', m2.multi);
ok(m2.mixF.r.ok && m2.mixF.r.changed && m2.mixF.parent === 'G-mix' && m2.mixF.unit === 'W-in' && same(m2.mixF.leaves, ['s-base', 's-x', 's-y', 'pf-in', 's-after']) && m2.mixF2.ok && m2.mixF2.changed === false, 'a wrapper inside G-mix: front moves W-in to the top of G-mix only (s-after stays above), a second front changes nothing', m2.mixF);
ok(m2.mixB.r.changed && same(m2.mixB.leaves, ['s-base', 'pf-in', 's-x', 's-y', 's-after']), 'Send to back moves W-in to the bottom of G-mix only (s-base stays below)', m2.mixB);
ok(m2.alt.ok === false && m2.alt.reason === 'unsupported' && m2.altStacks === 0, 'inside alternate content the move is still refused (unsupported) and nothing is recorded', m2);

// ---------------------------------------------------------------- 4. diagnostics: the exact reason of every move
section('4. Diagnostics: the exact reason for a refused move or a move that changes nothing');
const d = await page.evaluate(async () => {
  const W = window.W; const out = {}; const rep = (r, c) => ({ ok: r.ok, reason: r.reason, unit: r.unit && c.name(r.unit), viaGroup: r.viaGroup, changed: r.changed, noop: r.noop, parent: r.parentId, text: !!r.text });
  let c = await W.open(0);
  out.wrapped = rep(c.es.moveReport(c.sc, c.id('pf-a'), 'front'), c);
  out.rootTop = rep(c.es.moveReport(c.sc, c.id('pf-root'), 'front'), c); out.rootBack = rep(c.es.moveReport(c.sc, c.id('pf-root'), 'back'), c);
  out.bad = rep(c.es.moveReport(c.sc, c.id('pf-a'), 'sideways'), c);
  W.arrange(c, 'pf-a', 'front'); out.topAgain = rep(c.es.moveReport(c.sc, c.id('pf-a'), 'front'), c); out.bottomOf = rep(c.es.moveReport(c.sc, c.id('s-bg'), 'back'), c);
  c = await W.open(0); c.es.deleteNative(c.sc, c.id('pf-a')); out.deleted = rep(c.es.moveReport(c.sc, c.id('pf-a'), 'front'), c); out.deletedGo = W.strip(W.arrange(c, 'pf-a', 'front'));
  c = await W.open(0); for (const n of ['s-bg', 's-mid', 'pf-b', 's-top', 'pf-root']) c.es.deleteNative(c.sc, c.id(n)); out.alone = rep(c.es.moveReport(c.sc, c.id('pf-a'), 'front'), c); out.aloneGo = W.strip(W.arrange(c, 'pf-a', 'forward'));
  c = await W.open(2); W.arrange(c, 'pf-in', 'front'); out.mixTop = rep(c.es.moveReport(c.sc, c.id('pf-in'), 'forward'), c); out.mixTop.parentName = c.name(out.mixTop.parent);
  c = await W.open(3); out.alt = rep(c.es.moveReport(c.sc, c.id('pf-alt'), 'front'), c);
  c = await W.open(4); out.hid = rep(c.es.moveReport(c.sc, c.id('pf-h'), 'front'), c); out.hidGo = W.strip(W.arrange(c, 'pf-h', 'front'));
  c = await W.open(5); out.choice = rep(c.es.moveReport(c.sc, c.id('pf-c'), 'front'), c); c = await W.open(3);
  const tpl = c.sc.all.find((e) => e.origin !== 'slide'); out.tpl = tpl ? rep(c.es.moveReport(c.sc, tpl.id, 'front'), c) : { reason: 'not-slide' };
  return out;
});
ok(d.wrapped.ok && d.wrapped.viaGroup && d.wrapped.unit === 'W-A' && d.wrapped.changed && d.wrapped.noop === null, 'a wrapped picture: the report names the group that moves (W-A) and says the move changes the order', d.wrapped);
ok(d.rootTop.ok && !d.rootTop.changed && d.rootTop.noop === 'top' && d.rootTop.text && d.rootBack.changed, 'the top picture at the slide\'s level: front changes nothing, reason "top"; back changes the order', [d.rootTop, d.rootBack]);
ok(d.topAgain.noop === 'top' && d.topAgain.viaGroup && d.bottomOf.noop === 'bottom', 'after the group went to the top: front says "top" (through the group); the lowest element says "bottom" for back', [d.topAgain, d.bottomOf]);
ok(d.bad.ok === false && d.bad.reason === 'bad-position' && d.bad.text, 'a move that is not front / back / forward / backward: refused as bad-position, with a sentence', d.bad);
ok(d.deleted.ok === false && d.deleted.reason === 'deleted' && d.deletedGo.ok === false && d.deletedGo.reason === 'deleted', 'a deleted picture: the element\'s own reason (deleted) comes first, for the report and for the move', [d.deleted, d.deletedGo]);
ok(d.alone.ok && !d.alone.changed && d.alone.noop === 'no-peer' && d.aloneGo.ok && d.aloneGo.changed === false, 'when nothing else on the level takes part: nothing to pass, reason "no-peer"', [d.alone, d.aloneGo]);
ok(d.mixTop.noop === 'top' && d.mixTop.parentName === 'G-mix' && d.mixTop.unit === 'W-in', 'at the top of a group that has other children: reason "top" on the group\'s own level', d.mixTop);
ok(d.alt.ok === false && d.alt.reason === 'unsupported' && d.alt.text, 'inside alternate content: refused with reason "unsupported" and a sentence', d.alt);
ok(d.hid.ok === false && d.hid.reason === 'hidden' && d.hid.unit === 'W-h' && d.hidGo.reason === 'hidden', 'a hidden picture alone in a wrapper: the reason is the picture\'s own (hidden), not the group\'s (not-drawn)', [d.hid, d.hidGo]);
ok(d.choice.ok === false && d.choice.reason === 'unsupported' && d.choice.unit === 'pf-c', 'alternate content with one branch: refused as unsupported, nothing climbed', d.choice);
ok(d.tpl.reason === 'not-slide', 'a layout / master element: refused as not-slide', d.tpl);

// ---------------------------------------------------------------- 5. the real UI: the Layers panel, the four buttons, the pixels
section('5. The real UI: select a wrapped picture; the buttons are on; the slide, the panel and the pixels agree');
const ui = await browser.newPage({ viewport: { width: 1280, height: 1000 } });
ui.on('pageerror', (e) => errors.push('ui pageerror: ' + e.message));
ui.on('console', (m) => { if (m.type() === 'error' && !/Failed to load resource/.test(m.text())) errors.push('ui console: ' + m.text()); });
await ui.goto(BASE + '/index.html'); await ui.waitForSelector('.shell');
await ui.click('text=Templates >> nth=0'); await ui.waitForSelector('.dropzone');
const [fc] = await Promise.all([ui.waitForEvent('filechooser'), ui.click('.dropzone')]); await fc.setFiles(FIX);
await ui.waitForSelector('.modal #tpl-name'); await ui.fill('#tpl-name', 'n3wrap'); await ui.click('.modal >> text=Save to library');
await ui.waitForFunction(() => [...document.querySelectorAll('.tpl h3')].some((x) => x.textContent === 'n3wrap'));
await ui.click('.tpl:has-text("n3wrap") >> text=Preview'); await ui.waitForSelector('.film-item');
await ui.click('role=tab[name="Rendered"]'); await ui.waitForSelector('.rendered-host .sf-slide .sf-el');
const idle = async () => { await ui.waitForTimeout(450); await ui.waitForFunction(() => !document.querySelector('.sf-frame .status') && document.querySelector('.rendered-host .sf-slide') && !document.querySelector('.sf-add-tb').disabled); };
await idle();
const rows = () => ui.evaluate(() => [...document.querySelectorAll('.sf-layer')].map((r) => ({ id: r.dataset.id, name: r.querySelector('.sf-layer-name').textContent, kind: r.dataset.kind })));
const opsOn = () => ui.evaluate(() => Object.fromEntries([...document.querySelectorAll('.sf-layer-op')].map((b) => [b.dataset.op, !b.disabled])));
const statusText = () => ui.evaluate(() => document.querySelector('.sf-sel-status')?.textContent || '');
const prep = () => ui.evaluate(() => { const l = document.querySelector('.sf-layer-list'); if (l) { l.style.maxHeight = 'none'; l.scrollIntoView({ block: 'center' }); } });
const idOf = async (name) => (await rows()).find((r) => r.name === name)?.id;
const pick = async (name) => { await prep(); await ui.click(`.sf-layer[data-id="${await idOf(name)}"] .sf-layer-pick`); await ui.waitForTimeout(250); };
const press = async (op) => { await prep(); await ui.click(`.sf-layer-op[data-op="${op}"]`); await idle(); };
const force = async (op) => { await ui.evaluate((k) => document.querySelector(`.sf-layer-op[data-op="${k}"]`).removeAttribute('disabled'), op); await ui.click(`.sf-layer-op[data-op="${op}"]`, { force: true }); await idle(); };
const drawn = () => ui.evaluate(() => { const nm = new Map([...document.querySelectorAll('.sf-layer')].map((r) => [r.dataset.id, r.querySelector('.sf-layer-name').textContent])); return [...document.querySelectorAll('.rendered-host .sf-slide > .sf-el')].filter((n) => n.dataset.kind !== 'group').map((n) => nm.get(n.dataset.id)).filter(Boolean); });
const topAt = async (pts, names) => {
  await ui.evaluate(() => { document.querySelector('.rendered-host .sf-slide').scrollIntoView({ block: 'center' }); const s = document.querySelector('.sf-sel'); if (s) s.style.visibility = 'hidden'; }); await ui.waitForTimeout(80);
  const png = await (await ui.$('.rendered-host .sf-slide')).screenshot({ type: 'png' });
  await ui.evaluate(() => { const s = document.querySelector('.sf-sel'); if (s) s.style.visibility = ''; });
  const px = await ui.evaluate(async ([u, p]) => { const img = new Image(); img.src = 'data:image/png;base64,' + u; await img.decode(); const c = document.createElement('canvas'); c.width = img.width; c.height = img.height; const g = c.getContext('2d'); g.drawImage(img, 0, 0); const k = img.width / 960; return p.map(([x, y]) => [...g.getImageData(Math.round(x * k), Math.round(y * k), 1, 1).data].slice(0, 3)); }, [png.toString('base64'), pts]);
  return px.map((c) => colourName(c, names));
};
const panelLow = async () => (await rows()).slice().reverse().filter((r) => r.kind !== 'group' && r.kind !== 'alt').map((r) => r.name);

ok(same(await drawn(), S1) && same(await panelLow(), S1), 'slide 1 on screen: drawn order and panel both follow the file', [await drawn(), await panelLow()]);
// Q1 (400,200): s-bg, pf-a, s-mid, pf-b -> pf-b on top; Q2 (300,160): s-bg, pf-a, s-mid -> s-mid on top
let top = await topAt([[400, 200], [300, 160]], S1); ok(top[0] === 'pf-b' && top[1] === 's-mid', 'before: pf-b is on top at (400,200), s-mid at (300,160)', top);
await pick('pf-a'); let o = await opsOn();
ok(o.front && o.forward && o.backward && o.back, 'select the wrapped picture pf-a by its row: the four buttons are ON (they were off before the fix)', o);
await press('forward'); top = await topAt([[300, 160], [400, 200]], S1);
ok(same(await drawn(), ['s-bg', 's-mid', 'pf-a', 'pf-b', 's-top', 'pf-root']) && same(await panelLow(), await drawn()) && top[0] === 'pf-a' && top[1] === 'pf-b', 'Bring forward: the picture passes s-mid on the slide, in the panel and in the pixels ((300,160) is now pf-a)', [await drawn(), top]);
ok(/together with its group/.test(await statusText()) && /pf-a/.test(await statusText()), 'the status line says the group moved with it', await statusText());
o = await opsOn(); ok(o.backward && o.forward, 'pf-a is selected still, and may go both ways (one step up, one step down)', o);
await press('front'); top = await topAt([[400, 200], [480, 300], [300, 160]], S1);
ok(same(await drawn(), ['s-bg', 's-mid', 'pf-b', 's-top', 'pf-root', 'pf-a']) && same(await panelLow(), await drawn()) && top.join() === 'pf-a,pf-a,pf-a', 'Bring to front: pf-a is above everything at the slide\'s level (pixels at 3 points)', [await drawn(), top]);
o = await opsOn(); ok(!o.front && !o.forward && o.backward && o.back, 'at the top: forward and front are off, backward and back are on', o);
await force('front'); ok(same(await drawn(), ['s-bg', 's-mid', 'pf-b', 's-top', 'pf-root', 'pf-a']) && /already in front of the others/.test(await statusText()), 'a forced click at the top changes nothing and says so', await statusText());
await press('back'); top = await topAt([[400, 200]], S1);
ok(same(await drawn(), ['pf-a', 's-bg', 's-mid', 'pf-b', 's-top', 'pf-root']) && top[0] === 'pf-b', 'Send to back: pf-a is below s-bg; the pixel at (400,200) is pf-b again', [await drawn(), top]);
o = await opsOn(); ok(!o.back && !o.backward && o.forward && o.front, 'at the bottom: backward and back are off', o);
await force('backward'); ok(same(await drawn(), ['pf-a', 's-bg', 's-mid', 'pf-b', 's-top', 'pf-root']) && /already behind the others/.test(await statusText()), 'a forced Send backward at the bottom changes nothing and says so', await statusText());
// a second wrapped picture on the same slide, and the control at the slide's own level
await pick('pf-b'); await press('back'); ok(same(await drawn(), ['pf-b', 'pf-a', 's-bg', 's-mid', 's-top', 'pf-root']), 'pf-b (in W-B) goes to the back, below pf-a', await drawn());
await pick('pf-root'); o = await opsOn(); ok(o.backward && o.back && !o.forward && !o.front, 'the control: pf-root at the slide\'s own level behaves as before (top: forward off, backward on)', o);
await press('backward'); ok(same(await drawn(), ['pf-b', 'pf-a', 's-bg', 's-mid', 'pf-root', 's-top']), 'pf-root Send backward passes s-top', await drawn());

// slide 2: nested wrapper, wrapped <p:pic>, a group with two children
await ui.click('.rendered .film-item >> nth=1'); await idle();
ok(same(await drawn(), S2), 'slide 2 is drawn in the file\'s order', await drawn());
await pick('pf-deep'); o = await opsOn(); ok(o.front && o.forward && o.backward && o.back, 'pf-deep (two wrappers deep): the four buttons are on', o);
await press('front'); top = await topAt([[350, 250]], S2); ok(same(await drawn(), ['s-under', 's-over', 'pf-m1', 's-m2', 'i-sole', 's-last', 'pf-deep']) && top[0] === 'pf-deep', 'Bring to front on pf-deep: it is drawn above s-over; the pixel at (350,250) is its colour', [await drawn(), top]);
await pick('i-sole'); await press('front'); top = await topAt([[600, 200]], S2); ok(same(await drawn(), ['s-under', 's-over', 'pf-m1', 's-m2', 's-last', 'pf-deep', 'i-sole']) && top[0] === 'i-sole', 'Bring to front on the wrapped <p:pic>: above s-last and pf-deep; the pixel at (600,200) is i-sole', [await drawn(), top]);
await pick('pf-m1'); o = await opsOn(); await press('forward'); ok(same(await drawn(), ['s-under', 's-over', 's-m2', 'pf-m1', 's-last', 'pf-deep', 'i-sole']) && !/together with its group/.test(await statusText()), 'pf-m1 (in a group with two children) passes s-m2 inside M, and the message does not talk about a group move', [await drawn(), await statusText()]);
o = await opsOn(); ok(!o.front && !o.forward && o.backward, 'pf-m1 is at the top of M: forward is off (it never leaves M, although s-last is above M)', o);
await force('front'); ok(same(await drawn(), ['s-under', 's-over', 's-m2', 'pf-m1', 's-last', 'pf-deep', 'i-sole']) && /already in front of the others in its group/.test(await statusText()), 'a forced front at the top of M changes nothing and says so', await statusText());

// slide 3: a wrapper inside a group with other children
await ui.click('.rendered .film-item >> nth=2'); await idle();
await pick('pf-in'); await press('front'); top = await topAt([[400, 250], [500, 330]], S3);
ok(same(await drawn(), ['s-base', 's-x', 's-y', 'pf-in', 's-after']) && top[0] === 'pf-in' && top[1] === 's-after', 'pf-in front: above s-y inside G-mix; s-after (outside G-mix) is still above it at (500,330)', [await drawn(), top]);
await press('back'); ok(same(await drawn(), ['s-base', 'pf-in', 's-x', 's-y', 's-after']), 'pf-in back: the bottom of G-mix, still above s-base', await drawn());

// slide 4: alternate content
await ui.click('.rendered .film-item >> nth=3'); await idle();
const altRow = (await rows()).find((r) => r.kind === 'alt'); ok(!!altRow, 'slide 4 lists the alternate content as one row', await rows());
const dAlt = await drawn();
await ui.evaluate(() => document.querySelector('.rendered-host .sf-slide').scrollIntoView({ block: 'center' }));
const sr = await ui.evaluate(() => { const r = document.querySelector('.rendered-host .sf-slide').getBoundingClientRect(); return { x: r.left, y: r.top, k: r.width / 960 }; });
await ui.mouse.click(sr.x + 220 * sr.k, sr.y + 170 * sr.k); await ui.waitForTimeout(300); // (a point of pf-alt only: s-1 is below it, s-2 starts at x=300)
o = await opsOn(); ok(!o.front && !o.forward && !o.backward && !o.back, 'a picture inside alternate content, selected on the slide: the four buttons stay off', o);
await force('front'); ok(same(await drawn(), dAlt) && /alternate content/i.test(await statusText()), 'a forced click: nothing changes and the message names alternate content', await statusText());

section('6. Page health');
ok(errors.length === 0, 'no page errors, no console errors', errors.slice(0, 5));
await browser.close();
server.close();
console.log(`\n${pass} passed, ${fail} failed`);
process.exit(fail ? 1 : 0);
