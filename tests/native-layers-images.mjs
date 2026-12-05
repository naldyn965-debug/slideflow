// Native N3, pictures: ORIGINAL PPTX pictures in the Layers system. Run: node tests/native-layers-images.mjs
// What it pins: an original picture can go above and below original text, shapes and other pictures (also in a group, in alternate content, with ids that are not unique, as a placeholder),
// by drag-and-drop and by all four buttons, together with elements made in the preview; the PANEL, the DRAWN DOM and the PAINTED PIXELS always say the same thing; nothing but the edit-state changes.
// "Rendered" means PIXELS: every shape and picture of tests/fixtures/n3-images.pptx (made by tests/make_fixture_n3img.py) is an opaque, unrotated rectangle of ONE flat colour, so the colour of a pixel
// of a real screenshot names the element on top there. Expected colours below are typed by hand from the fixture's geometry (see the table in the generator), not computed from the code under test.
// Same setup as the other N3 tests: headless Chromium (playwright) against the app served with the real vercel.json headers (CSP enforced).
// Optional: SF_DECK=/path/to/deck.pptx also runs the picture sweep (every original picture, the four moves, drawn order == record order) on that deck.
import { chromium } from 'playwright';
import http from 'node:http';
import { readFileSync, existsSync, statSync } from 'node:fs';
import path from 'node:path';
import crypto from 'node:crypto';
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
const FIX = path.join(ROOT, 'tests/fixtures/n3-images.pptx');
const b64 = (f) => readFileSync(f).toString('base64');
const sha = (f) => crypto.createHash('sha256').update(readFileSync(f)).digest('hex');

// the flat colour of every element of the fixture (r, g, b)
const COL = {
  'i-bg': [200, 30, 30], 's-a': [0x2E, 0x75, 0xB6], 'i-b': [30, 160, 60], 't-1': [0xFF, 0xC0, 0x00], 'i-c': [120, 60, 200], 's-d': [0xED, 0x7D, 0x31], 'i-e': [0, 200, 220],
  'i-root0': [180, 180, 40], 'i-a1': [30, 30, 200], 's-a2': [0xC0, 0, 0], 'i-n1': [255, 0, 160], 's-n2': [0, 0xB0, 0x50], 'i-n3': [90, 90, 90], 'i-a3': [0, 120, 120], 's-top': [0x1F, 0x38, 0x64], 'i-root1': [255, 140, 0],
  'i-dup1': [200, 30, 30], 's-dup': [0x2E, 0x75, 0xB6], 'i-dup2': [30, 160, 60], 'i-noid': [120, 60, 200], 's-last': [0xED, 0x7D, 0x31],
  's-under': [0x44, 0x72, 0xC4], 'Picture Placeholder 2': [10, 120, 10], 'i-over': [255, 0, 160],
  's-1': [0x2E, 0x75, 0xB6], 'i-alt': [30, 160, 60], 's-2': [0xED, 0x7D, 0x31], 'i-after': [120, 60, 200], 'i-left': [200, 30, 30], 'i-right': [30, 160, 60], 's-mid': [0x2E, 0x75, 0xB6],
};
const P1 = ['i-bg', 's-a', 'i-b', 't-1', 'i-c', 's-d', 'i-e']; // slide 1, low -> high (the file's order)
const near = (a, b) => !!a && !!b && Math.abs(a[0] - b[0]) + Math.abs(a[1] - b[1]) + Math.abs(a[2] - b[2]) < 12;

const browser = await chromium.launch();
const errors = [];
const page = await browser.newPage({ viewport: { width: 1280, height: 1000 } });
page.on('pageerror', (e) => errors.push('pageerror: ' + e.message));
page.on('console', (m) => { if (m.type() === 'error' && !/Failed to load resource/.test(m.text())) errors.push('console: ' + m.text()); });
await page.goto(BASE + '/index.html');
await page.waitForSelector('.shell');

// ---------------------------------------------------------------- the page-side kit: real parser / scene / edit-state / renderer, and a PNG reader
await page.evaluate(async (data) => {
  const parser = await import('/js/pptx/parser.js'); const sceneM = await import('/js/model/scene.js'); const { resolveScene } = await import('/js/model/resolve.js');
  const { createEditState } = await import('/js/model/edit-state.js'); const { renderSlide } = await import('/js/render/render.js');
  const bytes = (b) => Uint8Array.from(atob(b), (c) => c.charCodeAt(0));
  const decor = (e) => e.rendered && e.world && !e.hidden && e.kind !== 'group' && e.kind !== 'alt'; // an element that paints
  const K = window.K = { parser, sceneM, resolveScene, createEditState, renderSlide, decor, decks: {} };
  K.load = async (key, b) => { K.decks[key] = await parser.parsePptx(bytes(b)); return K.decks[key].slides.length; };
  K.init = async (key, si) => {
    const S = K.S = { key, si, es: createEditState() };
    S.sc = await sceneM.buildScene(K.decks[key], si); await resolveScene(S.sc);
    S.slide = S.sc.all.filter((e) => e.origin === 'slide');
    S.id = (name) => { const e = S.slide.find((x) => x.name === name); if (!e) throw new Error('no element ' + name); return e.id; };
    S.xml0 = new XMLSerializer().serializeToString(S.sc.doc || document.implementation.createDocument('', '', null));
    return S.slide.map((e) => e.name).join(',');
  };
  K.reorder = (name, verb) => { const r = K.S.es.reorderElement(K.S.sc, K.S.id(name), verb); return { ok: r.ok, changed: !!r.changed, reason: r.reason || null, passed: (r.passed || []).map((id) => K.S.sc.byId.get(id)?.name) }; };
  K.drop = (name, target, side) => { const r = K.S.es.placeElement(K.S.sc, K.S.id(name), K.S.id(target), side); return { ok: r.ok, changed: !!r.changed, reason: r.reason || null }; };
  K.drawn = async (width = 960) => {
    const S = K.S; document.querySelectorAll('.k-host').forEach((n) => n.remove());
    const host = document.createElement('div'); host.className = 'k-host'; host.style.cssText = `position:absolute;left:0;top:0;width:${width}px`; document.body.append(host);
    K.h = await renderSlide(S.sc, host, { z: S.es.layerZ(S.sc) }); K.h.setWidth(width);
    const sl = host.querySelector('.sf-slide'); const r = sl.getBoundingClientRect();
    return { k: r.width / 960, dom: [...sl.querySelectorAll(':scope > .sf-el')].map((n) => n.dataset.id).filter((id) => S.sc.byId.get(id)?.origin === 'slide').map((id) => S.sc.byId.get(id).name) };
  };
  K.paintOrder = () => { // the reference painter: the record's own order, level by level (the tree of the scene, the lists of the record kept by the test)
    const S = K.S; const o = []; const walk = (lvl) => { for (const id of lvl) { const e = S.sc.byId.get(id); if (e.kind === 'alt') o.push(...e.childIds.filter((c) => decor(S.sc.byId.get(c)))); else { if (decor(e)) o.push(id); if (e.childIds?.length) walk(S.ref.get(id)); } } };
    walk(S.ref.get('')); return o.map((id) => S.sc.byId.get(id).name);
  };
  K.rects = () => Object.fromEntries(K.S.slide.filter((e) => e.world).map((e) => { const w = e.world; const L = (w.cx - w.w / 2) / 12700; const T = (w.cy - w.h / 2) / 12700; return [e.name, { L, T, R: L + w.w / 12700, B: T + w.h / 12700 }]; }));
  K.layerNames = () => K.S.es.layerZ(K.S.sc); // (a Map id -> z)
  K.order = () => { const z = K.S.es.layerZ(K.S.sc); return K.S.slide.filter((e) => !e.deleted && decor(e)).sort((a, b) => (z.get(a.id) ?? a.z) - (z.get(b.id) ?? b.z)).map((e) => e.name); }; // (no record: the file's own z)
  K.sample = async (png, pts) => { const img = new Image(); img.src = 'data:image/png;base64,' + png; await img.decode(); const c = document.createElement('canvas'); c.width = img.width; c.height = img.height; const g = c.getContext('2d'); g.drawImage(img, 0, 0); return pts.map(([x, y]) => [...g.getImageData(x, y, 1, 1).data].slice(0, 3)); };
  K.xmlSame = () => new XMLSerializer().serializeToString(K.S.sc.doc || document.implementation.createDocument('', '', null)) === K.S.xml0;
  K.stacks = () => K.S.es.listStacks();
}, null);
const nSlides = await page.evaluate((b) => window.K.load('fx', b), b64(FIX));
ok(nSlides === 6, 'the fixture has 6 slides', nSlides);

// the colour on top of the slide as drawn from the edit-state, at slide points (px at scale 1 = pt)
const topColours = async (pts) => {
  const d = await page.evaluate(() => window.K.drawn(960)); const el = await page.$('.k-host .sf-slide'); const png = await el.screenshot({ type: 'png' });
  const px = await page.evaluate(([p, q]) => window.K.sample(p, q), [png.toString('base64'), pts.map(([x, y]) => [Math.round(x * d.k), Math.round(y * d.k)])]);
  return { px, dom: d.dom };
};
const colourName = (rgb, cand) => Object.entries(COL).find(([n, c]) => (!cand || cand.includes(n)) && near(c, rgb))?.[0] || `rgb(${rgb})`; // (colours repeat from slide to slide: look only among the slide's own elements)
// run ops on a fresh slide of the fixture, then say who is on top at each probe (names; two elements of one colour: see the slide notes)
const scenario = async (si, ops, pts) => {
  const cand = (await page.evaluate((s) => window.K.init('fx', s), si)).split(','); const res = [];
  for (const o of ops) res.push(await page.evaluate((a) => (a[1] === 'drop' ? window.K.drop(a[0], a[2], a[3]) : window.K.reorder(a[0], a[1])), o));
  const { px, dom } = await topColours(pts);
  return { res, top: px.map((c) => colourName(c, cand)), dom, order: await page.evaluate(() => window.K.order()) };
};
const Q = { Q1: [400, 210], Q2: [400, 300], Q3: [500, 300], Q4: [440, 250], Q7: [320, 250], Q8: [390, 350], Q9: [500, 420], Q10: [620, 225] };
const probe = (...k) => k.map((n) => Q[n]);

// ---------------------------------------------------------------- 1. the drawn stack follows the record: pictures above / below text, shapes and pictures (model API, painted pixels)
section('1. Slide 1 (flat): a picture above / below text, shapes and other pictures; the painted pixels');
{
  // file order (low -> high): i-bg, s-a, i-b, t-1, i-c, s-d, i-e
  const base = await scenario(0, [], probe('Q1', 'Q2', 'Q3', 'Q4', 'Q7', 'Q8', 'Q9'));
  ok(base.top.join() === 't-1,i-c,i-e,s-d,i-b,i-c,i-e', 'start: who is on top at the seven probes (hand-typed from the fixture)', base.top);
  ok(base.order.join() === 'i-bg,s-a,i-b,t-1,i-c,s-d,i-e' && base.dom.join() === base.order.join(), 'start: record order == drawn order == the file\'s order', base);

  let s = await scenario(0, [['i-b', 'forward']], probe('Q1'));
  ok(s.res[0].ok && s.res[0].changed && s.res[0].passed.join() === 't-1' && s.top[0] === 'i-b', 'original picture ABOVE text: i-b forward passes t-1; at (400,210) the picture now covers the text box (was t-1)', s);
  s = await scenario(0, [['i-c', 'backward']], probe('Q2'));
  ok(s.res[0].ok && s.res[0].passed.join() === 't-1' && s.top[0] === 't-1', 'original picture BELOW text: i-c backward passes t-1; at (400,300) the text box now covers the picture (was i-c)', s);
  s = await scenario(0, [['i-c', 'forward']], probe('Q4'));
  ok(s.res[0].ok && s.res[0].passed.join() === 's-d' && s.top[0] === 'i-c', 'picture ABOVE a shape: i-c forward passes s-d; at (440,250) the picture covers the shape (was s-d)', s);
  s = await scenario(0, [['i-e', 'backward']], probe('Q3'));
  ok(s.res[0].ok && s.res[0].passed.join() === 's-d' && s.top[0] === 's-d', 'picture BELOW a shape: i-e backward passes s-d; at (500,300) the shape covers the picture (was i-e)', s);
  s = await scenario(0, [['i-b', 'backward']], probe('Q7'));
  ok(s.res[0].ok && s.res[0].passed.join() === 's-a' && s.top[0] === 's-a', 'picture below a shape (the other way): i-b backward passes s-a; at (320,250) the shape covers the picture (was i-b)', s);
  s = await scenario(0, [['i-c', 'back']], probe('Q8'));
  ok(s.res[0].ok && s.top[0] === 'i-b' && s.order[0] === 'i-c', 'picture relative to ANOTHER picture: i-c to back; at (390,350) i-b (a picture) is now on top (was i-c)', s);
  s = await scenario(0, [['i-c', 'back'], ['i-b', 'back']], probe('Q8'));
  ok(s.top[0] === 's-a' && s.order.slice(0, 2).join() === 'i-b,i-c', 'both pictures to the back: the shape s-a is on top at (390,350)', s);
  s = await scenario(0, [['i-bg', 'front']], probe('Q3', 'Q1'));
  ok(s.top.join() === 'i-bg,i-bg' && s.order.at(-1) === 'i-bg', 'the background picture to front: it covers everything at (500,300) and (400,210)', s);
  s = await scenario(0, [['i-e', 'back']], probe('Q9', 'Q3'));
  ok(s.top.join() === 'i-bg,s-d' && s.order[0] === 'i-e', 'i-e to back: the background picture shows at (500,420), the shape at (500,300)', s);
  s = await scenario(0, [['i-e', 'back']], [[500, 450]]);
  ok(s.top[0] === 'i-e' && s.order[0] === 'i-e', 'a picture sent to the back is still drawn where nothing else covers it (500,450)', s);

  // every word, one step at a time, with the painted result after each step
  const walk = [['i-c', 'backward', 'i-c'], ['i-c', 'backward', 'i-b'], ['i-c', 'forward', 'i-c'], ['i-c', 'back', 'i-b'], ['i-c', 'front', 'i-c']]; // (at (390,350) only i-bg, s-a, i-b and i-c overlap: the winner is whichever of i-b / i-c is higher)
  await page.evaluate(() => window.K.init('fx', 0)); let allOk = true; const seen = [];
  for (const [n, v, want] of walk) { await page.evaluate((a) => window.K.reorder(a[0], a[1]), [n, v]); const t = (await topColours([Q.Q8])).px.map((c) => colourName(c, P1))[0]; seen.push(`${v}=${t}`); if (t !== want) allOk = false; }
  ok(allOk, 'one picture through backward, backward, forward, back, front against another picture: the painted winner at (390,350) alternates exactly as the record says', seen);

  // the same words refuse where they have to
  await page.evaluate(() => window.K.init('fx', 0));
  let r = await page.evaluate(() => window.K.reorder('i-e', 'front'));
  ok(r.ok && !r.changed, 'a picture that is already on top: "front" is accepted and changes nothing', r);
  r = await page.evaluate(() => window.K.reorder('i-bg', 'back'));
  ok(r.ok && !r.changed, 'a picture that is already at the bottom: "back" changes nothing', r);
}

// ---------------------------------------------------------------- 2. the real UI: Layers panel row, the four buttons and the drag with the real mouse; panel == DOM == pixels
section('2. The real UI on slide 1: the four buttons and drag-and-drop with the original pictures');
const ui = await browser.newPage({ viewport: { width: 1280, height: 1000 } });
ui.on('pageerror', (e) => errors.push('ui pageerror: ' + e.message));
ui.on('console', (m) => { if (m.type() === 'error' && !/Failed to load resource/.test(m.text())) errors.push('ui console: ' + m.text()); });
await ui.goto(BASE + '/index.html'); await ui.waitForSelector('.shell');
await ui.click('text=Templates >> nth=0'); await ui.waitForSelector('.dropzone');
const [fc] = await Promise.all([ui.waitForEvent('filechooser'), ui.click('.dropzone')]); await fc.setFiles(FIX);
await ui.waitForSelector('.modal #tpl-name'); await ui.fill('#tpl-name', 'n3img'); await ui.click('.modal >> text=Save to library');
await ui.waitForFunction(() => [...document.querySelectorAll('.tpl h3')].some((x) => x.textContent === 'n3img'));
await ui.click('.tpl:has-text("n3img") >> text=Preview'); await ui.waitForSelector('.film-item');
await ui.click('role=tab[name="Rendered"]'); await ui.waitForSelector('.rendered-host .sf-slide .sf-el');
const idle = async () => { await ui.waitForTimeout(450); await ui.waitForFunction(() => !document.querySelector('.sf-frame .status') && document.querySelector('.rendered-host .sf-slide') && !document.querySelector('.sf-add-tb').disabled); };
await idle();
const rows = () => ui.evaluate(() => [...document.querySelectorAll('.sf-layer')].map((r) => ({ id: r.dataset.id, name: r.querySelector('.sf-layer-name').textContent, depth: Number(r.dataset.depth), movable: r.dataset.movable === 'true', kind: r.dataset.kind, sel: r.dataset.selected === 'true' })));
const opsOn = () => ui.evaluate(() => Object.fromEntries([...document.querySelectorAll('.sf-layer-op')].map((b) => [b.dataset.op, !b.disabled])));
const statusText = () => ui.evaluate(() => document.querySelector('.sf-sel-status')?.textContent || '');
const prep = () => ui.evaluate(() => { const l = document.querySelector('.sf-layer-list'); l.style.maxHeight = 'none'; l.scrollIntoView({ block: 'center' }); });
const rowRect = (id) => ui.evaluate((s) => { const r = document.querySelector(`.sf-layer[data-id="${s}"]`).getBoundingClientRect(); return { x: r.left, y: r.top, h: r.height }; }, id);
const gripC = (id) => ui.evaluate((s) => { const g = document.querySelector(`.sf-layer[data-id="${s}"] .sf-layer-grip`).getBoundingClientRect(); return { x: g.left + g.width / 2, y: g.top + g.height / 2 }; }, id);
const idOf = async (name) => (await rows()).find((r) => r.name === name)?.id;
const pick = async (name) => { await prep(); await ui.click(`.sf-layer[data-id="${await idOf(name)}"] .sf-layer-pick`); await ui.waitForTimeout(250); };
const press = async (op) => { await prep(); await ui.click(`.sf-layer-op[data-op="${op}"]`); await idle(); };
const dragRow = async (name, target, upper) => {
  await prep(); const t = await idOf(target); const rr = await rowRect(t); const g = await gripC(await idOf(name)); const y = upper ? rr.y + rr.h * 0.25 : rr.y + rr.h * 0.75;
  await ui.mouse.move(g.x, g.y); await ui.mouse.down(); await ui.mouse.move(g.x, g.y + (y > g.y ? 6 : -6), { steps: 2 }); await ui.mouse.move(g.x + 3, y, { steps: 8 }); await ui.mouse.up(); await idle();
};
// the slide on screen: drawn element names (low -> high), and the colour on top at slide points
const canvas = async (pts) => {
  await ui.evaluate(() => { document.querySelector('.rendered-host .sf-slide').scrollIntoView({ block: 'center' }); const s = document.querySelector('.sf-sel'); if (s) s.style.visibility = 'hidden'; }); await ui.waitForTimeout(80);
  const info = await ui.evaluate(() => { const sl = document.querySelector('.rendered-host .sf-slide'); const r = sl.getBoundingClientRect(); const k = r.width / 960; return { k, els: [...sl.querySelectorAll(':scope > .sf-el')].map((n) => { const b = n.getBoundingClientRect(); return { id: n.dataset.id, kind: n.dataset.kind, L: (b.left - r.left) / k, T: (b.top - r.top) / k, R: (b.right - r.left) / k, B: (b.bottom - r.top) / k }; }) }; });
  const png = await (await ui.$('.rendered-host .sf-slide')).screenshot({ type: 'png' });
  await ui.evaluate(() => { const s = document.querySelector('.sf-sel'); if (s) s.style.visibility = ''; });
  const px = pts.length ? await ui.evaluate(async ([u, p]) => { const img = new Image(); img.src = 'data:image/png;base64,' + u; await img.decode(); const c = document.createElement('canvas'); c.width = img.width; c.height = img.height; const g = c.getContext('2d'); g.drawImage(img, 0, 0); return p.map(([x, y]) => [...g.getImageData(x, y, 1, 1).data].slice(0, 3)); }, [png.toString('base64'), pts.map(([x, y]) => [Math.round(x * info.k), Math.round(y * info.k)])]) : [];
  return { ...info, top: px.map((c) => colourName(c, P1)) };
};
// panel (top first) -> the drawn leaves low -> high that the panel says; a wrapper of alternate content stands for its drawn picture
const panelLow = (rs, drawnIds) => rs.slice().reverse().filter((r) => r.kind !== 'group' && r.kind !== 'alt' && drawnIds.includes(r.id)).map((r) => r.name);
const synced = async (why) => {
  const rs = await rows(); const cv = await canvas([]); const known = new Set(rs.map((r) => r.id)); const nm = new Map(rs.map((r) => [r.id, r.name]));
  const ids = cv.els.filter((e) => known.has(e.id) && e.kind !== 'group').map((e) => e.id); const dom = ids.map((i) => nm.get(i)).filter((n) => rs.find((r) => r.name === n && r.kind !== 'alt'));
  const want = panelLow(rs, ids);
  ok(dom.join() === want.join(), `${why}: the drawn order equals the panel's order (bottom to top)`, { dom, want });
};

const names = async () => (await rows()).map((r) => r.name).reverse();
ok((await names()).join() === P1.join(), 'the panel lists the slide topmost first (i-e ... i-bg) and has a row for each picture', await names());
await pick('i-c'); let o = await opsOn(); let st = await statusText();
ok(o.front && o.forward && o.backward && o.back, 'select the original picture i-c by its row: the four buttons are on', o);
await press('backward'); ok((await names()).join() === 'i-bg,s-a,i-b,i-c,t-1,s-d,i-e', 'Send backward on i-c: the panel moves it below t-1', await names());
let cv = await canvas(probe('Q2')); ok(cv.top[0] === 't-1', '... and on the canvas the text box now covers the picture at (400,300)', cv.top);
await synced('after Send backward');
await press('forward'); await press('forward'); cv = await canvas(probe('Q4')); ok((await names()).join() === 'i-bg,s-a,i-b,t-1,s-d,i-c,i-e' && cv.top[0] === 'i-c', 'Bring forward twice: i-c passes t-1 and s-d: panel and canvas (at (440,250) the picture is on top of the shape)', { n: await names(), top: cv.top });
await press('front'); cv = await canvas(probe('Q3')); ok((await names()).at(-1) === 'i-c' && cv.top[0] === 'i-c', 'Bring to front: i-c is the last drawn: at (500,300) it covers every other element (i-e too)', { n: await names(), top: cv.top });
await synced('after Bring to front');
await press('back'); cv = await canvas(probe('Q8')); ok((await names())[0] === 'i-c' && cv.top[0] === 'i-b', 'Send to back: i-c is the first drawn; at (390,350) the other picture i-b is on top', { n: await names(), top: cv.top });
st = await statusText(); ok(/i-c|back/i.test(st) && /preview only|not saved/i.test(st), 'the status line names the move and says it is not saved', st);
await synced('after Send to back');

// drag and drop
await ui.evaluate(() => document.querySelector('.sf-layer-list').scrollTo?.(0, 0));
await dragRow('i-c', 's-d', true); // the row moves above s-d (= in front of the shape) in the panel
cv = await canvas(probe('Q4')); ok((await names()).join() === 'i-bg,s-a,i-b,t-1,s-d,i-c,i-e' && cv.top[0] === 'i-c', 'drag the i-c row above the s-d row: panel order changes AND the canvas follows (picture on top of the shape at (440,250))', { n: await names(), top: cv.top });
await synced('after the drag above a shape');
await dragRow('i-b', 't-1', true);
cv = await canvas(probe('Q1')); ok((await names()).join() === 'i-bg,s-a,t-1,i-b,s-d,i-c,i-e' && cv.top[0] === 'i-b', 'drag i-b above t-1: the picture covers the text box at (400,210)', { n: await names(), top: cv.top });
await dragRow('i-c', 't-1', false);
cv = await canvas(probe('Q10')); ok((await names()).join() === 'i-bg,s-a,i-c,t-1,i-b,s-d,i-e' && cv.top[0] === 't-1', 'drag i-c onto the lower half of the t-1 row: it goes right BEHIND the text box; at (620,225) the text box covers the picture', { n: await names(), top: cv.top });
await synced('after the drag below text');
await dragRow('i-e', 'i-bg', false);
cv = await canvas(probe('Q9', 'Q3')); ok((await names()).join() === 'i-e,i-bg,s-a,i-c,t-1,i-b,s-d' && cv.top.join() === 'i-bg,s-d', 'drag i-e below the i-bg row (the last row): the background picture covers it at (500,420), a shape at (500,300)', { n: await names(), top: cv.top });
await dragRow('i-bg', 'i-b', true); cv = await canvas(probe('Q8'));
ok((await names()).join() === 'i-e,s-a,i-c,t-1,i-b,i-bg,s-d' && cv.top[0] === 'i-bg', 'drag the picture i-bg above ANOTHER picture (i-b): i-bg is now on top there', { n: await names(), top: cv.top });
await synced('after drag between pictures');
// refused drop: a row that is not a sibling target stays as it was; the panel and canvas still agree
const before = (await names()).join(); await prep(); const g0 = await gripC(await idOf('i-b')); await ui.mouse.move(g0.x, g0.y); await ui.mouse.down(); await ui.mouse.move(g0.x, g0.y + 5, { steps: 2 }); await ui.mouse.move(g0.x - 400, g0.y + 5, { steps: 6 }); await ui.mouse.up(); await idle();
ok((await names()).join() === before, 'a drop outside the list changes nothing', await names()); await synced('after a cancelled drag');

await pick('i-b'); await press('front'); ok((await names()).join() === 'i-e,s-a,i-c,t-1,i-bg,s-d,i-b', 'Bring to front on i-b: the last drawn, the others keep their order', await names()); await synced('after front on i-b');

// ---------------------------------------------------------------- 3. groups: a picture stays inside its group; a group moves as one unit around pictures
section('3. Slide 2 (groups): sibling constraints with pictures; the painted pixels');
{
  // i-root0 (10); grp-A = [ i-a1, s-a2, grp-in = [ i-n1, s-n2, i-n3 ], i-a3 ]; s-top; i-root1
  const P2 = { G1: [260, 200], G2: [420, 250], G3: [460, 250], G4: [350, 300] };
  let s = await scenario(1, [], [P2.G1, P2.G2, P2.G3]);
  ok(s.top.join() === 'i-n1,s-top,i-root1' && s.order.join() === 'i-root0,i-a1,s-a2,i-n1,s-n2,i-n3,i-a3,s-top,i-root1', 'start: the nested picture i-n1 is on top at (260,200); s-top over the group at (420,250); i-root1 at (460,250)', s);
  s = await scenario(1, [['i-a1', 'front']], [P2.G1]);
  ok(s.res[0].ok && s.res[0].changed && s.top[0] === 'i-a1' && s.order.join() === 'i-root0,s-a2,i-n1,s-n2,i-n3,i-a3,i-a1,s-top,i-root1', 'a picture in a group goes in front of the group\'s other children, the nested group\'s pictures included', s);
  s = await scenario(1, [['i-a3', 'front']], [P2.G2]);
  ok(s.res[0].ok && s.top[0] === 's-top', 'a picture in a group in front of its siblings stays BEHIND s-top (the group boundary holds): at (420,250) s-top is still on top', s);
  s = await scenario(1, [['i-a3', 'back']], [[320, 150]]);
  ok(s.res[0].ok && s.order.slice(0, 2).join() === 'i-root0,i-a3' && s.top[0] === 's-a2', 'a picture in a group to its back: the lowest of the group, still above i-root0 (it never leaves the group); at (320,150) the shape s-a2 covers it', s);
  s = await scenario(1, [['i-n3', 'backward'], ['i-n3', 'backward']], [[400, 280]]);
  ok(s.res[0].ok && s.res[1].ok && s.order.join() === 'i-root0,i-a1,s-a2,i-n3,i-n1,s-n2,i-a3,s-top,i-root1', 'a picture two steps backward inside the NESTED group: the order of the nested group changes, nothing else', s);
  s = await scenario(1, [['i-a1', 'drop', 's-top', 'above']], []);
  ok(!s.res[0].ok && !s.res[0].changed && s.order.join() === 'i-root0,i-a1,s-a2,i-n1,s-n2,i-n3,i-a3,s-top,i-root1', 'drag a picture of the group onto a row of ANOTHER level: refused, nothing moves', s);
  s = await scenario(1, [['i-root0', 'forward']], [P2.G1]);
  ok(s.res[0].ok && s.res[0].passed.join() === 'grp-A' && s.top[0] === 'i-root0', 'a root picture in front of a whole group: i-root0 forward passes grp-A as ONE unit; at (260,200) it covers the group\'s pictures', s);
  s = await scenario(1, [['i-root1', 'back']], [P2.G3]);
  ok(s.res[0].ok && s.top[0] === 's-top' && s.order[0] === 'i-root1', 'a root picture to the very back (below the group and i-root0): s-top is on top at (460,250)', s);
  s = await scenario(1, [['grp-A', 'front']], [P2.G2, P2.G3]);
  ok(s.res[0].ok && s.top.join() === 'i-a3,i-a3' && s.order.slice(-6).join() === 'i-a1,s-a2,i-n1,s-n2,i-n3,i-a3', 'the group to front: its children come in front of s-top and i-root1, keeping their own order inside (i-a3 is on top at (420,250) and (460,250))', s);
}

// ---------------------------------------------------------------- 4. pictures that are special in the file: not-unique ids, no id, a placeholder, alternate content
section('4. Slides 3, 4, 5, 6: not-unique ids, a picture with no id, a placeholder picture, a picture in alternate content');
{
  let s = await scenario(2, [], [[250, 300], [350, 350], [420, 300], [500, 400]]);
  ok(s.order.join() === 'i-dup1,s-dup,i-dup2,i-noid,s-last' && s.top.join() === 's-dup,i-dup2,i-noid,s-last', 'slide 3 start: three elements share the id 5 and one picture has no id: all five are in the record and drawn in the file\'s order', s);
  s = await scenario(2, [['i-dup1', 'front']], [[250, 300]]);
  ok(s.res[0].ok && s.res[0].changed && s.order.at(-1) === 'i-dup1' && s.top[0] === 'i-dup1', 'the FIRST of the pictures with id 5 to front: exactly that one moves (not its namesakes), and it is drawn on top', s);
  s = await scenario(2, [['i-dup2', 'back']], [[250, 300]]);
  ok(s.res[0].ok && s.order[0] === 'i-dup2' && s.top[0] === 's-dup', 'the SECOND picture with id 5 to back: only that one moves; the shape with the same id shows at (250,300)', s);
  s = await scenario(2, [['i-noid', 'backward'], ['i-noid', 'backward']], [[420, 300]]);
  ok(s.res.every((r) => r.ok && r.changed) && s.order.join() === 'i-dup1,i-noid,s-dup,i-dup2,s-last' && s.top[0] === 'i-dup2', 'a picture with NO id attribute is ordered like any other (two steps backward); at (420,300) i-dup2 is now on top', s);
  s = await scenario(2, [['s-last', 'back']], [[500, 400]]);
  ok(s.order[0] === 's-last' && s.top[0] === 'i-noid', 'a shape to the back under pictures with shared ids: the picture is on top at (500,400)', s);
  // slide 4: placeholder picture
  await page.evaluate(() => window.K.init('fx', 3)); const rc = await page.evaluate(() => window.K.rects());
  const ph = 'Picture Placeholder 2'; const a = rc[ph]; const b = rc['i-over'];
  const ix = a && b ? [(Math.max(a.L, b.L) + Math.min(a.R, b.R)) / 2, (Math.max(a.T, b.T) + Math.min(a.B, b.B)) / 2] : [0, 0]; // (the placeholder's frame comes from the layout)
  ok(!!a && Math.min(a.R, b.R) - Math.max(a.L, b.L) > 20 && Math.min(a.B, b.B) - Math.max(a.T, b.T) > 20, 'slide 4: the placeholder picture (frame from the layout) overlaps i-over by more than 20 pt each way', { a, b });
  s = await scenario(3, [], [ix]);
  ok(s.order.join() === `s-under,${ph},i-over` && s.top[0] === 'i-over', 'slide 4 start: a shape, the placeholder picture, a picture (file order); i-over is on top at the overlap', s);
  s = await scenario(3, [[ph, 'front']], [ix]);
  ok(s.res[0].ok && s.order.at(-1) === ph && s.top[0] === ph, 'the placeholder picture to front: it is painted above i-over', s);
  s = await scenario(3, [['i-over', 'back']], [ix]);
  ok(s.res[0].ok && s.order[0] === 'i-over' && s.top[0] === ph, 'a picture to the back below a placeholder picture: the placeholder picture is on top', s);
  // slide 5: alternate content
  s = await scenario(4, [], [[250, 200], [350, 300], [450, 350]]);
  ok(s.order.join() === 's-1,i-alt,s-2,i-after' && s.top.join() === 'i-alt,s-2,i-after', 'slide 5 start: s-1, the picture of the alternate content (its Choice), s-2, i-after', s);
  let r = await page.evaluate(() => { const S = window.K.S; const alt = S.slide.find((e) => e.kind === 'alt'); return { has: !!alt, id: alt && alt.id }; });
  ok(r.has, 'slide 5: the alternate content is ONE element of the level (its picture has no layer of its own)', r);
  s = await scenario(4, [['i-after', 'back']], [[450, 350]]);
  ok(s.res[0].ok && s.top[0] === 's-2' && s.order[0] === 'i-after', 'a picture to the back below an alternate-content picture and shapes: s-2 shows at (450,350)', s);
  s = await scenario(4, [['i-after', 'backward'], ['i-after', 'backward']], [[450, 350]]);
  ok(s.res.every((x) => x.ok) && s.top[0] === 's-2', 'two steps backward: it passes s-2 and then the alternate content as one unit', s);
  // slide 6: pictures with no overlap
  s = await scenario(5, [['i-left', 'front']], [[100, 150], [700, 150]]);
  ok(s.res[0].ok && s.res[0].changed && s.order.at(-1) === 'i-left' && s.top.join() === 'i-left,i-right', 'slide 6: with no overlap a step still changes the record (a step passes the next DRAWN element, overlap or not); each picture shows where it is', s);
  s = await scenario(5, [['i-left', 'forward']], []);
  ok(s.res[0].ok && s.res[0].passed.join() === 'i-right' && s.order.join() === 'i-right,i-left,s-mid', 'slide 6: Bring forward passes the next drawn element even though the two do not overlap (documented behaviour: no overlap logic)', s);
}

// ---------------------------------------------------------------- 5. original and added elements together; nothing else changes
section('5. Mixed original and added elements through the real UI');
{
  const added = async (kind) => { await prep(); await ui.click(kind === 'textbox' ? '.sf-add-tb' : `.sf-add-sh[data-shape="${kind}"]`); await idle(); if (kind === 'textbox') { await ui.keyboard.press('Escape'); await ui.waitForTimeout(200); } };
  const bounds = (name) => ui.evaluate((id) => { const sl = document.querySelector('.rendered-host .sf-slide'); const r = sl.getBoundingClientRect(); const k = r.width / 960; const n = sl.querySelector(`.sf-el[data-id="${id}"]`); const b = n.getBoundingClientRect(); const p = n.querySelector('path, rect, ellipse'); return { L: (b.left - r.left) / k, T: (b.top - r.top) / k, R: (b.right - r.left) / k, B: (b.bottom - r.top) / k, fill: p?.getAttribute('fill') || null }; }, name);
  const before = await names(); await added('rect'); const after = await names();
  const newName = after.find((n) => !before.includes(n)); ok(after.length === before.length + 1 && !!newName && after.at(-1) === newName, 'an added rectangle is made, drawn on top of everything (the last)', { before, after });
  const nid = await idOf(newName); const bd = await bounds(nid); const ci = await bounds(await idOf('i-c'));
  const x = (Math.max(bd.L, ci.L) + Math.min(bd.R, ci.R)) / 2; const y = (Math.max(bd.T, ci.T) + Math.min(bd.B, ci.B)) / 2;
  ok(Math.min(bd.R, ci.R) - Math.max(bd.L, ci.L) > 20 && Math.min(bd.B, ci.B) - Math.max(bd.T, ci.T) > 20, 'the added rectangle overlaps the picture i-c by more than 20 pt each way (probe point inside both)', { bd, ci });
  const pixelAt = async (px, py) => { await ui.evaluate(() => { document.querySelector('.rendered-host .sf-slide').scrollIntoView({ block: 'center' }); const s = document.querySelector('.sf-sel'); if (s) s.style.visibility = 'hidden'; }); await ui.waitForTimeout(80); const png = (await (await ui.$('.rendered-host .sf-slide')).screenshot({ type: 'png' })).toString('base64'); const k = await ui.evaluate(() => document.querySelector('.rendered-host .sf-slide').getBoundingClientRect().width / 960); const rgb = await ui.evaluate(async ([u, p]) => { const img = new Image(); img.src = 'data:image/png;base64,' + u; await img.decode(); const c = document.createElement('canvas'); c.width = img.width; c.height = img.height; const g = c.getContext('2d'); g.drawImage(img, 0, 0); return [...g.getImageData(p[0], p[1], 1, 1).data].slice(0, 3); }, [png, [Math.round(px * k), Math.round(py * k)]]); await ui.evaluate(() => { const s = document.querySelector('.sf-sel'); if (s) s.style.visibility = ''; }); return rgb; };
  const hex = (bd.fill || '').replace('#', ''); const addRgb = /^[0-9a-f]{6}$/i.test(hex) ? [0, 2, 4].map((i) => parseInt(hex.slice(i, i + 2), 16)) : null;
  ok(!!addRgb, 'the added rectangle has a plain fill colour that can be compared with a pixel', bd);
  const px1 = await pixelAt(x, y); ok(near(px1, addRgb), 'start: at the overlap the ADDED rectangle is on top (painted)', { px1, addRgb });
  await pick('i-c'); await press('front'); let nm = await names(); const px2 = await pixelAt(x, y);
  ok(nm.at(-1) === 'i-c' && near(px2, COL['i-c']), 'the ORIGINAL picture to front: it passes the added rectangle; at the overlap the picture is on top (painted)', { nm, px2 });
  await synced('original picture in front of an added element');
  await pick(newName); await press('front'); const px3 = await pixelAt(x, y);
  ok((await names()).at(-1) === newName && near(px3, addRgb), 'the added rectangle to front again: it covers the picture (painted)', { px3 });
  await dragRow('i-c', newName, true); nm = await names(); ok(nm.at(-1) === 'i-c' && nm.at(-2) === newName, 'drag the original picture onto the upper half of the added element\'s row: it is in front of it', nm); await synced('after dragging an original picture above an added element'); ok(near(await pixelAt(x, y), COL['i-c']), 'painted: the original picture covers the added element at the overlap', null);
  await dragRow(newName, 'i-c', true); nm = await names(); ok(nm.at(-1) === newName && nm.at(-2) === 'i-c', 'drag the added element onto the upper half of i-c\'s row: it is in front of the picture', nm); await synced('after dragging an added element above an original picture'); ok(near(await pixelAt(x, y), addRgb), 'painted: the added element covers the picture at the overlap', null);
  await pick('i-c'); await press('back'); await synced('picture below an added element and below the file\'s elements'); ok((await names())[0] === 'i-c', 'the original picture to back: below every original element and the added one', await names());
  // an added text box and a duplicate
  await added('textbox'); await synced('with an added text box'); await pick('i-e'); await press('front'); await synced('picture to front over an added text box');
}

// ---------------------------------------------------------------- 6. the source file is never touched: edit-state only
section('6. Edit-state only: the file, its XML and the scene stay as they were');
{
  const res = await page.evaluate(async () => {
    const K = window.K; const P = K.decks.fx; const sha = async (u8) => [...new Uint8Array(await crypto.subtle.digest('SHA-256', u8))].map((b) => b.toString(16).padStart(2, '0')).join('');
    const zipKey = async (zip) => { const out = []; for (const n of Object.keys(zip.files).sort()) { const f = zip.files[n]; out.push(`${n}:${f.dir ? 'dir' : await sha(await f.async('uint8array'))}`); } return out.join('|'); };
    const sigOf = (sc) => JSON.stringify(sc.all.map((e) => [e.id, e.z, e.parentId, e.childIds, !!e.deleted, e.hidden, e.rendered, e.world && e.world.matrix]));
    const ser = (d) => (d ? new XMLSerializer().serializeToString(d) : '');
    await K.init('fx', 0); const S = K.S; const zip0 = await zipKey(P.zip); const sig0 = sigOf(S.sc); const doc0 = ser(S.sc.doc); const rec0 = S.es.listStacks().length;
    K.reorder('i-b', 'forward'); K.reorder('i-c', 'back'); K.drop('i-e', 's-a', 'below'); K.reorder('i-bg', 'front'); await K.drawn(960);
    return { zipSame: (await zipKey(P.zip)) === zip0, sceneSame: sigOf(S.sc) === sig0, docSame: ser(S.sc.doc) === doc0, rec0, rec1: S.es.listStacks().length, order: K.order(), docLen: doc0.length, stack: S.es.listStacks()[0] };
  });
  ok(res.rec0 === 0 && res.rec1 === 1 && res.stack.order.length === 7, 'the moves are kept as ONE record of the slide\'s level in the edit-state', res);
  ok(res.docLen > 1000 && res.docSame, 'the slide\'s XML document is byte-identical after the moves and a redraw');
  ok(res.sceneSame, 'the scene (ids, z, parents, children, frames) is identical: ordering exists only as the edit-state\'s layerZ');
  ok(res.zipSame, 'every part of the package (read back from the zip) has the same SHA-256 as before');
  ok(res.order.at(-1) === 'i-bg' && res.order[0] === 'i-c', 'and the record really did change what is drawn (so the checks above are not vacuous)', res.order);
}

// ---------------------------------------------------------------- 7. a seeded random walk on every slide against an independent reference painter; pixels, not rows
section('7. Random moves and drops on all six slides: the painted pixels follow an independent reference');
const walkResult = await (async () => {
  const bad = []; let draws = 0; let ops = 0; let refused = 0;
  for (let si = 0; si < 6; si++) for (let seed = 1; seed <= 3; seed++) {
    await page.evaluate(([a, b]) => window.K.init('fx', a).then(() => {
      const K = window.K; const S = K.S; S.ref = new Map(); for (const e of S.slide) { const k = e.parentId == null ? '' : e.parentId; if (!S.ref.has(k)) S.ref.set(k, []); S.ref.get(k).push(e.id); }
      for (const e of S.slide) if (e.childIds?.length && !S.ref.has(e.id)) S.ref.set(e.id, e.childIds.slice());
      let s = (b * 7919 + a * 31 + 1) >>> 0; S.R = () => { s = (s * 1664525 + 1013904223) >>> 0; return s / 4294967296; };
      K.step = () => {
        const { sc, es, R, ref, slide } = S; const units = slide.filter((e) => !(e.parentId && sc.byId.get(e.parentId).kind === 'alt') && (e.kind === 'group' || e.kind === 'alt' || K.decor(e)));
        const u = units[Math.floor(R() * units.length)]; const k = u.parentId == null ? '' : u.parentId; const arr = ref.get(k); const at = arr.indexOf(u.id);
        if (R() < 0.5) { const mv = ['front', 'back', 'forward', 'backward'][Math.floor(R() * 4)]; const r = es.reorderElement(sc, u.id, mv); if (!r.ok) return 'refused'; const na = arr.slice(); na.splice(at, 1); const to = mv === 'front' ? na.length : mv === 'back' ? 0 : mv === 'forward' ? Math.min(at + 1, na.length) : Math.max(at - 1, 0); na.splice(to, 0, u.id); ref.set(k, na); return 'ok'; }
        const sibs = arr.filter((x) => x !== u.id); const t = sibs[Math.floor(R() * sibs.length)]; if (!t) return 'none'; const side = R() < 0.5 ? 'above' : 'below'; const r = es.placeElement(sc, u.id, t, side); if (!r.ok) return 'refused';
        const na = arr.filter((x) => x !== u.id); const ti = na.indexOf(t); na.splice(side === 'above' ? ti + 1 : ti, 0, u.id); ref.set(k, na); return 'ok';
      };
    }), [si, seed]);
    for (let step = 0; step <= 10; step++) {
      if (step > 0) { const r = await page.evaluate(() => window.K.step()); ops++; if (r === 'refused') refused++; }
      const d = await page.evaluate(async () => {
        const K = window.K; const dd = await K.drawn(960); const want = K.paintOrder(); const rects = K.rects(); const pts = [];
        for (let x = 17; x < 950; x += 41) for (let y = 11; y < 530; y += 37) {
          const edge = want.some((n) => { const r = rects[n]; return x >= r.L - 4 && x <= r.R + 4 && y >= r.T - 4 && y <= r.B + 4 && !(x > r.L + 4 && x < r.R - 4 && y > r.T + 4 && y < r.B - 4); });
          if (edge) continue; let top = null; for (const n of want) { const r = rects[n]; if (x > r.L && x < r.R && y > r.T && y < r.B) top = n; } pts.push([x, y, top]);
        }
        return { k: dd.k, pts, want, got: dd.dom.filter((n) => want.includes(n)) };
      });
      const png = await (await page.$('.k-host .sf-slide')).screenshot({ type: 'png' });
      const px = await page.evaluate(([p, q]) => window.K.sample(p, q), [png.toString('base64'), d.pts.map(([x, y]) => [Math.round(x * d.k), Math.round(y * d.k)])]);
      let mism = 0; d.pts.forEach(([, , name], i) => { const want = name ? COL[name] : [255, 255, 255]; if (!near(want, px[i])) mism++; });
      draws++; if (JSON.stringify(d.got) !== JSON.stringify(d.want) || mism) bad.push({ si, seed, step, got: d.got, want: d.want, mism });
    }
  }
  return { bad, draws, ops, refused };
})();
ok(walkResult.draws === 198 && walkResult.ops > 150, `${walkResult.draws} draws after ${walkResult.ops} random moves / drops (${walkResult.refused} refused by the rules)`, walkResult);
ok(walkResult.bad.length === 0, 'every drawn slide: the drawn DOM order == the reference painter\'s order AND every sampled pixel is the colour of the element the reference puts on top', walkResult.bad.slice(0, 3));

// ---------------------------------------------------------------- 8. optional: the same picture sweep on a deck of your own
if (process.env.SF_DECK && existsSync(process.env.SF_DECK)) {
  section('8. SF_DECK: every original picture of ' + path.basename(process.env.SF_DECK) + ', the four moves, drawn order == record order');
  const n = await page.evaluate((b) => window.K.load('deck', b), b64(process.env.SF_DECK));
  const out = await page.evaluate(async (n) => {
    const K = window.K; const res = []; const P = K.decks.deck;
    for (let i = 0; i < n; i++) {
      const base = await K.sceneM.buildScene(P, i); await K.resolveScene(base);
      for (const img of base.all.filter((e) => e.origin === 'slide' && e.kind === 'image' && K.decor(e))) for (const mv of ['front', 'back', 'forward', 'backward']) {
        const es = K.createEditState(); const sc = await K.sceneM.buildScene(P, i); await K.resolveScene(sc); const r = es.reorderElement(sc, img.id, mv);
        if (!r.ok) { res.push({ slide: i + 1, id: img.id, mv, refused: r.reason }); continue; }
        const host = document.createElement('div'); document.body.append(host); const h = await K.renderSlide(sc, host, { z: es.layerZ(sc) });
        const dom = [...host.querySelectorAll('.sf-slide > .sf-el')].map((x) => x.dataset.id).filter((id) => sc.byId.get(id)?.origin === 'slide');
        const want = [...es.layerZ(sc).entries()].sort((a, b) => a[1] - b[1]).map(([k]) => k).filter((k) => { const e = sc.byId.get(k); return e && !e.deleted && e.rendered && e.world && e.kind !== 'alt'; });
        res.push({ slide: i + 1, id: img.id, mv, ok: !r.changed || JSON.stringify(dom.filter((x) => want.includes(x))) === JSON.stringify(want.filter((x) => dom.includes(x))) }); h.dispose(); host.remove();
      }
    }
    return res;
  }, n);
  const refused = out.filter((r) => r.refused); const bad = out.filter((r) => r.ok === false);
  ok(bad.length === 0, `${out.length} picture moves on ${n} slides: drawn order == record order`, bad.slice(0, 5));
  console.log('  info ' + (refused.length ? 'refused moves (reason): ' + JSON.stringify([...new Set(refused.map((r) => r.refused))]) : 'no refused moves'));
}

section('9. Page health');
ok(errors.length === 0, 'no page errors, no console errors', errors.slice(0, 5));
await browser.close();
server.close();
console.log(`\n${pass} passed, ${fail} failed`);
process.exit(fail ? 1 : 0);
