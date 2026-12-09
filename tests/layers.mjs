// Phase 3.2.7-E tests: Layers & Ordering of the elements made in the preview (text boxes, shapes, icons). Run: node tests/layers.mjs
// Same setup as tests/duplicate-delete.mjs: headless Chromium (playwright) against the app served with the real vercel.json headers (CSP enforced).
// Fixture: tests/fixtures/p321-selection.pptx (960 x 540 pt slide, three slides: 1 pt = 1 px at scale 1; the dialog draws it at about 0.575).
// Parts: (1) edit-state layerOrder / reorderAdded in Node (every operation, the edges, refusals, a randomised run against a reference model); (2) static guards; (3) the real modules in the page: the order of the records IS the
// order of the scene, of z and of the DOM, and the PPTX / the file's elements are never touched; (4) the real UI on a desktop screen with the real mouse and keyboard: the panel, the four buttons, selection both ways, drag and drop,
// keys, other slides, interplay with move / resize / style / text / duplicate / remove; (5) a phone (touch); (6) page health.
import { chromium } from 'playwright';
import http from 'node:http';
import { readFileSync, writeFileSync, mkdtempSync, existsSync, statSync } from 'node:fs';
import { tmpdir } from 'node:os';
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
const ok = (c, msg, extra) => { if (c) { pass++; console.log('  ok   ' + msg); } else { fail++; console.log('FAIL   ' + msg + (extra !== undefined ? '  -> ' + JSON.stringify(extra).slice(0, 700) : '')); } };
const section = (t) => console.log('\n# ' + t);
const near = (a, b, e) => Math.abs(a - b) <= e;
const SEL = path.join(ROOT, 'tests/fixtures/p321-selection.pptx');
// Native N3 lets an element made in the preview go BEHIND the elements of the file (before, it always stayed above them), so the 3.2.7-E checks of the real UI, which measure the order of the added elements among themselves,
// run on BARE: a temporary copy of the same fixture whose slides have no shapes of their own (same master, layouts and slide size), exactly as tests/align.mjs did for Native N1. Every assertion about the added elements is unchanged.
// The checks that stated the old restriction (a file element is selected: the four buttons are off, a click reorders nothing) are inverted in tests/native-layers.mjs, which uses the real fixture.
const JSZipN = (() => { const mod = { exports: {} }; new Function('module', 'exports', readFileSync(path.join(ROOT, 'vendor/jszip.min.js'), 'utf8'))(mod, mod.exports); return mod.exports; })();
const BARE = await (async () => {
  const z = await JSZipN.loadAsync(readFileSync(SEL)); let stripped = 0;
  for (const n of Object.keys(z.files)) {
    if (!/^ppt\/slides\/slide\d+\.xml$/.test(n)) continue;
    const x = await z.file(n).async('string');
    const y = x.replace(/(<p:spTree>[\s\S]*?<\/p:nvGrpSpPr>\s*(?:<p:grpSpPr\s*\/>|<p:grpSpPr[\s>][\s\S]*?<\/p:grpSpPr>))[\s\S]*?(<\/p:spTree>)/, '$1$2');
    if (y !== x) stripped++; z.file(n, y);
  }
  if (stripped !== 3) throw new Error('test setup: the bare copy of the fixture should have three stripped slides, got ' + stripped);
  const f = path.join(mkdtempSync(path.join(tmpdir(), 'sf-bare-')), 'p321-bare.pptx'); writeFileSync(f, await z.generateAsync({ type: 'nodebuffer', compression: 'STORE' })); return f;
})();
const b64 = (f) => readFileSync(f).toString('base64');
const read = (f) => readFileSync(path.join(ROOT, f), 'utf8');
const imp = (f) => import(pathToFileURL(path.join(ROOT, f)).href);
const same = (a, b) => JSON.stringify(a) === JSON.stringify(b);

const { createEditState } = await imp('js/model/edit-state.js');
const { ICONS } = await imp('js/data/icon-library.js');
const W = 12192000; const H = 6858000;

// ======================================================================================================
section('edit-state.layerOrder / reorderAdded (no browser)');
{
  const mk = (part) => ({ byId: new Map([[`${part}#1`, {}], [`${part}#4`, {}]]), part, width: W, height: H });
  const A = mk('a'); const B = mk('b');
  const es = createEditState(); const ic = ICONS.find((i) => i.id === 'house');
  const tb = es.addElement(A, 'textbox'); es.setAddedText(tb.id, ['Hello', 'مرحبا']);
  const r1 = es.addElement(A, 'rect'); const r2 = es.addElement(A, 'ellipse'); const r3 = es.addElement(A, 'line');
  const i1 = es.addIcon(A, { id: ic.id, label: ic.label, vb: ic.vb, d: ic.d });
  const b1 = es.addElement(B, 'rect'); const b2 = es.addElement(B, 'arrow');
  const a = [tb.id, r1.id, r2.id, r3.id, i1.id];
  ok(same(es.layerOrder('a'), a) && same(es.layerOrder('b'), [b1.id, b2.id]) && same(es.layerOrder('nothing'), []), 'layerOrder lists the elements of a slide from the lowest to the topmost (the order they were made in), one slide at a time');
  ok(es.layerOrder('a') !== es.layerOrder('a'), 'layerOrder hands out a new array every time (changing it changes nothing)');
  es.layerOrder('a').reverse(); ok(same(es.layerOrder('a'), a), 'reversing the array that was handed out does not reorder anything');

  const snap = () => JSON.stringify(es.listAdded().map((r) => r).sort((x, y) => (x.id < y.id ? -1 : 1)));
  const content0 = snap(); const v0 = es.version;
  let r = es.reorderAdded(tb.id, 'front');
  ok(r.ok && r.changed && r.from === 0 && r.to === 4 && r.count === 5 && same(r.order, [r1.id, r2.id, r3.id, i1.id, tb.id]) && same(es.layerOrder('a'), r.order), 'front: the lowest goes to the top (result says from, to, count and the new order)', r);
  ok(es.version === v0 + 1, 'a change moves the content version by one');
  ok(snap() === content0, 'only the ORDER changed: every record is exactly what it was (id, frame, text, name, icon path)');
  ok(same(es.layerOrder('b'), [b1.id, b2.id]), 'the other slide\'s order is untouched');
  r = es.reorderAdded(tb.id, 'front'); ok(r.ok && !r.changed && r.from === 4 && r.to === 4 && es.version === v0 + 1, 'front on the topmost: ok, changed false, the version does not move');
  r = es.reorderAdded(tb.id, 'forward'); ok(r.ok && !r.changed && es.version === v0 + 1, 'forward on the topmost: changed false (a step past the end)');
  r = es.reorderAdded(tb.id, 'back'); ok(r.ok && r.changed && same(es.layerOrder('a'), [tb.id, r1.id, r2.id, r3.id, i1.id]), 'back: the topmost goes to the bottom');
  r = es.reorderAdded(tb.id, 'backward'); ok(r.ok && !r.changed && r.to === 0, 'backward on the lowest: changed false');
  r = es.reorderAdded(tb.id, 'forward'); ok(r.ok && r.changed && same(es.layerOrder('a'), [r1.id, tb.id, r2.id, r3.id, i1.id]), 'forward: one step up (swaps with the one above)');
  r = es.reorderAdded(r3.id, 'backward'); ok(r.ok && r.changed && same(es.layerOrder('a'), [r1.id, tb.id, r3.id, r2.id, i1.id]), 'backward: one step down (swaps with the one below)');
  for (const [to, want] of [[0, [i1.id, r1.id, tb.id, r3.id, r2.id]], [4, [r1.id, tb.id, r3.id, r2.id, i1.id]], [2, [r1.id, tb.id, i1.id, r3.id, r2.id]], [1, [r1.id, i1.id, tb.id, r3.id, r2.id]], [3, [r1.id, tb.id, r3.id, i1.id, r2.id]]]) {
    const before = es.layerOrder('a'); const x = es.reorderAdded(i1.id, to);
    ok(x.ok && x.to === to && same(es.layerOrder('a'), want) && es.layerOrder('a').indexOf(i1.id) === to && same(es.layerOrder('a'), x.order) && same(es.layerOrder('a').filter((k) => k !== i1.id), before.filter((k) => k !== i1.id)), `index ${to}: the icon ends AT index ${to} and the others keep their relative order`, [x, want]);
  }
  r = es.reorderAdded(i1.id, 3); ok(r.ok && !r.changed, 'an index it already has: changed false');
  const S1 = es.listAdded().map((x) => x.id);
  ok(S1.filter((k) => k.startsWith('b#')).join() === [b1.id, b2.id].join() && S1.every((k) => es.isAdded(k)), 'the other slide\'s records are still all there and in their order inside the full list');

  // refusals change nothing
  const full = JSON.stringify(es.listAdded()); const v1 = es.version;
  const bad = [es.reorderAdded('a#1', 'front'), es.reorderAdded('a#999', 'front'), es.reorderAdded(undefined, 'front'), es.reorderAdded(null, 'back'), es.reorderAdded(tb.id, 'up'), es.reorderAdded(tb.id, undefined), es.reorderAdded(tb.id, null), es.reorderAdded(tb.id, -1), es.reorderAdded(tb.id, 5), es.reorderAdded(tb.id, 1.5), es.reorderAdded(tb.id, NaN), es.reorderAdded(tb.id, '2'), es.reorderAdded(tb.id, {}), es.reorderAdded(tb.id, Infinity)];
  ok(bad.map((x) => x.ok === false && x.reason).join() === 'not-added,not-added,not-added,not-added,bad-position,bad-position,bad-position,bad-position,bad-position,bad-position,bad-position,bad-position,bad-position,bad-position' && JSON.stringify(es.listAdded()) === full && es.version === v1, 'refused with a reason and NOTHING changed: an element of the file (a#1), an unknown id, no id, an unknown word, undefined / null, an index below 0, past the end, not whole, NaN, a string, an object, Infinity', bad.map((x) => x.reason));

  // the records of an element survive a reorder: style, move, resize, text
  const es2 = createEditState(); const q1 = es2.addElement(A, 'rect'); const q2 = es2.addElement(A, 'ellipse'); const q3 = es2.addElement(A, 'textbox');
  es2.setAddedText(q3.id, ['kept']);
  const scene = { ...A, byId: new Map([...A.byId, [q1.id, { id: q1.id, origin: 'slide', kind: 'shape', tag: 'sp', part: 'a', name: 'x', xfrm: { x: 0, y: 0, w: 100, h: 100 }, world: { w: 100, h: 100, matrix: [1, 0, 0, 1, 0, 0] }, text: null, style: { fill: { type: 'solid', hex: 'FF0000', alpha: 1 }, line: { type: 'none' } } }]]) };
  const st = es2.commitStyle(scene, q1.id, { fill: { hex: '#00ff00' } });
  const recs0 = JSON.stringify({ a: es2.listAdded().sort((x, y) => (x.id < y.id ? -1 : 1)), s: es2.listStyles(), m: es2.list(), z: es2.listResizes(), t: es2.listTexts() });
  es2.reorderAdded(q1.id, 'front'); es2.reorderAdded(q3.id, 'back'); es2.reorderAdded(q2.id, 0);
  ok(st.ok && JSON.stringify({ a: es2.listAdded().sort((x, y) => (x.id < y.id ? -1 : 1)), s: es2.listStyles(), m: es2.list(), z: es2.listResizes(), t: es2.listTexts() }) === recs0, 'style, move, resize and text records and every added record are exactly what they were after three reorders');
  const before = es2.getAdded(q3.id); es2.reorderAdded(q3.id, 'front'); es2.setAddedText(q3.id, ['typed after the reorder']);
  ok(es2.getAdded(q3.id).paras[0].text === 'typed after the reorder' && before.paras[0].text === 'kept', 'a text box can still be typed into after it was reordered (the record is the same one)');

  // interplay: duplicate goes on top, remove keeps the order of the rest, clear empties
  const es3 = createEditState(); const t1 = es3.addElement(A, 'rect'); const t2 = es3.addElement(A, 'rect'); const t3 = es3.addElement(A, 'rect');
  es3.reorderAdded(t3.id, 'back');
  const d = es3.duplicateAdded(A, t3.id);
  ok(d.ok && same(es3.layerOrder('a'), [t3.id, t1.id, t2.id, d.id]), 'a duplicate is made on top of every element of its slide (even when its original is at the bottom)');
  es3.removeAdded(t1.id); ok(same(es3.layerOrder('a'), [t3.id, t2.id, d.id]), 'removing an element leaves the others in their order');
  const n = es3.addElement(A, 'ellipse'); ok(same(es3.layerOrder('a'), [t3.id, t2.id, d.id, n.id]), 'a new element goes on top');
  es3.reorderAdded(n.id, 0); const n2 = es3.addElement(A, 'ellipse');
  ok(new Set(es3.layerOrder('a')).size === 5 && es3.layerOrder('a').at(-1) === n2.id && Number(n2.id.split('#')[1]) > Math.max(...es3.layerOrder('a').filter((k) => k !== n2.id).map((k) => Number(k.split('#')[1]))), 'new ids stay above every id in use whatever the order');
  es3.clear(); ok(same(es3.layerOrder('a'), []) && es3.listAdded().length === 0, 'clear() empties the order');

  // randomised run against a reference model
  let seed = 20260101; const rnd = (n) => { seed = (seed * 1664525 + 1013904223) >>> 0; return seed % n; };
  const es4 = createEditState(); const model = { a: [], b: [] }; const sA = mk('a'); const sB = mk('b');
  let bad4 = null; let changes = 0; let v = es4.version;
  for (let k = 0; k < 600 && !bad4; k++) {
    const kind = rnd(10);
    if (kind < 2 || model.a.length + model.b.length < 3) { const part = rnd(2) ? 'a' : 'b'; const e = es4.addElement(part === 'a' ? sA : sB, ['rect', 'ellipse', 'textbox', 'arrow'][rnd(4)]); model[part].push(e.id); v = es4.version; continue; }
    if (kind === 2 && model.a.length + model.b.length > 3) { const part = rnd(2) && model.a.length ? 'a' : 'b'; if (!model[part].length) continue; const id = model[part][rnd(model[part].length)]; es4.removeAdded(id); model[part] = model[part].filter((x) => x !== id); v = es4.version; continue; }
    const part = rnd(2) && model.a.length ? 'a' : 'b'; const list = model[part]; if (!list.length) continue;
    const id = list[rnd(list.length)]; const from = list.indexOf(id); const how = ['front', 'back', 'forward', 'backward', 'index'][rnd(5)]; const to = how === 'index' ? rnd(list.length) : how;
    const at = how === 'front' ? list.length - 1 : how === 'back' ? 0 : how === 'forward' ? Math.min(from + 1, list.length - 1) : how === 'backward' ? Math.max(from - 1, 0) : to;
    const res = es4.reorderAdded(id, to);
    if (at !== from) { list.splice(from, 1); list.splice(at, 0, id); changes++; }
    const vOk = es4.version === v + (at !== from ? 1 : 0); v = es4.version;
    if (!res.ok || res.changed !== (at !== from) || res.from !== from || res.to !== at || !vOk || !same(es4.layerOrder('a'), model.a) || !same(es4.layerOrder('b'), model.b) || es4.listAdded().length !== model.a.length + model.b.length) bad4 = { k, how, to, id, res, a: es4.layerOrder('a'), m: model.a };
  }
  ok(!bad4 && changes > 150, `600 random operations (add, remove, front, back, forward, backward, to an index; two slides) agree with a plain reference list after every step; ${changes} of them changed the order`, bad4);
}

// ======================================================================================================
section('static guards: one implementation, nothing duplicated');
{
  const strip = (s) => s.replace(/\/\*[\s\S]*?\*\//g, '').replace(/^\s*\/\/.*$/gm, '').replace(/\s\/\/ .*$/gm, '');
  const rd = strip(read('js/ui/rendered.js')); const es = strip(read('js/model/edit-state.js')); const ly = strip(read('js/ui/layers.js'));
  ok((es.match(/reorderAdded\(/g) || []).length === 1 && (rd.match(/edits\.reorderAdded\(/g) || []).length === 1, 'the order is changed in exactly one place (edit-state.reorderAdded) and the page calls it from exactly one place');
  const mut = es.split('reorderAdded(id, to) {')[1].split('\n    },')[0];
  ok((es.match(/added\.clear\(\)/g) || []).length === 3 && /added\.clear\(\); for \(const r of rebuilt\) added\.set\(r\.id, r\);/.test(mut) && !/moves\.|resizes\.|texts\.|styles\./.test(mut) && (mut.match(/keepStack\(/g) || []).length === 1, 'the only things reorderAdded rewrites are the list of added records and (Native N3, when the slide has one) the slide\'s stack record (it touches no move, resize, text or style record)');
  ok(/onSelect: \(id\) => selectLayer\(id\), onOrder: \(id, op\) => reorderLayer\(id, op\), onMove: \(id, to\) => reorderLayer\(id, to\)/.test(rd) && (rd.match(/function reorderLayer/g) || []).length === 1, 'the four buttons, the Alt+arrows and a drop all reach the same page function (reorderLayer)');
  ok(/sel\.select\(id\)/.test(rd.split('function selectLayer')[1].split('function reorderLayer')[0]) && !/edits\.(?!isAdded)/.test(rd.split('function selectLayer')[1].split('function reorderLayer')[0]), 'choosing a layer only asks the selection controller to select it (the same road as a click on the slide)');
  ok(/draw\(i\);\s*\/\/ the slide is drawn again in the new order/.test(read('js/ui/rendered.js')) && !/handle\.root\.(append|insertBefore|prepend)|\.style\.zIndex|\.style\.order/.test(rd) && !/\.append\(|insertBefore|appendChild/.test(rd.split('function reorderLayer')[1].split('function onKey')[0].split('Keyboard (Phase')[0]), 'a reorder redraws the slide from the edit-state; nothing moves nodes in the drawn slide by hand and no z-index is written (one source of truth)');
  ok(!/innerHTML|outerHTML|insertAdjacentHTML|localStorage|sessionStorage|indexedDB|fetch\(|XMLHttpRequest|\.style\.cssText|setAttribute\('style'/.test(ly), 'the panel builds no HTML, writes no inline style, uses no storage or network');
  ok(!/^import .*(scene|render|selection|edit-state|textbox)/m.test(read('js/ui/layers.js')) && /^import \{ h \} from '\.\.\/lib\/dom\.js';/m.test(read('js/ui/layers.js')), 'the panel imports only the DOM helper: it knows nothing of the scene, the renderer, the selection or the edit-state');
  ok(/layers\.setEnabled\(!off\)/.test(rd) && /layers\.dispose\(\)/.test(rd) && /layers\.clear\(\)/.test(rd) && (rd.match(/syncLayers\(/g) || []).length >= 3, 'the page switches the panel off while a slide is being drawn, empties it on another slide or an error, disposes it with the dialog, and syncs it after every selection change and every draw');
  ok(!/\bimport\b[^\n]*(selection|render|style-bar|rendered)/.test(es), 'edit-state imports nothing new (it still knows nothing of the page)');
  ok(/stopPropagation\(\)/.test(ly) && /e\.key !== 'Escape' && e\.key !== 'Tab'/.test(ly), 'keys typed in the panel stay in it, except Escape and Tab');
  const css = read('css/styles.css'); ok(/\.sf-layers\[hidden\] \{ display: none; \}/.test(css) && /\.sf-layer-grip \{[^}]*touch-action: none/.test(css), 'the stylesheet hides a hidden panel and stops the grip from scrolling the page under a finger');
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

section('the real modules in the page: records order = scene order = z = drawing order; the PPTX and the file\'s elements are never touched');
{
  const m = await page.evaluate(async ({ b64, icons }) => {
    const bytes = Uint8Array.from(atob(b64), (c) => c.charCodeAt(0));
    const parser = await import('/js/pptx/parser.js'); const parsed = await parser.parsePptx(bytes);
    const scene = await import('/js/model/scene.js'); const es = (await import('/js/model/edit-state.js')).createEditState(); const rn = await import('/js/render/render.js');
    const sha = async (u8) => [...new Uint8Array(await crypto.subtle.digest('SHA-256', u8))].map((b) => b.toString(16).padStart(2, '0')).join('');
    const zipKey = async (zip) => { const out = []; for (const n of Object.keys(zip.files).sort()) { const f = zip.files[n]; out.push(`${n}:${f.dir ? 'dir' : await sha(await f.async('uint8array'))}`); } return out.join('|'); };
    const part = parsed.slides[0].part; const zip0 = await zipKey(parsed.zip);
    const host = document.createElement('div'); host.style.cssText = 'position:fixed;left:0;top:0;width:960px;z-index:99999;background:#888'; document.body.append(host);
    const sel = await import('/js/render/selection.js'); let ctl = null;
    const draw = async () => { ctl?.dispose(); const sc = await scene.buildScene(parsed, 0, { added: es.addedFor(part) }); host.replaceChildren(); const h = await rn.renderSlide(sc, host, { width: 960 }); ctl = sel.attachSelection(h, sc, { edits: es }); await ctl.ready; return sc; }; // (the styles are drawn a moment after the controller is attached)
    const norm = (n) => n.outerHTML.replace(/ id="[^"]*"/g, '').replace(/url\(#[^)]*\)/g, 'url(#)').replace(/blob:[^"')]+/g, 'blob:').replace(/ ?(touch-action: none;|cursor: move;)/g, '');
    let sc = await draw(); const fileEls = () => sc.elements.filter((e) => !e.added); const fileIds = fileEls().map((e) => e.id);
    const fileHtml = () => fileIds.map((id) => norm([...host.querySelectorAll('.sf-el')].find((n) => n.dataset.id === id)));
    const fileZ = () => fileEls().map((e) => e.z);
    const first = fileIds[0]; es.commit(sc, first, 15, 9); sc = await draw();
    const file0 = fileHtml(); const fz0 = fileZ(); const mv0 = JSON.stringify(es.get(first));
    const mk = [es.addElement(sc, 'rect'), es.addElement(sc, 'ellipse'), es.addElement(sc, 'textbox'), es.addElement(sc, 'line'), es.addElement(sc, 'arrow'), es.addIcon(sc, icons[0]), es.addElement(sc, 'roundRect')];
    es.setAddedText(mk[2].id, ['Hello', 'مرحبا']); sc = await draw();
    es.commitStyle(sc, mk[0].id, { fill: { hex: '#ff0000' }, line: { hex: '#00ff00' } }); es.commit(sc, mk[1].id, 33, -20); es.commit(sc, mk[5].id, 10, 10);
    const nat = (id) => ({ w: sc.byId.get(id).world.w / 12700, h: sc.byId.get(id).world.h / 12700 });
    es.commitResize(sc, mk[0].id, { w: nat(mk[0].id).w * 1.4, h: nat(mk[0].id).h * 0.7, tx: 5, ty: 3 }); sc = await draw();
    const boxes = () => { const o = {}; for (const n of host.querySelectorAll('.sf-el')) { const e = sc.byId.get(n.dataset.id); if (e && e.added) { const b = n.getBoundingClientRect(); o[e.id] = [b.left, b.top, b.width, b.height].map((v) => Math.round(v * 100) / 100); } } return o; };
    const inner = () => { const o = {}; for (const n of host.querySelectorAll('.sf-el')) { const e = sc.byId.get(n.dataset.id); if (e && e.added) o[e.id] = norm(n).replace(/ data-z="\d+"/, ''); } return o; };
    const canon = (o) => JSON.stringify(Object.keys(o).sort().map((k) => [k, o[k]])); const boxes0 = boxes(); const inner0 = inner(); const recs = () => JSON.stringify({ a: es.listAdded().sort((x, y) => (x.id < y.id ? -1 : 1)), s: es.listStyles(), m: es.list(), z: es.listResizes(), t: es.listTexts() }); const recs0 = recs();
    const state = () => { const added = sc.elements.filter((e) => e.added); const dom = [...host.querySelectorAll('.sf-el')].filter((n) => sc.byId.get(n.dataset.id)?.added); return { edit: es.layerOrder(part), scene: added.map((e) => e.id), zs: added.map((e) => e.z), dom: dom.map((n) => n.dataset.id), domZ: dom.map((n) => Number(n.dataset.z)), all: [...host.querySelectorAll('.sf-el')].map((n) => n.dataset.id) }; };
    let seed = 7; const rnd = (n) => { seed = (seed * 1664525 + 1013904223) >>> 0; return seed % n; };
    const steps = []; const maxFileZ = Math.max(...fz0);
    const ops = ['front', 'back', 'forward', 'backward', 0, 3, 6, 2];
    for (let k = 0; k < 40; k++) {
      const id = mk[rnd(mk.length)].id; const to = ops[rnd(ops.length)]; es.reorderAdded(id, to); sc = await draw();
      const s = state();
      steps.push({ k, agree: JSON.stringify(s.edit) === JSON.stringify(s.scene) && JSON.stringify(s.scene) === JSON.stringify(s.dom), inc: s.zs.every((z, i) => i === 0 || z > s.zs[i - 1]) && s.zs[0] > maxFileZ && JSON.stringify(s.zs) === JSON.stringify(s.domZ), file: JSON.stringify(fileHtml()) === JSON.stringify(file0) && JSON.stringify(fileZ()) === JSON.stringify(fz0), top: s.all.slice(-s.dom.length).join() === s.dom.join() && s.all.length === s.dom.length + sc.all.filter((e) => e.rendered && e.world && e.kind !== 'alt' && !e.added).length, boxes: canon(boxes()) === canon(boxes0), inner: canon(inner()) === canon(inner0), recs: recs() === recs0, edit: s.edit, n: s.dom.length });
    }
    es.reorderAdded(mk[0].id, 'front'); sc = await draw(); const topOrder = state();
    const zipEnd = await zipKey(parsed.zip);
    ctl?.dispose(); host.remove();
    return { steps, fileN: fileIds.length, mvSame: JSON.stringify(es.get(first)) === mv0 && es.list().length === 3, zipSame: zip0 === zipEnd && zip0.includes('ppt/slides/'), topOrder, n: mk.length };
  }, { b64: b64(SEL), icons: [ICONS.find((i) => i.id === 'house')].map((i) => ({ id: i.id, label: i.label, vb: i.vb, d: i.d })) });
  ok(m.steps.length === 40 && m.steps.every((s) => s.agree), '40 random reorders of 7 elements (a rectangle, an oval, a text box, a line, an arrow, an icon, a rounded rectangle): after each, the edit-state\'s order, the scene\'s order and the order of the drawn nodes are the same list', m.steps.filter((s) => !s.agree).slice(0, 2));
  ok(m.steps.every((s) => s.top), 'after each, the elements made in the preview are the LAST nodes of the drawn slide, in list order (above every node of the file, the layout and the master)', m.steps.filter((s) => !s.top).slice(0, 2));
  ok(m.steps.every((s) => s.inc), 'after each, the z of the scene elements rises strictly along that list, every one above every element of the file, and the drawn data-z agrees', m.steps.filter((s) => !s.inc).slice(0, 2));
  ok(m.steps.every((s) => s.boxes && s.inner), 'after each, every element is drawn at exactly the same place, size and markup as before (a reorder moves nothing, restyles nothing: positions, resizes, fills, outlines, text)', m.steps.filter((s) => !(s.boxes && s.inner)).slice(0, 2));
  ok(m.steps.every((s) => s.recs), 'after each, every record (added, style, move, resize, text) is exactly what it was');
  ok(m.fileN > 0 && m.steps.every((s) => s.file), `after each, the file's own elements (${m.fileN}, one moved in the preview) are drawn exactly as before and keep their z`);
  ok(m.mvSame, 'the move of the file element is untouched');
  ok(m.zipSame, 'every part of the PPTX (SHA-256 per part, before and after all of it) is unchanged');
  ok(new Set(m.steps.map((s) => s.edit.join())).size > 10, 'the run really visited many different orders', new Set(m.steps.map((s) => s.edit.join())).size);
}

section('the panel control on its own (js/ui/layers.js): the 3.2.7-E rules, and Native N3\'s `arrange` input');
{
  const r = await page.evaluate(async () => {
    const { layersPanel } = await import('/js/ui/layers.js'); const calls = []; const pn = layersPanel({ onOrder: (id, op) => calls.push([id, op]) }); document.body.append(pn.el);
    const state = () => ({ hidden: pn.el.hidden, ops: Object.fromEntries([...pn.el.querySelectorAll('.sf-layer-op')].map((b) => [b.dataset.op, !b.disabled])), count: pn.el.querySelector('.sf-layers-count').textContent, rows: pn.el.querySelectorAll('.sf-layer').length });
    const click = (op) => { const b = pn.el.querySelector(`.sf-layer-op[data-op="${op}"]`); b.removeAttribute('disabled'); b.click(); };
    const items = [{ id: 'a', name: 'A', kind: 'rect' }, { id: 'b', name: 'B', kind: 'rect' }, { id: 'c', name: 'C', kind: 'rect' }]; const out = {};
    pn.sync({ items: [], selected: null }); out.empty = state();
    pn.sync({ items, selected: 'b' }); out.mid = state();
    pn.sync({ items, selected: 'c' }); out.top = state();
    pn.sync({ items, selected: 'a' }); out.bottom = state();
    pn.sync({ items, selected: 'zz-not-in-the-list' }); out.file = state();
    pn.sync({ items, selected: null }); out.none = state();
    pn.sync({ items, selected: 'b' }); pn.setEnabled(false); out.busy = state(); pn.setEnabled(true);
    calls.length = 0; pn.sync({ items, selected: 'zz-not-in-the-list' }); click('front'); out.fileClick = calls.slice();
    pn.sync({ items, selected: null }); calls.length = 0; click('front'); out.noneClick = calls.slice();
    pn.sync({ items, selected: 'b' }); calls.length = 0; click('back'); out.midClick = calls.slice();
    // Native N3: with `arrange` the page decides the buttons and the visibility
    pn.sync({ items: [], selected: null, arrange: { show: true, forward: false, backward: false } }); out.shownEmpty = state();
    pn.sync({ items: [], selected: null, arrange: { show: false, forward: false, backward: false } }); out.hiddenEmpty = state();
    pn.sync({ items: [], selected: 'file-el', arrange: { show: true, forward: true, backward: false } }); out.arrFwd = state();
    pn.sync({ items, selected: 'b', arrange: { show: true, forward: false, backward: true } }); out.arrBack = state();
    pn.sync({ items, selected: 'b', arrange: { show: true, forward: true, backward: true } }); out.arrBoth = state(); pn.setEnabled(false); out.arrBusy = state(); pn.setEnabled(true);
    pn.sync({ items: [], selected: 'file-el', arrange: { show: true, forward: true, backward: true } }); calls.length = 0; click('forward'); out.arrFileClick = calls.slice();
    pn.sync({ items: [], selected: null, arrange: { show: true, forward: true, backward: true } }); out.arrNoSel = state();
    pn.dispose(); pn.el.remove(); return out;
  });
  const off = { front: false, forward: false, backward: false, back: false };
  ok(r.empty.hidden && r.empty.rows === 0, 'no added element and no `arrange`: the panel is hidden');
  ok(r.mid.hidden === false && r.mid.count === '3 layers' && r.mid.rows === 3 && r.mid.ops.front && r.mid.ops.forward && r.mid.ops.backward && r.mid.ops.back, 'a middle row: all four buttons on', r.mid);
  ok(r.top.ops.front === false && r.top.ops.forward === false && r.top.ops.backward && r.top.ops.back, 'the topmost row: the two up buttons off', r.top.ops);
  ok(r.bottom.ops.front && r.bottom.ops.forward && r.bottom.ops.backward === false && r.bottom.ops.back === false, 'the lowest row: the two down buttons off', r.bottom.ops);
  ok(JSON.stringify(r.file.ops) === JSON.stringify(off) && JSON.stringify(r.none.ops) === JSON.stringify(off), 'without `arrange`, a selection that is not in the list, or none: all four off', [r.file.ops, r.none.ops]);
  ok(JSON.stringify(r.busy.ops) === JSON.stringify(off), 'while the slide is being drawn (setEnabled(false)): all four off');
  ok(r.fileClick.length === 0 && r.noneClick.length === 0 && JSON.stringify(r.midClick) === JSON.stringify([['b', 'back']]), 'a forced click asks for nothing without a selected row (no `arrange`), and asks for exactly (id, op) with one', [r.fileClick, r.noneClick, r.midClick]);
  ok(r.shownEmpty.hidden === false && r.shownEmpty.count === 'none added' && r.shownEmpty.rows === 0 && r.hiddenEmpty.hidden, 'with `arrange.show` an empty list is shown, labelled "none added"; without show it is hidden', [r.shownEmpty, r.hiddenEmpty]);
  ok(r.arrFwd.ops.front && r.arrFwd.ops.forward && !r.arrFwd.ops.backward && !r.arrFwd.ops.back && r.arrBack.ops.backward && r.arrBack.ops.back && !r.arrBack.ops.front && !r.arrBack.ops.forward, 'with `arrange` the buttons follow it (forward = front + forward, backward = backward + back), whatever the list says', [r.arrFwd.ops, r.arrBack.ops]);
  ok(Object.values(r.arrBoth.ops).every(Boolean) && Object.values(r.arrBusy.ops).every((v) => !v) && Object.values(r.arrNoSel.ops).every((v) => !v), 'with `arrange`: both on = all four on; busy = off; nothing selected = off', [r.arrBoth.ops, r.arrBusy.ops, r.arrNoSel.ops]);
  ok(JSON.stringify(r.arrFileClick) === JSON.stringify([['file-el', 'forward']]), 'with `arrange`, a button asks for the selected element even though it has no row', r.arrFileClick);
}

// ======================================================================================================
section('Layers in the real UI (desktop): panel, buttons, selection both ways, drag and drop, keys');
async function openRendered(pg, name, file = SEL) {
  await pg.goto(BASE + '/index.html'); await pg.waitForSelector('.shell');
  await pg.click('text=Templates >> nth=0'); await pg.waitForSelector('.dropzone');
  const [fc] = await Promise.all([pg.waitForEvent('filechooser'), pg.click('.dropzone')]); await fc.setFiles(file);
  await pg.waitForSelector('.modal #tpl-name'); await pg.fill('#tpl-name', name); await pg.click('.modal >> text=Save to library');
  await pg.waitForFunction((n) => [...document.querySelectorAll('.tpl h3')].some((x) => x.textContent === n), name);
  await pg.click(`.tpl:has-text("${name}") >> text=Preview`); await pg.waitForSelector('.film-item');
  await pg.click('role=tab[name="Rendered"]'); await pg.waitForSelector('.rendered-host .sf-slide');
}
{
  const ui = await ctx.newPage(); watch(ui, 'desktop: '); await ui.setViewportSize({ width: 1280, height: 1000 });
  const requests = []; ui.on('request', (r) => requests.push(r.url()));
  await openRendered(ui, 'Layers deck', BARE);
  const idle = async () => { await ui.waitForTimeout(700); await ui.waitForFunction(() => !document.querySelector('.sf-frame .status') && document.querySelector('.rendered-host .sf-slide') && !document.querySelector('.sf-add-tb').disabled); };
  await idle();
  const slideBox = () => ui.evaluate(() => { const r = document.querySelector('.rendered-host .sf-slide').getBoundingClientRect(); return { x: r.left, y: r.top, s: r.width / 960 }; });
  const at = async (x, y) => { // (Phase 3.2.7-F: the dialog's scroll extent grew with the align panel, so a click on a layer button can scroll the slide far out of view: bring the point back on screen first)
    let b = await slideBox(); const py = b.y + y * b.s;
    if (py < 60 || py > 900) { await ui.evaluate(() => document.querySelector('.rendered-host .sf-slide').scrollIntoView({ block: 'center' })); await ui.waitForTimeout(60); b = await slideBox(); }
    return [b.x + x * b.s, b.y + y * b.s];
  };
  const fileIds = await ui.evaluate(() => [...document.querySelectorAll('.rendered-host .sf-slide .sf-el')].map((n) => n.dataset.id));
  const norm = `(s) => s.replace(/ id="[^"]*"/g, '').replace(/url\\(#[^)]*\\)/g, 'url(#)').replace(/blob:[^"')]+/g, 'blob:')`;
  const nodes = () => ui.evaluate(({ fileIds, norm }) => { const N = eval(norm); return [...document.querySelectorAll('.rendered-host .sf-slide .sf-el')].map((n) => { const r = n.getBoundingClientRect(); return { id: n.dataset.id, added: !fileIds.includes(n.dataset.id), name: n.dataset.name || '', z: Number(n.dataset.z), html: N(n.outerHTML.replace(/ ?(touch-action: none;|cursor: move;)/g, '')), box: [r.left, r.top, r.width, r.height].map((v) => Math.round(v * 10) / 10) }; }); }, { fileIds, norm });
  const added = async () => (await nodes()).filter((n) => n.added);
  const order = async () => (await added()).map((n) => n.id); // the drawing order of the added elements: the DOM order, lowest first
  const fileNow = async () => (await nodes()).filter((n) => !n.added).map((n) => `${n.id}|${n.z}|${n.html}`).join('\n');
  const file0 = await fileNow();
  const panel = () => ui.evaluate(() => { const p = document.querySelector('.sf-layers'); const rows = [...p.querySelectorAll('.sf-layer')]; return { hidden: p.hidden || getComputedStyle(p).display === 'none', rows: rows.map((r) => ({ id: r.dataset.id, name: r.querySelector('.sf-layer-name').textContent, hint: r.querySelector('.sf-layer-hint')?.textContent || '', selected: r.dataset.selected === 'true', cur: r.querySelector('.sf-layer-pick').getAttribute('aria-current'), pos: r.dataset.pos, kind: r.dataset.kind })), ops: Object.fromEntries([...p.querySelectorAll('.sf-layer-op')].map((b) => [b.dataset.op, b.disabled])), count: p.querySelector('.sf-layers-count').textContent, labels: [...p.querySelectorAll('.sf-layer-op')].map((b) => b.textContent).join('|') }; });
  const selId = () => ui.evaluate(() => document.querySelector('.rendered-host .sf-sel')?.dataset.for || null);
  const status = () => ui.evaluate(() => document.querySelector('.sf-sel-status').textContent);
  const add = async (k) => { await ui.click(k === 'textbox' ? '.sf-add-tb' : `.sf-add-sh[data-shape="${k}"]`); await idle(); };
  const blur = async () => { await ui.mouse.click(...(await at(910, 530))); await ui.waitForTimeout(350); };
  const topAt = async (x, y) => { const [px, py] = await at(x, y); return ui.evaluate(([px, py]) => document.elementsFromPoint(px, py).filter((n) => n.matches('.rendered-host .sf-el')).map((n) => n.dataset.id), [px, py]); };
  const op = async (o) => { await ui.click(`.sf-layer-op[data-op="${o}"]`); await idle(); };
  const rowSel = (id) => `.sf-layer[data-id="${id}"]`;
  const gripBox = (id) => ui.evaluate((s) => { const r = document.querySelector(`${s} .sf-layer-grip`).getBoundingClientRect(); return { x: r.left + r.width / 2, y: r.top + r.height / 2 }; }, rowSel(id));
  const rowBox = (id) => ui.evaluate((s) => { const r = document.querySelector(s).getBoundingClientRect(); return { l: r.left, t: r.top, w: r.width, h: r.height }; }, rowSel(id));
  const names = (p) => p.rows.map((r) => r.name);

  // ---- before anything is added
  const p0 = await panel();
  ok(p0.hidden && p0.rows.length === 0, 'with no element of its own on the slide the Layers panel is hidden (nothing to list; the layout is what it was)');
  const btnList = await ui.evaluate(() => [...document.querySelectorAll('.sf-add .btn')].map((b) => `${b.dataset.act}:${b.dataset.shape || ''}:${b.textContent}:${b.disabled}`));
  ok(btnList.join('|') === 'add-textbox:textbox:Add text box:false|add-shape:rect:Rectangle:false|add-shape:roundRect:Rounded rectangle:false|add-shape:ellipse:Ellipse:false|add-shape:line:Line:false|add-shape:arrow:Arrow:false|open-library::Icons:false|undo::Undo:true|redo::Redo:true|duplicate-added::Duplicate:true|remove-added::Remove:true', 'the add row has exactly the nine controls it had before plus (Native N5) Undo and Redo (the layer buttons live in their own panel, not in the add row)', btnList);
  ok(await ui.evaluate(() => !document.querySelector('.sf-add .sf-layer-op') && !!document.querySelector('.stage-wrap > .sf-layers')), 'the panel sits in the stage under the status line, outside the add rows');
  const store = () => ui.evaluate(async () => ({ ls: JSON.stringify({ ...localStorage }), ss: JSON.stringify({ ...sessionStorage }), dbs: ((await indexedDB.databases?.()) || []).map((d) => d.name).sort().join() }));
  const store0 = await store();

  // ---- three overlapping shapes
  await add('rect'); await add('ellipse'); await add('roundRect');
  let p = await panel(); let ids = await order();
  ok(!p.hidden && p.rows.length === 3 && p.count === '3 layers' && ids.length === 3, 'adding three shapes shows the panel with three rows ("3 layers")', p);
  ok(p.rows.map((r) => r.id).join() === ids.slice().reverse().join(), 'the rows are listed from the TOPMOST to the lowest: the newest first, exactly the reverse of the drawing order', [p.rows.map((r) => r.id), ids]);
  ok(names(p).join().replace(/ \d+/g, '') === 'Rounded Rectangle,Oval,Rectangle' && names(p).every((n) => /^(Rounded Rectangle|Oval|Rectangle) \d+$/.test(n)), 'each row shows the element\'s own name, the newest (a rounded rectangle) first', names(p));
  ok(p.labels === 'Bring to front|Bring forward|Send backward|Send to back', 'the four buttons, in this order, with these labels', p.labels);
  // the newest (roundRect) is selected and on top: front / forward are off, backward / back on
  ok(p.rows[0].selected && !p.rows[1].selected && !p.rows[2].selected && p.rows[0].cur === 'true' && (await selId()) === p.rows[0].id, 'the selected element\'s row is marked (data-selected, aria-current) and is the one selected on the slide');
  ok(p.ops.front && p.ops.forward && !p.ops.backward && !p.ops.back, 'the topmost element is selected: Bring to front and Bring forward are off, Send backward and Send to back are on', p.ops);
  const common = [510, 300]; // inside all three shapes
  const stack0 = await topAt(...common);
  ok(stack0.slice(0, 3).join() === ids.slice().reverse().join(), 'what is on top at a point inside all three is the topmost of the list (the browser\'s own stacking agrees with the list)', [stack0, ids]);
  const A = ids[0]; const B = ids[1]; const C = ids[2]; // drawing order: A (rect) lowest, B (oval), C (rounded rect) top
  const fileSnap = file0;

  // ---- the buttons
  await op('back'); let o = await order(); p = await panel();
  ok(o.join() === [C, A, B].join() && p.rows.map((r) => r.id).join() === [B, A, C].join() && (await selId()) === C, 'Send to back: the selected element goes to the bottom; drawing order, panel and the slide\'s selection all agree, and it stays selected', { o, rows: p.rows.map((r) => r.id) });
  ok((await topAt(...common)).slice(0, 3).join() === [B, A, C].join(), 'and at the common point the browser now stacks them the same way');
  ok(/^Sent “[^”]+” to the back \(preview only: not saved\)\.$/.test(await status()), 'the status line says what happened', await status());
  ok(p.ops.backward && p.ops.back && !p.ops.front && !p.ops.forward, 'now at the bottom: Send backward and Send to back are off, Bring forward and Bring to front are on', p.ops);
  await op('forward'); o = await order(); ok(o.join() === [A, C, B].join(), 'Bring forward: one step up', o); ok(/^Brought “[^”]+” forward /.test(await status()), 'the status line says so', await status());
  await op('forward'); o = await order(); ok(o.join() === [A, B, C].join(), 'Bring forward again: it is on top', o);
  p = await panel(); ok(p.ops.front && p.ops.forward && !p.ops.backward && !p.ops.back, 'on top again: the up buttons are off', p.ops);
  await op('backward'); o = await order(); ok(o.join() === [A, C, B].join() && /^Sent “[^”]+” backward /.test(await status()), 'Send backward: one step down', { o, s: await status() });
  await op('front'); o = await order(); ok(o.join() === [A, B, C].join() && /^Brought “[^”]+” to the front /.test(await status()), 'Bring to front: straight to the top', { o, s: await status() });
  ok((await ui.evaluate(() => document.activeElement && document.activeElement.className)).includes('sf-layer-pick'), 'after a button is used up (it turned off) the focus moves to the selected layer\'s row, not to the page', await ui.evaluate(() => document.activeElement && document.activeElement.className));
  await op('backward'); await ui.waitForTimeout(100);
  ok((await ui.evaluate(() => document.activeElement && document.activeElement.dataset.act)) === 'layer-backward', 'a button that is still on keeps the focus after it was used (so Enter / Space can be pressed again)', await ui.evaluate(() => document.activeElement && document.activeElement.dataset.act));
  await op('front');

  // ---- selection both ways
  const aRow = rowSel(A);
  await ui.click(`${aRow} .sf-layer-pick`); await ui.waitForTimeout(300);
  p = await panel();
  ok((await selId()) === A && p.rows.find((r) => r.id === A).selected && p.rows.filter((r) => r.selected).length === 1, 'choosing a row selects that element on the slide (outline and handles move to it) and marks only that row');
  ok(/^Selected: .*\(.*\)/.test(await status()) && (await order()).join() === [A, B, C].join(), 'the status line names it; choosing a layer does not change the order');
  ok(p.ops.front === false && p.ops.forward === false && p.ops.backward && p.ops.back, 'the buttons follow the choice: A is at the bottom, so the down buttons are off', p.ops);
  ok(await ui.evaluate((s) => document.activeElement === document.querySelector(`${s} .sf-layer-pick`), aRow), 'the chosen row keeps the focus');
  const only = await at(...common); // the topmost element there is C (the rounded rectangle): a click on the slide selects it, whatever was selected
  ok((await topAt(...common))[0] === C && (await selId()) === A, 'setup: A is selected and C is on top at the common point');
  await ui.mouse.click(...only); await ui.waitForTimeout(350); p = await panel();
  ok((await selId()) === C && p.rows.find((r) => r.id === C).selected && p.rows.filter((r) => r.selected).length === 1 && p.rows[0].id === C, 'clicking an element on the slide marks its row (and only that row)', p.rows.map((r) => [r.id, r.selected]));
  await blur(); p = await panel();
  ok((await selId()) === null && p.rows.every((r) => !r.selected && r.cur === 'false') && Object.values(p.ops).every(Boolean) && p.rows.length === 3, 'clearing the selection unmarks every row, switches all four buttons off, and keeps the rows', p.ops);
  // (a file element selected, the four buttons and a forced click: inverted for Native N3 and moved to tests/native-layers.mjs; this session runs on BARE, whose slides have no element of the file)
  ok(fileIds.every((k) => !k.startsWith('ppt/slides/')) && (await ui.evaluate(() => [...document.querySelectorAll('.sf-layer-op')].every((b) => b.disabled))), 'setup: the slide has no element of its own in the file (BARE: only the template\'s shapes are drawn), and with nothing selected the four buttons are off', fileIds);

  // ---- drag and drop
  // the panel is under the slide, so it is scrolled into view before every mouse gesture (a mouse move does not scroll the page); `to` = { row, at: 'top' | 'bottom' } (an edge of a row) or { list: 'above' | 'below' } (outside the list)
  const reveal = async () => { await ui.evaluate(() => document.querySelector('.sf-layers').scrollIntoView({ block: 'center' })); await ui.waitForTimeout(80); };
  const dragRow = async (id, to, o2 = {}) => {
    await reveal(); const g = await gripBox(id);
    const y = await ui.evaluate(({ to }) => { const list = document.querySelector('.sf-layer-list').getBoundingClientRect(); if (to.list) return to.list === 'above' ? list.top - 40 : list.bottom + 60; const r = document.querySelector(`.sf-layer[data-id="${to.row}"]`).getBoundingClientRect(); return to.at === 'top' ? r.top + 2 : r.bottom - 2; }, { to });
    await ui.mouse.move(g.x, g.y); await ui.mouse.down(); await ui.mouse.move(g.x, (g.y + y) / 2, { steps: 4 }); await ui.mouse.move(g.x, y, { steps: 4 });
    if (o2.hold) return; await ui.mouse.up(); await idle();
  };
  const rowsTop = (await panel()).rows.map((r) => r.id); // [C, B, A] top first
  ok(rowsTop.join() === [C, B, A].join(), 'setup: the list reads C, B, A from the top');
  // drag the lowest row (A) above the first row: it becomes the topmost
  await dragRow(A, { row: rowsTop[0], at: 'top' }); o = await order(); p = await panel();
  ok(o.join() === [B, C, A].join() && p.rows.map((r) => r.id).join() === [A, C, B].join() && (await selId()) === A, 'dragging the lowest row to the top of the list makes it the topmost element; it is selected afterwards', { o, rows: p.rows.map((r) => r.id) });
  ok((await topAt(...common)).slice(0, 3).join() === [A, C, B].join(), 'the browser stacks the slide the way the list now reads');
  ok(/^Moved “[^”]+” to layer 1 of 3 from the top \(preview only: not saved\)\.$/.test(await status()), 'the status line says where it went', await status());
  // drag the topmost row (A) to the very bottom (below the last row)
  await dragRow(A, { row: (await panel()).rows.at(-1).id, at: 'bottom' }); o = await order(); p = await panel();
  ok(o.join() === [A, B, C].join() && p.rows.at(-1).id === A, 'dragging the top row below the last row makes it the lowest', { o });
  // drag to the middle: A (bottom) between C and B  -> list C, A, B
  const rowsNow = (await panel()).rows.map((r) => r.id); 
  await dragRow(A, { row: rowsNow[1], at: 'top' }); o = await order(); p = await panel();
  ok(p.rows.map((r) => r.id).join() === [rowsNow[0], A, rowsNow[1]].join() && o.join() === [rowsNow[1], A, rowsNow[0]].join(), 'dropping on the upper half of the middle row puts it just above that row', { rows: p.rows.map((r) => r.id), o });
  // drop where it was: nothing changes and the slide is not drawn again
  await ui.evaluate(() => { document.querySelector('.rendered-host .sf-slide').dataset.mark = 'same-slide'; });
  await reveal(); const g0 = await gripBox(A); const before = await order(); const st0 = await status();
  await ui.mouse.move(g0.x, g0.y); await ui.mouse.down(); await ui.mouse.move(g0.x, g0.y + 6, { steps: 3 }); await ui.mouse.move(g0.x, g0.y, { steps: 3 }); await ui.mouse.up(); await ui.waitForTimeout(500);
  ok((await order()).join() === before.join() && (await ui.evaluate(() => document.querySelector('.rendered-host .sf-slide').dataset.mark)) === 'same-slide' && (await status()) === st0, 'dropping a row where it was changes nothing, does not redraw the slide and leaves the status line alone', [await status(), st0]);
  // Manual Layers: and on the lower or the upper part of its own row (the row stands for the gap above it and the gap below it, both are where it is)
  for (const dy of [8, -8]) { await reveal(); const g1 = await gripBox(A); await ui.mouse.move(g1.x, g1.y); await ui.mouse.down(); await ui.mouse.move(g1.x, g1.y - Math.sign(dy) * 6, { steps: 3 }); await ui.mouse.move(g1.x, g1.y + dy, { steps: 3 }); await ui.mouse.up(); await ui.waitForTimeout(500);
    ok((await order()).join() === before.join() && (await ui.evaluate(() => document.querySelector('.rendered-host .sf-slide').dataset.mark)) === 'same-slide' && (await status()) === st0, `dropping a row on the ${dy > 0 ? 'lower' : 'upper'} part of its own row changes nothing, does not redraw the slide and says nothing`, [await status(), st0]); }
  // a tiny wobble is not a drag
  await ui.mouse.move(g0.x, g0.y); await ui.mouse.down(); await ui.mouse.move(g0.x, g0.y + 2); await ui.mouse.up(); await ui.waitForTimeout(400);
  ok((await order()).join() === before.join() && (await ui.evaluate(() => document.querySelector('.rendered-host .sf-slide').dataset.mark)) === 'same-slide', 'a press on the grip that moves less than a few pixels is not a drag');
  // the indicator while dragging, and Escape cancels
  await dragRow((await panel()).rows.at(-1).id, { row: (await panel()).rows[0].id, at: 'top' }, { hold: true });
  const ind = await ui.evaluate(() => ({ line: (() => { const r = document.querySelector('.sf-layer[data-drop="before"]'); const c = r && getComputedStyle(r, '::before'); return c ? [c.top, c.height, c.position] : null; })(), dragging: document.querySelector('.sf-layer-list').dataset.dragging, drop: [...document.querySelectorAll('.sf-layer')].map((r) => r.dataset.drop || ''), ghost: [...document.querySelectorAll('.sf-layer')].filter((r) => r.dataset.dragging === 'true').length }));
  ok(ind.dragging === 'true' && ind.drop[0] === 'before' && ind.drop.filter(Boolean).length === 1 && ind.ghost === 1 && ind.line && ind.line.join() === '-2px,3px,absolute', 'while dragging the list shows one drop line (a 3 px bar just above the row the pointer is over) and dims the row being dragged', ind);
  const dlgOpen = () => ui.evaluate(() => document.querySelector('dialog.modal')?.open === true);
  await ui.keyboard.press('Escape'); await ui.waitForTimeout(150);
  const ind2 = await ui.evaluate(() => ({ dragging: document.querySelector('.sf-layer-list').dataset.dragging || '', drops: [...document.querySelectorAll('.sf-layer')].filter((r) => r.dataset.drop).length }));
  await ui.mouse.up(); await ui.waitForTimeout(400);
  ok(ind2.dragging === '' && ind2.drops === 0 && (await order()).join() === before.join() && (await dlgOpen()), 'Escape in the middle of a drag drops nothing, clears the line, and does not close the dialog; the release afterwards changes nothing', { ind2, o: await order() });
  // a drag that ends outside the list still drops by the pointer's height (above the list = top)
  const lastRow = (await panel()).rows.at(-1).id;
  await dragRow(lastRow, { list: 'above' }); o = await order();
  ok(o.at(-1) === lastRow, 'a drop above the list counts as the top', { o, lastRow });
  await dragRow(lastRow, { list: 'below' }); o = await order();
  ok(o[0] === lastRow, 'a drop below the list counts as the bottom', { o, lastRow });
  // a right-click or middle press on the grip does not drag
  await reveal(); const g1 = await gripBox((await panel()).rows[0].id); const before2 = await order();
  await ui.mouse.move(g1.x, g1.y); await ui.mouse.down({ button: 'right' }); await ui.mouse.move(g1.x, g1.y + 80, { steps: 4 }); await ui.mouse.up({ button: 'right' }); await ui.waitForTimeout(300);
  ok((await order()).join() === before2.join(), 'a press with the right button does not drag');

  // ---- keyboard
  const rowsK = (await panel()).rows.map((r) => r.id);
  await ui.focus(`${rowSel(rowsK[1])} .sf-layer-pick`);
  await ui.keyboard.press('ArrowDown'); const f1 = await ui.evaluate(() => document.activeElement.parentElement.dataset.id);
  await ui.keyboard.press('ArrowUp'); await ui.keyboard.press('ArrowUp'); const f2 = await ui.evaluate(() => document.activeElement.parentElement.dataset.id);
  await ui.keyboard.press('End'); const f3 = await ui.evaluate(() => document.activeElement.parentElement.dataset.id); await ui.keyboard.press('Home'); const f4 = await ui.evaluate(() => document.activeElement.parentElement.dataset.id);
  const curSlide = await ui.evaluate(() => document.querySelector('.film-item[aria-current="true"]')?.dataset.i);
  ok(f1 === rowsK[2] && f2 === rowsK[0] && f3 === rowsK.at(-1) && f4 === rowsK[0], 'Up / Down move between rows, Home / End jump to the first / last (top of the list is Up)', [f1, f2, f3, f4, rowsK]);
  ok(curSlide === '0', 'the arrow keys typed in the panel do not change the slide (the dialog does not see them)', curSlide);
  const orderK0 = await order();
  await ui.focus(`${rowSel(rowsK[1])} .sf-layer-pick`); await ui.keyboard.press('Alt+ArrowUp'); await idle();
  const rowsK1 = (await panel()).rows.map((r) => r.id);
  ok(rowsK1.join() === [rowsK[1], rowsK[0], rowsK[2]].join() && (await selId()) === rowsK[1], 'Alt+Up on a row brings that element one step forward (up the list) and selects it', rowsK1);
  ok(await ui.evaluate((id) => document.activeElement && document.activeElement.parentElement && document.activeElement.parentElement.dataset.id === id, rowsK[1]), 'the focus stays on that row after the slide was drawn again (Alt+Up can be pressed again)');
  await ui.keyboard.press('Alt+ArrowUp'); await ui.waitForTimeout(500);
  ok(/already in front of the others/.test(await status()) && (await panel()).rows[0].id === rowsK[1], 'Alt+Up on the topmost: nothing changes; the status line says it is already in front', await status());
  await ui.keyboard.press('Alt+ArrowDown'); await idle(); await ui.keyboard.press('Alt+ArrowDown'); await idle(); await ui.keyboard.press('Alt+ArrowDown'); await ui.waitForTimeout(500);
  ok((await panel()).rows.at(-1).id === rowsK[1] && /already behind the others/.test(await status()), 'Alt+Down three times: it is at the bottom, and a fourth says so', { rows: (await panel()).rows.map((r) => r.id), s: await status() });
  const orderK = await order(); await ui.focus(`${rowSel(rowsK[0])} .sf-layer-pick`);
  await ui.keyboard.press('Control+d'); await ui.keyboard.press('Delete'); await ui.keyboard.press('Backspace'); await ui.waitForTimeout(400);
  ok((await order()).join() === orderK.join() && (await panel()).rows.length === 3, 'Ctrl+D, Delete and Backspace typed in the panel do not duplicate or remove (the panel keeps its keys)');
  await ui.focus(`${rowSel(rowsK[1])} .sf-layer-pick`); // the lowest row: a step forward from here WOULD change the order
  const focusId = () => ui.evaluate(() => document.activeElement?.parentElement?.dataset?.id || null);
  for (const k of ['Shift+ArrowUp', 'Control+ArrowUp', 'Alt+Shift+ArrowUp', 'Control+Alt+ArrowUp', 'Shift+ArrowDown', 'Alt+Control+ArrowDown', 'Shift+Home']) await ui.keyboard.press(k);
  await ui.waitForTimeout(400);
  ok((await order()).join() === orderK.join() && (await focusId()) === rowsK[1], 'Shift+Up / Down, Ctrl+Up, Alt+Shift+Up, Ctrl+Alt+Up / Down and Shift+Home do nothing: the order stays and the focus stays on the row', { o: await order(), f: await focusId() });
  const onRow = await ui.evaluate(() => { const a = document.activeElement; a.dataset.probe = 'row'; return a.className; }); await ui.keyboard.press('Tab'); const tabbed = await ui.evaluate(() => ({ moved: document.activeElement.dataset.probe !== 'row', body: document.activeElement === document.body }));
  ok(onRow.includes('sf-layer-pick') && tabbed.moved && !tabbed.body, 'Tab leaves the row for the next control (the panel does not trap the focus)', tabbed);
  await blur();

  // ---- interplay with move / resize / style / text, Duplicate, Remove
  const rowsX = (await panel()).rows.map((r) => r.id); const bottomId = rowsX.at(-1); const topId = rowsX[0];
  await ui.click(`${rowSel(bottomId)} .sf-layer-pick`); await ui.waitForTimeout(300);
  const c0 = await ui.evaluate((id) => { const n = [...document.querySelectorAll('.rendered-host .sf-el')].find((x) => x.dataset.id === id); const r = n.getBoundingClientRect(); return [r.left + r.width / 2, r.top + r.height / 2]; }, bottomId);
  // move the bottom element by dragging it where it is the topmost thing at the pointer: first bring it to front
  await op('front');
  const c1 = await ui.evaluate((id) => { const n = [...document.querySelectorAll('.rendered-host .sf-el')].find((x) => x.dataset.id === id); const r = n.getBoundingClientRect(); return [r.left + r.width / 2, r.top + r.height / 2]; }, bottomId);
  await ui.mouse.move(c1[0], c1[1]); await ui.mouse.down(); await ui.mouse.move(c1[0] + 30, c1[1] + 24, { steps: 6 }); await ui.mouse.up(); await ui.waitForTimeout(400);
  const hdl = await ui.evaluate(() => { const e = document.querySelector('.rendered-host .sf-sel .sf-hdl[data-h="se"]').getBoundingClientRect(); return { x: e.left + e.width / 2, y: e.top + e.height / 2 }; });
  await ui.mouse.move(hdl.x, hdl.y); await ui.mouse.down(); await ui.mouse.move(hdl.x + 25, hdl.y + 12, { steps: 6 }); await ui.mouse.up(); await ui.waitForTimeout(400);
  await ui.evaluate(() => document.querySelector('.sf-style-bar [data-ctl="fill"]')?.focus());
  const hasFill = await ui.evaluate(() => !!document.querySelector('.sf-style-bar [data-ctl="fill"]'));
  if (hasFill) { await ui.locator('.sf-style-bar [data-ctl="fill"]').evaluate((el) => { el.value = '#12ab34'; el.dispatchEvent(new Event('input', { bubbles: true })); el.dispatchEvent(new Event('change', { bubbles: true })); }); await ui.waitForTimeout(500); }
  const edited = (await nodes()).find((n) => n.id === bottomId); const others0 = (await nodes()).filter((n) => n.added && n.id !== bottomId);
  const ordBefore = await order();
  await op('back'); await idle(); const after = (await nodes()).find((n) => n.id === bottomId);
  const others1 = (await nodes()).filter((n) => n.added && n.id !== bottomId);
  ok(JSON.stringify(after.box) === JSON.stringify(edited.box) && after.html.replace(/ data-z="\d+"/, '') === edited.html.replace(/ data-z="\d+"/, '') && others0.every((n, i) => JSON.stringify(n.box) === JSON.stringify(others1.find((q) => q.id === n.id).box)), 'an element that was moved, resized and recoloured keeps its place, size and colour when it is reordered, and so do the others', { b: [after.box, edited.box] });
  ok((await order())[0] === bottomId && (await order()).join() !== ordBefore.join(), 'and it is now the lowest');
  // text box
  await add('textbox'); await ui.keyboard.type('Layer text'); await blur();
  p = await panel(); const tbRow = p.rows[0];
  ok(/^TextBox \d+$/.test(tbRow.name) && tbRow.hint === 'Layer text' && tbRow.kind === 'textbox', 'a text box is listed with its text as a hint ("Layer text")', tbRow);
  await add('textbox'); await ui.keyboard.type('first line'); await ui.keyboard.press('Enter'); await ui.keyboard.type('second line'); await blur();
  p = await panel(); ok(p.rows[0].hint === 'first line second line', 'the hint of a two-paragraph text box joins the paragraphs with a space', p.rows[0].hint);
  await ui.click(`${rowSel(p.rows[0].id)} .sf-layer-pick`); await ui.waitForTimeout(250); await ui.keyboard.press('Delete'); await ui.waitForTimeout(200); // (Delete typed in the panel does nothing: remove it with the button)
  await ui.click('.sf-add-rm'); await idle();
  await add('textbox'); await ui.keyboard.type('x'.repeat(40)); await blur();
  p = await panel(); ok(p.rows[0].hint === `${'x'.repeat(28)}…`, 'a long text is cut after 28 characters with an ellipsis', p.rows[0].hint);
  await ui.click(`${rowSel(p.rows[0].id)} .sf-layer-pick`); await ui.waitForTimeout(250); await ui.click('.sf-add-rm'); await idle();
  p = await panel();
  await ui.click(`${rowSel(tbRow.id)} .sf-layer-pick`); await ui.waitForTimeout(300); await op('back'); await idle();
  const tbN = (await nodes()).find((n) => n.id === tbRow.id); p = await panel();
  ok((await order())[0] === tbRow.id && tbN.html.includes('Layer text') && p.rows.at(-1).id === tbRow.id && p.rows.at(-1).hint === 'Layer text', 'a text box sent to the back keeps its text, in the drawing and in the list');
  // a text box that is being edited keeps what was typed when a button of the panel reorders it
  await add('textbox'); await ui.keyboard.type('typed during the reorder');
  const editing = await ui.evaluate(() => document.querySelectorAll('.sf-text-free').length);
  await ui.evaluate(() => document.querySelector('.sf-layer-op[data-op="back"]').click()); await idle(); // (a script click: a real click would first move the focus, which already ends the edit by itself)
  const kept = (await nodes()).find((n) => n.id === (p.rows[0] && undefined) || n.html.includes('typed during the reorder'));
  p = await panel(); await blur();
  ok(editing === 1 && kept && p.rows.at(-1).hint.startsWith('typed during the reorder') && (await order())[0] === p.rows.at(-1).id, 'a text box that is still being edited is reordered by a button of the panel without losing the text typed so far', { editing, hint: p.rows.at(-1).hint });
  await ui.click(`${rowSel(p.rows.at(-1).id)} .sf-layer-pick`); await ui.waitForTimeout(250); await ui.click('.sf-add-rm'); await idle();
  // icon
  await ui.click('.sf-lib-toggle'); await ui.waitForSelector('.sf-lib-tile'); await ui.click('.sf-lib-tile >> nth=0'); await idle();
  p = await panel(); ok(p.rows[0].kind === 'icon' && p.rows.length === 5 && p.rows[0].selected && p.count === '5 layers', 'an icon is listed too ("5 layers"), on top and selected', p.rows[0]);
  await op('backward'); p = await panel(); ok(p.rows[1].kind === 'icon', 'an icon can be sent backward like any other element', p.rows.map((r) => r.kind));
  // duplicate goes on top
  await ui.click('.sf-add-sh[data-shape="rect"]'); await idle(); const rectId = await selId();
  await ui.click(`${rowSel(rectId)} .sf-layer-pick`); await ui.waitForTimeout(250); await op('back');
  await ui.click('.sf-add-dup'); await idle(); p = await panel(); const dupId = await selId();
  ok(p.rows[0].id === dupId && p.rows.at(-1).id === rectId && /^Duplicated/.test(await status()), 'Duplicate puts the copy on top of every element, even when its original is at the bottom');
  // remove keeps the others' order
  const beforeRm = (await panel()).rows.map((r) => r.id); await ui.click(`${rowSel(beforeRm[2])} .sf-layer-pick`); await ui.waitForTimeout(250); await ui.click('.sf-add-rm'); await idle();
  ok((await panel()).rows.map((r) => r.id).join() === beforeRm.filter((x, i) => i !== 2).join() && (await order()).join() === beforeRm.filter((x, i) => i !== 2).reverse().join(), 'Remove drops its row and leaves the others in their order');
  // empty text box being left is removed from the list too
  await add('textbox'); const rowsBeforeEmpty = (await panel()).rows.length; await ui.click(`${rowSel((await panel()).rows[1].id)} .sf-layer-pick`); await ui.waitForTimeout(900);
  ok((await panel()).rows.length === rowsBeforeEmpty - 1 && (await ui.evaluate(() => document.querySelectorAll('.sf-text-free').length)) === 0, 'choosing another layer while an empty new text box is being edited removes the empty box (as clicking away does) and its row goes with it');

  // ---- what the page does at the moment a redraw starts (read in the same tick as the click: the start of a draw is synchronous)
  await ui.click(`${rowSel((await panel()).rows[1].id)} .sf-layer-pick`); await ui.waitForTimeout(250);
  const mid = await ui.evaluate(() => { const fr = document.querySelector('.sf-frame'); const h0 = fr.offsetHeight; const b = document.querySelector('.sf-layer-op[data-op="front"]'); const lay0 = document.querySelector('.sf-layers').getBoundingClientRect().top; b.click(); return { h0, h1: fr.offsetHeight, spinner: !!fr.querySelector('.status'), ops: [...document.querySelectorAll('.sf-layer-op')].map((x) => x.disabled), lay0, lay1: document.querySelector('.sf-layers').getBoundingClientRect().top, mh: fr.style.minHeight }; });
  ok(mid.spinner && mid.h0 > 150 && Math.abs(mid.h1 - mid.h0) <= 1 && mid.mh === `${mid.h0}px` && Math.abs(mid.lay1 - mid.lay0) < 30, 'while the slide is drawn again it keeps its height, so the panel under it moves by at most one status line (the status text is cleared for the moment; without the held height it would move by the whole slide)', mid);
  ok(mid.ops.length === 4 && mid.ops.every(Boolean), 'and all four buttons are off from the moment the redraw starts', mid.ops);
  await idle();
  ok((await ui.evaluate(() => document.querySelector('.sf-frame').style.minHeight)) === '', 'the held height is released when the slide is drawn');
  // ---- other slides
  const lastOrder = (await panel()).rows.map((r) => r.id).join(); const n1 = (await panel()).rows.length;
  await ui.click('.rendered .film-item >> nth=1'); await idle();
  p = await panel(); ok(p.hidden && p.rows.length === 0, 'another slide with no element of its own: the panel is hidden and empty (no row of slide 1 is left over)');
  const swSync = await ui.evaluate(() => { document.querySelectorAll('.rendered .film-item')[0].click(); return { rows: document.querySelectorAll('.sf-layer').length, hidden: document.querySelector('.sf-layers').hidden }; });
  await idle();
  const swBack = await ui.evaluate(() => { document.querySelectorAll('.rendered .film-item')[1].click(); return { rows: document.querySelectorAll('.sf-layer').length, hidden: document.querySelector('.sf-layers').hidden }; });
  ok(swBack.rows === 0 && swBack.hidden, 'at the moment another slide starts to be drawn the old slide\'s rows are already gone (not left over while it renders)', { swSync, swBack });
  await idle();
  await add('ellipse'); p = await panel(); ok(p.count === '1 layer' && p.rows.length === 1, 'one element: the count reads "1 layer"', p.count);
  await add('line'); p = await panel();
  ok(p.rows.length === 2 && /^Straight Connector/.test(p.rows[0].name) && /^Oval/.test(p.rows[1].name), 'slide 2 has its own two layers', names(p));
  await ui.click(`${rowSel(p.rows[1].id)} .sf-layer-pick`); await ui.waitForTimeout(300); await op('front'); const s2 = (await panel()).rows.map((r) => r.id).join();
  await ui.click('.rendered .film-item >> nth=0'); await idle(); p = await panel();
  ok(p.rows.length === n1 && p.rows.map((r) => r.id).join() === lastOrder, 'back on slide 1 the layers are exactly as left (slide 2\'s reorder did not touch them)', { got: p.rows.map((r) => r.id), want: lastOrder });
  await ui.click('.rendered .film-item >> nth=1'); await idle(); p = await panel();
  const s2ids = s2.split(','); const domS2 = await ui.evaluate((ids) => [...document.querySelectorAll('.rendered-host .sf-slide .sf-el')].map((n) => n.dataset.id).filter((id) => ids.includes(id)), s2ids);
  ok(p.rows.map((r) => r.id).join() === s2 && domS2.join() === s2ids.slice().reverse().join(), 'and slide 2 keeps its own order too (list and drawing)', { rows: p.rows.map((r) => r.id), domS2 });
  await ui.click('.rendered .film-item >> nth=0'); await idle();
  // the tab changes and comes back
  await ui.click('role=tab[name="Slides"]'); await ui.waitForTimeout(200); await ui.click('role=tab[name="Rendered"]'); await idle(); p = await panel();
  ok(p.rows.map((r) => r.id).join() === lastOrder, 'switching to another tab and back keeps the order');

  // ---- nothing of the file changed, nothing stored, nothing fetched
  ok((await fileNow()) === fileSnap, 'after everything, the file\'s own elements are drawn exactly as at the start (markup, position, z)', null);
  ok(requests.every((u) => u.startsWith(BASE) || u.startsWith('data:') || u.startsWith('blob:')), 'no request left the page', requests.filter((u) => !(u.startsWith(BASE) || u.startsWith('data:') || u.startsWith('blob:'))).slice(0, 3));
  ok(same(await store(), store0), 'the order is kept in memory only: localStorage, sessionStorage and IndexedDB are exactly as before all of it');
  await ui.close();
}

// ======================================================================================================
section('Layers on a phone (390 x 844, touch)');
{
  const mctx = await browser.newContext({ viewport: { width: 390, height: 844 }, hasTouch: true, isMobile: true, deviceScaleFactor: 2 });
  const ui = await mctx.newPage(); watch(ui, 'phone: ');
  await openRendered(ui, 'Phone layers', BARE);
  const idle = async () => { await ui.waitForTimeout(700); await ui.waitForFunction(() => !document.querySelector('.sf-frame .status') && document.querySelector('.rendered-host .sf-slide') && !document.querySelector('.sf-add-tb').disabled); };
  await idle();
  const fileIds = await ui.evaluate(() => [...document.querySelectorAll('.rendered-host .sf-slide .sf-el')].map((n) => n.dataset.id));
  const order = () => ui.evaluate((fileIds) => [...document.querySelectorAll('.rendered-host .sf-slide .sf-el')].map((n) => n.dataset.id).filter((id) => !fileIds.includes(id)), fileIds);
  const rows = () => ui.evaluate(() => [...document.querySelectorAll('.sf-layer')].map((r) => r.dataset.id));
  await ui.evaluate(() => document.querySelector('.sf-add').scrollIntoView({ block: 'start' }));
  for (const k of ['rect', 'ellipse', 'roundRect']) { await ui.tap(`.sf-add-sh[data-shape="${k}"]`); await idle(); }
  const g = await ui.evaluate(() => { const p = document.querySelector('.sf-layers'); const bs = [...p.querySelectorAll('.sf-layer-op')].map((b) => { const r = b.getBoundingClientRect(); return [Math.round(r.width), Math.round(r.height)]; }); const rr = [...p.querySelectorAll('.sf-layer')].map((r) => { const q = r.getBoundingClientRect(); return [Math.round(q.width), Math.round(q.height)]; }); const gr = [...p.querySelectorAll('.sf-layer-grip')].map((r) => { const q = r.getBoundingClientRect(); return [Math.round(q.width), Math.round(q.height)]; }); const pr = p.getBoundingClientRect(); return { sw: document.documentElement.scrollWidth, cw: document.documentElement.clientWidth, panel: [Math.round(pr.left), Math.round(pr.right)], bs, rr, gr, hidden: p.hidden }; });
  ok(!g.hidden && g.sw === g.cw && g.panel[0] >= 0 && g.panel[1] <= g.cw, 'on a phone the panel fits the screen (no sideways scroll)', g);
  ok(g.bs.length === 4 && g.bs.every(([w, h]) => h >= 40 && w >= 44) && g.rr.every(([w, h]) => h >= 44) && g.gr.every(([w, h]) => w >= 40 && h >= 44), 'the buttons, rows and grips are finger-sized (buttons at least 40 px high, rows 44 px, grips 40 px wide)', g);
  const r0 = await rows(); const o0 = await order();
  await ui.evaluate(() => document.querySelector('.sf-layers').scrollIntoView({ block: 'center' }));
  await ui.tap('.sf-layer-op[data-op="back"]'); await idle();
  ok((await order())[0] === o0[2] && (await rows()).at(-1) === o0[2], 'a tap on Send to back sends the selected (newest) element to the bottom', { o: await order(), r: await rows() });
  await ui.evaluate(() => document.querySelector('.sf-layers').scrollIntoView({ block: 'center' }));
  const target = (await rows())[0]; await ui.tap(`.sf-layer[data-id="${target}"] .sf-layer-pick`); await ui.waitForTimeout(300);
  ok(await ui.evaluate((id) => document.querySelector('.rendered-host .sf-sel')?.dataset.for === id, target), 'a tap on a row selects that element');
  // touch drag of the last row's grip to the top, with the real touch events
  const cdp = await mctx.newCDPSession(ui);
  const pt = (id, where) => ui.evaluate(({ id, where }) => { const row = document.querySelector(`.sf-layer[data-id="${id}"]`); const r = (where === 'grip' ? row.querySelector('.sf-layer-grip') : row).getBoundingClientRect(); return { x: r.left + r.width / 2, y: where === 'top' ? r.top + 3 : r.top + r.height / 2 }; }, { id, where });
  const rr0 = await rows(); const moving = rr0.at(-1); const scrolled = () => ui.evaluate(() => [document.scrollingElement, document.querySelector('.modal'), document.querySelector('.stage-wrap'), document.querySelector('.sf-layer-list')].reduce((a, n) => a + (n ? n.scrollTop : 0), 0)); const sy0 = await scrolled();
  const from = await pt(moving, 'grip'); const to = await pt(rr0[0], 'top');
  await cdp.send('Input.dispatchTouchEvent', { type: 'touchStart', touchPoints: [{ x: from.x, y: from.y }] });
  for (let i = 1; i <= 8; i++) await cdp.send('Input.dispatchTouchEvent', { type: 'touchMove', touchPoints: [{ x: from.x, y: from.y + (to.y - from.y) * i / 8 }] });
  await cdp.send('Input.dispatchTouchEvent', { type: 'touchEnd', touchPoints: [] }); await idle();
  const rr1 = await rows(); const sy1 = await scrolled();
  ok(rr1[0] === moving && rr1.length === 3 && (await order()).at(-1) === moving, 'a finger drag on the grip moves the layer (here from the bottom to the top)', { rr0, rr1 });
  ok(Math.abs(sy1 - sy0) < 3, 'and the page did not scroll under the finger (the grip owns the gesture)', [sy0, sy1]);
  // a swipe on the list's name part scrolls the page / list, and does not reorder
  const nm = await pt(rr1[1], 'row'); const before = await rows();
  await cdp.send('Input.dispatchTouchEvent', { type: 'touchStart', touchPoints: [{ x: nm.x + 40, y: nm.y }] });
  for (let i = 1; i <= 6; i++) await cdp.send('Input.dispatchTouchEvent', { type: 'touchMove', touchPoints: [{ x: nm.x + 40, y: nm.y - i * 25 }] });
  await cdp.send('Input.dispatchTouchEvent', { type: 'touchEnd', touchPoints: [] }); await ui.waitForTimeout(500);
  ok((await rows()).join() === before.join(), 'a swipe on a row\'s name does not reorder anything (only the grip drags)');
  await mctx.close();
}

// ======================================================================================================
section('page health');
ok(consoleErrors.length === 0, 'no console errors / CSP violations during the run', consoleErrors.slice(0, 5));

await browser.close(); server.close();
console.log(`\n${pass} passed, ${fail} failed`);
process.exit(fail ? 1 : 0);
