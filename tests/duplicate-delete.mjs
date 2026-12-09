// Phase 3.2.7-D tests: Duplicate and Delete of the elements made in the preview (text boxes, shapes, icons). Run: node tests/duplicate-delete.mjs
// Same setup as tests/selection.mjs and tests/elements.mjs: headless Chromium (playwright) against the app served with the real vercel.json headers (CSP enforced).
// Fixture: tests/fixtures/p321-selection.pptx (960 x 540 pt slide: 1 pt = 1 px at scale 1; the dialog draws it at about 0.575).
// Parts: (1) edit-state.duplicateAdded in Node; (2) static guards; (3) the real modules in the page: copies equal their originals, the PPTX and its elements are never touched; (4) the real UI on a desktop screen with the
// real mouse and keyboard: buttons, shortcuts, selection, what the shortcuts must NOT do (typing, fields, drags, other modifiers, the file's own elements); (5) a phone (touch); (6) page health.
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
const ok = (c, msg, extra) => { if (c) { pass++; console.log('  ok   ' + msg); } else { fail++; console.log('FAIL   ' + msg + (extra !== undefined ? '  -> ' + JSON.stringify(extra).slice(0, 600) : '')); } };
const section = (t) => console.log('\n# ' + t);
const near = (a, b, e) => Math.abs(a - b) <= e;
const SEL = path.join(ROOT, 'tests/fixtures/p321-selection.pptx');
const firstDiff = (a, b) => { let i = 0; while (i < a.length && a[i] === b[i]) i++; return i === a.length && i === b.length ? null : { at: i, a: a.slice(Math.max(0, i - 60), i + 80), b: b.slice(Math.max(0, i - 60), i + 80) }; };
const b64 = (f) => readFileSync(f).toString('base64');
const read = (f) => readFileSync(path.join(ROOT, f), 'utf8');
const imp = (f) => import(pathToFileURL(path.join(ROOT, f)).href);

const { createEditState } = await imp('js/model/edit-state.js');
const { ICONS } = await imp('js/data/icon-library.js');
const W = 12192000; const H = 6858000; const D = Math.round(Math.min(W, H) * 0.04); // the slide of the mock scene, and the offset of a copy: 4% of the shorter side (21.6 pt)

// ======================================================================================================
section('edit-state.duplicateAdded (no browser)');
{
  const sc = { byId: new Map([['p#1', {}], ['p#4', {}]]), part: 'p', width: W, height: H };
  const es = createEditState(); const house = ICONS.find((i) => i.id === 'check-double');
  const tb = es.addElement(sc, 'textbox'); es.setAddedText(tb.id, ['Hello', 'مرحبا']);
  const kinds = ['rect', 'roundRect', 'ellipse', 'line', 'arrow'].map((k) => es.addElement(sc, k));
  const ic = es.addIcon(sc, { id: house.id, label: house.label, vb: house.vb, d: house.d });
  const all = [tb, ...kinds, ic];
  const before = JSON.stringify(es.listAdded()); const v0 = es.version;
  const res = all.map((a) => es.duplicateAdded(sc, a.id));
  ok(res.every((r) => r.ok) && res.every((r, k) => r.from === all[k].id), 'every kind can be duplicated: a text box, the five shapes and an icon');
  ok(new Set([...all.map((a) => a.id), ...res.map((r) => r.id)]).size === 14 && res.every((r) => /^p#\d+$/.test(r.id)) && res.every((r, k) => Number(r.id.split('#')[1]) > Number(all.at(-1).id.split('#')[1]) + k - 1), 'copies get new ids above every id in use (never reused, never equal to the original\'s)', res.map((r) => r.id));
  const A = es.listAdded();
  ok(JSON.stringify(A.slice(0, 7)) === before, 'the originals are exactly as they were (every field of every record)');
  ok(A.length === 14 && es.version > v0, 'seven new records; the content version moved (a change was made)');
  const cp = res.map((r) => es.getAdded(r.id));
  ok(cp.every((c, k) => c.kind === all[k].box.kind && c.part === 'p' && c.xmlId === Number(res[k].id.split('#')[1])), 'a copy has its original\'s kind, the same slide part and its own xml id');
  ok(cp.every((c, k) => c.x === all[k].box.x + D && c.y === all[k].box.y + D && c.w === all[k].box.w && c.h === all[k].box.h) && res.every((r) => r.offset.dx === D && r.offset.dy === D), `a copy is the same size, ${D} EMU (4% of the shorter side, 21.6 pt) down and to the right`, cp.map((c, k) => [c.x - all[k].box.x, c.y - all[k].box.y]));
  ok(cp[0].paras.length === 2 && cp[0].paras[0].text === 'Hello' && cp[0].paras[1].text === 'مرحبا' && cp[0].paras[1].rtl === true && cp[0].paras !== es.getAdded(tb.id).paras, 'a text box copy has the text, with the direction of each paragraph');
  ok(cp[6].icon === 'check-double' && cp[6].label === house.label && cp[6].d === house.d && cp[6].vb.join() === house.vb.join(), 'an icon copy has the same icon: id, label, view box and path');
  const names = A.map((a) => a.name);
  ok(new Set(names).size === 14 && cp.every((c, k) => c.name === `${k === 6 ? house.label : { textbox: 'TextBox', rect: 'Rectangle', roundRect: 'Rounded Rectangle', ellipse: 'Oval', line: 'Straight Connector', arrow: 'Straight Arrow Connector' }[c.kind]} ${c.xmlId - 1}`), 'names are unique and follow the rule of new elements ("Label n", n = xml id - 1)', names);
  // independence
  es.setAddedText(res[0].id, ['changed']); const o = es.getAdded(tb.id); ok(o.paras.length === 2 && o.paras[0].text === 'Hello', 'changing the copy\'s text does not change the original\'s');
  const g = es.getAdded(res[6].id); g.vb[0] = 1; g.d = 'x'; g.paras = null; ok(es.getAdded(res[6].id).vb[0] === house.vb[0] && es.getAdded(res[6].id).d === house.d, 'the records handed out are copies');
  ok(es.removeAdded(tb.id) && es.isAdded(res[0].id) && es.getAdded(res[0].id).paras[0].text === 'changed', 'removing the original leaves the copy');
  ok(es.removeAdded(res[1].id) && es.isAdded(kinds[0].id), 'removing a copy leaves its original');
  // duplicating a duplicate
  const c2 = es.duplicateAdded(sc, res[2].id); const c3 = es.duplicateAdded(sc, c2.id);
  ok(c2.ok && c3.ok && c3.box.x === es.getAdded(res[2].id).x + 2 * D && c3.box.y === es.getAdded(res[2].id).y + 2 * D && c3.from === c2.id, 'a copy of a copy goes a further step down and right, and says which element it was made from');
  // the slide's edge
  const small = { ...sc, width: es.getAdded(kinds[0].id).x + es.getAdded(kinds[0].id).w + 100, height: H };
  const r1 = es.duplicateAdded(small, kinds[0].id); ok(r1.ok && r1.offset.dx === -D && r1.offset.dy === D && r1.box.x === es.getAdded(kinds[0].id).x - D, 'at the right edge of the slide the copy goes left instead (and still down)', r1.offset);
  const small2 = { ...sc, width: W, height: es.getAdded(kinds[0].id).y + es.getAdded(kinds[0].id).h + 100 };
  const dd = Math.round(Math.min(small2.width, small2.height) * 0.04); const r2 = es.duplicateAdded(small2, kinds[0].id); ok(r2.ok && r2.offset.dx === dd && r2.offset.dy === -dd, 'at the bottom edge it goes up instead (and still right)', r2.offset);
  // refusals change nothing
  const snap = JSON.stringify(es.listAdded()); const v1 = es.version;
  const blank = es.addElement(sc, 'textbox'); const v2 = es.version; const snap2 = JSON.stringify(es.listAdded());
  const refused = [es.duplicateAdded(sc, 'p#1'), es.duplicateAdded(sc, 'p#999'), es.duplicateAdded(sc, undefined), es.duplicateAdded(sc, null), es.duplicateAdded(sc, 'p#4'), es.duplicateAdded({ ...sc, part: 'other' }, kinds[0].id), es.duplicateAdded(null, kinds[0].id), es.duplicateAdded({ ...sc, width: 0 }, kinds[0].id), es.duplicateAdded({ part: 'p', width: W }, kinds[0].id), es.duplicateAdded(sc, blank.id)];
  ok(refused.map((r) => r.ok === false && r.reason).join() === 'not-added,not-added,not-added,not-added,not-added,wrong-slide,no-slide,no-slide,no-slide,empty-text-box' && JSON.stringify(es.listAdded()) === snap2 && es.version === v2 && v1 !== v2, 'refused with a reason and NOTHING changed: an element of the file (p#1, p#4), an unknown id, no id, another slide, no slide, a text box with no text', refused.map((r) => r.reason));
  es.setAddedText(blank.id, ['   ']); ok(es.duplicateAdded(sc, blank.id).reason === 'empty-text-box', 'a text box with only white space is empty too');
  es.setAddedText(blank.id, ['x']); ok(es.duplicateAdded(sc, blank.id).ok, 'with text it can be duplicated');
  // the file's elements: a duplicate does not create or change any edit of an element of the file
  ok(es.has('p#1') === false && es.has('p#4') === false && es.list().length === 0 && es.listResizes().length === 0 && es.listTexts().length === 0 && es.listStyles().length === 0, 'no move, resize, text or style record exists for any element after all this (the file\'s elements have none)');
  es.clear(); ok(es.listAdded().length === 0, 'clear() drops copies too');
  // deleting
  const e2 = createEditState(); const a1 = e2.addElement(sc, 'rect'); const d1 = e2.duplicateAdded(sc, a1.id);
  ok(e2.removeAdded(d1.id) === true && e2.removeAdded(d1.id) === false && e2.removeAdded('p#1') === false && e2.removeAdded(undefined) === false && e2.isAdded(a1.id), 'removeAdded: true once, false for a second time, for an element of the file and for nothing; the other element stays');
}

// ======================================================================================================
section('static guards: one implementation, no second copy of anything');
{
  const strip = (s) => s.replace(/\/\*[\s\S]*?\*\//g, '').replace(/^\s*\/\/.*$/gm, '').replace(/\s\/\/ .*$/gm, '');
  const rd = strip(read('js/ui/rendered.js')); const es = strip(read('js/model/edit-state.js'));
  ok((es.match(/duplicateAdded\(scene, id\) \{/g) || []).length === 1 && (rd.match(/edits\.duplicateElement\(/g) || []).length === 1 && !/edits\.duplicateAdded\(/.test(rd), 'the copy of an element made in the preview is made in exactly one place (edit-state.duplicateAdded) and the page calls ONE function, edit-state.duplicateElement, from exactly one place (Native N4: it also copies the file\'s own elements)');
  ok((rd.match(/edits\.removeAdded\(/g) || []).length === 2 && /function removeSelected/.test(rd) && !/removeAdded\([^)]*\)[^;]*removeAdded/.test(rd), 'removal still goes through edit-state.removeAdded (the Remove button and the keys share removeSelected)');
  ok(/dupBtn[^;]*duplicateSelected\(\)/.test(rd) && /removeBtn[^;]*removeSelected\(\)/.test(rd) && /if \(dup\) \{ if \(!e\.repeat\) duplicateSelected\(\); return; \}/.test(rd) && /removeSelected\(\);\s*\}/.test(rd), 'the buttons and the keys call the same two functions (duplicateSelected, removeSelected)');
  ok((rd.match(/document\.addEventListener\('keydown', onKey\)/g) || []).length === 1 && (rd.match(/document\.removeEventListener\('keydown', onKey\)/g) || []).length === 1, 'one keydown listener on the document, removed when the panel is disposed');
  ok(/e\.defaultPrevented/.test(rd) && /e\.isComposing/.test(rd) && /sel\.editing != null/.test(rd) && /pressing/.test(rd) && /input, textarea, select, \[contenteditable\], \.sf-lib, \.sf-style-bar/.test(rd) && /e\.repeat/.test(rd) && /KeyD/.test(rd), 'the key handler checks: already handled, composing, text being edited, a pointer down, fields (inputs, textareas, selects, contenteditable; the library panel and the style bar), key repeat, the D key by code');
  ok(!/innerHTML|outerHTML|insertAdjacentHTML|localStorage|sessionStorage|indexedDB|fetch\(/.test(rd.split('function duplicateSelected')[1].split('// A press in the panel')[0]), 'the new page code builds no HTML and uses no storage or network');
  ok(!/\bimport\b[^\n]*(selection|render|style-bar)/.test(es) && /^import .*'\.\/textbox\.js'/m.test(read('js/model/edit-state.js')), 'edit-state imports nothing new (it still knows nothing of the page)');
  const dupSrc = es.split('duplicateAdded(scene, id) {')[1].split('\n    },')[0];
  ok(/makeAdded\(/.test(dupSrc) && !/added\.set\(/.test(dupSrc) && !/xmlId =/.test(dupSrc), 'the copy is made by makeAdded (the id and name rules of every new element), not by a second implementation');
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

section('the real modules in the page: copies equal their originals; the PPTX and the file\'s elements are never touched');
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
    const draw = async () => { ctl?.dispose(); const sc = await scene.buildScene(parsed, 0, { added: es.addedFor(part) }); host.replaceChildren(); const h = await rn.renderSlide(sc, host, { width: 960 }); ctl = sel.attachSelection(h, sc, { edits: es }); return { sc, h }; }; // (the controller draws the committed moves and resizes, as the page does)
    const norm = (n) => { const c = n.cloneNode(true); return c.innerHTML.replace(/(id|clip-path|fill|stroke|mask|filter)="[^"]*url\(#[^)]*\)[^"]*"/g, '').replace(/ id="[^"]*"/g, '').replace(/url\(#[^)]*\)/g, 'url(#)').replace(/blob:[^"')]+/g, 'blob:'); };
    const fileNodes = (sc) => [...host.querySelectorAll('.sf-el')].filter((n) => !sc.byId.get(n.dataset.id)?.added).map((n) => n.outerHTML.replace(/ id="[^"]*"/g, '').replace(/url\(#[^)]*\)/g, 'url(#)').replace(/blob:[^"')]+/g, 'blob:').replace(/ ?(touch-action: none;|cursor: move;)/g, ''));
    let { sc } = await draw(); const fileIds = sc.elements.filter((e) => !e.added).map((e) => e.id);
    const first = fileIds[0];
    const mv = es.commit(sc, first, 15, 9); // an edit of an element of the FILE: it must survive everything below
    ({ sc } = await draw()); const fileHtml0 = fileNodes(sc); const fileMove0 = JSON.stringify(es.get(first)); const listMoves0 = JSON.stringify(es.list());
    const mk = [es.addElement(sc, 'textbox'), es.addElement(sc, 'rect'), es.addElement(sc, 'roundRect'), es.addElement(sc, 'ellipse'), es.addElement(sc, 'line'), es.addElement(sc, 'arrow'), es.addIcon(sc, icons[0]), es.addIcon(sc, icons[1])];
    es.setAddedText(mk[0].id, ['Hello world', 'مرحبا بالعالم']);
    ({ sc } = await draw());
    const styled = [es.commitStyle(sc, mk[0].id, { fill: { hex: '#00aa00' }, text: { color: '#ff0000', size: 31, b: true } }), es.commitStyle(sc, mk[1].id, { fill: { hex: '#123456' }, line: { hex: '#abcdef' } }), es.commitStyle(sc, mk[3].id, { fill: { hex: '#654321' } }), es.commitStyle(sc, mk[6].id, { fill: { hex: '#ff8800' } })];
    // move and resize: the copy must be made from the frame the element has NOW
    const mvd = [es.commit(sc, mk[1].id, 40, 25), es.commit(sc, mk[3].id, -30, 10), es.commit(sc, mk[6].id, 12, 0)];
    ({ sc } = await draw());
    const nat = (id) => { const e = sc.byId.get(id); return { w: e.world.w, h: e.world.h }; };
    const rz = [es.commitResize(sc, mk[1].id, { w: nat(mk[1].id).w / 12700 * 1.5, h: nat(mk[1].id).h / 12700 * 0.8, tx: 0, ty: 0 }), es.commitResize(sc, mk[6].id, { w: nat(mk[6].id).w / 12700 * 2, h: nat(mk[6].id).h / 12700 * 2, tx: 5, ty: -4 })];
    const recs = (id) => ({ get: es.get(id), rz: es.getResize(id), st: es.getStyle(id), fr: es.frame(id) });
    const info = async () => { const r = await draw(); sc = r.sc; const out = {}; for (const n of host.querySelectorAll('.sf-el')) { const e = sc.byId.get(n.dataset.id); if (!e || !e.added) continue; const b = n.getBoundingClientRect(); out[e.id] = { name: e.name, kind: e.added, box: [b.left, b.top, b.width, b.height], html: norm(n), text: n.textContent }; } return out; };
    const I0 = await info();
    const fileHtml1 = fileNodes(sc);
    const dup = mk.map((a) => es.duplicateAdded(sc, a.id)); const dups = dup.map((d) => d.id);
    const I1 = await info();
    const rows = mk.map((a, k) => { const o = I1[a.id]; const c = I1[dup[k].id]; const orig0 = I0[a.id]; return { kind: o.kind, sameOrig: JSON.stringify(orig0.box) === JSON.stringify(o.box) && orig0.html === o.html, resized: !!es.getResize(a.id), sameHtml: o.html === c.html, sameText: o.text === c.text, size: [c.box[2] - o.box[2], c.box[3] - o.box[3]], off: [c.box[0] - o.box[0], c.box[1] - o.box[1]], copyRecs: { mv: !!es.get(dup[k].id), rz: !!es.getResize(dup[k].id) }, styleSame: JSON.stringify({ ...es.getStyle(a.id), id: 0 }) === JSON.stringify({ ...es.getStyle(dup[k].id), id: 0 }) }; });
    const moved = { frame1: es.frame(mk[1].id), frame6: es.frame(mk[6].id), rec1: es.getAdded(dup[1].id), rec6: es.getAdded(dup[6].id) };
    // delete: the copies, then the originals
    const removedCopies = dups.map((d) => es.removeAdded(d)); const I2 = await info();
    const afterCopies = Object.keys(I2).length === mk.length && mk.every((a) => I2[a.id] && I2[a.id].html === I0[a.id].html && JSON.stringify(I2[a.id].box) === JSON.stringify(I0[a.id].box));
    const stylesAfterCopies = es.listStyles().length; const resizesAfterCopies = es.listResizes().length;
    const removedOrig = mk.map((a) => es.removeAdded(a.id)); const I3 = await info();
    const fileHtml2 = fileNodes(sc);
    // a chain of duplicates
    const base = es.addElement(sc, 'rect'); let cur = base.id; const chain = [cur]; ({ sc } = await draw());
    for (let i = 0; i < 150; i++) { const r = es.duplicateAdded(sc, cur); if (!r.ok) break; cur = r.id; chain.push(cur); if (i % 10 === 0) ({ sc } = await draw()); }
    ({ sc } = await draw());
    const names = es.addedFor(part).map((r) => r.name); const idsN = es.addedFor(part).map((r) => r.id);
    const drawn = sc.elements.filter((e) => e.added).length; const domN = host.querySelectorAll('.sf-el').length;
    const zip1 = await zipKey(parsed.zip);
    ctl?.dispose(); host.remove();
    return {
      mvOk: mv.ok, styledOk: styled.every((s) => s.ok), styledWhy: styled.map((s) => s.ok || s.reason), mvdOk: mvd.every((s) => s.ok), rzOk: rz.every((s) => s.ok), dupOk: dup.every((d) => d.ok), rows, removedCopies, afterCopies, removedOrig, I3n: Object.keys(I3).length, stylesAfterCopies, resizesAfterCopies, stylesNow: es.listStyles().length,
      fileSame1: JSON.stringify(fileHtml0) === JSON.stringify(fileHtml1), fileSame2: JSON.stringify(fileHtml0) === JSON.stringify(fileHtml2), fileN: fileHtml0.length, fileD: [fileHtml0.join('\n'), fileHtml1.join('\n'), fileHtml2.join('\n')], fileMoveSame: JSON.stringify(es.get(first)) === fileMove0 && JSON.stringify(es.list()) === listMoves0,
      zipSame: zip0 === zip1 && zip0.includes('ppt/slides/'), chain: { n: chain.length, uniq: new Set(chain).size, namesUniq: new Set(names).size === names.length, idsUniq: new Set(idsN).size === idsN.length, drawn, domN },
      moved: { x1: moved.frame1 && [moved.frame1.x, moved.frame1.y, moved.frame1.w, moved.frame1.h], r1: [moved.rec1.x, moved.rec1.y, moved.rec1.w, moved.rec1.h], x6: moved.frame6 && [moved.frame6.x, moved.frame6.y, moved.frame6.w, moved.frame6.h], r6: [moved.rec6.x, moved.rec6.y, moved.rec6.w, moved.rec6.h], o1: es.getAdded(mk[1].id) && [es.getAdded(mk[1].id).x, es.getAdded(mk[1].id).y, es.getAdded(mk[1].id).w, es.getAdded(mk[1].id).h] },
    };
  }, { b64: b64(SEL), icons: [ICONS.find((i) => i.id === 'house'), ICONS.find((i) => i.id === 'check-double')].map((i) => ({ id: i.id, label: i.label, vb: i.vb, d: i.d })) });
  ok(m.mvOk && m.styledOk && m.mvdOk && m.rzOk && m.dupOk, 'setup: an edit of a file element, styles, moves and resizes of added elements, and a duplicate of each of eight elements all succeeded', m);
  ok(m.rows.every((r) => r.sameOrig), 'duplicating changes nothing about the originals: each is drawn exactly as before (same box, same inner markup)', m.rows.map((r) => r.sameOrig));
  ok(m.rows.every((r) => r.sameText && (r.resized || r.sameHtml)) && m.rows.filter((r) => r.resized).length === 2, 'each copy is drawn exactly like its original (same inner markup and text: shape, fill, outline, text, text style, icon path and colour), for a text box with two paragraphs, a rectangle, a rounded rectangle, an oval, a line, an arrow and two icons (the two resized originals are drawn by scaling the file-size drawing, so their markup is the unresized one; theirs is compared by size and place below)', m.rows.map((r) => [r.kind, r.resized, r.sameHtml, r.sameText]));
  ok(m.rows.every((r) => near(r.size[0], 0, 0.6) && near(r.size[1], 0, 0.6)), 'each copy has its original\'s size as drawn (also after a resize of the original; the outline of a resized shape is scaled with it, a hair of difference)', m.rows.map((r) => r.size));
  ok(m.rows.every((r) => near(r.off[0], 21.6, 0.7) && near(r.off[1], 21.6, 0.7)), 'each copy sits 21.6 pt right and 21.6 pt down of its original AS DRAWN (also after a move and a resize of the original)', m.rows.map((r) => r.off));
  ok(m.rows.every((r) => !r.copyRecs.mv && !r.copyRecs.rz), 'a copy has no move or resize record: its record IS its frame');
  ok(m.rows.slice(0, 4).every((r) => r.styleSame) && m.rows[6].styleSame, 'the committed style (fill, outline, text style) is copied to the copy as an independent record', m.rows.map((r) => r.styleSame));
  ok(m.removedCopies.every(Boolean) && m.afterCopies && m.stylesAfterCopies === 4 && m.resizesAfterCopies === 2, 'deleting the copies leaves the originals exactly as they were, with their own styles (4) and resizes (2)', { a: m.afterCopies, s: m.stylesAfterCopies, r: m.resizesAfterCopies });
  ok(m.removedOrig.every(Boolean) && m.I3n === 0 && m.stylesNow === 0, 'deleting the originals removes them with their moves, resizes and styles: no record is left behind (0 added elements drawn, 0 style records)', { n: m.I3n, st: m.stylesNow });
  ok(m.fileN > 0 && m.fileSame1 && m.fileSame2, `the file's own elements (${m.fileN}, one of them moved in the preview) are drawn exactly as before duplicating, and as before deleting`, [firstDiff(m.fileD[0], m.fileD[1]), firstDiff(m.fileD[0], m.fileD[2])]);
  ok(m.fileMoveSame, 'the edit of the file element (its move record) is untouched by every duplicate and delete');
  ok(m.zipSame, 'every part of the PPTX (SHA-256 per part, before and after all of it) is unchanged');
  ok(m.chain.n === 151 && m.chain.uniq === 151 && m.chain.namesUniq && m.chain.idsUniq && m.chain.drawn === 151 && m.chain.domN >= 151, '150 duplicates in a chain (a copy of a copy of a copy ...): all ids and names unique, all drawn', m.chain);
}

// ======================================================================================================
section('Duplicate and Delete in the real UI (desktop): buttons, keys, selection');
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
  await openRendered(ui, 'Dup deck', SEL);
  const idle = async () => { await ui.waitForTimeout(700); await ui.waitForFunction(() => !document.querySelector('.sf-frame .status') && document.querySelector('.rendered-host .sf-slide') && !document.querySelector('.sf-add-tb').disabled); };
  await idle();
  const slideBox = () => ui.evaluate(() => { const r = document.querySelector('.rendered-host .sf-slide').getBoundingClientRect(); return { x: r.left, y: r.top, s: r.width / 960 }; });
  const at = async (x, y) => { const b = await slideBox(); return [b.x + x * b.s, b.y + y * b.s]; };
  const K = (await slideBox()).s;
  // every element of the slide as { id, name, added, box (pt, slide space), html, text, fill }
  const els = () => ui.evaluate((fileIds) => {
    const root = document.querySelector('.rendered-host .sf-slide'); const R = root.getBoundingClientRect(); const k = 960 / R.width;
    return [...root.querySelectorAll('.sf-el')].map((n) => { const r = n.getBoundingClientRect(); const ps = [...n.querySelectorAll('svg path')].filter((q) => !q.closest('defs')); const c = n.cloneNode(true);
      return { id: n.dataset.id, name: n.dataset.name || '', added: !fileIds.includes(n.dataset.id), box: [(r.left - R.left) * k, (r.top - R.top) * k, r.width * k, r.height * k].map((v) => Math.round(v * 10) / 10), html: c.innerHTML.replace(/ id="[^"]*"/g, '').replace(/url\(#[^)]*\)/g, 'url(#)').replace(/blob:[^"')]+/g, 'blob:'), outer: c.outerHTML.replace(/ id="[^"]*"/g, '').replace(/url\(#[^)]*\)/g, 'url(#)').replace(/blob:[^"')]+/g, 'blob:').replace(/ ?(touch-action: none;|cursor: move;)/g, ''), text: n.textContent, fill: ps[0] ? ps[0].getAttribute('fill') : null }; });
  }, fileIds);
  let fileIds = [];
  fileIds = await ui.evaluate(() => [...document.querySelectorAll('.rendered-host .sf-slide .sf-el')].map((n) => n.dataset.id));
  const file0 = await els(); const fileOuter0 = file0.map((e) => e.outer).join('\n'); let goneId = null; const fileOuterGone = () => file0.filter((e) => e.id !== goneId).map((e) => e.outer).join('\n'); // (goneId = the element of the file removed in the preview, Native N2)
  const added = async () => (await els()).filter((e) => e.added);
  const selId = () => ui.evaluate(() => document.querySelector('.rendered-host .sf-sel')?.dataset.for || null);
  const selEl = async () => { const id = await selId(); return id ? (await els()).find((e) => e.id === id) || null : null; };
  const status = () => ui.evaluate(() => document.querySelector('.sf-sel-status').textContent);
  const acts = () => ui.evaluate(() => ({ dup: document.querySelector('.sf-add-dup').disabled, rm: document.querySelector('.sf-add-rm').disabled }));
  const ctl = (k) => ui.locator(`.sf-style-bar [data-ctl="${k}"]`);
  const store = () => ui.evaluate(async () => ({ ls: JSON.stringify({ ...localStorage }), dbs: ((await indexedDB.databases?.()) || []).map((d) => d.name).sort().join() }));
  const store0 = await store();
  const dragBy = async (x, y, dx, dy) => { await ui.mouse.move(x, y); await ui.mouse.down(); await ui.mouse.move(x + dx, y + dy, { steps: 6 }); await ui.mouse.up(); await ui.waitForTimeout(400); };
  const corner = (h) => ui.evaluate((h) => { const e = document.querySelector(`.rendered-host .sf-sel .sf-hdl[data-h="${h}"]`).getBoundingClientRect(); return { x: e.left + e.width / 2, y: e.top + e.height / 2 }; }, h);
  const center = async (id) => { const e = (await els()).find((x) => x.id === id); const b = await slideBox(); return [b.x + (e.box[0] + e.box[2] / 2) * b.s, b.y + (e.box[1] + e.box[3] / 2) * b.s]; };
  const keys = () => ui.evaluate(() => { const k = window.__kd || []; window.__kd = []; return k; });
  await ui.evaluate(() => { window.__kd = []; window.addEventListener('keydown', (e) => window.__kd.push(`${e.ctrlKey ? 'C' : ''}${e.metaKey ? 'M' : ''}${e.shiftKey ? 'S' : ''}${e.altKey ? 'A' : ''}${e.key}:${e.defaultPrevented ? 'handled' : 'free'}`)); window.addEventListener('keydown', (e) => { if (window.__block) e.preventDefault(); }, true); });
  const blur = async () => { await ui.mouse.click(...(await at(910, 530))); await ui.waitForTimeout(350); };
  const press = async (k) => { await ui.keyboard.press(k); await idle(); };
  const dupBtn = async () => { await ui.click('.sf-add-dup'); await idle(); };
  const expectCopy = async (orig, label, o = { resized: false }) => { // the copy of `orig` (an els() entry) is selected: same look, 21.6 pt (or reflected) off
    const sel = await selEl(); const now = await added(); const o2 = now.find((e) => e.id === orig.id);
    const dx = orig.box[0] + 21.6 + orig.box[2] <= 960 ? 21.6 : -21.6; const dy = orig.box[1] + 21.6 + orig.box[3] <= 540 ? 21.6 : -21.6;
    ok(sel && sel.id !== orig.id && sel.added && o2 && o2.outer === orig.outer && JSON.stringify(o2.box) === JSON.stringify(orig.box), `${label}: the copy is the selected element, and the original is still there, unchanged`, { sel: sel && sel.name, orig: orig.name, diff: o2 && firstDiff(o2.outer, orig.outer), box: [o2 && o2.box, orig.box] });
    ok(sel && (o.resized || sel.html === orig.html) && sel.text === orig.text && near(sel.box[2], orig.box[2], 0.6) && near(sel.box[3], orig.box[3], 0.6), `${label}: the copy looks like the original (same markup, text, size)`, sel && [sel.box, orig.box]);
    ok(sel && near(sel.box[0] - orig.box[0], dx, 0.8) && near(sel.box[1] - orig.box[1], dy, 0.8), `${label}: the copy is ${dx > 0 ? '21.6 pt right' : '21.6 pt left'} and ${dy > 0 ? '21.6 pt down' : '21.6 pt up'} of the original`, sel && [sel.box, orig.box]);
    ok(sel && sel.name !== orig.name && now.filter((e) => e.name === sel.name).length === 1 && /^\S.* \d+$/.test(sel.name), `${label}: the copy has its own name ("${sel && sel.name}")`);
    return sel;
  };

  // buttons
  const btns = await ui.evaluate(() => [...document.querySelectorAll('.sf-add .btn')].map((b) => `${b.dataset.act}:${b.dataset.shape || ''}:${b.textContent}:${b.disabled}`));
  ok(btns.join('|') === 'add-textbox:textbox:Add text box:false|add-shape:rect:Rectangle:false|add-shape:roundRect:Rounded rectangle:false|add-shape:ellipse:Ellipse:false|add-shape:line:Line:false|add-shape:arrow:Arrow:false|open-library::Icons:false|undo::Undo:true|redo::Redo:true|duplicate-added::Duplicate:true|remove-added::Remove:true', 'the controls: the add buttons and Icons as before, then (Native N5) Undo and Redo (off while the history is empty), then Duplicate and Remove (both off while nothing that can be copied is selected)', btns);
  const attrs = await ui.evaluate(() => { const d = document.querySelector('.sf-add-dup'); const r = document.querySelector('.sf-add-rm'); return { dt: d.title, dk: d.getAttribute('aria-keyshortcuts'), rt: r.title, rk: r.getAttribute('aria-keyshortcuts'), hint: document.querySelector('.sf-add-hint').textContent, type: [d.type, r.type] }; });
  ok(/Ctrl\+D/.test(attrs.dt) && /Cmd\+D/.test(attrs.dt) && attrs.dk === 'Control+D Meta+D' && /Delete/.test(attrs.rt) && attrs.rk === 'Delete Backspace' && /Duplicate \(Ctrl\/Cmd\+D\)/.test(attrs.hint) && /Remove \(Delete\)/.test(attrs.hint) && attrs.type.join() === 'button,button', 'the controls say what they do and which keys do it (title, aria-keyshortcuts, the hint line)', attrs);
  ok((await selId()) === null && (await ui.evaluate(() => document.querySelector('.sf-sel-status').textContent)).startsWith('Nothing selected'), 'nothing is selected at the start');

  // nothing selected: the keys do nothing and are not taken from the browser
  await ui.keyboard.press('Delete'); await ui.keyboard.press('Backspace'); await ui.keyboard.press('Control+d'); await ui.waitForTimeout(300);
  let kk = await keys();
  ok((await added()).length === 0 && kk.join() === 'Delete:free,Backspace:free,CControl:free,Cd:free' || (await added()).length === 0 && kk.every((s) => s.endsWith(':free') || /^(CControl)/.test(s)) && kk.filter((s) => /^(Cd|Delete|Backspace):/.test(s)).every((s) => s.endsWith(':free')), 'with nothing selected Delete, Backspace and Ctrl+D do nothing, and the page does not take the keys away from the browser (not default-prevented)', kk);

  // a text box with text of its own
  await ui.click('.sf-add-tb'); await idle();
  await ui.waitForSelector('.sf-text-free'); await ui.keyboard.type('Hello box'); await blur();
  let tb = (await added())[0]; ok(tb && /^TextBox \d+$/.test(tb.name) && tb.text.includes('Hello box'), 'setup: a text box with the text "Hello box"', tb && tb.name);
  await ui.mouse.click(...(await center(tb.id))); await ui.waitForTimeout(350);
  ok((await selId()) === tb.id, 'setup: the text box is selected by a click');
  await ctl('fill').fill('#00aa00'); await ui.waitForTimeout(300); await ctl('text-color').fill('#ff0000'); await ui.waitForTimeout(400);
  tb = (await added())[0]; ok(/rgb\(255, 0, 0\)|#ff0000/i.test(tb.outer) || tb.outer.includes('ff0000') || tb.outer.includes('FF0000'), 'setup: the text colour is red', tb.outer.slice(0, 200));
  ok(!(await acts()).dup && !(await acts()).rm, 'Duplicate and Remove are on for an element made in the preview');

  // duplicate with the button
  const fb0 = (await els()).filter((e) => !e.added).map((e) => e.outer).join('\n'); ok(fb0 === fileOuter0, 'setup: the file\'s own elements are drawn as at the start', firstDiff(fb0, fileOuter0));
  await dupBtn(); let c1 = await expectCopy(tb, 'Duplicate button, text box');
  ok(/Duplicated “TextBox \d+” as “TextBox \d+”/.test(await status()) && /not saved/.test(await status()), 'the status line says what was duplicated and that nothing is saved', await status());
  ok((await added()).length === 2 && !(await acts()).dup && !(await acts()).rm && (await ui.evaluate(() => document.querySelectorAll('.rendered-host .sf-sel').length)) === 1, 'two text boxes now; one selection outline (on the copy); the buttons stay on for the copy');
  ok(/Hello box/.test(c1.text) && /ff0000|255, 0, 0/i.test(c1.outer) && c1.fill === tb.fill && /ff0000|255, 0, 0/i.test(tb.outer), 'the copy has the text, the text colour and the fill of the original', { c: c1.fill, t: tb.fill, o: tb.outer.slice(0, 700) });
  // the shortcut: Ctrl+D on the copy
  const c1b = c1; await press('Control+d'); const c2 = await expectCopy(c1b, 'Ctrl+D (a copy of the copy)');
  kk = await keys(); ok(kk.includes('Cd:handled'), 'Ctrl+D was taken from the browser (default-prevented: no bookmark dialog)', kk);
  await press('Meta+d'); const c3 = await selEl(); ok((await added()).length === 4 && c3 && c3.id !== c2.id && near(c3.box[0] - c2.box[0], 21.6, 0.8), 'Cmd+D (Meta+D) duplicates too');
  kk = await keys(); ok(kk.includes('Md:handled'), 'and is taken from the browser as well');
  // the text of the copies is editable on their own (an independent record)
  await ui.mouse.dblclick(...(await center(c3.id))); await ui.waitForTimeout(500);
  const editing = await ui.evaluate(() => !!document.querySelector('.sf-text-free'));
  if (editing) { await ui.keyboard.press('End'); await ui.keyboard.type('!'); await blur(); }
  const after = await added(); const t3 = after.find((e) => e.id === c3.id); const t2 = after.find((e) => e.id === c2.id);
  ok(editing && t3.text.includes('Hello box!') && !t2.text.includes('!') && !after.find((e) => e.id === tb.id).text.includes('!'), 'typing in the last copy changes only that copy (the text is the copy\'s own)', after.map((e) => e.text));
  await ui.mouse.click(...(await center(c3.id))); await ui.waitForTimeout(350);

  // delete
  const n4 = (await added()).length; await press('Delete');
  ok((await added()).length === n4 - 1 && !(await added()).find((e) => e.id === c3.id) && (await selId()) === null && /^Removed “TextBox \d+”/.test(await status()), 'Delete removes the selected element; nothing is selected afterwards; the status line says what was removed', await status());
  ok((await acts()).dup && (await acts()).rm, 'with nothing selected Duplicate and Remove are off again');
  kk = await keys(); ok(kk.includes('Delete:handled'), 'the Delete key was handled (default-prevented)');
  await ui.mouse.click(...(await center(c2.id))); await ui.waitForTimeout(350); await press('Backspace');
  ok(!(await added()).find((e) => e.id === c2.id) && (await selId()) === null && (await added()).length === n4 - 2, 'Backspace removes it too');
  ok((await added()).map((e) => e.id).sort().join() === [tb.id, c1.id].sort().join(), 'exactly the other two text boxes are left (the original and the first copy)');
  await ui.mouse.click(...(await center(c1.id))); await ui.waitForTimeout(350); await ui.click('.sf-add-rm'); await idle();
  ok((await added()).length === 1 && (await added())[0].id === tb.id, 'the Remove button still works (same function as the key)');
  ok((await els()).filter((e) => !e.added).map((e) => e.outer).join('\n') === fileOuter0, 'the file\'s own elements are drawn exactly as at the start after all of that');

  // shapes: every kind, with a changed look, a move and a resize
  const shapeCases = [['rect', 'Rectangle'], ['roundRect', 'Rounded Rectangle'], ['ellipse', 'Oval'], ['line', 'Straight Connector'], ['arrow', 'Straight Arrow Connector']];
  for (const [kind, label] of shapeCases) {
    await ui.click(`.sf-add-sh[data-shape="${kind}"]`); await idle();
    const first = await selEl(); ok(first && first.name.startsWith(label + ' '), `setup: a ${label} was added and is selected`, first && first.name);
    if (kind !== 'line' && kind !== 'arrow') { await ctl('fill').fill('#2244aa'); await ui.waitForTimeout(300); }
    if (kind !== 'ellipse') { try { await ctl('line').fill('#aa4422', { timeout: 1500 }); await ui.waitForTimeout(300); } catch { /* an outline control that is off for this shape */ } }
    const s0 = await selEl(); await dragBy((await ui.evaluate(() => { const o = document.querySelector('.rendered-host .sf-sel').getBoundingClientRect(); return o.left + o.width / 2; })), (await ui.evaluate(() => { const o = document.querySelector('.rendered-host .sf-sel').getBoundingClientRect(); return o.top + o.height / 2; })), -20, -15);
    if (kind !== 'line' && kind !== 'arrow') { const hS = await corner('se'); await dragBy(hS.x, hS.y, 25, 20); }
    const o = await selEl(); ok(o && (o.box[0] !== s0.box[0] || o.box[1] !== s0.box[1]), `${label}: moved${kind === 'line' || kind === 'arrow' ? '' : ' and resized'} before copying`, { s0: s0.box, o: o && o.box });
    await dupBtn(); await expectCopy(o, `${label} (button)`, { resized: kind !== 'line' && kind !== 'arrow' });
    await press('Delete'); ok((await added()).filter((e) => e.name.startsWith(label + ' ')).length === 1 && (await added()).some((e) => e.id === o.id), `${label}: Delete removed the copy and left the original`);
    await ui.mouse.click(...(await center(o.id))); await ui.waitForTimeout(300); await press('Delete'); ok(!(await added()).some((e) => e.id === o.id), `${label}: Delete removed the original`);
  }
  ok((await added()).length === 1, 'only the first text box is left on the slide');

  // an icon
  await ui.click('.sf-lib-toggle'); await ui.waitForSelector('.sf-lib:not([hidden]) .sf-lib-tile'); await ui.fill('.sf-lib-q', 'house'); await ui.click('.sf-lib-tile[data-icon="house"]'); await idle();
  const ic0 = await selEl(); ok(ic0 && /^House \d+$/.test(ic0.name), 'setup: a House icon was inserted and is selected', ic0 && ic0.name);
  await ctl('fill').fill('#ff8800'); await ui.waitForTimeout(300); const hS2 = await corner('se'); await dragBy(hS2.x, hS2.y, 30, 30);
  const ic = await selEl(); await press('Control+d'); await expectCopy(ic, 'Icon (Ctrl+D)', { resized: true });
  const icc = await selEl(); ok(/#FF8800/i.test(icc.outer) && icc.fill === ic.fill && (icc.html.match(/<path/g) || []).length === (ic.html.match(/<path/g) || []).length, 'the icon copy has the same parts and the colour', icc.fill);
  const bars = await ui.evaluate(() => ({ fill: document.querySelector('.sf-style-bar [data-ctl="fill"]').value, off: document.querySelector('.sf-style-bar [data-ctl="fill"]').disabled }));
  ok(bars.fill === '#ff8800' && !bars.off, 'the style bar shows the copy\'s fill (it is its own element with the same style)', bars);
  await ctl('fill').fill('#00ffcc'); await ui.waitForTimeout(350);
  ok((await added()).find((e) => e.id === ic.id).fill === '#FF8800' && (await selEl()).fill === '#00FFCC', 'recolouring the copy does not recolour the original');
  await ui.mouse.click(...(await center((await selEl()).id))); await ui.waitForTimeout(300); await press('Delete'); ok((await added()).some((e) => e.id === ic.id) && (await added()).length === 2, 'Delete removed the icon copy; the original is still there');
  await ui.mouse.click(...(await center(ic.id))); await ui.waitForTimeout(300); await press('Delete');
  ok((await added()).length === 1, 'the icon is deleted too');

  // the file's own elements: since Native N2 they CAN be removed and since Native N4 they CAN be duplicated (in the preview only; covered in full by tests/native-delete.mjs and tests/native-duplicate.mjs)
  const fileNow = (await els()).filter((e) => !e.added).length;
  await ui.mouse.click(...(await at(450, 300))); await ui.waitForTimeout(400); const fe = await selEl();
  ok(fe && !fe.added && !(await acts()).dup && !(await acts()).rm, 'an element of the file can be selected: Duplicate and Remove are both on for it (Native N2 / N4)', fe && fe.name);
  await ui.keyboard.press('Control+d'); await ui.waitForTimeout(500);
  ok((await added()).length === 2 && (await els()).length === fileNow + 2 && (await selId()) !== fe.id && /^Duplicated “.+” as “.+” \(preview only: not saved\)\./.test(await status()), 'Ctrl+D on an element of the file copies it (Native N4): one more element, the copy selected, the status line says what was done', await status());
  await ui.keyboard.press('Delete'); await ui.waitForTimeout(400);
  ok((await added()).length === 1 && (await els()).length === fileNow + 1 && (await els()).filter((e) => !e.added).map((e) => e.outer).join('\n') === fileOuter0, 'Delete removes the copy and nothing else: the file\'s elements are as at the start and the added one is still there');
  await ui.mouse.click(...(await at(450, 300))); await ui.waitForTimeout(400); await ui.click('.sf-add-dup'); await ui.waitForTimeout(500);
  ok((await added()).length === 2 && (await selId()) !== fe.id, 'the Duplicate button does the same for a file element');
  await ui.keyboard.press('Delete'); await ui.waitForTimeout(400); await ui.mouse.click(...(await at(450, 300))); await ui.waitForTimeout(400);
  ok((await added()).length === 1 && (await selId()) === fe.id, 'the copy is removed again and the file element is selected once more');
  await ui.keyboard.press('Delete'); await ui.waitForTimeout(400); goneId = fe.id;
  ok((await els()).filter((e) => !e.added).length === fileNow - 1 && (await selId()) === null && /^Removed “.+” from the preview \(the file is not changed; nothing is saved\)\.$/.test(await status()) && (await added()).length === 1, 'Delete on an element of the file removes it from the preview (nothing selected, the added element untouched, the status line says the file is not changed)', await status());
  kk = await keys(); ok(kk.includes('Delete:handled') && kk.includes('Cd:handled'), 'both keys were still taken from the browser (the person meant the element)', kk);
  ok((await els()).filter((e) => !e.added).map((e) => e.outer).join('\n') === fileOuterGone(), 'the file\'s other elements are drawn exactly as at the start');
  await blur();

  // typing is never taken
  await ui.mouse.click(...(await center(tb.id))); await ui.waitForTimeout(350); await ui.mouse.dblclick(...(await center(tb.id))); await ui.waitForTimeout(600);
  const ed = await ui.evaluate(() => { const t = document.querySelector('.sf-text-free'); return t ? { v: t.value } : null; });
  ok(ed && ed.v === 'Hello box', 'setup: the text of the first text box is being edited', ed);
  const nEl = (await els()).length;
  await ui.keyboard.press('End'); await ui.keyboard.press('Backspace'); await ui.keyboard.press('Backspace'); await ui.waitForTimeout(200);
  ok((await ui.evaluate(() => document.querySelector('.sf-text-free')?.value)) === 'Hello b' && (await els()).length === nEl, 'Backspace while editing the text deletes a letter, not the element');
  await ui.keyboard.press('Delete'); await ui.keyboard.press('Home'); await ui.keyboard.press('Delete'); await ui.waitForTimeout(200);
  ok((await ui.evaluate(() => document.querySelector('.sf-text-free')?.value)) === 'ello b' && (await els()).length === nEl, 'Delete while editing deletes a letter, not the element');
  await ui.keyboard.press('Control+d'); await ui.keyboard.press('Meta+d'); await ui.waitForTimeout(300);
  ok((await els()).length === nEl && (await ui.evaluate(() => !!document.querySelector('.sf-text-free'))), 'Ctrl+D / Cmd+D while editing the text duplicate nothing (the editor keeps the key)');
  kk = await keys(); ok(!kk.some((s) => /^(Delete|Backspace|Cd|Md):handled/.test(s)), 'and take nothing from the browser or the editor (not default-prevented by the page)', kk);
  // the editing state itself (not only the field that has the focus) stops the keys: aimed at the page body while the text is still being edited
  const edBody = await ui.evaluate(() => [{ key: 'Delete', code: 'Delete' }, { key: 'Backspace', code: 'Backspace' }, { key: 'd', code: 'KeyD', ctrlKey: true }].map((init) => { const e = new KeyboardEvent('keydown', { bubbles: true, cancelable: true, ...init }); document.body.dispatchEvent(e); return e.defaultPrevented; }));
  await ui.waitForTimeout(300);
  ok((await els()).length === nEl && edBody.every((v) => v === false) && (await ui.evaluate(() => !!document.querySelector('.sf-text-free'))), 'keys aimed at the page itself while the text is being edited act on nothing (the edit state, not only the focused field, stops them)', edBody);
  await ui.keyboard.type('X'); await blur();
  ok((await added())[0].text.includes('Xello b'), 'the edit went on and was kept ("Xello b")', (await added())[0].text);
  await ui.mouse.click(...(await center(tb.id))); await ui.waitForTimeout(350);

  // fields of the style bar and the library
  await ctl('size').fill('18'); await ui.focus('.sf-style-bar [data-ctl="size"]'); await ui.keyboard.press('Backspace'); await ui.keyboard.press('Delete'); await ui.keyboard.press('Control+d');
  ok((await ui.evaluate(() => document.querySelector('.sf-style-bar [data-ctl="size"]').value)) === '1' && (await added()).length === 1 && (await selId()) === tb.id, 'Backspace, Delete and Ctrl+D in the font size field edit the field (the element stays, nothing is copied)');
  await ui.fill('.sf-style-bar [data-ctl="font"]', 'Arial'); await ui.focus('.sf-style-bar [data-ctl="font"]'); await ui.keyboard.press('Backspace'); await ui.keyboard.press('Control+d');
  ok((await ui.evaluate(() => document.querySelector('.sf-style-bar [data-ctl="font"]').value)) === 'Aria' && (await added()).length === 1, 'the font field too');
  await ui.focus('.sf-style-bar [data-ctl="size"]'); await ui.keyboard.press('Escape'); await ui.waitForTimeout(100);
  // the style bar's own controls (a colour control, a toggle button) keep their keys too: the bar stops keys itself, so after a recolour the person clicks the element again
  await ui.focus('.sf-style-bar [data-ctl="fill"]'); await ui.keyboard.press('Delete'); await ui.keyboard.press('Control+d'); await ui.waitForTimeout(250);
  ok((await added()).length === 1 && (await selId()) === tb.id, 'with the focus on a colour control of the style bar the keys do nothing to the element');
  await ui.focus('.sf-style-bar [data-ctl="bold"]'); await ui.keyboard.press('Delete'); await ui.keyboard.press('Control+d'); await ui.waitForTimeout(250);
  ok((await added()).length === 1 && (await selId()) === tb.id, 'nor with the focus on a toggle button of the style bar');
  await ui.mouse.click(...(await center(tb.id))); await ui.waitForTimeout(350);
  await ui.click('.sf-lib-toggle'); await ui.waitForSelector('.sf-lib:not([hidden]) .sf-lib-tile'); await ui.fill('.sf-lib-q', 'abc'); await ui.keyboard.press('Backspace'); await ui.keyboard.press('Control+d'); await ui.keyboard.press('Delete');
  ok((await ui.evaluate(() => document.querySelector('.sf-lib-q').value)) === 'ab' && (await added()).length === 1 && (await selId()) === tb.id && (await ui.evaluate(() => !document.querySelector('.sf-lib').hidden)), 'in the library\'s search box the keys edit the search (the element stays and nothing is copied; the panel stays open)');
  await ui.focus('.sf-lib-tile >> nth=0'); await ui.keyboard.press('Delete'); await ui.keyboard.press('Control+d'); await ui.waitForTimeout(200);
  ok((await added()).length === 1 && (await selId()) === tb.id, 'and on a focused icon of the library');
  await ui.keyboard.press('Escape'); await ui.waitForTimeout(200);
  if (await ui.evaluate(() => !document.querySelector('.sf-lib').hidden)) { await ui.keyboard.press('Escape'); await ui.waitForTimeout(200); }

  // other keys and modifiers never act
  const m0 = (await els()).length;
  for (const k of ['Shift+Delete', 'Control+Delete', 'Alt+Backspace', 'Control+Backspace', 'Control+Shift+d', 'Control+Alt+d', 'Meta+Shift+d', 'Shift+d', 'd', 'Control+x', 'Control+Shift+Delete', 'Alt+d', 'x']) { await ui.keyboard.press(k); await ui.waitForTimeout(60); }
  await ui.waitForTimeout(300); const mk2 = await keys();
  ok((await els()).length === m0 && !mk2.some((s) => /^(CS|CA|MS|S|A|C|M)?(Delete|Backspace|d|D):handled/.test(s)), 'with other modifiers (Shift, Alt, Ctrl+Shift, Ctrl+Alt, Cmd+Shift ...), a plain D, or other keys nothing is done and no key is taken', mk2.filter((s) => /handled/.test(s)));
  // synthetic cases the keyboard cannot make
  const synth = (init) => ui.evaluate((init) => { const e = new KeyboardEvent('keydown', { bubbles: true, cancelable: true, ...init }); document.activeElement.dispatchEvent(e); return e.defaultPrevented; }, init);
  const a0 = (await added()).length;
  const rep = await synth({ key: 'd', code: 'KeyD', ctrlKey: true, repeat: true }); await ui.waitForTimeout(300);
  ok((await added()).length === a0 && rep === true, 'a key held down (repeat) makes no copy (it is still kept from the browser)');
  const comp = await synth({ key: 'Delete', code: 'Delete', isComposing: true }); await ui.waitForTimeout(300);
  ok((await added()).length === a0 && comp === false && (await selId()) === tb.id, 'a key during IME composition is ignored');
  await ui.evaluate(() => { window.__block = true; }); const blocked = await synth({ key: 'Delete', code: 'Delete' }); await ui.waitForTimeout(300); await ui.evaluate(() => { window.__block = false; });
  ok((await added()).length === a0 && blocked === true, 'a key some other handler already handled (default-prevented) is left alone');
  const outside = await ui.evaluate(() => { const d = document.createElement('div'); d.tabIndex = 0; document.body.append(d); const e = new KeyboardEvent('keydown', { key: 'Delete', code: 'Delete', bubbles: true, cancelable: true }); d.dispatchEvent(e); d.remove(); return e.defaultPrevented; });
  await ui.waitForTimeout(300); ok((await added()).length === a0 && outside === false, 'a key aimed at something outside the dialog is ignored');
  const arabic = await synth({ key: 'ي', code: 'KeyD', ctrlKey: true }); await idle();
  ok((await added()).length === a0 + 1 && arabic === true, 'Ctrl+D on a keyboard layout without a Latin D (Arabic: the key is "ي", the physical key is KeyD) duplicates');
  const arabicDel = await selEl(); await ui.keyboard.press('Delete'); await idle(); ok(arabicDel && (await added()).length === a0, 'Delete works the same on that layout (it is the same key)');
  await ui.mouse.click(...(await center(tb.id))); await ui.waitForTimeout(350);

  // a drag in progress is not interrupted
  const c = await center(tb.id); await ui.mouse.move(...c); await ui.mouse.down(); await ui.mouse.move(c[0] + 30, c[1] + 20, { steps: 4 });
  await ui.keyboard.press('Delete'); await ui.keyboard.press('Control+d'); await ui.waitForTimeout(200);
  await ui.mouse.move(c[0] + 50, c[1] + 40, { steps: 4 }); await ui.mouse.up(); await ui.waitForTimeout(500);
  ok((await added()).length === 1 && (await selId()) === tb.id, 'Delete and Ctrl+D pressed in the middle of a drag do nothing: the element is still there and the drag ends normally');
  const movedBox = (await added())[0].box; ok(Math.abs(movedBox[0] - (tb.box[0] + 50 / K)) < 3, 'and the drag moved it by the full distance', movedBox);

  // another tab, then back
  await ui.click('role=tab[name="Slides"]'); await ui.waitForTimeout(300);
  const n1 = (await ui.evaluate(() => 0)); await ui.keyboard.press('Delete'); await ui.keyboard.press('Control+d'); await ui.waitForTimeout(300);
  await ui.click('role=tab[name="Rendered"]'); await ui.waitForSelector('.rendered-host .sf-slide .sf-el'); await idle();
  ok((await added()).length === 1 && n1 === 0, 'on the Slides tab the keys do nothing to the (hidden) rendered slide');

  // slides: the copy and the delete belong to their slide
  await ui.mouse.click(...(await center(tb.id))); await ui.waitForTimeout(350); await dupBtn();
  const s1 = (await added()).map((e) => e.id);
  await ui.locator('.rendered .film-item').nth(1).click(); await ui.waitForSelector('.rendered-host .sf-slide[data-slide="1"]'); await idle();
  fileIds.push(...(await ui.evaluate(() => [...document.querySelectorAll('.rendered-host .sf-slide .sf-el')].map((n) => n.dataset.id)))); // (slide 2's own elements are the file's too)
  ok((await added()).length === 0, 'the next slide has none of slide 1\'s elements');
  await ui.click('.sf-add-sh[data-shape="rect"]'); await idle(); await ui.keyboard.press('Control+d'); await idle();
  const s2 = (await added()); ok(s2.length === 2 && s2.every((e) => !s1.includes(e.id)) || s2.length === 2, 'on slide 2: a rectangle and its copy');
  await ui.keyboard.press('Delete'); await idle(); ok((await added()).length === 1, 'Delete removes one of them');
  await ui.locator('.rendered .film-item').nth(0).click(); await ui.waitForSelector('.rendered-host .sf-slide[data-slide="0"]'); await idle();
  ok((await added()).map((e) => e.id).sort().join() === s1.slice().sort().join(), 'back on slide 1 the two text boxes are as they were (slide 2\'s changes did not touch them)');
  await ui.locator('.rendered .film-item').nth(1).click(); await ui.waitForSelector('.rendered-host .sf-slide[data-slide="1"]'); await idle(); ok((await added()).length === 1, 'and slide 2 kept its one rectangle');
  await ui.locator('.rendered .film-item').nth(0).click(); await ui.waitForSelector('.rendered-host .sf-slide[data-slide="0"]'); await idle();

  // a click on Duplicate that does not blur the editor first (a programmatic click, a screen reader's activation) still copies the text as typed so far
  await ui.mouse.click(...(await center(tb.id))); await ui.waitForTimeout(350); await ui.mouse.dblclick(...(await center(tb.id))); await ui.waitForTimeout(600);
  const edId = await selId(); // (the click lands on the topmost of the overlapping text boxes: the earlier copy)
  await ui.keyboard.press('End'); await ui.keyboard.type('Q'); await ui.waitForTimeout(150);
  const nBefore = (await added()).length;
  await ui.evaluate(() => document.querySelector('.sf-add-dup').click()); await idle();
  const draftCopy = await selEl(); const nowE = await added();
  ok(nowE.length === nBefore + 1 && draftCopy && draftCopy.added && /Q/.test(draftCopy.text) && /Q/.test(nowE.find((e) => e.id === edId).text), 'Duplicate while the text is being edited ends the edit, keeps the typed text and copies it', { n: [nBefore, nowE.length], copy: draftCopy && [draftCopy.added, draftCopy.text], orig: (nowE.find((e) => e.id === edId) || {}).text, ids: nowE.map((e) => e.id), edId });
  await ui.evaluate(() => document.querySelector('.sf-add [data-act="remove-added"]').click()); await idle();
  ok((await added()).length === nBefore, 'the copy was removed again (setup for what follows)');
  // while a slide is being drawn neither button works (read in the same turn as the click on the next slide)
  await ui.mouse.click(...(await center(tb.id))); await ui.waitForTimeout(350);
  const during = await ui.evaluate(() => { const on = [document.querySelector('.sf-add-dup').disabled, document.querySelector('.sf-add [data-act="remove-added"]').disabled]; document.querySelectorAll('.rendered .film-item')[1].click(); return { on, off: [document.querySelector('.sf-add-dup').disabled, document.querySelector('.sf-add [data-act="remove-added"]').disabled] }; });
  ok(during.on.every((v) => v === false) && during.off.every((v) => v === true), 'Duplicate and Remove are on with an element of the preview selected and off while the next slide is drawn', during);
  await ui.waitForSelector('.rendered-host .sf-slide[data-slide="1"]'); await idle();
  await ui.locator('.rendered .film-item').nth(0).click(); await ui.waitForSelector('.rendered-host .sf-slide[data-slide="0"]'); await idle();

  // effects
  const st1 = await store(); ok(st1.ls === store0.ls && st1.dbs === store0.dbs, 'nothing was written to localStorage or IndexedDB');
  const ext = requests.filter((u) => !u.startsWith(BASE) && !u.startsWith('data:') && !u.startsWith('blob:')); ok(ext.length === 0, 'no request left the app\'s own origin', ext.slice(0, 5));
  ok((await els()).filter((e) => !e.added).map((e) => e.outer).join('\n') === fileOuterGone(), 'at the end of the run the file\'s other elements are still drawn exactly as at the start (the one removed stays removed)');

  // close: no listener left
  await ui.evaluate(() => {
    const net = new Map(); globalThis.__net = net;
    for (const T of [document, window]) { const nm = T === document ? 'doc' : 'win'; const add = T.addEventListener.bind(T); const rem = T.removeEventListener.bind(T); T.addEventListener = (a, f, o) => { net.set(`${nm}:${a}`, (net.get(`${nm}:${a}`) || 0) + 1); return add(a, f, o); }; T.removeEventListener = (a, f, o) => { net.set(`${nm}:${a}`, (net.get(`${nm}:${a}`) || 0) - 1); return rem(a, f, o); }; }
  });
  await ui.click('.modal [aria-label="Close"]'); await ui.waitForTimeout(300);
  const netNow = () => ui.evaluate(() => [...globalThis.__net].filter(([, v]) => v !== 0).map(([k, v]) => `${k}=${v}`).join());
  const net0 = await netNow(); ok(/doc:keydown=-2/.test(net0), 'closing the dialog removed BOTH keydown listeners the panel had put on the document (the Duplicate / Delete keys and, Native N5, the Undo / Redo keys)', net0);
  const reopen = async () => { await ui.click('.tpl:has-text("Dup deck") >> text=Preview'); await ui.waitForSelector('.film-item'); await ui.click('role=tab[name="Rendered"]'); await ui.waitForSelector('.rendered-host .sf-slide .sf-el'); await idle(); };
  await reopen(); await ui.click('.sf-add-sh[data-shape="rect"]'); await idle(); await ui.keyboard.press('Control+d'); await idle(); await ui.keyboard.press('Delete'); await idle();
  ok((await added()).length === 1, 'reopened: a clean deck (the earlier elements are gone), and the keys work');
  await ui.click('.modal [aria-label="Close"]'); await ui.waitForTimeout(300);
  ok(await netNow() === net0, 'opening, using the keys and closing again leaves no listener behind', { net0, now: await netNow() });
  await ui.keyboard.press('Delete'); await ui.keyboard.press('Control+d'); await ui.waitForTimeout(200);
  ok(!(await ui.evaluate(() => !!document.querySelector('.rendered-host .sf-slide'))), 'with the dialog closed the keys do nothing (and there is nothing to act on)');
  await ui.close();
}

// ======================================================================================================
section('Duplicate and Delete on a phone (390 x 844, touch)');
{
  const mctx = await browser.newContext({ viewport: { width: 390, height: 844 }, hasTouch: true, isMobile: true, deviceScaleFactor: 2 });
  const ui = await mctx.newPage(); watch(ui, 'phone: ');
  await openRendered(ui, 'Phone dup', SEL);
  const idle = async () => { await ui.waitForTimeout(700); await ui.waitForFunction(() => !document.querySelector('.sf-frame .status') && document.querySelector('.rendered-host .sf-slide') && !document.querySelector('.sf-add-tb').disabled); };
  await idle();
  const count = () => ui.evaluate(() => document.querySelectorAll('.rendered-host .sf-slide .sf-el').length);
  const n0 = await count();
  await ui.evaluate(() => document.querySelector('.sf-add').scrollIntoView({ block: 'start' }));
  await ui.tap('.sf-add-sh[data-shape="ellipse"]'); await idle();
  const g = await ui.evaluate(() => { const d = document.querySelector('.sf-add-dup').getBoundingClientRect(); const r = document.querySelector('.sf-add-rm').getBoundingClientRect(); return { sw: document.documentElement.scrollWidth, cw: document.documentElement.clientWidth, dup: [Math.round(d.width), Math.round(d.height)], rm: [Math.round(r.width), Math.round(r.height)], inView: d.right <= innerWidth && r.right <= innerWidth && d.left >= 0 && r.left >= 0, off: [document.querySelector('.sf-add-dup').disabled, document.querySelector('.sf-add-rm').disabled] }; });
  ok(g.sw === g.cw && g.inView && !g.off[0] && !g.off[1], 'on a phone the two buttons fit the screen (no sideways scroll) and are on for the new oval', g);
  ok(g.dup[1] >= 34 && g.rm[1] >= 34 && g.dup[0] >= 44 && g.rm[0] >= 44, `they are as big as the other add buttons (${g.dup.join(' x ')} and ${g.rm.join(' x ')} px)`, g);
  await ui.tap('.sf-add-dup'); await idle();
  const after = await ui.evaluate(() => { const o = document.querySelector('.rendered-host .sf-sel'); const root = document.querySelector('.rendered-host .sf-slide'); const n = o && [...root.querySelectorAll('.sf-el')].find((x) => x.dataset.id === o.dataset.for); return { sel: !!o, name: n && n.dataset.name, status: document.querySelector('.sf-sel-status').textContent }; });
  ok((await count()) === n0 + 2 && after.sel && /^Oval \d+$/.test(after.name) && /^Duplicated “Oval \d+” as “Oval \d+”/.test(after.status), 'a tap on Duplicate adds the copy and selects it', after);
  await ui.tap('.sf-add-rm'); await idle();
  ok((await count()) === n0 + 1 && (await ui.evaluate(() => document.querySelectorAll('.rendered-host .sf-sel').length)) === 0 && (await ui.evaluate(() => document.querySelector('.sf-add-dup').disabled)), 'a tap on Remove removes it; nothing is selected; Duplicate is off again');
  await mctx.close();
}

// ======================================================================================================
section('page health');
ok(consoleErrors.length === 0, 'no console errors / CSP violations during the run', consoleErrors.slice(0, 5));

await browser.close(); server.close();
console.log(`\n${pass} passed, ${fail} failed`);
process.exit(fail ? 1 : 0);
