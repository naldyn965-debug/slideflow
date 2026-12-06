// Manual Layers tests (after Native N3): the Layers panel lists EVERY element of the slide (the file's and the ones made in the preview, groups with what is inside them) and reorders them by drag and drop.
// Run: node tests/manual-layers.mjs. Same setup as tests/native-layers.mjs: headless Chromium (playwright) against the app served with the real vercel.json headers (CSP enforced).
// Fixture: tests/fixtures/n3-layers.pptx (slide 1: a flat stack with a hidden element; slide 2: groups in groups, a group with nothing drawn; slide 3: alternate content, a placeholder with no position, SmartArt).
// Parts: (1) static guards; (2) the real modules in the page on the real scenes (layerTree, planDrop, placeElement: every drop, every refusal, nothing else touched, a randomised run against an independent reference);
// (3) the real UI on a desktop screen with the real mouse and keyboard (drags both ways, drop lines, selection sync, groups, invalid / stale drops, the four buttons, auto-scroll); (4) a phone (touch drag); (5) page health.
import { chromium } from 'playwright';
import http from 'node:http';
import { readFileSync, existsSync, statSync } from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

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
const ok = (c, msg, extra) => { if (c) { pass++; console.log('  ok   ' + msg); } else { fail++; console.log('FAIL   ' + msg + (extra !== undefined ? '  -> ' + JSON.stringify(extra).slice(0, 900) : '')); } };
const section = (t) => console.log('\n# ' + t);
const N3 = path.join(ROOT, 'tests/fixtures/n3-layers.pptx');
const read = (f) => readFileSync(path.join(ROOT, f), 'utf8');
const strip = (t) => t.replace(/\/\*[\s\S]*?\*\//g, '').replace(/(^|[^:'"`\\])\/\/.*$/gm, '$1'); // (comments out: the guards read code)

// ======================================================================================================
section('static guards');
{
  const nl = strip(read('js/model/native-layers.js')); const es = strip(read('js/model/edit-state.js')); const rd = strip(read('js/ui/rendered.js')); const ly = strip(read('js/ui/layers.js')); const css = read('css/styles.css');
  ok(/export function layerTree\(/.test(nl) && /export function planDrop\(/.test(nl), 'native-layers.js exports layerTree and planDrop');
  ok(!/^\s*import\b/m.test(nl) && !/\b(document|window|DOMParser|XMLSerializer|innerHTML|setAttribute|appendChild|removeChild|replaceChild|insertBefore|\.remove\(|createElement|localStorage|fetch\()/.test(nl), 'native-layers.js still imports nothing and has no DOM / XML / storage / network call');
  const tree = nl.slice(nl.indexOf('export function layerTree('), nl.indexOf('export function planDrop('));
  ok(!/\.(set|delete|clear|push|splice|sort|reverse)\(/.test(tree.replace(/rows\.push\(/, '').replace(/seen\.add\(/, '')) && !/=\s*[^=]*\.(z|parentId|childIds|hidden|deleted)\b\s*=[^=]/.test(tree), 'layerTree only reads the scene (it writes nothing but its own rows)');
  const drop = nl.slice(nl.indexOf('export function planDrop('));
  ok(/planMove\(scene, id, 'front', ctx\)/.test(drop) && !/\.(set|delete|clear)\(/.test(drop), 'planDrop reuses planMove for every check of the element itself and writes nothing');
  const place = es.split('placeElement(scene, id, target, side) {')[1].split('\n    },')[0];
  ok(/planDrop\(scene, id, target, side,/.test(place) && /keepStack\(part, scene\.index, plan\.parentId, orig, plan\.next\)/.test(place) && /orderAdded\(part, now\)/.test(place) && !/moves\.|resizes\.|texts\.|styles\.|deleted\.|added\.(set|delete|clear)/.test(place), 'placeElement goes through planDrop and writes one stack record (and the order of the added records), nothing else');
  ok((es.match(/stacks\.(set|delete|clear)\(/g) || []).length === 3, 'the stack map is still written from the same three places only');
  ok(/layerTree\(scene\) \{ const part = scene && scene\.part; return layerTree\(scene,/.test(es), 'edit-state.layerTree hands the scene and the records to the pure function');
  ok(/onMove: \(id, to\) => reorderLayer\(id, to\)/.test(rd) && (rd.match(/edits\.placeElement\(/g) || []).length === 1 && (rd.match(/edits\.layerTree\(/g) || []).length === 1 && (rd.match(/edits\.reorderAdded\(/g) || []).length === 1 && (rd.match(/edits\.reorderElement\(/g) || []).length === 1, 'the page wires the panel to ONE reorderLayer and calls each edit-state function from one place');
  ok(!/innerHTML|\.style\.cssText|setAttribute\('style'|insertAdjacentHTML/.test(ly) && /onMove\(id, slot < bl\.length \? \{ target: bl\[slot\]\.id, side: 'above' \} : \{ target: bl\[bl\.length - 1\]\.id, side: 'below' \}\)/.test(ly), 'the panel is DOM-only (no inline style: the CSP forbids it) and reports a drop as { target, side }');
  ok(/\.sf-layer\[data-depth="5"\]/.test(css) && /\.sf-layer\[data-no-drop="true"\]/.test(css) && /\.sf-layer-grip\[data-off="true"\]/.test(css), 'the stylesheet has the indent, the "no place for it" and the "cannot be dragged" rules');
  ok(['js/pptx/parser.js', 'js/model/scene.js'].every((f) => !/placeElement|layerTree|planDrop/.test(read(f))), 'the parser and the scene builder know nothing of the new functions (the scene and the PPTX stay read-only)');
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

section('the real modules in the page: layerTree, planDrop, placeElement on the real scenes of the fixture');
{
  const res = await page.evaluate(async (n3) => {
    const R = []; const ck = (c, m, x) => R.push([!!c, m, x === undefined ? undefined : JSON.stringify(x)]);
    const parser = await import('/js/pptx/parser.js'); const sceneM = await import('/js/model/scene.js'); const { resolveScene } = await import('/js/model/resolve.js');
    const { createEditState } = await import('/js/model/edit-state.js'); const NL = await import('/js/model/native-layers.js');
    const sha = async (u8) => [...new Uint8Array(await crypto.subtle.digest('SHA-256', u8))].map((b) => b.toString(16).padStart(2, '0')).join('');
    const zipKey = async (zip) => { const out = []; for (const n of Object.keys(zip.files).sort()) { const f = zip.files[n]; out.push(`${n}:${f.dir ? 'dir' : await sha(await f.async('uint8array'))}`); } return out.join('|'); };
    const ser = (d) => (d ? new XMLSerializer().serializeToString(d) : '');
    const same = (a, b) => JSON.stringify(a) === JSON.stringify(b);
    const N = await parser.parsePptx(Uint8Array.from(atob(n3), (c) => c.charCodeAt(0))); const zip0 = await zipKey(N.zip);
    const PART = N.slides.map((s) => s.part); const sh = (id) => id.replace(/^ppt\/slides\/slide\d+\.xml/, '');
    const K = (i, n) => `${PART[i]}#${n}`; const W = (i, n) => `${PART[i]}@${n}`;
    const build = async (i, opts) => { const sc = await sceneM.buildScene(N, i, opts); await resolveScene(sc); return sc; };
    const SC = []; for (let i = 0; i < N.slides.length; i++) SC.push(await build(i));
    const sigOf = (sc) => JSON.stringify(sc.all.map((e) => [e.id, e.z, e.parentId, e.childIds, !!e.deleted, e.hidden, e.rendered, e.xfrm && [e.xfrm.x, e.xfrm.y, e.xfrm.w, e.xfrm.h], e.world && e.world.matrix]));
    const sig0 = SC.map(sigOf);
    const docsNow = () => [...SC.map((s) => s.doc), SC[0].layout && SC[0].layout.doc, SC[0].master && SC[0].master.doc].map(ser).join('\n--\n'); const docs0 = docsNow();
    const dump = (es) => JSON.stringify([es.list(), es.listResizes(), es.listTexts(), es.listStyles(), es.listAdded(), es.listDeleted(), es.listStacks(), es.version]);
    const flat = (es, sc) => { const t = es.layerTree(sc); return t.ok ? t.rows.map((r) => sh(r.id)).join(' ') : t.reason; };
    const rank = (es, sc) => { const m = es.layerZ(sc); const ord = [...m.entries()].sort((a, b) => a[1] - b[1]).map(([k]) => k); return new Map(ord.map((k, i) => [k, i])); };
    const contig = (es, sc) => { const rk = rank(es, sc); if (!rk.size) return null; for (const e of sc.all.filter((x) => x.origin === 'slide' && x.childIds.length && !x.deleted)) { const all = []; const walk = (x) => { for (const c of x.childIds) { all.push(c); walk(sc.byId.get(c)); } }; walk(e); const rs = all.map((k) => rk.get(k)); if (Math.min(...rs) !== rk.get(e.id) + 1 || Math.max(...rs) - Math.min(...rs) + 1 !== all.length) return `block of ${sh(e.id)}`; } return null; };

    // ---------- layerTree: what the panel lists
    {
      const es = createEditState();
      const t0 = es.layerTree(SC[0]);
      ck(t0.ok && flat(es, SC[0]) === '#9 #8 #7 #6 #5 #4 #3 #2', 'slide 1 (flat): every element, topmost first (the hidden one too)', flat(es, SC[0]));
      const r5 = t0.rows.find((r) => r.id === K(0, 5)); const r4 = t0.rows.find((r) => r.id === K(0, 4));
      ck(r5.hidden && !r5.movable && r5.why === 'hidden' && r4.movable && r4.why === '' && t0.rows.every((r) => r.depth === 0 && r.parentId === null && !r.container), 'the hidden row cannot be dragged (and says why); the others can; all on the slide\'s own level', [r5, r4]);
      const rs = es.layerTree(SC[1]).rows;
      ck(rs.map((r) => `${r.depth}${sh(r.id)}`).join(' ') === '0#26 1#28 1#27 0#23 1#25 1#24 0#21 1#22 0#19 1#20 0#18 0#11 1#17 1#13 2#16 2#15 2#14 1#12 0#10', 'slide 2: groups are followed by their children, one level deeper (groups in groups too), each level topmost first', rs.map((r) => `${r.depth}${sh(r.id)}`).join(' '));
      ck(rs.find((r) => r.id === K(1, 11)).container && rs.find((r) => r.id === K(1, 17)).parentId === K(1, 11) && rs.find((r) => r.id === K(1, 16)).parentId === K(1, 13), 'every row knows its parent', 0);
      const g21 = rs.find((r) => r.id === K(1, 21)); const h22 = rs.find((r) => r.id === K(1, 22));
      ck(!g21.movable && g21.why === 'not-drawn' && !h22.movable && h22.hidden, 'a group with nothing drawn is listed and cannot be dragged; its hidden child neither', [g21, h22]);
      const r3 = es.layerTree(SC[2]).rows;
      ck(r3.map((r) => sh(r.id)).join(' ') === '#46 #45 #44 @6 #40 #43 @5/3 #41 #32 @3 #30', 'slide 3: wrappers are ONE row (what is inside alternate content is not listed), the placeholder with no position and the content part are listed', r3.map((r) => sh(r.id)).join(' '));
      const alt = r3.find((r) => r.id === W(2, 3)); const un = r3.find((r) => r.id === K(2, 44));
      ck(alt.container && alt.kind === 'alt' && alt.movable && !un.movable && un.why === 'unplaced' && !r3.find((r) => r.id === W(2, 6)).movable, 'a wrapper moves as one unit; an element with no position cannot be dragged', [alt, un]);
      ck(!SC[2].all.filter((e) => e.parentId === W(2, 3)).some((e) => r3.some((r) => r.id === e.id)), 'no child of alternate content has a row', 0);
      const gone = es.deleteNative(SC[0], K(0, 7)); const t1 = es.layerTree(SC[0]);
      ck(gone.ok && flat(es, SC[0]) === '#9 #8 #6 #5 #4 #3 #2', 'a deleted element is not listed', flat(es, SC[0]));
      const gd = es.deleteNative(SC[1], K(1, 17)); ck(gd.ok && !es.layerTree(SC[1]).rows.some((r) => r.id === K(1, 17)) && es.layerTree(SC[1]).rows.some((r) => r.id === K(1, 11)), 'a deleted child leaves its group listed', 0);
      ck(!NL.layerTree(null).ok && !NL.layerTree({}).ok && NL.layerTree(null).reason === 'no-slide', 'no scene: nothing is listed, no throw', NL.layerTree(null));
      const broken = { part: 'p', elements: [{ id: 'a', origin: 'slide', parentId: null, kind: 'shape' }], byId: new Map([['x', {}]]) };
      ck(!NL.layerTree(broken).ok, 'an inconsistent scene lists nothing and says so', NL.layerTree(broken));
    }

    // ---------- placeElement: one drop, flat slide
    const f = (n) => K(0, n); const ids = (r) => r.order.map(sh).join(' ');
    {
      const es = createEditState(); let r = es.placeElement(SC[0], f(3), f(7), 'above');
      ck(r.ok && r.changed && ids(r) === '#2 #4 #5 #6 #7 #3 #8 #9' && r.from === 1 && r.to === 5 && same(r.passed.map(sh), ['#4', '#6', '#7']) && r.parentId === null && r.target === f(7) && r.side === 'above' && es.version === 1, 'drop f-blue above f-text: it lands right above it (the hidden one is not counted as passed)', r);
      ck(same(es.stacksFor(PART[0]).map((x) => x.order.map(sh)), [['#2', '#4', '#5', '#6', '#7', '#3', '#8', '#9']]) && es.stacksFor(PART[0]).length === 1 && contig(es, SC[0]) === null, 'one record: the slide\'s level; the z order follows it', es.stacksFor(PART[0]));
      r = es.placeElement(SC[0], f(8), f(3), 'below'); ck(r.ok && ids(r) === '#2 #4 #5 #6 #7 #8 #3 #9' && r.from === 6 && r.to === 5, 'drop below: it lands right below the target (downwards: the other direction)', r);
      const v = es.version; const d0 = dump(es);
      r = es.placeElement(SC[0], f(9), f(3), 'above'); ck(r.ok && !r.changed && es.version === v && dump(es) === d0, 'dropped where it already is: ok, changed false, nothing changes (not even the version)', r);
      r = es.placeElement(SC[0], f(2), f(5), 'above'); ck(r.ok && r.changed && ids(r).startsWith('#4 #5 #2') && contig(es, SC[0]) === null, 'a hidden sibling is a place like any other (the drop is relative to the row that is shown)', r);
      r = es.placeElement(SC[0], f(2), f(9), 'above'); ck(r.ok && ids(r).endsWith('#9 #2'), 'above the topmost: the very top', ids(r));
      r = es.placeElement(SC[0], f(9), f(4), 'below'); ck(r.ok && ids(r).startsWith('#9 #4'), 'below the lowest: the very bottom', ids(r));
    }
    // ---------- refusals change nothing
    {
      const es = createEditState(); es.placeElement(SC[0], f(3), f(7), 'above'); es.placeElement(SC[2], K(2, 30), K(2, 32), 'above'); const v = es.version; const d0 = dump(es);
      const R2 = (sc, id, t, s) => es.placeElement(sc, id, t, s);
      const cases = [
        ['hidden element', R2(SC[0], f(5), f(4), 'above'), 'hidden'], ['onto itself', R2(SC[0], f(4), f(4), 'above'), 'self'], ['bad side', R2(SC[0], f(4), f(6), 'left'), 'bad-side'], ['no side', R2(SC[0], f(4), f(6)), 'bad-side'],
        ['unknown target', R2(SC[0], f(4), 'nope#1', 'above'), 'unknown-target'], ['unknown element', R2(SC[0], 'nope#1', f(4), 'above'), 'unknown'], ['target on another slide', R2(SC[0], f(4), K(1, 10), 'above'), 'unknown-target'],
        ['child onto a root sibling', R2(SC[1], K(1, 12), K(1, 18), 'above'), 'other-level'], ['root element onto a group\'s child', R2(SC[1], K(1, 18), K(1, 12), 'above'), 'other-level'],
        ['inner child onto outer sibling', R2(SC[1], K(1, 14), K(1, 12), 'below'), 'other-level'], ['group onto its own child', R2(SC[1], K(1, 11), K(1, 12), 'above'), 'other-level'],
        ['unplaced element', R2(SC[2], K(2, 44), K(2, 46), 'above'), 'unplaced'], ['not drawn group', R2(SC[1], K(1, 21), K(1, 18), 'above'), 'not-drawn'],
        ['no scene', es.placeElement(null, f(4), f(6), 'above'), 'no-slide'],
      ];
      for (const [name, r, why] of cases) ck(!r.ok && r.reason === why, `refused: ${name} (${why})`, r);
      const inAlt = SC[2].all.find((e) => e.parentId === W(2, 3));
      if (inAlt) { const r = es.placeElement(SC[2], inAlt.id, K(2, 32), 'above'); ck(!r.ok && r.reason === 'unsupported', 'refused: an element inside alternate content (unsupported)', r); const r2 = es.placeElement(SC[2], K(2, 32), inAlt.id, 'above'); ck(!r2.ok && r2.reason === 'other-level', 'refused: a drop onto an element inside alternate content (other-level)', r2); }
      const gone = es.deleteNative(SC[0], f(6)); const v2 = es.version; const d1 = dump(es);
      let r = es.placeElement(SC[0], f(4), f(6), 'above'); ck(!r.ok && r.reason === 'target-deleted' && dump(es) === d1, 'refused: the target was deleted since the panel was drawn (target-deleted)', r);
      r = es.placeElement(SC[0], f(6), f(4), 'above'); ck(!r.ok && r.reason === 'deleted' && dump(es) === d1, 'refused: the element itself was deleted (deleted)', r);
      ck(dump(es) === d1 && es.version === v2 && JSON.stringify(es.stacksFor(PART[0])) !== '[]', 'after all the refusals the records and the version are exactly what they were', 0);
      const st = createEditState(); const stale = st.placeElement(SC[0], f(4), f(6), 'above'); ck(stale.ok, 'a fresh edit-state places on a scene it never saw', stale);
      ck(NL.planDrop(SC[0], f(4), f(6), 'above', { addedIds: new Set(['ghost']) }).reason === 'stale-scene', 'a record of an element the scene does not have is stale: refused (stale-scene)', NL.planDrop(SC[0], f(4), f(6), 'above', { addedIds: new Set(['ghost']) }));
    }
    // ---------- groups
    {
      const es = createEditState(); const g = K(1, 11); const c = (n) => K(1, n);
      let r = es.placeElement(SC[1], c(12), c(17), 'above');
      ck(r.ok && r.changed && ids(r) === '#13 #17 #12' && r.parentId === g && same(es.stacksFor(PART[1]).map((x) => [x.parentId, x.order.map(sh)]), [[g, ['#13', '#17', '#12']]]) && contig(es, SC[1]) === null, 'a child dropped within its group: only that group\'s record (the slide\'s level has none)', es.stacksFor(PART[1]));
      r = es.placeElement(SC[1], c(15), c(14), 'below'); ck(r.ok && r.parentId === c(13) && ids(r) === '#15 #14 #16' && contig(es, SC[1]) === null, 'inside a group in a group: its own level', r);
      r = es.placeElement(SC[1], g, c(10), 'below'); ck(r.ok && r.parentId === null && ids(r).startsWith('#11 #10') && contig(es, SC[1]) === null, 'a group is dropped as ONE unit: its children go with it, in block', ids(r));
      const rk = rank(es, SC[1]); ck(rk.get(g) < rk.get(c(10)) && rk.get(c(17)) < rk.get(c(10)), 'the whole block is now below the element', 0);
      const fl = flat(es, SC[1]); ck(fl === '#26 #28 #27 #23 #25 #24 #21 #22 #19 #20 #18 #10 #11 #12 #17 #13 #16 #14 #15', 'the panel follows: the group\'s block (with the orders its levels were given) under the element', fl);
      r = es.placeElement(SC[1], c(26), c(23), 'below'); ck(r.ok && contig(es, SC[1]) === null && flat(es, SC[1]).startsWith('#23 #25 #24 #26 #28 #27'), 'a scaled group moves as a unit too', flat(es, SC[1]));
      r = es.placeElement(SC[1], c(19), c(18), 'above'); ck(r.ok && r.parentId === null, 'a one-child group is a unit', r);
    }
    // ---------- alternate content
    {
      const es = createEditState(); const r = es.placeElement(SC[2], W(2, 3), K(2, 30), 'below'); ck(r.ok && r.changed && r.order.map(sh).slice(0, 2).join(' ') === '@3 #30' && contig(es, SC[2]) === null, 'a wrapper is dropped as one unit', r.order.map(sh));
    }
    // ---------- randomised run against an independent reference
    {
      let seed = 20260704; const rnd = () => { seed |= 0; seed = (seed + 0x6D2B79F5) | 0; let t = Math.imul(seed ^ (seed >>> 15), 1 | seed); t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t; return ((t ^ (t >>> 14)) >>> 0) / 4294967296; };
      const pick = (a) => a[Math.floor(rnd() * a.length)];
      let bad = null; let nOk = 0; let nNo = 0;
      for (const si of [0, 1]) {
        const sc = SC[si]; const es = createEditState();
        // reference levels: lowest first, key = parent id or '' for the slide's level
        const ref = new Map(); const level = (p) => (p ? sc.all.filter((e) => e.parentId === p) : sc.all.filter((e) => e.origin === 'slide' && !e.parentId)).map((e) => e.id);
        for (const e of [null, ...sc.all.filter((x) => x.kind === 'group')]) ref.set(e ? e.id : '', level(e && e.id));
        const expectRows = () => { const out = []; const walk = (p) => { for (const id of ref.get(p).slice().reverse()) { out.push(sh(id)); if (ref.has(id)) walk(id); } }; walk(''); return out.join(' '); };
        for (let n = 0; n < 160 && !bad; n++) {
          const keys = [...ref.keys()].filter((k) => ref.get(k).length > 1); const key = pick(keys); const arr = ref.get(key);
          const id = pick(arr); const target = pick(arr.filter((x) => x !== id)); const side = pick(['above', 'below']);
          const movable = es.layerTree(sc).rows.find((r) => r.id === id).movable;
          const r = es.placeElement(sc, id, target, side);
          if (!movable) { if (r.ok) bad = ['moved an immovable', n, sh(id)]; nNo++; continue; }
          const rest = arr.filter((x) => x !== id); const at = rest.indexOf(target); rest.splice(side === 'above' ? at + 1 : at, 0, id);
          if (!r.ok) { bad = ['refused', n, sh(id), r.reason]; break; }
          ref.set(key, rest); nOk++;
          if (!same(r.order, rest) || flat(es, sc) !== expectRows() || contig(es, sc) !== null) bad = ['mismatch', n, key && sh(key), sh(id), sh(target), side, r.order.map(sh).join(' '), rest.map(sh).join(' '), flat(es, sc), expectRows(), contig(es, sc)];
        }
      }
      ck(!bad && nOk > 150, `160 random drops on 2 slides (${nOk} done, ${nNo} refused as not movable): the level, the panel rows and the blocks always equal an independent reference`, bad);
    }
    // ---------- the panel itself: a very deep tree is indented at most five steps, and the rows keep their data
    {
      const { layersPanel } = await import('/js/ui/layers.js'); const moves = []; const pn = layersPanel({ onMove: (id, to) => moves.push([id, to]) }); document.body.append(pn.el);
      const items = []; for (let d = 8; d >= 0; d--) items.push({ id: `r${d}`, name: `row ${d}`, kind: 'shape', hint: '', parentId: d ? `r${d - 1}` : null, depth: d, container: d < 8, movable: true });
      pn.sync({ items, selected: 'r3', arrange: { show: true, forward: true, backward: true } });
      const rows = [...pn.el.querySelectorAll('.sf-layer')]; const lefts = rows.map((r) => Math.round(r.querySelector('.sf-layer-name').getBoundingClientRect().left)); // (the indent is on the name: the handles stay in one column)
      ck(rows.map((r) => r.dataset.depth).join() === '0,1,2,3,4,5,5,5,5' && lefts[5] > lefts[4] && lefts[6] === lefts[5] && lefts[8] === lefts[5], 'a very deep tree: nine levels are indented five steps at most (the same indent from the fifth on)', { d: rows.map((r) => r.dataset.depth), lefts });
      ck(pn.el.querySelector('.sf-layer[data-selected="true"]')?.dataset.id === 'r3', 'the selected row is marked', 0);
      pn.sync({ items: [{ id: 'a', name: 'a' }, { id: 'b', name: 'b' }], selected: null }); ck(pn.el.querySelectorAll('.sf-layer').length === 2 && pn.el.querySelector('.sf-layer').dataset.depth === '0' && pn.el.querySelector('.sf-layer').dataset.movable === 'true', 'a flat list of plain rows (the 3.2.7-E contract) is one level, every row movable', 0);
      pn.dispose(); pn.el.remove();
    }
    // ---------- elements made in the preview among the file's: the records
    {
      const es = createEditState(); const A = es.addElement(SC[0], 'rect').id; const B = es.addElement(SC[0], 'ellipse').id; let sc = await build(0, { added: es.addedFor(PART[0]) }); const again = async () => { sc = await build(0, { added: es.addedFor(PART[0]) }); }; // (the page draws the slide again from the edit-state after every change)
      const base = [2, 3, 4, 5, 6, 7, 8, 9].map((n) => K(0, n)); const lv = () => es.stacksFor(PART[0]).find((x) => x.parentId === null);
      ck(flat(es, sc) === `${sh(B)} ${sh(A)} #9 #8 #7 #6 #5 #4 #3 #2`, 'added elements are listed at the top, above the file\'s', flat(es, sc));
      let r = es.placeElement(sc, B, A, 'below'); await again();
      ck(r.ok && r.changed && same(es.layerOrder(PART[0]), [B, A]) && lv() === undefined && flat(es, sc) === `${sh(A)} ${sh(B)} #9 #8 #7 #6 #5 #4 #3 #2`, 'an added element dropped below another added one: the order of the added records follows (that IS the default order, so no stack record is kept)', [es.layerOrder(PART[0]), lv()]);
      r = es.placeElement(sc, A, K(0, 4), 'below'); await again();
      ck(r.ok && same(lv().order.map(sh), ['#2', '#3', sh(A), '#4', '#5', '#6', '#7', '#8', '#9', sh(B)]) && same(es.layerOrder(PART[0]), [A, B]) && same(lv().orig, base) && flat(es, sc) === `${sh(B)} #9 #8 #7 #6 #5 #4 ${sh(A)} #3 #2`, 'an added element dropped between file elements: the record (with the file\'s own order as orig) and the list agree; the order of the added records is their order on the slide', [lv(), flat(es, sc), es.layerOrder(PART[0])]);
      r = es.placeElement(sc, K(0, 6), B, 'above'); await again(); ck(r.ok && flat(es, sc).startsWith(`#6 ${sh(B)}`) && same(es.layerOrder(PART[0]), [A, B]), 'a file element dropped above an added one', flat(es, sc));
    }
    // ---------- nothing else is ever touched
    ck(SC.map(sigOf).every((s, i) => s === sig0[i]), 'the scenes are exactly as built (z, parents, children, hidden, frames, matrices)', 0);
    ck(docsNow() === docs0 && (await zipKey(N.zip)) === zip0, 'the parsed slide, layout and master documents and every part of the PPTX are byte-identical', 0);
    { const es = createEditState(); es.placeElement(SC[0], f(3), f(7), 'above'); ck(same([es.list(), es.listResizes(), es.listTexts(), es.listStyles(), es.listAdded(), es.listDeleted()], [[], [], [], [], [], []]) && es.listStacks().length === 1, 'a drop writes the stack record and nothing else (no move, resize, text, style, add or delete)', es.listStacks()); }
    return R;
  }, readFileSync(N3).toString('base64'));
  for (const [c, m, x] of res) ok(c, m, x === undefined ? undefined : JSON.parse(x));
}

// ======================================================================================================
async function openRendered(pg, name, file = N3) {
  await pg.goto(BASE + '/index.html'); await pg.waitForSelector('.shell');
  await pg.click('text=Templates >> nth=0'); await pg.waitForSelector('.dropzone');
  const [fc] = await Promise.all([pg.waitForEvent('filechooser'), pg.click('.dropzone')]); await fc.setFiles(file);
  await pg.waitForSelector('.modal #tpl-name'); await pg.fill('#tpl-name', name); await pg.click('.modal >> text=Save to library');
  await pg.waitForFunction((n) => [...document.querySelectorAll('.tpl h3')].some((x) => x.textContent === n), name);
  await pg.click(`.tpl:has-text("${name}") >> text=Preview`); await pg.waitForSelector('.film-item');
  await pg.click('role=tab[name="Rendered"]'); await pg.waitForSelector('.rendered-host .sf-slide .sf-el');
}
const SH = (id) => id.replace(/^ppt\/slides\/slide\d+\.xml/, '');
{
  const ui = await ctx.newPage(); watch(ui, 'desktop: '); await ui.setViewportSize({ width: 1280, height: 1000 });
  const requests = []; ui.on('request', (r) => requests.push(r.url()));
  await openRendered(ui, 'Manual layers');
  const idle = async () => { await ui.waitForTimeout(700); await ui.waitForFunction(() => !document.querySelector('.sf-frame .status') && document.querySelector('.rendered-host .sf-slide') && !document.querySelector('.sf-add-tb').disabled); };
  await idle();
  const slideNo = async (k) => { await ui.click(`.rendered .film-item >> nth=${k}`); await idle(); };
  const domList = () => ui.evaluate(() => [...document.querySelectorAll('.rendered-host .sf-slide .sf-el')].map((n) => n.dataset.id).filter((id) => id.startsWith('ppt/slides/')).map((id) => id.replace(/^ppt\/slides\/slide\d+\.xml/, '')));
  const dom = async () => (await domList()).join(' ');
  const selId = () => ui.evaluate(() => { const i = document.querySelector('.rendered-host .sf-sel')?.dataset.for; return i ? i.replace(/^ppt\/slides\/slide\d+\.xml/, '') : null; });
  const status = () => ui.evaluate(() => document.querySelector('.sf-sel-status').textContent);
  const panel = () => ui.evaluate(() => { const p = document.querySelector('.sf-layers'); const q = (r) => r.dataset.id.replace(/^ppt\/slides\/slide\d+\.xml/, ''); return { hidden: p.hidden || getComputedStyle(p).display === 'none', rows: [...p.querySelectorAll('.sf-layer')].map(q), depth: [...p.querySelectorAll('.sf-layer')].map((r) => `${q(r)}:${r.dataset.depth}`), ops: Object.fromEntries([...p.querySelectorAll('.sf-layer-op')].map((b) => [b.dataset.op, !b.disabled])), count: p.querySelector('.sf-layers-count').textContent, marked: [...p.querySelectorAll('.sf-layer[data-selected="true"]')].map(q), movable: Object.fromEntries([...p.querySelectorAll('.sf-layer')].map((r) => [q(r), r.dataset.movable === 'true'])), names: [...p.querySelectorAll('.sf-layer')].map((r) => r.querySelector('.sf-layer-name').textContent) }; });
  const probe = () => ui.evaluate(() => { const l = document.querySelector('.sf-layer-list'); const q = (r) => r.dataset.id.replace(/^ppt\/slides\/slide\d+\.xml/, ''); const rs = [...l.querySelectorAll('.sf-layer')]; return { dragging: l.dataset.dragging || null, dropOk: l.dataset.dropOk || null, drop: rs.filter((r) => r.dataset.drop).map((r) => `${q(r)}:${r.dataset.drop}`), noDrop: rs.filter((r) => r.dataset.noDrop).map(q), dim: rs.filter((r) => r.dataset.dragging).map(q) }; });
  const prep = (big = true) => ui.evaluate((b) => { const l = document.querySelector('.sf-layer-list'); l.style.maxHeight = b ? 'none' : ''; l.scrollIntoView({ block: 'center' }); }, big);
  const rect = (id) => ui.evaluate((s) => { const r = document.querySelector(`.sf-layer[data-id$="${s}"]`).getBoundingClientRect(); return { x: r.left, y: r.top, w: r.width, h: r.height, b: r.bottom }; }, id);
  const gripC = (id) => ui.evaluate((s) => { const g = document.querySelector(`.sf-layer[data-id$="${s}"] .sf-layer-grip`).getBoundingClientRect(); return { x: g.left + g.width / 2, y: g.top + g.height / 2 }; }, id);
  const yAt = async (id, f) => { const r = await rect(id); return r.y + r.h * f; }; // f = 0.25: the upper part of the row (a line ABOVE it), 0.75: the lower part
  const pressGrip = async (id) => { await prep(); const g = await gripC(id); await ui.mouse.move(g.x, g.y); await ui.mouse.down(); return g; };
  const toY = async (spec) => (typeof spec === 'function' ? spec() : Array.isArray(spec) ? yAt(spec[0], spec[1]) : spec); // (resolved after the panel is scrolled into place: the page may move)
  const dragTo = async (id, spec, { hold = false, probeIt = false } = {}) => { const g = await pressGrip(id); const y = await toY(spec); await ui.mouse.move(g.x, g.y + (y > g.y ? 6 : -6), { steps: 2 }); await ui.mouse.move(g.x + 3, y, { steps: 8 }); const p = probeIt ? await probe() : null; if (!hold) { await ui.mouse.up(); await idle(); } return p; };
  const rowClick = async (id) => { await prep(); await ui.click(`.sf-layer[data-id$="${id}"] .sf-layer-pick`); await ui.waitForTimeout(250); };
  const op = async (o) => { await ui.click(`.sf-layer-op[data-op="${o}"]`); await idle(); };
  const store = () => ui.evaluate(async () => ({ ls: JSON.stringify({ ...localStorage }), dbs: ((await indexedDB.databases?.()) || []).map((d) => d.name).sort().join() }));
  const store0 = await store();
  const slideBox = () => ui.evaluate(() => { const r = document.querySelector('.rendered-host .sf-slide').getBoundingClientRect(); return { x: r.left, y: r.top, s: r.width / 960 }; });
  const clickAt = async (x, y) => { await ui.evaluate(() => document.querySelector('.rendered-host .sf-slide').scrollIntoView({ block: 'center' })); await ui.waitForTimeout(80); const b = await slideBox(); await ui.mouse.click(b.x + x * b.s, b.y + y * b.s); await ui.waitForTimeout(300); };
  const clickEl = async (id, dx = 6, dy = 6) => { await ui.evaluate(() => document.querySelector('.rendered-host .sf-slide').scrollIntoView({ block: 'center' })); await ui.waitForTimeout(80); const r = await ui.evaluate((k) => { const b = document.querySelector(`.rendered-host .sf-slide .sf-el[data-id$="${k}"]`).getBoundingClientRect(); return { x: b.left, y: b.top }; }, id); await ui.mouse.click(r.x + dx, r.y + dy); await ui.waitForTimeout(300); };
  const refDrop = (arr, id, target, side) => { const rest = arr.filter((k) => k !== id); const at = rest.indexOf(target); rest.splice(side === 'above' ? at + 1 : at, 0, id); return rest; };
  const nReq0 = requests.length;

  // ---------------- slide 1: a flat stack with a hidden element
  section('desktop, slide 1 (flat): the list, drags in both directions, drop lines');
  let exp = ['#2', '#3', '#4', '#5', '#6', '#7', '#8', '#9']; // lowest first (= the DOM order)
  let p = await panel();
  ok(!p.hidden && p.rows.join(' ') === '#9 #8 #7 #6 #5 #4 #3 #2' && p.count === '8 layers' && p.marked.length === 0, 'the panel lists the file\'s elements, topmost first, none marked', p);
  ok(p.movable['#5'] === false && ['#9', '#8', '#7', '#6', '#4', '#3', '#2'].every((k) => p.movable[k]), 'the hidden row is marked as one that cannot be dragged; the others can', p.movable);
  ok(p.names.includes('f-hidden') && p.names.includes('f-pic'), 'rows carry the names of the elements', p.names);
  await prep(); const hint = await ui.evaluate(() => document.querySelector('.sf-layer[data-id$="#5"] .sf-layer-hint').textContent); ok(/hidden/.test(hint), 'the hidden row says it is hidden', hint);

  // upwards: f-blue above f-text
  let pr = await dragTo('#3', ['#7', 0.25], { hold: true, probeIt: true });
  ok(pr.dragging === 'true' && pr.drop.join() === '#7:before' && pr.dropOk === 'true' && pr.dim.join() === '#3', 'while dragging upwards: a line above the row it would land on, the dragged row dimmed, the list says a drop is possible', pr);
  await ui.mouse.up(); await idle();
  exp = refDrop(exp, '#3', '#7', 'above');
  ok((await dom()) === exp.join(' '), 'dropped: the canvas order changes at once (drawing order = new order)', await dom());
  p = await panel(); ok(p.rows.join(' ') === exp.slice().reverse().join(' ') && p.marked.join() === '#3' && (await selId()) === '#3', 'the panel shows the same order and the dropped element stays selected (row marked, selection frame on the slide)', p);
  ok(/^Moved “f-blue” to layer \d of 8 from the top \(preview only: not saved\)\.$/.test(await status()), 'the status line says where it went', await status());
  pr = await probe(); ok(pr.dragging === null && pr.drop.length === 0 && pr.dim.length === 0 && pr.noDrop.length === 0, 'after the drop no mark is left on any row', pr);
  // downwards: f-line below f-green
  pr = await dragTo('#8', ['#4', 0.75], { hold: true, probeIt: true });
  ok(pr.drop.join() === '#2:before', 'while dragging downwards: the line is under the row it would land below (drawn as the top of the row after it)', pr);
  await ui.mouse.up(); await idle();
  exp = refDrop(exp, '#8', '#4', 'below'); ok((await dom()) === exp.join(' ') && (await selId()) === '#8', 'dropped below it: moved down, and still selected', { d: await dom(), exp: exp.join(' ') });
  // right to the very bottom / top
  pr = await dragTo('#9', async () => (await rect('#2')).b + 12, { hold: true, probeIt: true }); ok(pr.drop.join() === '#2:after', 'below the last row: the line is under the last row', pr);
  await ui.mouse.up(); await idle(); exp = refDrop(exp, '#9', '#2', 'below'); ok((await dom()) === exp.join(' '), 'dropped at the very bottom', await dom());
  const first = (await panel()).rows[0];
  pr = await dragTo('#2', async () => (await rect(first)).y - 10, { hold: true, probeIt: true }); ok(pr.drop.join() === `${first}:before`, 'above the first row: the line is over the first row', pr);
  await ui.mouse.up(); await idle(); exp = refDrop(exp, '#2', first, 'above'); ok((await dom()) === exp.join(' ') && (await panel()).rows[0] === '#2', 'dropped at the very top', { d: await dom(), exp: exp.join(' ') });
  // a drop where it is, a tiny movement, Escape, a hidden row
  const before = await dom(); const st0 = await status();
  await dragTo('#4', ['#4', 0.25]); const sA = await status(); await dragTo('#4', ['#4', 0.8]); ok((await dom()) === before && sA === st0 && (await status()) === st0, 'a drop on its own row (its upper or its lower half) does nothing and says nothing', { d: await dom(), sA, s: await status() });
  const g4 = await gripC('#4'); await ui.mouse.move(g4.x, g4.y); await ui.mouse.down(); await ui.mouse.move(g4.x, g4.y + 2); await ui.mouse.up(); await idle(); ok((await dom()) === before && (await probe()).dragging === null, 'a press that hardly moves is not a drag', await dom());
  pr = await dragTo('#4', ['#7', 0.25], { hold: true, probeIt: true }); await ui.keyboard.press('Escape'); const pe = await probe(); await ui.mouse.up(); await idle();
  ok(pr.dragging === 'true' && pe.dragging === null && pe.drop.length === 0 && (await dom()) === before, 'Escape in the middle of a drag drops nothing and clears the marks', { pr, pe });
  pr = await dragTo('#5', ['#9', 0.25], { hold: true, probeIt: true }); await ui.mouse.up(); await idle(); ok(pr.dragging === null && pr.drop.length === 0 && (await dom()) === before, 'the hidden row cannot be dragged: no drag even starts', pr);
  const off = await ui.evaluate(() => [...document.querySelectorAll('.sf-layer-grip[data-off="true"]')].map((g) => g.parentElement.dataset.id.replace(/^ppt\/slides\/slide\d+\.xml/, ''))); ok(off.join() === '#5', 'only its grip is marked as one that cannot drag', off);
  ok((await panel()).movable['#5'] === false, 'and it is still listed', 0);

  // ---------------- selection sync and the four buttons
  section('desktop, slide 1: selection sync (panel <-> slide) and the four buttons');
  await rowClick('#6'); ok((await selId()) === '#6' && (await panel()).marked.join() === '#6', 'a click on a row selects that element on the slide and marks the row', { s: await selId(), p: (await panel()).marked });
  await clickAt(590, 130); p = await panel(); ok((await selId()) === '#4' && p.marked.join() === '#4', 'a click on the slide selects an element and the panel marks its row', { s: await selId(), m: p.marked });
  ok(p.ops.front && p.ops.forward && p.ops.backward && p.ops.back, 'the four buttons are on for the selected element', p.ops);
  const d1 = await dom(); await op('front'); ok((await domList()).at(-1) === '#4' && (await selId()) === '#4' && (await panel()).marked.join() === '#4', 'Bring to front still works (and keeps the selection)', await dom());
  await op('backward'); const d2 = await domList(); ok(d2.indexOf('#4') === d2.length - 2, 'Send backward still works', d2.join(' '));
  await op('forward'); await op('back'); ok((await domList())[0] === '#4', 'Bring forward and Send to back still work', await dom());
  await rowClick('#5'); ok((await selId()) === '#4', 'a click on the hidden row selects nothing new (the selection stays where it was)', await selId()); ok(/not drawn/.test(await status()), 'and says it is not drawn', await status());
  await rowClick('#9'); await ui.focus('.sf-layer[data-id$="#9"] .sf-layer-pick'); const k0 = await dom(); await ui.keyboard.press('Alt+ArrowDown'); await idle(); ok((await dom()) !== k0, 'Alt+Down on a focused row still moves it', await dom());
  // a drop then the buttons act on the dropped element
  exp = await domList(); await dragTo('#3', async () => yAt((await panel()).rows[0], 0.25)); ok((await selId()) === '#3', 'after a drop the buttons act on the dropped element', await selId());
  await op('back'); ok((await domList())[0] === '#3', 'Send to back on it', await dom());

  // ---------------- mixed: elements made in the preview among the file's
  section('desktop, slide 1: elements made in the preview and the file\'s elements in ONE list');
  await ui.click('.sf-add-sh[data-shape="rect"]'); await idle(); const A = await selId(); await ui.click('.sf-add-sh[data-shape="rect"]'); await idle(); const B = await selId();
  p = await panel(); const base0 = (await domList()).filter((k) => k !== A && k !== B);
  ok(A && B && A !== B && p.rows[0] === B && p.rows[1] === A && p.count === '10 layers' && p.rows.slice(2).join(' ') === base0.slice().reverse().join(' ') && p.marked.join() === B, 'two added shapes are at the top of the list, above the file\'s elements; the newest is marked', p);
  ok(p.movable[A] && p.movable[B], 'added rows can be dragged', p.movable);
  let ex = await domList(); // lowest first
  await dragTo(A, async () => yAt('#4', 0.75)); ex = refDrop(ex, A, '#4', 'below');
  ok((await dom()) === ex.join(' ') && (await selId()) === A, 'an ADDED element dropped below a file element: it goes between the file\'s elements (z order = the list)', { d: await dom(), ex: ex.join(' ') });
  p = await panel(); ok(p.rows.join(' ') === ex.slice().reverse().join(' '), 'the list is exactly the slide\'s order', { r: p.rows, ex });
  await dragTo('#6', async () => yAt(B, 0.25)); ex = refDrop(ex, '#6', B, 'above');
  ok((await dom()) === ex.join(' ') && (await selId()) === '#6', 'a FILE element dropped above an added one', { d: await dom(), ex: ex.join(' ') });
  await dragTo(B, async () => yAt('#8', 0.25)); ex = refDrop(ex, B, '#8', 'above'); ok((await dom()) === ex.join(' '), 'an added element dropped above a file element (the other way)', { d: await dom(), ex: ex.join(' ') });
  await op('back'); ex = [B, ...ex.filter((k) => k !== B)]; ok((await domList())[0] === B && (await selId()) === B, 'the buttons still work on an added element', await dom());
  // the order survives a redraw of the slide (switching away and back) and a duplicate
  const keep = await dom(); await slideNo(1); await slideNo(0); ok((await dom()) === keep && (await panel()).rows.join(' ') === (await domList()).slice().reverse().join(' '), 'switching to another slide and back keeps the order of the whole stack', { keep, now: await dom() });
  await rowClick(A); await ui.click('.sf-add-dup'); await idle(); const dupId = await selId(); p = await panel(); ok(dupId && dupId !== A && p.rows.includes(dupId) && p.count === '11 layers' && p.rows.join(' ') === (await domList()).slice().reverse().join(' '), 'Duplicate adds a row that follows the slide', { dupId, rows: p.rows });
  await ui.click('.sf-add-rm'); await idle(); p = await panel(); ok(!p.rows.includes(dupId) && p.count === '10 layers' && p.rows.join(' ') === (await domList()).slice().reverse().join(' '), 'Remove takes it out of the list and the slide', p.rows);
  await rowClick(A); await ui.click('.sf-add-rm'); await rowClick(B); await ui.click('.sf-add-rm'); await idle(); p = await panel(); ok(!p.rows.includes(A) && !p.rows.includes(B) && p.count === '8 layers', 'the added elements are removed: the file\'s eight are listed', p.rows);

  // ---------------- slide 2: groups
  section('desktop, slide 2 (groups in groups): levels, boundaries, groups as units');
  await slideNo(1); await prep();
  const tree0 = '#26 #28 #27 #23 #25 #24 #21 #22 #19 #20 #18 #11 #17 #13 #16 #15 #14 #12 #10';
  p = await panel(); ok(p.rows.join(' ') === tree0 && p.count === '19 layers', 'the panel lists every element, a group followed by what is inside it', p.rows);
  ok(p.depth.join(' ') === '#26:0 #28:1 #27:1 #23:0 #25:1 #24:1 #21:0 #22:1 #19:0 #20:1 #18:0 #11:0 #17:1 #13:1 #16:2 #15:2 #14:2 #12:1 #10:0', 'children are indented one level per group (groups in groups too)', p.depth);
  ok(p.movable['#21'] === false && p.movable['#22'] === false && p.movable['#11'] && p.movable['#12'], 'the group with nothing drawn and its hidden child cannot be dragged; the others can', p.movable);
  const indent = await ui.evaluate(() => [...document.querySelectorAll('.sf-layer')].map((r) => Math.round(r.querySelector('.sf-layer-name').getBoundingClientRect().left - document.querySelector('.sf-layer-list').getBoundingClientRect().left)));
  ok(indent[0] === indent[10] && indent[1] > indent[0] && indent[14] > indent[12] && indent[12] > indent[11], 'the indent really grows with the level', indent);
  const kids = (list, g) => { const i = list.indexOf(g); return i; };
  const contigDom = async () => { const d = await domList(); const all = { '#11': ['#12', '#13', '#14', '#15', '#16', '#17'], '#13': ['#14', '#15', '#16'], '#23': ['#24', '#25'], '#26': ['#27', '#28'] }; for (const [g, c] of Object.entries(all)) { const ix = c.filter((k) => d.includes(k)).map((k) => d.indexOf(k)); if (Math.min(...ix) !== d.indexOf(g) + 1 || Math.max(...ix) - Math.min(...ix) + 1 !== ix.length) return `block of ${g}`; } return null; };
  ok((await contigDom()) === null, 'to begin with, every group is one block on the slide', await dom());

  // a child inside its group
  let dd = await dom();
  pr = await dragTo('#12', ['#17', 0.25], { hold: true, probeIt: true });
  ok(pr.drop.join() === '#17:before' && pr.dropOk === 'true' && pr.dim.join() === '#12', 'dragging a child over its siblings: the line is where it would land', pr);
  ok(pr.noDrop.includes('#18') && pr.noDrop.includes('#10') && pr.noDrop.includes('#26') && pr.noDrop.includes('#11') && !pr.noDrop.includes('#16') && !pr.noDrop.includes('#13') && !pr.noDrop.includes('#17'), 'the rows that are no place for it (the other levels) are dimmed; its siblings and the whole block of a sibling are not', pr.noDrop);
  await ui.mouse.up(); await idle();
  p = await panel(); ok(p.rows.join(' ') === '#26 #28 #27 #23 #25 #24 #21 #22 #19 #20 #18 #11 #12 #17 #13 #16 #15 #14 #10' && (await selId()) === '#12' && (await contigDom()) === null, 'dropped inside the group: it went above its sibling, the group is still one block, the child is selected', { r: p.rows.join(' '), d: await dom() });
  // out of the group: onto a root row, onto another group's child
  dd = await dom(); const rowsBefore = (await panel()).rows.join(' '); const stBefore = await status();
  pr = await dragTo('#12', ['#18', 0.5], { hold: true, probeIt: true });
  ok(pr.dropOk === 'false' && pr.drop.length === 0 && pr.noDrop.includes('#18'), 'a child over a row of another level: no line, the list says it is not a place', pr);
  await ui.mouse.up(); await idle(); ok((await dom()) === dd && (await panel()).rows.join(' ') === rowsBefore && /own level/.test(await status()), 'released there: nothing moves (it cannot leave its group) and the status line says it stays on its own level', { d: await dom(), dd, st: await status() });
  pr = await dragTo('#12', ['#23', 0.5], { hold: true, probeIt: true }); await ui.mouse.up(); await idle(); ok(pr.dropOk === 'false' && (await dom()) === dd, 'and not into another group either', pr);
  // a root element over a group's children: it is dropped next to the GROUP (unit), never inside
  pr = await dragTo('#18', ['#14', 0.75], { hold: true, probeIt: true });
  ok(pr.drop.join() === '#10:before' && pr.dropOk === 'true', 'a root element over a group\'s children: the line is at the GROUP\'s edge (under its whole block), not between its children', pr);
  await ui.mouse.up(); await idle(); p = await panel(); const dl = await domList();
  ok((await contigDom()) === null && dl.indexOf('#18') < dl.indexOf('#11') && p.rows.indexOf('#10') === p.rows.indexOf('#18') + 1 && p.depth.includes('#18:0'), 'dropped: it is right below the group (the whole block is above it), the group is still one block, it did not go inside', { r: p.rows.join(' '), d: dl.join(' ') });
  // a group is one unit
  const topRow = (await panel()).rows[0];
  await dragTo('#11', async () => (await rect(topRow)).y + 4); p = await panel();
  ok(p.rows[0] === '#11' && p.rows.slice(0, 7).sort().join() === ['#11', '#12', '#13', '#14', '#15', '#16', '#17'].sort().join() && (await contigDom()) === null, 'a group dropped at the top takes its children along: all of its rows are the first rows and it is one block on the slide', { r: p.rows.join(' '), d: await dom() });
  ok((await selId()) === null, 'a group is not selected on the slide (it cannot be), the slide shows no selection', await selId());
  ok(p.marked.join() === '#11', 'but the panel keeps the group as its chosen row', p.marked); ok(/arranged as one unit|Moved “grp-outer”/.test(await status()), 'and the status says what happened', await status());
  ok(p.ops.back && p.ops.backward && !p.ops.front && !p.ops.forward, 'the four buttons are for the group as a unit: it is on top, so only the two that move it down are on', p.ops);
  await op('back'); p = await panel(); ok(p.rows.at(-7) === '#11' && new Set(p.rows.slice(-7)).size === 7 && ['#12', '#13', '#14', '#15', '#16', '#17'].every((k) => p.rows.slice(-6).includes(k)) && (await contigDom()) === null && p.marked.join() === '#11', 'Send to back moves the whole group (still chosen, still one block, all its rows at the bottom of the list)', { r: p.rows.join(' ') });
  ok(p.ops.front && !p.ops.back && !p.ops.backward, 'and the buttons follow where it is (it is at the back: Bring to front is on, Send to back is off)', p.ops);

  // clicking rows: a group, a child, a not-drawn group
  await rowClick('#12'); ok((await selId()) === '#12', 'select a child first', await selId());
  await rowClick('#23'); p = await panel(); ok((await selId()) === null && p.marked.join() === '#23' && /Group “grp-two”/.test(await status()), 'a click on a group row chooses the group on the panel only (no selection on the slide)', { s: await selId(), m: p.marked, t: await status() });
  await rowClick('#25'); p = await panel(); ok((await selId()) === '#25' && p.marked.join() === '#25', 'a click on a child selects it on the slide and takes over the panel\'s pick', { s: await selId(), m: p.marked });
  await rowClick('#23'); await clickAt(10, 10); p = await panel(); ok(p.marked.length <= 1, 'the group pick and a click on the slide never mark two rows', p.marked);
  await rowClick('#21'); p = await panel(); ok(Object.values(p.ops).every((v) => !v) && p.marked.join() === '#21', 'a group with nothing drawn can be chosen but cannot be arranged: the four buttons are off', p.ops);
  const gridBox = await ui.evaluate(() => document.documentElement.scrollWidth <= window.innerWidth + 1); ok(gridBox, 'the page does not scroll sideways with the indented list');

  // ---------------- stale and deleted
  section('desktop, slide 2: deleted, stale and long lists');
  await rowClick('#25'); ok((await selId()) === '#25', 'select a file element to delete', await selId());
  await ui.click('.sf-add-rm'); await idle(); p = await panel(); ok(!p.rows.includes('#25') && p.rows.includes('#23') && p.rows.includes('#24') && p.count === '18 layers', 'a deleted element leaves the list (its group and its sibling stay listed)', p.rows);
  ok(!(await domList()).includes('#25') && (await contigDom()) === null, 'and the slide (the group is still one block)', await dom());
  // a drag in progress when its element is deleted from under it: the drop drops nothing
  await rowClick('#18'); const dq = await dom(); const gp = await pressGrip('#10'); await ui.mouse.move(gp.x, gp.y - 8, { steps: 2 }); await ui.mouse.move(gp.x, gp.y - 60, { steps: 4 });
  await ui.evaluate(() => document.querySelector('.sf-add-rm').click()); await ui.waitForTimeout(900); const pm = await probe(); await ui.mouse.up(); await idle();
  p = await panel(); ok(pm.dragging === null && !p.rows.includes('#18') && !(await domList()).includes('#18') && (await domList()).join(' ') === dq.replace(' #18', '').replace('#18 ', ''), 'the list changed under a drag (the element was deleted): the drag is cancelled and the release moves nothing', { pm, d: await dom(), dq });
  // a selection made on the slide brings its row into view in a long list
  await prep(false); await ui.evaluate(() => { document.querySelector('.sf-layer-list').scrollTop = 0; }); await clickEl('#10', 8, 8); const rv = await ui.evaluate(() => { const l = document.querySelector('.sf-layer-list').getBoundingClientRect(); const r = document.querySelector('.sf-layer[data-selected="true"]')?.getBoundingClientRect(); return r ? { inside: r.top >= l.top - 1 && r.bottom <= l.bottom + 1, top: document.querySelector('.sf-layer-list').scrollTop } : null; });
  ok((await selId()) === '#10' && rv && rv.inside && rv.top > 0, 'a click on the slide on an element far down the list: its row is scrolled into view in the panel', { s: await selId(), rv });
  // a long list scrolls while a drag is held at its edge
  await prep(false); await ui.evaluate(() => { document.querySelector('.sf-layer-list').scrollTop = 0; }); const sc0 = await ui.evaluate(() => { const l = document.querySelector('.sf-layer-list'); return { top: l.scrollTop, can: l.scrollHeight > l.clientHeight, h: l.clientHeight }; });
  ok(sc0.can && sc0.top === 0, 'the list is taller than its window (it scrolls)', sc0);
  const gt = await gripC((await panel()).rows[0]); const lb = await ui.evaluate(() => { const r = document.querySelector('.sf-layer-list').getBoundingClientRect(); return { top: r.top, bottom: r.bottom }; });
  await ui.mouse.move(gt.x, gt.y); await ui.mouse.down(); await ui.mouse.move(gt.x, gt.y + 10, { steps: 2 }); await ui.mouse.move(gt.x, lb.bottom - 6, { steps: 6 }); await ui.waitForTimeout(700);
  const sc1 = await ui.evaluate(() => document.querySelector('.sf-layer-list').scrollTop); const pa = await probe();
  ok(sc1 > 40, 'held near the bottom edge, the drag scrolls the list', sc1);
  ok(pa.drop.length === 1 && pa.dragging === 'true', 'and the line follows (one line, a drag in progress)', pa);
  await ui.mouse.move(gt.x, lb.top + 4, { steps: 4 }); await ui.waitForTimeout(900); const sc2 = await ui.evaluate(() => document.querySelector('.sf-layer-list').scrollTop); ok(sc2 < sc1, 'held near the top edge it scrolls back', { sc1, sc2 });
  const dEsc = await dom(); await ui.keyboard.press('Escape'); await ui.mouse.up(); await idle(); ok((await dom()) === dEsc && (await probe()).dragging === null, 'Escape ends it without moving anything', await dom());

  // ---------------- slide 3: alternate content, no position, SmartArt
  section('desktop, slide 3 (alternate content, placeholder with no position, SmartArt)');
  await slideNo(2); await prep(); p = await panel();
  ok(p.rows.join(' ') === '#46 #45 #44 @6 #40 #43 @5/3 #41 #32 @3 #30', 'the wrappers are one row each; what is inside them is not listed', p.rows);
  ok(p.movable['#44'] === false && p.movable['@6'] === false && p.movable['@3'] === true && p.movable['#45'] !== undefined, 'the element with no position and the content part cannot be dragged; the wrapper can', p.movable);
  ok(p.names[p.rows.indexOf('@3')] === 'Alternate content', 'the wrapper row is called "Alternate content"', p.names);
  await clickEl('#31', 6, 6); p = await panel(); ok((await selId()) === '#31' && p.marked.join() === '@3' && Object.values(p.ops).every((v) => !v), 'an element inside alternate content, selected on the slide, is shown on its wrapper\'s row; its order cannot be changed (the four buttons are off)', { s: await selId(), m: p.marked, o: p.ops });
  await clickEl('#42', 6, 6); p = await panel(); ok((await selId()) === '#42' && p.marked.join() === '@5/3', 'the same inside a group: the wrapper in that group is marked', { s: await selId(), m: p.marked });
  await ui.evaluate(() => document.querySelector('.sf-layer-op[data-op="front"]').removeAttribute('disabled')); await ui.click('.sf-layer-op[data-op="front"]', { force: true }); await idle(); ok((await domList()).join(' ') === '#30 #31 #32 #40 #41 #42 #43 #45 #46'.split(' ').join(' ') && /inside alternate content/.test(await status()), 'a forced click on a button for it is refused with the reason, nothing moves', { d: await dom(), s: await status() });
  const d3 = await dom(); await dragTo('@3', ['#46', 0.25]); const d3b = await dom(); ok(d3b !== d3 || (await panel()).rows[0] === '@3', 'a wrapper is dragged as one unit', { d3, d3b });
  p = await panel(); ok(p.rows[0] === '@3' && p.marked.join() === '@3' && (await selId()) === null, 'it is on top, chosen on the panel, nothing selected on the slide', p);
  await dragTo('#44', ['#46', 0.25]); ok((await dom()) === d3b, 'the element with no position cannot be dragged', await dom());
  await rowClick('#40'); ok(/Group “grp-alt”/.test(await status()), 'a group that holds a wrapper is chosen like any group', await status());

  // ---------------- one slide only, other slides
  section('desktop: other slides, the preview only');
  await slideNo(3); p = await panel(); ok(p.rows.join(' ') === '#50' && p.count === '1 layer', 'a one-element slide lists its element', p);
  await slideNo(4); p = await panel(); ok(p.rows.join(' ') === '#61 #60', 'a two-element slide lists both', p.rows);
  ok((await dom()) === '#60 #61', 'drawn in the file\'s order', await dom()); await dragTo('#60', ['#61', 0.25]); ok((await dom()) === '#61 #60' && (await panel()).rows.join(' ') === '#60 #61', 'and reorders them (a drop above the top row)', { d: await dom(), p: (await panel()).rows });
  await slideNo(0); ok((await panel()).rows.join(' ') === (await domList()).slice().reverse().join(' ') && (await panel()).rows.length === 8, 'back on slide 1 the list is the slide\'s order (what was done there is kept, the other slides did not touch it)', { r: (await panel()).rows, d: await dom() });
  const store1 = await store(); ok(store1.ls === store0.ls && store1.dbs === store0.dbs, 'nothing was saved (no localStorage, no IndexedDB)', { store0, store1 });
  const extra = requests.slice(nReq0).filter((u) => !u.startsWith(BASE) && !/^(blob|data):/.test(u)); ok(extra.length === 0, 'no request left the page while dragging', extra);
}

// ======================================================================================================
section('phone (touch): a finger drags the grip, the list still scrolls');
{
  const mctx = await browser.newContext({ viewport: { width: 390, height: 844 }, hasTouch: true, isMobile: true, deviceScaleFactor: 2 });
  const ui = await mctx.newPage(); watch(ui, 'phone: ');
  await openRendered(ui, 'Phone manual layers');
  const idle = async () => { await ui.waitForTimeout(700); await ui.waitForFunction(() => !document.querySelector('.sf-frame .status') && document.querySelector('.rendered-host .sf-slide') && !document.querySelector('.sf-add-tb').disabled); };
  await idle();
  const domList = () => ui.evaluate(() => [...document.querySelectorAll('.rendered-host .sf-slide .sf-el')].map((n) => n.dataset.id).filter((id) => id.startsWith('ppt/slides/')).map((id) => id.replace(/^ppt\/slides\/slide\d+\.xml/, '')));
  const cdp = await mctx.newCDPSession(ui);
  const touch = (type, x, y) => cdp.send('Input.dispatchTouchEvent', { type, touchPoints: type === 'touchEnd' ? [] : [{ x, y, id: 1 }] });
  await ui.evaluate(() => { const l = document.querySelector('.sf-layer-list'); l.style.maxHeight = 'none'; l.scrollIntoView({ block: 'center' }); });
  await ui.waitForTimeout(200);
  const c = (id, f = 0.5) => ui.evaluate(({ s, f }) => { const r = document.querySelector(`.sf-layer[data-id$="${s}"]`); const b = r.getBoundingClientRect(); const g = r.querySelector('.sf-layer-grip').getBoundingClientRect(); return { gx: g.left + g.width / 2, gy: g.top + g.height / 2, y: b.top + b.height * f }; }, { s: id, f });
  const hit = await ui.evaluate(() => { const g = document.querySelector('.sf-layer[data-id$="#3"] .sf-layer-grip').getBoundingClientRect(); return Math.round(Math.min(g.width, g.height)); });
  ok(hit >= 20, 'the grip is a usable touch target', hit);
  const before = (await domList()).join(' ');
  const from = await c('#3'); const to = await c('#7', 0.2);
  await touch('touchStart', from.gx, from.gy); for (let k = 1; k <= 8; k++) await touch('touchMove', from.gx, from.gy + (to.y - from.gy) * (k / 8)); const mid = await ui.evaluate(() => ({ d: document.querySelector('.sf-layer-list').dataset.dragging || null, drop: [...document.querySelectorAll('.sf-layer[data-drop]')].map((r) => r.dataset.drop) }));
  await touch('touchEnd'); await idle(); const after = (await domList()).join(' ');
  ok(mid.d === 'true' && mid.drop.length === 1, 'a finger on the grip starts a drag and the line shows', mid);
  ok(before === '#2 #3 #4 #5 #6 #7 #8 #9' && after === '#2 #4 #5 #6 #7 #3 #8 #9', 'released: the element moved (touch), same result as with the mouse', { before, after });
  ok(await ui.evaluate(() => document.documentElement.scrollWidth <= window.innerWidth + 1), 'the page does not scroll sideways on a phone');
  await mctx.close();
}

// ======================================================================================================
section('page health');
ok(consoleErrors.length === 0, 'no console errors / CSP violations during the run', consoleErrors);
await browser.close(); server.close();
console.log(`\n${pass} passed, ${fail} failed`);
process.exit(fail ? 1 : 0);
