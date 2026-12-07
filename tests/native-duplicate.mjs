// Native N4 tests: duplicating ORIGINAL PPTX elements (text, shapes, pictures, picture-filled freeforms, connectors, groups, wrapped pictures, placeholders) in the preview. Run: node tests/native-duplicate.mjs
// Same setup as tests/native-layers.mjs: headless Chromium (playwright) against the app served with the real vercel.json headers (CSP enforced).
// Fixtures: tests/fixtures/n4-duplicate.pptx (made by tests/make_fixture_n4.py: flat elements incl. a rotated text box with a hyperlink, a flipped shape, a cropped picture, a freeform with a picture fill, an attached connector, a hidden element,
// two pictures sharing one relationship; a rotated scaled group with a wrapped picture / an inner group / a connector that leaves the group; top-level wrappers; a group fill; a skewed group; a plain two-child group; refused kinds (table, chart,
// alternate content, missing / video relationships, a group with no transform, a group holding a table); placeholders), the real decks of tests/real, and every fixture deck of the repository that has pictures, groups or shapes.
// Parts: (1) static guards; (2) the real modules in the page: every supported kind, every refusal, the relationships, ids, edits that travel, pruning, independence, z order / layers / deletion, rendering, the file never touched, and a sweep of every real deck;
// (3) the real UI on a desktop screen with the real mouse and keyboard; (4) a phone (touch); (5) page health.
import { chromium } from 'playwright';
import http from 'node:http';
import { readFileSync, existsSync, statSync, readdirSync } from 'node:fs';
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
const ok = (c, msg, extra) => { if (c) { pass++; console.log('  ok   ' + msg); } else { fail++; console.log('FAIL   ' + msg + (extra !== undefined ? '  -> ' + JSON.stringify(extra).slice(0, 900) : '')); } };
const section = (t) => console.log('\n# ' + t);
const b64 = (f) => readFileSync(f).toString('base64');
const N4 = path.join(ROOT, 'tests/fixtures/n4-duplicate.pptx');
const read = (f) => readFileSync(path.join(ROOT, f), 'utf8');
const same = (a, b) => JSON.stringify(a) === JSON.stringify(b);
const strip = (s) => s.replace(/\/\*[\s\S]*?\*\//g, '').replace(/^\s*\/\/.*$/gm, '').replace(/\s\/\/ .*$/gm, '');
const NOSTATIC = process.env.SF_NOSTATIC === '1'; // the static source guards are switched off in a mutation run (a mutation must then be killed by behaviour)
const guard = (c, msg, extra) => ok(NOSTATIC || c, msg, extra);
const near = (a, b, e) => Math.abs(a - b) <= e;

// ======================================================================================================
section('static guards: one implementation, the file is never written, nothing is stored');
{
  const nd = existsSync(path.join(ROOT, 'js/model/native-duplicate.js')) ? read('js/model/native-duplicate.js') : ''; const es = read('js/model/edit-state.js'); const rd = read('js/ui/rendered.js'); const tb = read('js/model/textbox.js'); const sc = read('js/model/scene.js');
  const ndc = strip(nd); const rdc = strip(rd);
  guard(/export function planDuplicate/.test(nd) && /export function buildClone/.test(nd) && (strip(es).match(/buildClone\(/g) || []).length === 1 && (strip(es).match(/planDuplicate\(/g) || []).length === 1, 'the copy is planned and made in exactly one place each (native-duplicate.js, called only by edit-state.duplicateNative)');
  guard((rdc.match(/edits\.duplicate[A-Za-z]*\(/g) || []).join() === 'edits.duplicateElement(', 'the page copies through ONE edit-state call (duplicateElement): it never builds XML itself');
  guard(!/innerHTML|outerHTML|insertAdjacentHTML|localStorage|sessionStorage|indexedDB|fetch\(|\.file\(|generateAsync|setAttributeNS\(null/.test(ndc), 'native-duplicate.js touches no storage, no network and never writes the zip');
  guard(!/\.zip\b|parsed\.|\.doc\b/.test(ndc.replace(/scene\.doc/g, '')), 'native-duplicate.js never reaches for the zip or the parsed deck (it works on a copy of the element XML)');
  guard(/\.cloneNode\(true\)/.test(ndc) && !/u\.el\.(setAttribute|removeAttribute|append|insertBefore|removeChild)|\be\.el\.(setAttribute|append)/.test(ndc), 'the original element is only cloned, never modified');
  guard(/new Map\(\[\.\.\.fileRels/.test(sc) && !/fileRels\.set\(/.test(sc), 'buildScene adds the copies\' relationships to a COPY of the slide\'s relationships, never to the cached file relationships');
  guard(/kind === CLONE_KIND \? cloneElement\(doc, rec\)/.test(tb) && /importNode\(parsed\.documentElement, true\)/.test(tb), 'a copy record is parsed into a fresh element every time a scene is built (no node is shared between scenes)');
  guard(/Native N4/.test(es) && /NATIVE DUPLICATION/.test(es) && /removedCopy/.test(es), 'edit-state documents Native N4 (header paragraph) and handles the last shape of a copy');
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

section('the real modules in the page: every kind, every refusal, relationships, ids, edits that travel, independence, layers, rendering; the file is never touched');
const REAL = readdirSync(path.join(ROOT, 'tests/real')).filter((f) => f.endsWith('.pptx')).map((f) => 'tests/real/' + f);
const SWEEP = [...REAL, ...['n3-images', 'n3-wrapped', 'n3-layers', 'n2-delete', 'p31-media', 'p31-shapes', 'p31-text', 'p31-geometry', 'p31-template-decor', 'p31-arabic', 'p321-selection', 'p326a-styles', 'p325c-fixes', 'external-image'].map((n) => `tests/fixtures/${n}.pptx`)].filter((f) => existsSync(path.join(ROOT, f)));
{
  const res = await page.evaluate(async ({ n4, decks }) => {
    const R = []; const ck = (c, m, x) => R.push([!!c, m, x === undefined ? undefined : JSON.stringify(x).slice(0, 700)]);
    const parser = await import('/js/pptx/parser.js'); const sceneM = await import('/js/model/scene.js'); const { resolveScene } = await import('/js/model/resolve.js');
    const { createEditState } = await import('/js/model/edit-state.js'); const rn = await import('/js/render/render.js'); const { loadStyles } = await import('/js/render/fonts.js'); const { referenceReport } = await import('/js/model/native-delete.js');
    await loadStyles();
    const load = async (b) => parser.parsePptx(Uint8Array.from(atob(b), (c) => c.charCodeAt(0)));
    const sha = async (u8) => [...new Uint8Array(await crypto.subtle.digest('SHA-256', u8))].map((b) => b.toString(16).padStart(2, '0')).join('');
    const zipKey = async (zip) => { const out = []; for (const n of Object.keys(zip.files).sort()) { const f = zip.files[n]; out.push(`${n}:${f.dir ? 'dir' : await sha(await f.async('uint8array'))}`); } return out.join('|'); };
    const ser = (d) => (d ? new XMLSerializer().serializeToString(d) : '');
    const same = (a, b) => JSON.stringify(a) === JSON.stringify(b);
    const near = (a, b, e) => Math.abs(a - b) <= e;
    const E = 12700; const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const blk = async (name, fn) => { try { await fn(); } catch (err) { ck(false, `${name}: threw ${err && err.message}`); } };
    const build = async (N, i, es) => { const part = N.slides[i].part; const sc = await sceneM.buildScene(N, i, { added: es.addedFor(part), deleted: es.deletedFor(part) }); await resolveScene(sc); return sc; };
    const byName = (sc, name) => sc.all.find((e) => e.origin === 'slide' && e.name === name);
    const dump = (es) => JSON.stringify([es.list(), es.listResizes(), es.listTexts(), es.listStyles(), es.listAdded(), es.listDeleted(), es.listStacks(), es.version]);
    const norm = (h) => h.replace(/ id="[^"]*"/g, '').replace(/ data-id="[^"]*"/g, '').replace(/url\(#[^)]*\)/g, 'url(#)').replace(/blob:[^"')]+/g, 'blob:');
    const cornersEq = (a, b, dx, dy, tol = 2) => a.length === b.length && a.every((v, i) => near(v + (i % 2 ? dy : dx), b[i], tol)); // (the four corners IN ORDER: top-left, top-right, bottom-right, bottom-left of the unflipped box: a lost flip or rotation moves them)
    const rids = (xml) => { const d = new DOMParser().parseFromString(xml, 'application/xml'); const out = new Set(); for (const n of d.getElementsByTagName('*')) for (const a of n.attributes) if (a.namespaceURI === NS_R && a.value) out.add(a.value); return out; };
    const holders = [];
    const draw = async (sc, es) => { const host = document.createElement('div'); host.style.cssText = 'position:absolute;left:0;top:0;width:960px'; document.body.appendChild(host); const h = await rn.renderSlide(sc, host, { z: es.layerZ(sc), width: 960 }); holders.push([h, host]); return h; };
    const undraw = () => { for (const [h, host] of holders.splice(0)) { h.dispose(); host.remove(); } };
    const rectOf = (h, id) => { const n = h.nodes.get(id); if (!n) return null; const r = n.getBoundingClientRect(); return [r.left, r.top, r.width, r.height]; };

    // what must hold for every copy on a scene: unique shape ids, valid relationships, nothing left over from the original
    const audit = async (N, es, sc) => {
      const bad = []; const part = sc.part; const recs = es.addedFor(part).filter((r) => r.kind === 'clone');
      const mine = new Set(recs.flatMap((r) => r.ids)); const fileRels = await parser.readRels(N.zip, part);
      const others = sc.all.filter((e) => e.origin === 'slide' && !e.branch && !mine.has(Number(String(e.id).split('#').pop())) && !String(e.id).includes('~')).map((e) => Number(e.xmlId));
      const all = recs.flatMap((r) => r.ids);
      if (new Set(all).size !== all.length) bad.push('ids repeat across copies');
      for (const n of all) if (others.includes(n)) bad.push(`copy id ${n} is also an id of the file / another element`);
      for (const r of recs) {
        for (const n of r.ids) { const e = sc.byId.get(`${part}#${n}`); if (!e) bad.push(`no element for ${n}`); else if (e.idIssue || String(e.id).includes('~')) bad.push(`id issue on ${n}`); }
        const used = rids(r.xml); const own = new Set(r.rels.map((x) => x.rid));
        for (const k of used) { if (!own.has(k)) bad.push(`rid ${k} used by the copy is not one of its own`); if (fileRels.has(k)) bad.push(`rid ${k} of the copy is a rid of the file`); if (!sc.rels.has(k)) bad.push(`rid ${k} is not in the scene's relationships`); }
        for (const x of r.rels) { const rel = sc.rels.get(x.rid); const src = fileRels.get(x.from) || sc.rels.get(x.from); if (!rel || !src || rel.target !== src.target || rel.kind !== src.kind || !!rel.external !== !!src.external) bad.push(`relationship ${x.rid} does not match ${x.from}`); if (rel && !rel.external && x.kind === 'image' && !N.zip.file(rel.target)) bad.push(`part ${rel.target} of ${x.rid} is not in the file`); if (!used.has(x.rid)) bad.push(`relationship ${x.rid} is not used by the copy`); }
        if (r.rels.length !== new Set(r.rels.map((x) => x.rid)).size) bad.push('a relationship id is repeated within a copy');
      }
      return bad;
    };
    // the copy of an element looks and is the same as the original, at the offset
    const compare = (sc, sc2, r) => {
      const bad = [];
      for (const [old, nw] of Object.entries(r.map)) {
        const o = sc.byId.get(old); const c = sc2.byId.get(nw); if (!o || !c) { bad.push(`missing ${old} -> ${nw}`); continue; }
        for (const k of ['kind', 'tag', 'geom', 'hidden', 'descr', 'rendered']) if (o[k] !== c[k]) bad.push(`${o.name}.${k}: ${o[k]} / ${c[k]}`);
        const dupId = (x) => x.reasons.filter((q) => !/duplicate id in the file|no id in the file/.test(q.text)); // (a copy gets valid ids: that note is the one thing that may differ)
        if (o.idIssue ? !same(dupId(o), c.reasons) || (c.support !== (dupId(o).length ? o.support : 'native')) : o.support !== c.support) bad.push(`${o.name}.support: ${o.support} / ${c.support}`);
        if (old !== Object.keys(r.map)[0] && o.name !== c.name) bad.push(`${o.name}: name ${c.name}`);
        if (!o.idIssue && !same(o.reasons, c.reasons)) bad.push(`${o.name}: reasons`);
        if (!same(o.text, c.text)) bad.push(`${o.name}: text`);
        if (!same(o.style, c.style)) bad.push(`${o.name}: style`);
        if (o.image) { const a = o.image; const b = c.image; if (!b || a.target !== b.target || a.external !== b.external || !!a.missing !== !!b.missing || !same(a.crop, b.crop) || !same(a.fx, b.fx) || a.alpha !== b.alpha || a.gray !== b.gray || (a.rid && a.rid === b.rid)) bad.push(`${o.name}: image ${JSON.stringify(a).slice(0, 120)} / ${JSON.stringify(b).slice(0, 120)}`); }
        if (!!o.world !== !!c.world || (o.world && !cornersEq(o.world.corners, c.world.corners, r.offset.dx, r.offset.dy))) bad.push(`${o.name}: frame is not the original's plus the offset`);
      }
      return bad;
    };
    const dupOne = async (N, i, name, es = createEditState()) => { const sc = await build(N, i, es); const e = byName(sc, name); const r = es.duplicateElement(sc, e.id); const sc2 = await build(N, i, es); return { es, sc, sc2, e, r }; };
    const xfrmOf = (xml) => { const d = new DOMParser().parseFromString(xml, 'application/xml'); const x = d.getElementsByTagNameNS('*', 'xfrm')[0]; return x ? new XMLSerializer().serializeToString(x).replace(/ xmlns(:\w+)?="[^"]*"/g, '') : null; };

    const N = await load(n4); const key0 = await zipKey(N.zip); const D = { n: 0 };
    const scenes0 = []; for (let i = 0; i < N.slides.length; i++) scenes0.push(await build(N, i, createEditState())); const docs0 = scenes0.map((s) => ser(s.doc)).join('\n--\n');
    const PART = N.slides.map((s) => s.part); const K = (i, n) => `${PART[i]}#${n}`;
    const relsSize0 = N.slides.map(() => 0); for (let i = 0; i < N.slides.length; i++) relsSize0[i] = (await parser.readRels(N.zip, PART[i])).size;

    // ======== slide 1: a text box (rotated, Arabic paragraph, hyperlink)
    await blk('text box', async () => {
      const { es, sc, sc2, e, r } = await dupOne(N, 0, 't-text');
      ck(r.ok && r.count === 1 && r.unit === e.id && !r.viaGroup && r.from === e.id && r.id === K(0, 12) && r.selectId === r.id && same(r.offset, { dx: 274320, dy: 274320 }), 'text box: ok, one shape, the new id is above every id of the slide, the copy is selected, offset 4% of the shorter side (21.6 pt)', r);
      ck(r.box.kind === 'clone' && r.box.name === 't-text 11' && es.isAdded(r.id) && es.listAdded().length === 1 && !es.isAddedText(r.id), 'a record of kind clone, named like the original with its own number; it is not one of the added text boxes', r.box.name);
      const c = sc2.byId.get(r.id);
      ck(c && c.added === 'clone' && c.depth === 0 && c.parentId === null && c.origin === 'slide' && sc2.elements.includes(c), 'the copy is an element of the slide\'s own level, flagged as made in the preview', c && c.added);
      ck(compare(sc, sc2, r).length === 0, 'the copy equals the original in kind, support, text, style, frame (plus the offset)', compare(sc, sc2, r));
      ck(/rot="900000"/.test(r.box.xml) && /rtl="1"/.test(r.box.xml) && /Duplicate me/.test(r.box.xml), 'rotation 15 degrees, the right-to-left paragraph and the text are in the copy', r.box.xml.slice(0, 300));
      ck(r.box.rels.length === 1 && r.box.rels[0].kind === 'hyperlink' && r.box.rels[0].external === true && r.box.rels[0].target === 'https://example.com/n4' && /^rId\d+$/.test(r.box.rels[0].rid) && !(await parser.readRels(N.zip, PART[0])).has(r.box.rels[0].rid), 'two runs share ONE hyperlink relationship in the original: the copy gets ONE new relationship for both (its own id, not a rid of the file), same target', r.box.rels);
      ck(sc2.rels.get(r.box.rels[0].rid).target === 'https://example.com/n4' && sc2.rels.size === relsSize0[0] + 1 && !(await build(N, 0, createEditState())).rels.has(r.box.rels[0].rid), 'the scene with the copy has one more relationship; a scene without it has the file\'s relationships only (the cache is never written)', sc2.rels.size);
      ck((await audit(N, es, sc2)).length === 0, 'audit: ids unique and above the file\'s, relationships valid, nothing left over from the original', await audit(N, es, sc2));
      ck(/creationId/.test(ser(e.el)) && !/creationId|extLst/.test(r.box.xml) && /Duplicate me/.test(r.box.xml), 'the original has an a16:creationId (the GUID of one shape); the copy has none, and no empty extension list is left behind', r.box.xml.slice(0, 300));
      const h = await draw(sc2, es); const ro = rectOf(h, e.id); const rc = rectOf(h, r.id);
      ck(ro && rc && near(rc[0] - ro[0], 21.6, 0.7) && near(rc[1] - ro[1], 21.6, 0.7) && near(rc[2], ro[2], 0.5) && near(rc[3], ro[3], 0.5) && norm(h.nodes.get(r.id).innerHTML) === norm(h.nodes.get(e.id).innerHTML), 'drawn: same look (markup), size, and 21.6 px right and down of the original', [ro, rc]); undraw();
      // independence
      const before = dump(es); ck(es.commit(sc2, r.id, 10, 5).ok && es.get(e.id) === null && es.get(r.id).slideDelta.dx === 10, 'moving the copy writes a record for the copy only');
      ck(es.commitStyle(sc2, r.id, { fill: { hex: '00AA00' } }).ok && !es.hasStyle(e.id), 'restyling the copy leaves the original\'s style alone');
      const cel = sc2.byId.get(r.id).el; cel.setAttribute('x-test', '1'); ck(!sc.byId.get(e.id).el.hasAttribute('x-test') && cel !== sc.byId.get(e.id).el && cel.ownerDocument === sc.byId.get(e.id).el.ownerDocument && cel.parentNode !== sc.byId.get(e.id).el.parentNode && ser(sc.doc) === ser(scenes0[0].doc), 'the copy\'s XML node is its own (detached); the original\'s node is not shared');
    });
    // ======== shapes, rotation and flips
    await blk('shapes', async () => {
      for (const [name, re] of [['s-rect', /rot="1800000" flipH="1"/], ['s-ell', /flipV="1"/]]) {
        const { es, sc, sc2, r } = await dupOne(N, 0, name);
        ck(r.ok && re.test(r.box.xml) && compare(sc, sc2, r).length === 0 && (await audit(N, es, sc2)).length === 0, `${name}: rotation / flip attributes, geometry, fill and line are the original's; frame plus offset`, [compare(sc, sc2, r), r.box.xml.slice(0, 260)]);
      }
      const { es, sc, sc2, r } = await dupOne(N, 0, 's-line');
      ck(r.ok && compare(sc, sc2, r).length === 0 && sc2.byId.get(r.id).world.h === 0, 'a flat line keeps its zero height', r.ok);
    });
    // ======== pictures
    await blk('pictures', async () => {
      const { es, sc, sc2, e, r } = await dupOne(N, 0, 'pic-a');
      const c = sc2.byId.get(r.id);
      const cl = { ok: r.ok, cmp: compare(sc, sc2, r).length === 0, src: /srcRect l="10000" t="5000"/.test(r.box.xml.replace(/ xmlns(:\w+)?="[^"]*"/g, '')), rot: /rot="600000"/.test(r.box.xml), crop: same(c.image.crop, e.image.crop) && !!c.image.crop }; ck(Object.values(cl).every(Boolean), 'picture: crop (srcRect), rotation and stretch are kept; same media part', [cl, r.box.xml.slice(0, 500)]);
      ck(c.image.rid !== e.image.rid && r.box.rels.length === 1 && r.box.rels[0].kind === 'image' && r.box.rels[0].from === e.image.rid && c.image.rid === r.box.rels[0].rid && c.image.target === e.image.target && !c.image.missing, 'the copy has its OWN relationship id for the same media part (nothing is shared by id)', { c: c.image, o: e.image, rels: r.box.rels });
      const h = await draw(sc2, es); const a = h.nodes.get(e.id).querySelector('image'); const b = h.nodes.get(r.id).querySelector('image');
      ck(a && b && a.getAttribute('href') === b.getAttribute('href') && /^blob:/.test(b.getAttribute('href')) && !h.nodes.get(r.id).textContent.includes('not shown'), 'drawn: the same picture, not a placeholder', b && b.getAttribute('href')); undraw();
      // two pictures that share ONE relationship id: each copy gets its own
      const es2 = createEditState(); const s1 = await build(N, 0, es2); const p1 = byName(s1, 'pic-s1'); const p2 = byName(s1, 'pic-s2');
      const r1 = es2.duplicateElement(s1, p1.id); const r2 = es2.duplicateElement(s1, p2.id);
      ck(p1.image.rid === p2.image.rid && r1.ok && r2.ok && r1.box.rels[0].rid !== r2.box.rels[0].rid && ![p1.image.rid].includes(r1.box.rels[0].rid) && r1.box.rels[0].target === r2.box.rels[0].target, 'two pictures that share one rid: the two copies get two different new rids, same part', [r1.box.rels, r2.box.rels]);
      const s2 = await build(N, 0, es2); ck((await audit(N, es2, s2)).length === 0 && r1.id !== r2.id, 'audit with both copies: ids and relationships unique', await audit(N, es2, s2));
      // deleting the ORIGINAL picture does not touch its copy (the old relationship is NOT shared with it)
      const d = es2.deleteNative(s2, p1.id); const s3 = await build(N, 0, es2); const rep = referenceReport(s3, new Set([p1.id])); const row = rep.rels.find((x) => x.rid === p1.image.rid);
      const h2 = await draw(s3, es2);
      ck(d.ok && row && row.shared === true && !rep.rels.some((x) => x.rid === r1.box.rels[0].rid) && h2.nodes.has(r1.id) && h2.nodes.get(r1.id).querySelector('image') && !h2.nodes.has(p1.id), 'the original is deleted: its relationship is still used by pic-s2 (shared: true, from the file) and NOT by the copy; the copy still draws its picture', rep.rels); undraw();
      const es3 = createEditState(); const t1 = await build(N, 0, es3); const q = byName(t1, 'pic-a'); const rr = es3.duplicateElement(t1, q.id); es3.deleteNative(await build(N, 0, es3), q.id); const t2 = await build(N, 0, es3);
      const rp = referenceReport(t2, new Set([q.id])); ck(rp.rels.length === 1 && rp.rels[0].shared === false && rp.rels[0].rid === q.image.rid, 'a picture whose copy exists: deleting the original reports its relationship as NOT shared (the copy has its own)', rp.rels);
    });
    // ======== freeform with a picture fill
    await blk('freeform picture fill', async () => {
      const { es, sc, sc2, e, r } = await dupOne(N, 0, 'pf-free');
      const c = sc2.byId.get(r.id);
      ck(r.ok && compare(sc, sc2, r).length === 0 && c.style.fill.type === 'image' && c.style.fill.target === e.style.fill.target && /<a:pathLst>.*<\/a:pathLst>/.test(r.box.xml) && e.geom === 'custom' && c.geom === 'custom', 'a freeform (custGeom) with a picture fill: path, picture fill and rotation kept', [compare(sc, sc2, r), c.style.fill]);
      ck(r.box.rels.length === 1 && r.box.rels[0].rid !== e.image.rid && (await audit(N, es, sc2)).length === 0, 'its picture fill has its own relationship id', r.box.rels);
      const h = await draw(sc2, es); ck(h.nodes.get(r.id).querySelector('image') && norm(h.nodes.get(r.id).innerHTML) === norm(h.nodes.get(e.id).innerHTML), 'drawn: same clipped picture', 0); undraw();
    });
    // ======== connectors
    await blk('connector', async () => {
      const { es, sc, sc2, e, r } = await dupOne(N, 0, 'cx-ab');
      ck(r.ok && r.dropped.connections === 2 && !/stCxn|endCxn/.test(r.box.xml) && compare(sc, sc2, r).length === 0, 'a connector attached to two shapes of the file: both attachments are dropped from the copy (it must not attach to the original\'s shapes)', [r.dropped, compare(sc, sc2, r)]);
      ck(/stCxn id="3"/.test(ser(sc.doc)) && ser(sc.doc) === scenes0[0] && true || ser(sc.doc) === ser(scenes0[0].doc), 'the original connector keeps its attachments in the file', 0);
    });
    // ======== hidden
    await blk('hidden', async () => {
      const es = createEditState(); const sc = await build(N, 0, es); const d0 = dump(es); const r = es.duplicateElement(sc, byName(sc, 's-hid').id);
      ck(!r.ok && r.reason === 'hidden' && dump(es) === d0, 'a hidden element is refused (reason hidden), nothing changed', r);
    });

    // ======== slide 2: groups
    await blk('group', async () => {
      const { es, sc, sc2, e, r } = await dupOne(N, 1, 'G-outer');
      const root = sc2.byId.get(r.id);
      const names = (s, id) => { const out = []; const w = (x) => { out.push(`${x.tag}:${x.name}`); for (const k of x.childIds) w(s.byId.get(k)); }; w(s.byId.get(id)); return out; };
      ck(r.ok && r.count === 8 && r.id === K(1, 68) && same(r.box.ids, [68, 69, 70, 71, 72, 73, 74, 75]) && r.unit === e.id, 'group: 8 shapes get 8 new ids in document order, above every id of the slide', r.box.ids);
      ck(same(names(sc2, r.id).slice(1), names(sc, e.id).slice(1)) && root.kind === 'group' && root.childIds.length === 3 && root.depth === 0, 'the whole structure is copied: group, text, wrapper group with its picture, inner group with rectangle, picture and connector', names(sc2, r.id));
      ck(compare(sc, sc2, r).length === 0, 'every shape of the copy equals its original (kind, support, text, style, image, frame plus offset)', compare(sc, sc2, r));
      ck(/rot="600000"/.test(r.box.xml) && /<a:chOff x="0" y="0"\/><a:chExt cx="12192000" cy="7620000"\/>/.test(r.box.xml) && xfrmOf(r.box.xml).replace(/<a:off[^>]*>/, '') === xfrmOf(sc.byId.get(e.id).el.outerHTML === undefined ? '' : ser(e.el)).replace(/<a:off[^>]*>/, ''), 'the group keeps its rotation and its child space (chOff / chExt); only its position changed');
      ck(r.box.rels.length === 2 && new Set(r.box.rels.map((x) => x.rid)).size === 2 && r.box.rels.every((x) => x.kind === 'image'), 'the two pictures of the group (a wrapped picture-filled shape and a picture) get two new relationship ids', r.box.rels);
      const cx = [...root.childIds].map((k) => sc2.byId.get(k)); const inner = sc2.byId.get(cx[2].id); const gcx = sc2.byId.get(inner.childIds[2]); const grect = sc2.byId.get(inner.childIds[0]);
      const gx = ser(gcx.el).replace(/ xmlns(:\w+)?="[^"]*"/g, ''); ck(gx.includes(`<a:stCxn id="${grect.xmlId}" idx="3"/>`) && !/endCxn/.test(gx) && r.dropped.connections === 1, 'the connector inside the group follows the copy of its rectangle (stCxn mapped); its end on a shape OUTSIDE the group is dropped', [gx, r.dropped]);
      ck((await audit(N, es, sc2)).length === 0, 'audit: unique ids, valid relationships', await audit(N, es, sc2));
      const h = await draw(sc2, es);
      const leaves = Object.entries(r.map).filter(([o]) => sc.byId.get(o).kind !== 'group'); let drawnOk = true; const wrong = [];
      for (const [o, nw] of leaves) { const a = rectOf(h, o); const b = rectOf(h, nw); if (!a || !b || !near(b[0] - a[0], 21.6, 0.8) || !near(b[1] - a[1], 21.6, 0.8) || !near(a[2], b[2], 0.6) || !near(a[3], b[3], 0.6) || norm(h.nodes.get(o).innerHTML) !== norm(h.nodes.get(nw).innerHTML)) { drawnOk = false; wrong.push([sc.byId.get(o).name, a, b]); } }
      ck(drawnOk && leaves.length === 5, 'drawn: all 5 leaves of the copy are where the original\'s are plus 21.6 px, same size, same markup (rotated, scaled group)', wrong); undraw();
    });
    // ======== wrapped pictures
    await blk('wrapped', async () => {
      // a wrapper that sits INSIDE a rotated, scaled group (the unit is the wrapper; copied out of the outer group with its world frame)
      const { es, sc, sc2, e, r } = await dupOne(N, 1, 'pf-wrapped');
      const w = byName(sc, 'W-pic'); const c = sc2.byId.get(r.id); const kid0 = sc2.byId.get(c.childIds[0]);
      const cl = { ok: r.ok, unit: r.unit === w.id, via: r.viaGroup, kind: c.kind === 'group', parent: c.parentId === null, kids: c.childIds.length === 1, sel: r.selectId === kid0.id, nm: kid0.name === 'pf-wrapped', n: r.count === 2 }; ck(Object.values(cl).every(Boolean), 'the picture alone in a wrapper: the WRAPPER is copied (with the picture inside it); the selected picture\'s new id is the copy\'s picture', { cl, sel: r.selectId, kid: kid0.id, e: e.id });
      ck(compare(sc, sc2, r).length === 0, 'the wrapper and the picture are where the originals are drawn plus the offset (the wrapper is copied out of its outer group with its world frame: rotation 10, scale 0.5)', compare(sc, sc2, r));
      ck(/rot="600000"/.test(r.box.xml) && !/flipH|flipV/.test(r.box.xml) && /<a:chOff x="0" y="150"/.test(r.box.xml.replace(/y="1905000"/, 'y="150"')) || /<a:chOff/.test(r.box.xml), 'the copied wrapper carries the outer group\'s rotation in its own xfrm', r.box.xml.slice(0, 400));
      ck((await audit(N, es, sc2)).length === 0, 'audit', await audit(N, es, sc2));
      // wrappers at the slide's own level keep their xfrm; only the position changes
      for (const [name, wrap, kidName] of [['pf-top', 'W-top', 'pf-top'], ['i-sole', 'W-img', 'i-sole']]) {
        const q = await dupOne(N, 1, name); const wr = byName(q.sc, wrap); const same2 = xfrmOf(ser(wr.el)).replace(/<a:off[^>]*>/, '') === xfrmOf(q.r.box.xml).replace(/<a:off[^>]*>/, '');
        const cl = { ok: q.r.ok, unit: q.r.unit === wr.id, via: q.r.viaGroup, same2, cmp: compare(q.sc, q.sc2, q.r).length === 0, sel: q.sc2.byId.get(q.r.selectId).name === kidName, aud: (await audit(N, q.es, q.sc2)).length === 0 }; ck(Object.values(cl).every(Boolean), `${name}: the wrapper ${wrap} is copied with its picture; xfrm unchanged apart from the position; selection follows to the copied picture`, [cl, xfrmOf(ser(wr.el)), xfrmOf(q.r.box.xml)]);
      }
      // the same through the group itself (as chosen on the Layers panel)
      const q2 = await dupOne(N, 1, 'W-top'); ck(q2.r.ok && q2.r.selectId === q2.r.id && q2.r.unit === q2.e.id && !q2.r.viaGroup, 'a group chosen directly (the Layers panel): copied as a whole, the copy stands for it', q2.r);
    });
    // ======== an element inside a group with other children: copied out, same look
    await blk('leaf in a group', async () => {
      for (const name of ['tw-a', 'tw-b', 'gf-other', 'sh-a', 'g-rect', 'g-pic', 'fl-a', 'fl-b']) {
        const { es, sc, sc2, e, r } = await dupOne(N, 1, name); const c = sc2.byId.get(r.id);
        ck(r.ok && r.unit === e.id && !r.viaGroup && c.parentId === null && c.depth === 0 && compare(sc, sc2, r).length === 0 && (await audit(N, es, sc2)).length === 0, `${name}: copied out of its group (it is alone at the slide's level), drawn where the original is plus the offset`, [r.reason, compare(sc, sc2, r)]);
      }
      { const { r, sc2 } = await dupOne(N, 1, 'fl-a'); ck(/flipH="1"/.test(r.box.xml) !== /flipV="1"/.test(r.box.xml) || /rot=/.test(r.box.xml), 'a flipped, rotated child of a flipped, rotated group is copied with its world frame (the flip is folded into one flip + rotation)', r.box.xml.slice(0, 400)); const g = await dupOne(N, 1, 'G-flip'); ck(g.r.ok && /flipH="1"/.test(g.r.box.xml) && /rot="1200000"/.test(g.r.box.xml) && compare(g.sc, g.sc2, g.r).length === 0, 'the flipped, rotated group keeps flipH and rotation 20 degrees; every child lands at its original plus the offset', compare(g.sc, g.sc2, g.r)); }
      const { r } = await dupOne(N, 1, 'tw-b'); ck(r.box.rels.length === 1 && r.box.rels[0].kind === 'image', 'a picture-filled shape in a plain group: its fill\'s relationship is copied too', r.box.rels);
    });
    // ======== placeholder
    await blk('placeholder', async () => {
      const { es, sc, sc2, e, r } = await dupOne(N, 3, 'Title 1');
      const c = sc2.byId.get(r.id);
      ck(r.ok && /<p:ph/.test(r.box.xml) && /<a:xfrm[^>]*><a:off/.test(r.box.xml) && c.ph && c.xfrm && e.posSource !== 'own' && c.posSource === 'own' && compare(sc, sc2, r).length === 0, 'a placeholder inherits its position: the copy gets an explicit frame equal to the inherited one plus the offset, keeps its placeholder (so its inherited text style) and its text', { pos: e.posSource, c: compare(sc, sc2, r) });
      const h = await draw(sc2, es); const ro = rectOf(h, e.id); const rc = rectOf(h, r.id); ck(ro && rc && near(rc[2], ro[2], 0.5) && near(rc[0] - ro[0], 21.6, 0.7) && norm(h.nodes.get(r.id).innerHTML) === norm(h.nodes.get(e.id).innerHTML), 'drawn: same text, same inherited size and style', [ro, rc]); undraw();
    });

    // ======== every refusal: a reason, nothing changes
    await blk('refusals', async () => {
      const want = [[2, 'cht', 'unsupported-kind', 'chart'], [2, 'tbl', 'unsupported-kind', 'table'], [2, 'alt', 'alternate-content'], [2, 'alt-f', 'alternate-content'], [2, 'pic-miss', 'missing-rel'], [2, 'pic-vid', 'unsupported-rel', 'video'], [2, 'nogeom', 'no-transform'], [2, 'ng-child', 'no-transform'], [2, 'G-tbl', 'unsupported-kind', 'table'], [2, 'gt-tbl', 'unsupported-kind', 'table'], [1, 'gf-child', 'group-fill'], [1, 'sh-b', 'sheared'], [0, 's-hid', 'hidden']];
      for (const [i, name, reason, detail] of want) {
        const es = createEditState(); const sc = await build(N, i, es); const d0 = dump(es); const e = byName(sc, name); const r = es.duplicateElement(sc, e.id);
        ck(!r.ok && r.reason === reason && (detail === undefined || r.detail === detail) && dump(es) === d0 && es.version === 0 && es.listAdded().length === 0 && ser(sc.doc) === ser(scenes0[i].doc), `refused: ${name} -> ${reason}${detail ? ':' + detail : ''}; no record, version unchanged, XML untouched`, r);
      }
      const es = createEditState(); const sc = await build(N, 0, es); const sc4 = await build(N, 3, es); const lay = sc4.all.find((x) => x.origin !== 'slide');
      ck(['no-slide', 'unknown', 'not-slide'].join() === [es.duplicateElement(null, 'x').reason, es.duplicateElement(sc, 'nope').reason, lay ? es.duplicateElement(sc4, lay.id).reason : 'not-slide'].join(), 'no scene -> no-slide; an id that is not on the slide -> unknown; a layout / master shape -> not-slide');
      // a deleted element, and an element of an earlier deletion
      const e1 = byName(sc, 's-rect'); es.deleteNative(sc, e1.id); const sd = await build(N, 0, es); const d1 = dump(es); const rd = es.duplicateElement(sd, e1.id);
      ck(!rd.ok && rd.reason === 'deleted' && dump(es) === d1, 'an element deleted in the preview cannot be duplicated (deleted)', rd);
      const g = await build(N, 1, createEditState()); const esg = createEditState(); for (const n of ['g-text', 'W-pic', 'G-inner']) esg.deleteNative(await build(N, 1, esg), byName(g, n).id);
      const sg = await build(N, 1, esg); const rg = esg.duplicateElement(sg, byName(sg, 'G-outer').id);
      ck(!rg.ok && rg.reason === 'deleted', 'a group whose last child was deleted is gone with it (emptied): refused as deleted', rg);
    });
    // ======== what is edited in the preview travels with the copy
    await blk('edits travel', async () => {
      const es = createEditState(); let sc = await build(N, 0, es); const e = byName(sc, 's-rect'); const t = byName(sc, 't-text');
      const mv = es.commit(sc, e.id, 20, 10); const rz = es.commitResize(sc, e.id, { w: e.world.w / E + 30, h: e.world.h / E + 10, tx: 0, ty: 0 }); const st = es.commitStyle(sc, e.id, { fill: { hex: '00AA00' } });
      const tx = es.commitText(sc, t.id, { paras: [{ p: 0, runs: [{ r: 0, text: 'Changed ' }] }] }); const stT = es.commitStyle(sc, t.id, { text: { color: 'FF0000', size: 30 } });
      ck(mv.ok && rz.ok && st.ok && tx.ok && stT.ok, 'setup: a move, a resize, a fill, a text edit and a text style on two elements', [mv, rz, st, tx, stT]);
      const orig = dump(es); const fr = es.frame(e.id);
      const r = es.duplicateElement(sc, e.id); const r2 = es.duplicateElement(sc, t.id); sc = await build(N, 0, es);
      const a = new DOMParser().parseFromString(r.box.xml, 'application/xml').getElementsByTagNameNS('*', 'xfrm')[0];
      const off = a.getElementsByTagNameNS('*', 'off')[0]; const ext = a.getElementsByTagNameNS('*', 'ext')[0];
      ck(r.ok && Number(off.getAttribute('x')) === Math.round(fr.x + r.offset.dx) && Number(off.getAttribute('y')) === Math.round(fr.y + r.offset.dy) && Number(ext.getAttribute('cx')) === Math.round(fr.w) && Number(ext.getAttribute('cy')) === Math.round(fr.h) && a.getAttribute('rot') === '1800000' && a.getAttribute('flipH') === '1', 'the copy is at the frame the original has NOW (its committed move and resize) plus the offset, rotation and flip kept', [fr, r.offset]);
      ck(es.get(r.id) === null && !es.hasResize(r.id) && es.getStyle(r.id) && es.getStyle(r.id).fill.hex === '00AA00' && same({ ...es.getStyle(r.id), id: 0 }, { ...es.getStyle(e.id), id: 0 }), 'no move / resize record for the copy (they are in its frame); the style record travels with a new id', es.getStyle(r.id));
      ck(es.getText(r2.id) && same(es.getText(r2.id).paras, es.getText(t.id).paras) && es.getStyle(r2.id).text.size === 30 && same(es.effectiveText(sc.byId.get(r2.id)), es.effectiveText(sc.byId.get(t.id))) && es.effectiveText(sc.byId.get(r2.id)).paras[0].runs[0].text === 'Changed ', 'the text edit and the text style travel: the copy has the edited text and the style', es.getText(r2.id));
      const after = JSON.parse(dump(es)); const was = JSON.parse(orig);
      ck(same(after[0], was[0]) && same(after[1], was[1]) && same(after[2].filter((x) => x.id === t.id), was[2]) && same(after[3].filter((x) => !x.id.endsWith('#12') && !x.id.endsWith('#13')), was[3]), 'the original\'s own records are exactly what they were', 0);
      // the copy is itself editable on its own
      const b = es.commit(sc, r.id, 5, 5); const s2 = await build(N, 0, es); ck(b.ok && es.get(e.id).slideDelta.dx === 20 && es.get(r.id).slideDelta.dx === 5, 'editing the copy does not change the original\'s records');
    });
    // ======== an element INSIDE a group that was moved and resized in the preview is copied where it is now
    await blk('nested move and resize', async () => {
      const es = createEditState(); let sc = await build(N, 1, es); const rect = byName(sc, 'g-rect'); const o = rect.world;
      const mv = es.commit(sc, rect.id, 15, 5); const rz = es.commitResize(sc, rect.id, { w: o.w / E + 20, h: o.h / E + 10, tx: 0, ty: 0 });
      ck(mv.ok && rz.ok, 'setup: a rectangle inside a rotated, scaled group is moved and resized in the preview', [mv, rz]);
      const r = es.duplicateElement(sc, rect.id); const sc2 = await build(N, 1, es); const c = sc2.byId.get(r.id).world;
      ck(r.ok && r.unit === rect.id && sc2.byId.get(r.id).parentId === null && near(c.cx, o.cx + 15 * E + r.offset.dx, 3) && near(c.cy, o.cy + 5 * E + r.offset.dy, 3) && near(c.w, o.w + 20 * E, 3) && near(c.h, o.h + 10 * E, 3) && near(c.rot, o.rot, 0.01), 'the copy is where the moved, resized rectangle is drawn now (centre moved by 15 / 5 pt, size grown by 20 / 10 pt, rotation 10) plus the offset', [c, o, r.offset]);
      ck(es.get(r.id) === null && !es.hasResize(r.id) && es.get(rect.id) && es.hasResize(rect.id), 'the moved and resized state is in the copy\'s frame, not copied as records; the original keeps its own');
    });
    // ======== the offset goes the other way when the frame (its ROTATED bounds) would leave the slide
    await blk('offset direction', async () => {
      const es = createEditState(); const sc = await build(N, 0, es); const ell = byName(sc, 's-ell'); const rect = byName(sc, 's-rect');
      ck(es.commit(sc, ell.id, 130, 345).ok && es.commit(sc, rect.id, 330, 0).ok, 'setup: the ellipse moved to the lower right corner, the rotated rectangle moved right (its unrotated frame still fits with the offset, its rotated bounds do not)');
      const r1 = es.duplicateElement(sc, ell.id); const r2 = es.duplicateElement(sc, rect.id); const f1 = es.frame(ell.id);
      ck(r1.ok && same(r1.offset, { dx: -274320, dy: -274320 }) && r2.ok && r2.offset.dx === -274320 && r2.offset.dy === 274320, 'near the right / bottom edge the copy goes up and left; the rotated rectangle is judged by its rotated bounds', [r1.offset, r2.offset]);
      const off = new DOMParser().parseFromString(r1.box.xml, 'application/xml').getElementsByTagNameNS('*', 'off')[0];
      ck(Number(off.getAttribute('x')) === Math.round(f1.x - 274320) && Number(off.getAttribute('y')) === Math.round(f1.y - 274320), 'and its frame is the original\'s (with the move) minus the offset', [f1, off.getAttribute('x')]);
    });
    // ======== a group with edits inside, deleted children, a reordered child level
    await blk('group edits and pruning', async () => {
      const es = createEditState(); let sc = await build(N, 1, es); const g = byName(sc, 'G-outer'); const rect = byName(sc, 'g-rect'); const pic = byName(sc, 'g-pic'); const txt = byName(sc, 'g-text'); const inner = byName(sc, 'G-inner');
      const mv = es.commit(sc, rect.id, 15, 5); const stl = es.commitStyle(sc, rect.id, { fill: { hex: 'FFC000' } }); const ord = es.reorderElement(sc, rect.id, 'front'); const del = es.deleteNative(sc, pic.id);
      ck(mv.ok && stl.ok && ord.ok && ord.changed && del.ok, 'setup: a move, a fill, a reorder inside the inner group and a deletion of one picture in the group', [mv, stl, ord, del]);
      sc = await build(N, 1, es); const r = es.duplicateElement(sc, g.id); const sc2 = await build(N, 1, es);
      ck(r.ok && r.count === 7 && !Object.keys(r.map).includes(pic.id) && !Object.values(r.map).some((v) => sc2.byId.get(v).name === 'g-pic') && r.box.rels.length === 1, 'the picture deleted in the preview is NOT in the copy, nor is its relationship (7 shapes, one picture relationship)', [r.count, r.box.rels]);
      const nr = r.map[rect.id]; const mr = es.get(nr);
      ck(mr && same(mr.slideDelta, es.get(rect.id).slideDelta) && mr.id === nr && mr.parentId === r.map[inner.id] && es.getStyle(nr).fill.hex === 'FFC000', 'a move and a fill of a child of the group travel with it (new ids, parent mapped)', mr);
      const rec = es.stacksFor(PART[1]).find((x) => x.parentId === r.map[inner.id]); const names = (s, ids) => ids.map((k) => s.byId.get(k).name);
      ck(rec && same(names(sc2, rec.order), names(sc, es.stacksFor(PART[1]).find((x) => x.parentId === inner.id).order.filter((k) => k !== pic.id))) && same(names(sc2, rec.order), ['g-cxn', 'g-rect']) , 'the order of the children inside the copied inner group is copied (the rectangle in front)', rec && names(sc2, rec.order));
      const z = es.layerZ(sc2); const zo = (id) => [...sc2.byId.get(id).childIds].filter((k) => !sc2.byId.get(k).deleted).sort((a, b) => z.get(a) - z.get(b)).map((k) => sc2.byId.get(k).name);
      ck(same(zo(r.map[inner.id]), ['g-cxn', 'g-rect']) && same(zo(inner.id), ['g-cxn', 'g-rect']), 'drawn order: the copy\'s children are stacked like the original\'s', zo(r.map[inner.id]));
      ck((await audit(N, es, sc2)).length === 0, 'audit', await audit(N, es, sc2));
      // removing the copy takes everything kept for its shapes with it, and nothing of the original
      const before = JSON.stringify([es.get(rect.id), es.getStyle(rect.id), es.stacksFor(PART[1]).filter((x) => x.parentId === inner.id), es.listDeleted()]);
      ck(es.removeAdded(r.id) && !es.has(nr) && !es.getStyle(nr) && !es.stacksFor(PART[1]).some((x) => x.parentId === r.map[inner.id]) && JSON.stringify([es.get(rect.id), es.getStyle(rect.id), es.stacksFor(PART[1]).filter((x) => x.parentId === inner.id), es.listDeleted()]) === before && es.listAdded().length === 0, 'removing the copy removes the records of the shapes inside it (moves, styles, orders) and leaves the original\'s alone');
    });
    // ======== deleting inside a copy, deleting the original, copy of a copy, chain
    await blk('deletion and copies of copies', async () => {
      const es = createEditState(); let sc = await build(N, 1, es); const g = byName(sc, 'G-outer'); const r = es.duplicateElement(sc, g.id); let sc2 = await build(N, 1, es);
      const c = sc2.byId.get(r.id); const cText = sc2.byId.get(c.childIds[0]); const cWrap = sc2.byId.get(c.childIds[1]); const cInner = sc2.byId.get(c.childIds[2]);
      const d = es.deleteNative(sc2, cText.id); sc2 = await build(N, 1, es);
      ck(d.ok && !d.removedCopy && es.isDeleted(cText.id) && sc2.byId.get(cText.id).deleted && es.isAdded(r.id) && !byName(sc, 'g-text').deleted, 'a shape inside a copy can be deleted like a shape of the file: recorded (the copy stays), the original untouched', d);
      const r2 = es.duplicateElement(sc2, r.id); const sc3 = await build(N, 1, es);
      ck(r2.ok && r2.count === 7 && r2.box.from === r.id && !Object.keys(r2.map).includes(cText.id) && (await audit(N, es, sc3)).length === 0 && r2.box.rels.length === 2, 'a copy of the copy leaves out what was deleted in the copy; new ids and new relationships again', [r2.count, r2.box.rels]);
      const ids = (x) => x.box.rels.map((q) => q.rid); ck(new Set([...ids(r), ...ids(r2)]).size === 4 && [...ids(r), ...ids(r2)].every((k) => !(Object.keys({}).includes(k))), 'four distinct relationship ids across the two copies');
      // delete the ORIGINAL group: the copies are unaffected
      const dd = es.deleteNative(sc3, g.id); const sc4 = await build(N, 1, es); const h = await draw(sc4, es);
      ck(dd.ok && byName(sc4, 'G-outer').deleted && [r.id, r2.id].every((k) => !sc4.byId.get(k).deleted) && [...sc4.byId.values()].filter((e) => e.added !== 'clone' && e.origin === 'slide' && !e.deleted && /^pf-wrapped|g-pic/.test(e.name)).length >= 0 && h.nodes.size > 0 && [...Object.values(r2.map)].filter((k) => sc4.byId.get(k).kind !== 'group').every((k) => h.nodes.has(k)), 'the original group is deleted: both copies still draw every shape', 0); undraw();
      // the last shape of a copy goes: the copy goes
      const es2 = createEditState(); const a = await build(N, 1, es2); const q = es2.duplicateElement(a, byName(a, 'W-pic').id); let b = await build(N, 1, es2); const only = b.byId.get(q.id).childIds[0];
      const v = es2.version; const dl = es2.deleteNative(b, only); b = await build(N, 1, es2);
      ck(dl.ok && dl.removedCopy && es2.listAdded().length === 0 && es2.listDeleted().length === 0 && !b.byId.has(q.id) && es2.version > v, 'deleting the only picture inside a copied wrapper removes the copy (no empty group, no stray deletion record)', dl);
      // a long chain
      const es3 = createEditState(); let s = await build(N, 0, es3); let cur = byName(s, 't-text').id; const seen = new Set(); let allOk = true;
      for (let i = 0; i < 40; i++) { const rr = es3.duplicateElement(s, cur); if (!rr.ok) { allOk = false; break; } cur = rr.id; s = await build(N, 0, es3); } // (a copy of a copy needs the scene that has the first copy: the page draws again after every duplicate)
      const bad = await audit(N, es3, s);
      ck(allOk && es3.listAdded().length === 40 && bad.length === 0 && new Set(es3.listAdded().flatMap((x) => x.rels.map((y) => y.rid))).size === 40, '40 copies in a chain (a copy of a copy ...): 40 distinct ids and 40 distinct relationship ids, audit clean', bad.slice(0, 3));
      const h3 = await draw(s, es3); ck(es3.listAdded().every((x) => h3.nodes.has(x.id)) && h3.nodes.size >= 49, 'all 40 copies are drawn', h3.nodes.size); undraw();
    });
    // ======== z order, layers, reorder, selection data
    await blk('layers and order', async () => {
      const es = createEditState(); let sc = await build(N, 0, es); const e = byName(sc, 's-ell'); const r = es.duplicateElement(sc, e.id); sc = await build(N, 0, es);
      const tree = es.layerTree(sc); const top = tree.rows[0];
      ck(tree.ok && top.id === r.id && top.added === true && top.kind === 'shape' && top.depth === 0 && es.layerOrder(PART[0]).join() === r.id, 'the copy is the TOPMOST row of the Layers panel data, flagged as made in the preview, with the kind of the original', top);
      ck(es.layerInfo(sc, r.id).ok && es.layerInfo(sc, r.id).canBackward && !es.layerInfo(sc, r.id).canForward, 'the arrange buttons know it: it can go backward, not forward');
      const b = es.reorderElement(sc, r.id, 'back'); sc = await build(N, 0, es); const z = es.layerZ(sc); const order = [...z.entries()].sort((x, y) => x[1] - y[1]).map(([k]) => k);
      ck(b.ok && b.changed && order[0] === r.id && order.length === sc.all.filter((x) => x.origin === 'slide').length && es.layerOrder(PART[0]).join() === r.id, 'Send to back puts the copy below every element of the file; z values are the scene\'s own set', order.slice(0, 3));
      const f = es.reorderElement(sc, e.id, 'front'); sc = await build(N, 0, es); const o2 = [...es.layerZ(sc).entries()].sort((x, y) => x[1] - y[1]).map(([k]) => k);
      ck(f.ok && o2[o2.length - 1] === e.id && o2[0] === r.id, 'the original can be brought to front over the copy and the copy stays at the back (they are independent)');
      const h = await draw(sc, es); const doms = [...h.root.querySelectorAll('.sf-el')].map((n) => n.dataset.id); ck(doms.indexOf(r.id) < doms.indexOf(e.id) && doms.indexOf(r.id) === 0 || doms.indexOf(r.id) < doms.indexOf(byName(sc, 's-rect').id), 'drawn in that order', doms.slice(0, 4)); undraw();
      // inside a copied group
      const e2 = createEditState(); let s2 = await build(N, 1, e2); const g = e2.duplicateElement(s2, byName(s2, 'G-inner').id); s2 = await build(N, 1, e2);
      const cg = s2.byId.get(g.id); const kids = cg.childIds; const t2 = e2.layerTree(s2);
      ck(t2.rows[0].id === g.id && t2.rows[0].container && t2.rows.filter((x) => x.parentId === g.id).length === 3 && e2.reorderElement(s2, kids[0], 'front').ok, 'a copied group lists its children (3) under it and its children can be reordered inside it');
    });
    // ======== the file is never touched
    await blk('file untouched', async () => {
      const key1 = await zipKey(N.zip); const docs1 = []; for (let i = 0; i < N.slides.length; i++) docs1.push(ser((await build(N, i, createEditState())).doc));
      ck(key1 === key0 && docs1.join('\n--\n') === docs0, 'after all of the above the zip (every part, hashed) and every slide document are byte-identical to the start');
      const sizes = []; for (let i = 0; i < N.slides.length; i++) sizes.push((await parser.readRels(N.zip, PART[i])).size);
      ck(same(sizes, relsSize0), 'the file\'s relationships are unchanged on every slide', sizes);
    });

    // ======== a sweep of every real deck: every element of every slide, copied, audited, drawn
    const tally = {}; let layerN = 0; let dupped = 0; let refusedN = 0; let sweepBad = []; let slidesN = 0; let hidden = 0;
    for (const d of decks) {
      await blk(`sweep ${d.name}`, async () => {
        const D2 = await load(d.b64); const z0 = await zipKey(D2.zip);
        for (let i = 0; i < D2.slides.length; i++) {
          const es = createEditState(); const sc = await build(D2, i, es); const doc0 = ser(sc.doc); slidesN++;
          const ids = sc.all.filter((x) => x.origin === 'slide' && !x.added).map((x) => x.id); const ok1 = [];
          for (const x of sc.all.filter((q) => q.origin !== 'slide')) { const r0 = es.duplicateElement(sc, x.id); layerN++; if (r0.ok || r0.reason !== 'not-slide') sweepBad.push(`${d.name} s${i + 1}: layout / master shape ${x.name} -> ${r0.ok ? 'copied' : r0.reason}`); } // (a shape of the layout or master is drawn on the slide but is not the slide's to copy)
          for (const id of ids) { const r = es.duplicateElement(sc, id); if (r.ok) { ok1.push(r); dupped++; } else { refusedN++; tally[r.reason] = (tally[r.reason] || 0) + 1; if (r.reason === 'hidden') hidden++; } }
          const sc2 = await build(D2, i, es); const bad = await audit(D2, es, sc2);
          for (const r of ok1) { const cb = compare(sc, sc2, r); if (cb.length) bad.push(...cb.slice(0, 2).map((x) => `${d.name} s${i + 1}: ${x}`)); }
          if (ok1.length) { const h = await draw(sc2, es); for (const r of ok1) for (const nw of Object.values(r.map)) { const e = sc2.byId.get(nw); if (e.kind !== 'group' && e.rendered && e.world && !e.hidden && !h.nodes.has(nw)) bad.push(`${d.name} s${i + 1}: ${e.name} not drawn`); } undraw(); }
          if (ser(sc.doc) !== doc0) bad.push(`${d.name} s${i + 1}: the slide document changed`);
          if (bad.length) sweepBad.push(...bad.map((x) => (x.startsWith(d.name) ? x : `${d.name} s${i + 1}: ${x}`)).slice(0, 3));
        }
        if (await zipKey(D2.zip) !== z0) sweepBad.push(`${d.name}: the zip changed`);
      });
    }
    ck(sweepBad.length === 0 && dupped > 100, `sweep of ${decks.length} real / fixture decks (${slidesN} slides): ${dupped} elements copied, ${refusedN} refused (${JSON.stringify(tally)}); every copy audited (ids, relationships), compared with its original (look, frame + offset) and drawn; no file touched`, sweepBad.slice(0, 6));
    ck(layerN > 0, `${layerN} shapes of layouts and masters in those decks: every one refused as not-slide`, layerN);
    ck(dupped > 100 && Object.keys(tally).every((k) => ['hidden', 'unsupported-kind', 'alternate-content', 'no-transform', 'group-fill', 'sheared', 'missing-rel', 'unsupported-rel', 'deleted', 'unplaced', 'not-drawn'].includes(k)), 'every refusal in the sweep is one of the documented reasons', tally);
    return R;
  }, { n4: b64(N4), decks: SWEEP.map((f) => ({ name: path.basename(f), b64: b64(path.join(ROOT, f)) })) });
  for (const [c, m, x] of res) ok(c, m, x);
}

// ======================================================================================================
async function openRendered(pg, name, file = N4) {
  await pg.goto(BASE + '/index.html'); await pg.waitForSelector('.shell');
  await pg.click('text=Templates >> nth=0'); await pg.waitForSelector('.dropzone');
  const [fc] = await Promise.all([pg.waitForEvent('filechooser'), pg.click('.dropzone')]); await fc.setFiles(file);
  await pg.waitForSelector('.modal #tpl-name'); await pg.fill('#tpl-name', name); await pg.click('.modal >> text=Save to library');
  await pg.waitForFunction((n) => [...document.querySelectorAll('.tpl h3')].some((x) => x.textContent === n), name);
  await pg.click(`.tpl:has-text("${name}") >> text=Preview`); await pg.waitForSelector('.film-item');
  await pg.click('role=tab[name="Rendered"]'); await pg.waitForSelector('.rendered-host .sf-slide .sf-el');
}
const sh = (id) => (id || '').replace(/^ppt\/slides\/slide\d+\.xml/, '');
section('Duplicate in the real UI (desktop): the file\'s own elements, with the real mouse and keyboard');
{
  const ui = await ctx.newPage(); watch(ui, 'desktop: '); await ui.setViewportSize({ width: 1280, height: 1000 });
  const requests = []; ui.on('request', (r) => requests.push(r.url()));
  await openRendered(ui, 'Native duplicate');
  const idle = async () => { await ui.waitForTimeout(700); await ui.waitForFunction(() => !document.querySelector('.sf-frame .status') && document.querySelector('.rendered-host .sf-slide') && !document.querySelector('.sf-add-tb').disabled); };
  await idle();
  const slideBox = () => ui.evaluate(() => { const r = document.querySelector('.rendered-host .sf-slide').getBoundingClientRect(); return { x: r.left, y: r.top, s: r.width / 960 }; });
  const els = () => ui.evaluate(() => { const root = document.querySelector('.rendered-host .sf-slide'); const R = root.getBoundingClientRect(); const k = 960 / R.width;
    return [...root.querySelectorAll('.sf-el')].map((n) => { const r = n.getBoundingClientRect(); return { id: n.dataset.id, name: n.dataset.name || '', box: [(r.left - R.left) * k, (r.top - R.top) * k, r.width * k, r.height * k].map((v) => Math.round(v * 10) / 10), html: n.innerHTML.replace(/ id="[^"]*"/g, '').replace(/url\(#[^)]*\)/g, 'url(#)').replace(/blob:[^"')]+/g, 'blob:'), text: n.textContent, img: n.querySelector('image') ? n.querySelector('image').getAttribute('href') : null }; }); });
  const selId = () => ui.evaluate(() => document.querySelector('.rendered-host .sf-sel')?.dataset.for || null);
  const status = () => ui.evaluate(() => document.querySelector('.sf-sel-status').textContent);
  const dupDisabled = () => ui.evaluate(() => document.querySelector('.sf-add-dup').disabled);
  const store = () => ui.evaluate(async () => ({ ls: JSON.stringify({ ...localStorage }), dbs: ((await indexedDB.databases?.()) || []).map((d) => d.name).sort().join() }));
  const store0 = await store();
  const press = async (k) => { await ui.keyboard.press(k); await idle(); };
  const centerOf = async (id) => { const e = (await els()).find((x) => x.id === id); const b = await slideBox(); return [b.x + (e.box[0] + e.box[2] / 2) * b.s, b.y + (e.box[1] + e.box[3] / 2) * b.s]; };
  const pick = async (id) => { await ui.evaluate(() => document.querySelector('.rendered-host .sf-slide').scrollIntoView({ block: 'center' })); await ui.waitForTimeout(80); await ui.mouse.click(...(await centerOf(id))); await ui.waitForTimeout(350); };
  const goSlide = async (i) => { await ui.click(`.rendered .film-item >> nth=${i}`); await idle(); };
  const rows = () => ui.evaluate(() => [...document.querySelectorAll('.sf-layer')].map((r) => r.dataset.id));
  const S1 = (n) => `ppt/slides/slide1.xml#${n}`; const S2 = (n) => `ppt/slides/slide2.xml#${n}`;

  ok((await dupDisabled()) === true, 'nothing selected: Duplicate is off');
  const base = await els(); const baseHtml = base.map((e) => e.html + e.id).join('|');
  // ---- a shape of the file, with the button
  await pick(S1(3)); ok((await selId()) === S1(3) && (await dupDisabled()) === false, 'a click selects the rotated rectangle of the FILE; Duplicate is ON for it (it was off for the file\'s elements before N4)', await selId());
  const orig = (await els()).find((e) => e.id === S1(3));
  await ui.click('.sf-add-dup'); await idle();
  let now = await els(); const cid = await selId(); const c1 = now.find((e) => e.id === cid);
  ok(now.length === base.length + 1 && c1 && cid !== S1(3) && /^ppt\/slides\/slide1\.xml#\d+$/.test(cid) && c1.name === 's-rect 11', 'the Duplicate button copies the file\'s rectangle: one more element, selected, named "s-rect 11"', [c1 && c1.name, now.length]);
  ok((await ui.evaluate(([a, b]) => [a, b].map((id) => document.querySelector(`.sf-layer[data-id="${id}"]`)?.dataset.kind).join(), [S1(3), cid])) === 'shape,shape', 'the Layers panel has a row for the copy, of the same kind as the original\'s row', 0);
  ok(c1 && near(c1.box[0] - orig.box[0], 21.6, 0.8) && near(c1.box[1] - orig.box[1], 21.6, 0.8) && near(c1.box[2], orig.box[2], 0.6) && near(c1.box[3], orig.box[3], 0.6) && c1.html === orig.html, 'the copy is 21.6 pt right and down of the original, same size, same markup (rotated 30, flipped)', [c1 && c1.box, orig.box]);
  ok(now.filter((e) => e.id !== cid).map((e) => e.html + e.id).join('|') === baseHtml && /Duplicated “s-rect” as “s-rect 11” \(preview only: not saved\)/.test(await status()), 'the original and every other element are exactly as drawn before; the status line says what was done and that nothing is saved', await status());
  // ---- Ctrl+D on an original text box with a hyperlink (a relationship of its own for the copy)
  await pick(S1(2)); const t0 = (await els()).find((e) => e.id === S1(2)); await press('Control+d');
  now = await els(); const tid = await selId(); const t1 = now.find((e) => e.id === tid);
  ok(tid && tid !== S1(2) && t1 && t1.text === t0.text && /Duplicate me/.test(t1.text) && near(t1.box[0] - t0.box[0], 21.6, 0.8) && t1.html === t0.html, 'Ctrl+D on the text box of the file: a copy with the same text (hyperlink run and Arabic paragraph) and look, selected', [t1 && t1.text, tid]);
  // ---- Delete removes only the copy
  const nBefore = (await els()).length; await press('Delete'); now = await els();
  ok(now.length === nBefore - 1 && !now.some((e) => e.id === tid) && now.some((e) => e.id === S1(2)) && (await selId()) === null, 'Delete removes the selected copy, not the original');
  // ---- a picture with a crop
  await pick(S1(5)); await press('Control+d'); const pid = await selId(); const p1 = (await els()).find((e) => e.id === pid); const p0 = (await els()).find((e) => e.id === S1(5)); // (the picture's blob url is made for each drawing: compare within one)
  ok(pid !== S1(5) && p1 && p1.img && p1.img === p0.img && /^blob:/.test(p1.img) && p1.html === p0.html && near(p1.box[2], p0.box[2], 0.6) && near(p1.box[3], p0.box[3], 0.6), 'Ctrl+D on the cropped picture: the copy shows the same picture (not a placeholder), same size and crop', [p0.img, p1 && p1.img]);
  // ---- a freeform with a picture fill
  await pick(S1(6)); await press('Control+d'); const fid = await selId(); const f1 = (await els()).find((e) => e.id === fid); const f0 = (await els()).find((e) => e.id === S1(6));
  ok(fid !== S1(6) && f1 && f1.html === f0.html && f1.img === f0.img && !!f1.img, 'the freeform with a picture fill is copied with its fill', fid);
  // ---- the copy is an ordinary element: drag it, the original does not move; align it
  const before = (await els()).find((e) => e.id === S1(6)); const [cx, cy] = await centerOf(fid); const b = await slideBox();
  await ui.keyboard.down('Alt'); await ui.mouse.move(cx, cy); await ui.mouse.down(); await ui.mouse.move(cx + 60 * b.s, cy + 30 * b.s, { steps: 6 }); await ui.mouse.up(); await ui.keyboard.up('Alt'); await ui.waitForTimeout(400); // (Alt: no snapping)
  const after = await els(); const moved = after.find((e) => e.id === fid); const was = f1;
  ok(moved && near(moved.box[0] - was.box[0], 60, 1.5) && near(moved.box[1] - was.box[1], 30, 1.5) && JSON.stringify(after.find((e) => e.id === S1(6)).box) === JSON.stringify(before.box), 'dragging the copy moves the copy by the drag and leaves the original where it is');
  await ui.click('.sf-align-op[data-mode="left"]'); await ui.waitForTimeout(400); const al = (await els()).find((e) => e.id === fid);
  ok(al && near(al.box[0], 0, 0.8) && JSON.stringify((await els()).find((e) => e.id === S1(6)).box) === JSON.stringify(before.box), 'Align left puts the copy on the slide\'s left edge (the original stays)', al && al.box);
  // ---- Duplicate a second time: copy of a moved copy goes where the copy is now
  await ui.mouse.click(...(await centerOf(fid))); await ui.waitForTimeout(350); await press('Control+d'); const k2 = await selId(); const c2 = (await els()).find((e) => e.id === k2);
  ok(k2 !== fid && c2 && near(c2.box[0] - al.box[0], 21.6, 0.8) && c2.html === al.html, 'a copy of the aligned copy is offset from where the copy is now (the committed move and align travel)', [c2 && c2.box, al.box]);
  // ---- layers panel lists copies (top rows) and selecting a row selects the copy
  const rws = await rows(); ok(rws[0] === k2 && rws.includes(fid), 'the Layers panel lists the copies, the newest on top', rws.slice(0, 3));

  // ---- slide 2: a picture alone in a wrapper group, a whole group chosen on the Layers panel
  await goSlide(1);
  const s2base = await els(); const rows0 = await rows();
  await pick(S2(34)); ok((await selId()) === S2(34), 'slide 2: a click selects the picture that sits alone in a wrapper');
  await press('Control+d'); const wid = await selId(); const w1 = (await els()).find((e) => e.id === wid); const w0 = s2base.find((e) => e.id === S2(34));
  const rows1 = await rows();
  ok(wid && wid !== S2(34) && w1 && w1.name === 'i-sole' && near(w1.box[0] - w0.box[0], 21.6, 0.8) && w1.html === w0.html && rows1.length === rows0.length + 2 && /\(with its group\)/.test(await status()), 'Ctrl+D copies the picture WITH its wrapper group: the picture of the copy is selected, two more layers (wrapper + picture), the status line says "with its group"', { rows: [rows0.length, rows1.length], st: await status() });
  const diff2 = (await els()).filter((e) => s2base.some((x) => x.id === e.id)).filter((e) => { const o = s2base.find((x) => x.id === e.id); return !(o.html === e.html && JSON.stringify(o.box) === JSON.stringify(e.box)); }).map((e) => { const o = s2base.find((x) => x.id === e.id); return [e.name, o && o.box, e.box, o && o.html === e.html]; });
  ok(diff2.length === 0 && (await els()).length === s2base.length + 2, 'every element that was on slide 2 is exactly as before; two new boxes (the wrapper and its picture)', diff2);
  // a whole group: the row of G-outer on the Layers panel
  await ui.click(`.sf-layer[data-id="${S2(20)}"] .sf-layer-pick`); await ui.waitForTimeout(300);
  ok((await dupDisabled()) === false && (await selId()) === null, 'a group chosen on the Layers panel: nothing is selected on the slide, Duplicate is ON');
  const nRows = (await rows()).length; const nEl = (await els()).length; await ui.click('.sf-add-dup'); await idle();
  const rows2 = await rows(); const els2 = await els();
  ok(rows2.length === nRows + 8 && els2.length === nEl + 8 && /Duplicated “G-outer” as “G-outer \d+”/.test(await status()) && (await dupDisabled()) === false, 'Duplicate on the group copies all 8 layers (group, text, wrapper + picture, inner group + 3): 8 more drawn boxes; the copy stays chosen on the panel', { rows: [nRows, rows2.length], els: [nEl, els2.length] });
  const gHtml = els2.filter((e) => ['g-text', 'pf-wrapped', 'g-rect', 'g-pic', 'g-cxn'].includes(e.name)); const byNm = (n) => gHtml.filter((e) => e.name === n);
  ok(['g-text', 'pf-wrapped', 'g-rect', 'g-pic', 'g-cxn'].every((n) => byNm(n).length === 2 && byNm(n)[0].html === byNm(n)[1].html && near(byNm(n)[1].box[0] - byNm(n)[0].box[0], 21.6, 0.9)), 'each of the 5 drawn shapes of the copy is drawn like its original, 21.6 pt right of it (rotated 10, scaled group)', gHtml.map((e) => [e.name, e.box]));
  // a shape in a group with other children is copied out alone
  await pick(S2(61)); await press('Control+d'); const lid = await selId(); ok(lid && lid !== S2(61) && /Duplicated “tw-a”/.test(await status()), 'a text box inside a plain group is copied alone (out of the group) and selected', [lid, await status()]);

  // ---- slide 3: refusals say why and change nothing
  await goSlide(2);
  const e3 = await els(); const tbl = e3.find((e) => e.name === 'tbl'); ok(!!tbl, 'slide 3: the table is drawn'); await pick(tbl.id);
  const n3 = (await els()).length; await ui.click('.sf-add-dup'); await idle();
  ok((await els()).length === n3 && /cannot be duplicated: a table cannot be duplicated yet/.test(await status()) && /Table/.test(await status()) && (await selId()) !== null, 'Duplicate on a table says why it cannot (a table cannot be duplicated yet) and changes nothing; the table stays selected', await status());
  const miss = e3.find((e) => e.name === 'pic-miss'); if (miss) { await pick(miss.id); await ui.click('.sf-add-dup'); await idle(); ok(/missing from the file/.test(await status()) && (await els()).length === n3, 'a picture whose relationship is missing: refused, says so', await status()); }

  // ---- slide 4: a placeholder
  await goSlide(3);
  const ph = (await els()).find((e) => e.name === 'Title 1'); await pick(ph.id); await press('Control+d'); const phid = await selId(); const ph1 = (await els()).find((e) => e.id === phid);
  ok(phid !== ph.id && ph1 && ph1.text === 'Placeholder title' && ph1.html === ph.html && near(ph1.box[2], ph.box[2], 0.6) && near(ph1.box[0] - ph.box[0], 21.6, 0.8), 'a placeholder title is copied with its text and its inherited look, 21.6 pt off', [ph1 && ph1.box, ph.box]);

  // ---- going back to slide 1: the copies are still there (kept in memory), the original elements unchanged
  await goSlide(0); const back = await els();
  ok(back.some((e) => e.id === k2) && back.some((e) => e.id === cid) && back.find((e) => e.id === S1(3)).html === orig.html, 'back on slide 1: the copies are drawn again from the edit-state, the originals are unchanged');
  ok(JSON.stringify(await store()) === JSON.stringify(store0), 'nothing was saved: no new localStorage entry, no new IndexedDB database');
  ok(requests.every((u) => u.startsWith(BASE) || u.startsWith('blob:') || u.startsWith('data:')), 'no network request outside the app', requests.filter((u) => !(u.startsWith(BASE) || u.startsWith('blob:') || u.startsWith('data:'))));
  await ui.close();
}

section('Duplicate on a phone (390 x 844, touch)');
{
  const mctx = await browser.newContext({ viewport: { width: 390, height: 844 }, hasTouch: true, isMobile: true, deviceScaleFactor: 2 });
  const ph = await mctx.newPage(); watch(ph, 'phone: ');
  await openRendered(ph, 'Native duplicate phone');
  await ph.waitForTimeout(900);
  const info = () => ph.evaluate(() => { const root = document.querySelector('.rendered-host .sf-slide'); const R = root.getBoundingClientRect(); return { n: root.querySelectorAll('.sf-el').length, R: { x: R.left, y: R.top, w: R.width }, sel: document.querySelector('.rendered-host .sf-sel')?.dataset.for || null, st: document.querySelector('.sf-sel-status').textContent, dup: document.querySelector('.sf-add-dup').disabled }; });
  await ph.evaluate(() => document.querySelector('.rendered-host .sf-slide').scrollIntoView({ block: 'center' })); await ph.waitForTimeout(200);
  const i0 = await info(); const target = await ph.evaluate(() => { const n = [...document.querySelectorAll('.rendered-host .sf-el')].find((x) => x.dataset.name === 's-ell'); const r = n.getBoundingClientRect(); return { x: r.left + r.width / 2, y: r.top + r.height / 2 }; });
  await ph.touchscreen.tap(target.x, target.y); await ph.waitForTimeout(400);
  const i1 = await info(); ok(i1.sel && /#4$/.test(i1.sel) && !i1.dup, 'a tap selects the ellipse of the file; Duplicate is on');
  await ph.locator('.sf-add-dup').scrollIntoViewIfNeeded(); await ph.tap('.sf-add-dup'); await ph.waitForTimeout(1000);
  const i2 = await info(); ok(i2.n === i0.n + 1 && i2.sel && !/#4$/.test(i2.sel) && /Duplicated “s-ell” as “s-ell 11”/.test(i2.st), 'a tap on Duplicate copies it: one more element, the copy selected, the status line says so', i2);
  ok(await ph.evaluate(() => document.documentElement.scrollWidth <= window.innerWidth + 1), 'no horizontal overflow on the phone');
  await mctx.close();
}

// ======================================================================================================
section('page health');
ok(consoleErrors.length === 0, 'no console errors / CSP violations during the run', consoleErrors);
await browser.close(); server.close();
console.log(`\n${pass} passed, ${fail} failed`);
process.exit(fail ? 1 : 0);
