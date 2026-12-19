// Native N2 tests: deleting ORIGINAL PPTX elements in the preview. Run: node tests/native-delete.mjs
// Same setup as tests/duplicate-delete.mjs: headless Chromium (playwright) against the app served with the real vercel.json headers (CSP enforced).
// Fixtures: tests/fixtures/n2-delete.pptx (made by tests/make_fixture_n2.py: connectors with attached ends, a group in a group, a group with one child, shared pictures, a hyperlink, animations,
// alternate content inside a group, duplicate ids), tests/fixtures/p321-selection.pptx (960 x 540 pt: 1 pt = 1 px at scale 1; the dialog draws it at about 0.575) and p31-unsupported.pptx (chart,
// SmartArt, OLE, content part, unknown element, alternate content, placeholders).
// Parts: (1) static guards; (2) the real modules in the page: what a deletion covers, what it drops, what it leaves dangling, what it refuses, that the file / XML / scene are untouched, the renderer, the
// reports, hit-testing and selection; (3) the real UI on a desktop screen with the real mouse and keyboard; (4) a phone (touch); (5) page health.
import { chromium } from 'playwright';
import http from 'node:http';
import { readFileSync, existsSync, statSync } from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const MIME = { html: 'text/html; charset=utf-8', js: 'text/javascript; charset=utf-8', css: 'text/css; charset=utf-8', json: 'application/json', svg: 'image/svg+xml', png: 'image/png', ttf: 'font/ttf', woff2: 'font/woff2', txt: 'text/plain; charset=utf-8' };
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
const FIX = (n) => path.join(ROOT, 'tests/fixtures', n);
const SEL = FIX('p321-selection.pptx'); const N2 = FIX('n2-delete.pptx'); const UNSUP = FIX('p31-unsupported.pptx');
const b64 = (f) => readFileSync(f).toString('base64');
const read = (f) => readFileSync(path.join(ROOT, f), 'utf8');
const strip = (s) => s.replace(/\/\*[\s\S]*?\*\//g, '').replace(/^\s*\/\/.*$/gm, '').replace(/\s\/\/ .*$/gm, '');

// ======================================================================================================
section('static guards: the XML is never written, there is one place that records a deletion, one that draws without it');
if (process.env.SF_NOSTATIC) console.log('  (static guards switched off by SF_NOSTATIC: the mutation runner uses it so that behaviour alone has to catch a mutation)');
else {
  const nd = strip(read('js/model/native-delete.js')); const es = strip(read('js/model/edit-state.js')); const sc = strip(read('js/model/scene.js'));
  const rd = strip(read('js/ui/rendered.js')); const rn = strip(read('js/render/render.js')); const sl = strip(read('js/render/selection.js')); const fo = strip(read('js/render/fonts.js'));
  const WRITES = /removeChild|\.remove\(|replaceChild|replaceWith|setAttribute|appendChild|insertBefore|\.append\(|\.prepend\(|innerHTML|outerHTML|textContent\s*=|\.after\(|\.before\(|removeAttribute/;
  ok(!WRITES.test(nd), 'native-delete.js contains no DOM / XML write of any kind (it only reads)');
  ok(!WRITES.test(es), 'edit-state.js contains no DOM / XML write of any kind');
  ok(/^import \{ kid, desc \} from '\.\.\/pptx\/parser\.js';$/m.test(read('js/model/native-delete.js')) && (read('js/model/native-delete.js').match(/^import /gm) || []).length === 1, 'native-delete.js imports only the two XML readers of the parser (no page, no renderer, no storage)');
  ok(!/\b(fetch|localStorage|sessionStorage|indexedDB|document|window)\b/.test(nd), 'native-delete.js touches no page API, storage or network');
  ok((es.match(/deleted\.set\(/g) || []).length === 1 && /deleteNative\(scene, id\) \{[\s\S]*deleted\.set\(/.test(es), 'a deletion record is written in exactly one place: edit-state.deleteNative');
  ok((es.match(/planDelete\(/g) || []).length === 1 && (es.match(/referenceReport\(/g) || []).length === 1, 'edit-state asks native-delete for the plan and for the report, once each (no second implementation)');
  ok(['commit(scene, id, dx, dy)', 'commitResize(scene, id, frame)', 'commitText(scene, id, draft)', 'commitStyle(scene, id, patch)'].every((sig) => { const body = es.split(sig + ' {')[1] || ''; return /deleted\.has\(id\)\) return \{ ok: false, reason: 'deleted' \}/.test(body.slice(0, 900)); }), 'all four commits (move, resize, text, style) refuse an element that is deleted');
  ok(/moves\.delete\(x\.id\); resizes\.delete\(x\.id\); texts\.delete\(x\.id\); styles\.delete\(x\.id\)/.test(es), 'a deletion drops the move, resize, text and style record of every element it covers');
  ok(!/byId\.delete|byId\.clear|elements\.splice|all\.splice|\.filter\([^)]*deleted/.test(sc), 'the scene never drops a deleted element (it is flagged `deleted`, byId / elements / all keep it)');
  ok(/e\.origin === 'slide'\) e\.deleted = true/.test(sc) && (sc.match(/\.deleted = true/g) || []).length === 1, 'the scene only sets the flag, in one place, and only for elements of the slide (not master / layout shapes)');
  ok(/if \(e\.deleted \|\| !e\.rendered \|\| !e\.world \|\| e\.kind === 'alt'\) continue;/.test(rn) && (rn.match(/e\.deleted/g) || []).length === 3, 'the renderer skips a deleted element when drawing, and the report skips it in its counts, kinds, issues, unplaced list and total');
  ok(/!e\.deleted && e\.origin === 'slide' && e\.kind !== 'group' && e\.kind !== 'alt'/.test(sl) && /if \(e\.deleted\) continue;/.test(fo), 'selection (and with it hit-testing, snapping and aligning) and the font list ignore a deleted element');
  ok((rd.match(/edits\.deleteNative\(/g) || []).length === 1 && (rd.match(/edits\.removeAdded\(/g) || []).length === 2, 'the page deletes an original element in one place (deleteNative); removal of added elements still uses removeAdded (same two calls as before)');
  ok((rd.match(/removeSelected\(\)/g) || []).length === 3 && /onclick: \(\) => removeSelected\(\)/.test(rd), 'the Remove button and the Delete / Backspace key call the same function (removeSelected)');
  ok(/const sigOf = \(part\) => JSON\.stringify\(\[edits\.addedFor\(part\), edits\.deletedFor\(part\)\.map\(\(r\) => r\.id\), edits\.rotationsFor\(part\)\]\)/.test(rd) && (rd.match(/sigOf\(/g) || []).length === 2, 'a scene is rebuilt when the slide\'s added elements OR its deleted elements change (one signature function, used for the cache stamp and the redraw check)'); // E2: Native N6-A added rotationsFor to sigOf in js/ui/rendered.js and this pin was not updated
  ok(!/innerHTML|outerHTML|insertAdjacentHTML|localStorage|sessionStorage|indexedDB|fetch\(/.test(rd.split('function removeSelected')[1].split('function startEdit')[0]), 'the new page code builds no HTML and uses no storage or network');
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

section('the real modules in the page: what a deletion covers, drops, refuses and leaves dangling; the file is never touched');
{
  const res = await page.evaluate(async ({ n2, sel, unsup }) => {
    const R = []; const ck = (c, m, x) => R.push([!!c, m, x === undefined ? undefined : JSON.stringify(x)]);
    const parser = await import('/js/pptx/parser.js'); const sceneM = await import('/js/model/scene.js'); const { resolveScene } = await import('/js/model/resolve.js');
    const { createEditState } = await import('/js/model/edit-state.js'); const nd = await import('/js/model/native-delete.js'); const rn = await import('/js/render/render.js');
    const selM = await import('/js/render/selection.js'); const fonts = await import('/js/render/fonts.js');
    const load = async (b) => parser.parsePptx(Uint8Array.from(atob(b), (c) => c.charCodeAt(0)));
    const sha = async (u8) => [...new Uint8Array(await crypto.subtle.digest('SHA-256', u8))].map((b) => b.toString(16).padStart(2, '0')).join('');
    const zipKey = async (zip) => { const out = []; for (const n of Object.keys(zip.files).sort()) { const f = zip.files[n]; out.push(`${n}:${f.dir ? 'dir' : await sha(await f.async('uint8array'))}`); } return out.join('|'); };
    const ser = (d) => (d ? new XMLSerializer().serializeToString(d) : '');
    const sh = (id) => id.replace(/^ppt\/slides\/slide\d+\.xml/, '');
    const roles = (r) => r.records.map((x) => `${sh(x.id)}:${x.role}`).join(' ');
    const N = await load(n2); const zip0 = await zipKey(N.zip);
    const P1 = N.slides[0].part; const P2 = N.slides[1].part; const I = (n) => `${P1}#${n}`; const J = (n) => `${P2}#${n}`;
    const sc = await sceneM.buildScene(N, 0); const sc2 = await sceneM.buildScene(N, 1); await resolveScene(sc); await resolveScene(sc2);
    const docsNow = () => [sc.doc, sc2.doc, sc.layout && sc.layout.doc, sc.master && sc.master.doc].map(ser).join('\n--\n'); const docs0 = docsNow();
    const same = (a, b) => JSON.stringify(a) === JSON.stringify(b);

    // ---- one leaf
    { const es = createEditState(); const v0 = es.version; const r = es.deleteNative(sc, I(2));
      const want = { id: I(2), part: P1, slideIndex: 0, xmlId: '2', tag: 'sp', kind: 'shape', name: 'box-a', parentId: null, role: 'target', cause: I(2) };
      ck(r.ok && r.id === I(2) && same(r.ids, [I(2)]) && same(r.records, [want]), 'deleting a shape records exactly that shape: id, part, slide, xml id, tag, kind, name, parent, role "target", cause', r);
      ck(es.isDeleted(I(2)) && !es.isDeleted(I(3)) && !es.isDeleted(undefined) && es.has(I(2)) && !es.has(I(3)) && es.size === 1 && es.version === v0 + 1, 'isDeleted / has / size / version say so (one element, the content version moved once)');
      const g = es.getDeleted(I(2)); g.name = 'x'; const d = es.deletedFor(P1); d[0].role = 'y'; const l = es.listDeleted(); l.pop();
      ck(es.getDeleted(I(2)).name === 'box-a' && es.deletedFor(P1)[0].role === 'target' && es.listDeleted().length === 1 && es.getDeleted('nope') === null && es.deletedFor(P2).length === 0, 'getDeleted / deletedFor / listDeleted hand out copies; another slide has none; an unknown id gives null'); }

    // ---- everything kept for the element goes with it
    { const es = createEditState(); const e = sc.byId.get(I(40)); const fw = e.world.w / 12700; const fh = e.world.h / 12700;
      const a = [es.commit(sc, I(40), 10, 5), es.commitResize(sc, I(40), { w: fw * 1.1, h: fh, tx: 0, ty: 0 }), es.commitText(sc, I(40), { paras: [{ p: 0, runs: [{ r: 0, text: 'Changed' }] }] }), es.commitStyle(sc, I(40), { text: { b: true } }), es.commit(sc, I(3), 7, 7)];
      ck(a.every((x) => x.ok && x.edit), 'setup: the text box has a committed move, resize, text edit and style edit, and box-b has a move', a.map((x) => x.reason));
      ck(es.get(I(40)) && es.getResize(I(40)) && es.getText(I(40)) && es.getStyle(I(40)) && es.frame(I(40)), 'setup: all four records exist before the deletion');
      const r = es.deleteNative(sc, I(40));
      ck(r.ok && es.get(I(40)) === null && es.getResize(I(40)) === null && es.getText(I(40)) === null && es.getStyle(I(40)) === null && es.frame(I(40)) === null, 'the move, resize, text and style record of a deleted element are dropped (no record points at a deleted element)');
      ck(!es.list().some((x) => x.id === I(40)) && !es.listResizes().length && !es.listTexts().length && !es.listStyles().length && !es.forSlide(P1).some((x) => x.id === I(40)) && !es.textsForSlide(P1).length && !es.stylesForSlide(P1).length && !es.resizesForSlide(P1).length, 'none of the list / per-slide getters shows a record of it');
      ck(es.get(I(3)) && es.get(I(3)).slideDelta.dx === 7 && es.size === 2, 'another element\'s record is untouched (and size counts the moved element and the deleted one)');
      const v = es.version; es.discard(I(40)); ck(es.isDeleted(I(40)) && es.version === v, 'discard() (forget the edits of one element) does not bring a deleted element back'); }

    // ---- refusals change nothing
    { const es = createEditState(); es.deleteNative(sc, I(3)); const snap = JSON.stringify(es.listDeleted()); const v = es.version;
      const S = await load(sel); const scS = await sceneM.buildScene(S, 0); const lay = scS.all.find((e) => e.origin === 'layout'); const mas = scS.all.find((e) => e.origin === 'master');
      const U = await load(unsup); const scU = await sceneM.buildScene(U, 0); const unpl = scU.unplaced.filter((e) => e.kind !== 'group' && e.kind !== 'alt').map((e) => e.id);
      const ad = es.addElement(sc, 'rect');
      const v1 = es.version; const snap1 = JSON.stringify(es.listAdded());
      const out = { unknown: es.deleteNative(sc, 'nope'), undef: es.deleteNative(sc, undefined), noscene: es.deleteNative(null, I(2)), nobyid: es.deleteNative({ part: 'p' }, I(2)), again: es.deleteNative(sc, I(3)), added: es.deleteNative(sc, ad.id), layout: es.deleteNative(scS, lay.id), master: es.deleteNative(scS, mas.id), notdrawn: es.deleteNative(sc2, `${J(51)}~fallback`), unplaced: es.deleteNative(scU, unpl[0]) };
      ck(Object.values(out).every((r) => r.ok === false) && ['unknown', 'unknown', 'no-slide', 'no-slide', 'already', 'added', 'not-slide', 'not-slide', 'not-drawn', 'unplaced'].join() === Object.values(out).map((r) => r.reason).join(), 'refused with a reason: unknown id, undefined, no scene, a scene without ids, an element deleted already, an element made in the preview, a layout shape, a master shape, the undrawn alternate branch, an element with no position', Object.values(out).map((r) => r.reason));
      { const scF = await sceneM.buildScene(S, 0, { deleted: [lay.id, mas.id, ...es.deletedFor(P1).map((r) => r.id)] }); ck(scF.byId.get(lay.id) && scF.byId.get(mas.id) && !scF.byId.get(lay.id).deleted && !scF.byId.get(mas.id).deleted, 'buildScene never flags a layout or master shape, even when its id is passed (they are not slide content)'); }
      ck(unpl.length >= 3 && scU.unplaced.length >= 3, 'setup: the unsupported-types fixture has several elements with no position (content part, unknown element, orphan placeholder)', unpl.length);
      ck(JSON.stringify(es.listDeleted()) === snap && es.version === v1 && JSON.stringify(es.listAdded()) === snap1, 'every refusal changed nothing (deleted records, added records and the content version are as they were)'); }

    // ---- groups: what a deleted group covers
    { const es = createEditState(); const r = es.deleteNative(sc, I(10));
      ck(r.ok && roles(r) === '#10:target #11:descendant #12:descendant #13:descendant #14:descendant #15:descendant' && r.records.every((x) => x.cause === I(10)), 'deleting a group deletes everything inside it, through the nested group, in document order (the connector inside too)', roles(r));
      ck(!es.isDeleted(I(20)) && !es.isDeleted(I(2)) && r.records[2].parentId === I(10) && r.records[3].parentId === I(12), 'nothing outside the group is touched; each record keeps its parent id'); }

    // ---- a group left empty goes too
    { const es = createEditState(); const log = []; const del = (id) => { const r = es.deleteNative(sc, id); log.push(`${sh(id)}=>${r.ok ? roles(r) : r.reason}`); return r; };
      del(I(13)); ck(!es.isDeleted(I(12)) && !es.isDeleted(I(14)), 'deleting one of two children keeps the group and the other child', log.at(-1));
      const r = del(I(14)); ck(roles(r) === '#14:target #12:emptied' && r.records[1].cause === I(14) && es.isDeleted(I(12)) && !es.isDeleted(I(10)), 'deleting the last child of the inner group removes the inner group too (role "emptied", cause = the element deleted) but not the outer group, which still has children', roles(r));
      del(I(11)); ck(!es.isDeleted(I(10)), 'the outer group still has its connector: kept', log.at(-1));
      const r2 = del(I(15)); ck(roles(r2) === '#15:target #10:emptied' && es.isDeleted(I(10)), 'when the last child of the outer group goes, the outer group goes (emptiness is followed upwards through nested groups)', roles(r2));
      const r3 = del(I(21)); ck(roles(r3) === '#21:target #20:emptied', 'a group with a single child: deleting the child removes the group', roles(r3));
      ck(es.deletedFor(P1).length === 8 && es.deletedFor(P1).filter((x) => x.role === 'emptied').length === 3, 'in all: 5 elements the person deleted and 3 groups that went with them', es.deletedFor(P1).map((x) => sh(x.id) + x.role[0])); }

    // ---- alternate content
    { const es = createEditState(); const r = es.deleteNative(sc2, J(51));
      ck(roles(r) === '#51:target @2/2:emptied #51~fallback:descendant #50:emptied', 'deleting the drawn element of alternate content in a group removes the wrapper, the twin in the other branch and the group (nothing is left half-deleted)', roles(r));
      const e2 = createEditState(); const w = e2.deleteNative(sc2, sc2.byId.get(J(51)).parentId);
      ck(w.ok && roles(w) === '@2/2:target #51:descendant #51~fallback:descendant #50:emptied', 'the alternate-content wrapper can be deleted as a whole (all branches go; its group is then empty and goes)', roles(w));
      const e3 = createEditState(); const g = e3.deleteNative(sc2, J(50)); ck(g.ok && roles(g) === '#50:target @2/2:descendant #51:descendant #51~fallback:descendant', 'a group that holds alternate content can be deleted as a whole', roles(g)); }

    // ---- unsupported element types: deletable when drawn, with their relationships reported
    { const U = await load(unsup); const scU = await sceneM.buildScene(U, 0); await resolveScene(scU); const PU = U.slides[0].part; const K = (n) => `${PU}#${n}`;
      const es = createEditState(); const kinds = {};
      for (const n of [2, 3, 600, 601, 650]) { const r = es.deleteNative(scU, K(n)); kinds[scU.byId.get(K(n)).kind] = r.ok; }
      ck(Object.values(kinds).length === 5 && Object.values(kinds).every(Boolean), 'a chart, table, SmartArt, OLE object and picture with a broken relationship (all drawn, as boxes or content) can be deleted', kinds);
      const rels = es.deletionReport(scU).rels; const by = (rid) => rels.find((x) => x.rid === rid);
      ck(by('rId2') && by('rId2').kind === 'chart' && by('rId2').missing === false && by('rId2').shared === false, 'the chart\'s relationship is listed as orphaned (kind chart, found in the file, not shared)', rels);
      ck(['rId90', 'rId91', 'rId92', 'rId93'].every((k) => by(k) && by(k).missing && by(k).kind === null && by(k).owners.join() === K(600)) && by('rId94').missing && by('rId999').missing, 'the SmartArt\'s four and the OLE object\'s relationship ids are listed too, flagged `missing` (the file has no such relationship), with their owner', rels.map((x) => x.rid));
      const e2 = createEditState(); const bad = [e2.deleteNative(scU, `${PU}@6`), e2.deleteNative(scU, `${PU}#620`), e2.deleteNative(scU, `${PU}#640`)].map((r) => r.reason);
      ck(bad.join() === 'unplaced,unplaced,unplaced' && e2.size === 0, 'a content part, an unknown element and a placeholder with no position (none drawn, none selectable) are refused: nothing is recorded', bad);
      const e3 = createEditState(); const wrap = e3.deleteNative(scU, `${PU}@7`); const keep = e3.deleteNative(scU, `${PU}#630`);
      ck(wrap.ok && roles(wrap).startsWith('@7:target') && keep.ok && !e3.isDeleted(`${PU}@8`), 'an alternate-content wrapper next to other elements is deleted alone; the rest of the slide stays'); }

    // ---- what the file still says: connectors, animations, relationships (computed from the XML, never stale)
    { const es = createEditState(); const rep = () => es.deletionReport(sc); const cn = (r) => r.connectors.map((c) => `${sh(c.connector)}.${c.end}[${c.idx}]->${sh(c.target)}${c.shared ? '*' : ''}`).join(' ');
      ck(cn(rep()) === '' && rep().animations.length === 0 && rep().rels.length === 0, 'with nothing deleted the report is empty');
      es.deleteNative(sc, I(2));
      ck(cn(rep()) === '#5.start[3]->#2 #8.start[2]->#2', 'deleting box-a: the connector that started at it and the one that hangs from it are reported (end, connection site, target)', cn(rep()));
      ck(rep().animations.map((a) => `${a.kind}:${a.spid}${a.shared ? '*' : ''}`).join() === 'spTgt:2,bldP:2', 'the animation effect and the build entry that name box-a are reported', rep().animations);
      es.deleteNative(sc, I(3));
      ck(cn(rep()) === '#5.start[3]->#2 #5.end[1]->#3 #6.start[3]->#3 #8.start[2]->#2', 'deleting box-b as well: both ends of the first connector and the second connector\'s start are reported', cn(rep()));
      es.deleteNative(sc, I(5)); ck(cn(rep()) === '#6.start[3]->#3 #8.start[2]->#2', 'deleting a connector removes its entries from the report (nothing stale)', cn(rep()));
      es.deleteNative(sc, I(4)); ck(cn(rep()) === '#6.start[3]->#3 #6.end[1]->#4 #8.start[2]->#2', 'deleting box-c reports the second connector\'s other end', cn(rep()));
      es.deleteNative(sc, I(11)); ck(cn(rep()).includes('#15.start[3]->#11') && !cn(rep()).includes('#15.end'), 'a connector inside a group that names a deleted shape is reported (only the end that names it)', cn(rep()));
      es.deleteNative(sc, I(13)); ck(cn(rep()).includes('#15.end[1]->#13'), 'and its other end once that shape is deleted too', cn(rep()));
      es.deleteNative(sc, I(10)); ck(!cn(rep()).includes('#15'), 'deleting the group that holds the connector takes the connector out of the report', cn(rep()));
      es.deleteNative(sc, I(40)); ck(rep().animations.map((a) => `${a.kind}:${a.spid}`).join() === 'spTgt:2,spTgt:40,bldP:2,bldP:40', 'the effect and build entry of the text box are reported too', rep().animations);
      ck(rep().rels.length === 1 && rep().rels[0].rid === 'rId4' && rep().rels[0].kind === 'hyperlink' && rep().rels[0].external === true && rep().rels[0].target === 'https://example.com/n2' && rep().rels[0].owners.join() === I(40) && rep().rels[0].shared === false, 'the hyperlink of the deleted text box is reported as an orphaned (external, not shared) relationship', rep().rels);
      es.deleteNative(sc, I(30)); const r1 = rep().rels.find((x) => x.rid === 'rId2');
      ck(r1 && r1.shared === true && r1.kind === 'image' && r1.owners.join() === I(30), 'a picture that shares its image relationship with another picture: the relationship is listed as shared (it must stay)', r1);
      es.deleteNative(sc, I(31)); const r2 = rep().rels.find((x) => x.rid === 'rId2');
      ck(r2 && r2.shared === false && r2.owners.join() === `${I(30)},${I(31)}`, 'once the other picture is deleted too the relationship is not shared any more', r2);
      es.deleteNative(sc, I(32)); ck(rep().rels.find((x) => x.rid === 'rId3') && rep().rels.find((x) => x.rid === 'rId3').shared === false, 'a picture with a relationship of its own: not shared');
      const e2 = createEditState(); e2.deleteNative(sc2, J(60)); const c2 = e2.deletionReport(sc2).connectors;
      ck(c2.length === 1 && c2[0].connector === J(61) && c2[0].shared === true, 'two elements with the same id: the connector that names that id is reported but marked shared (the id alone does not say which one)', c2);
      ck(e2.deletionReport(sc2).animations.map((x) => `${x.kind}:${x.spid}:${x.shared}`).join() === 'spTgt:60:true,bldP:60:true', 'the animation effect and build entry that name the shared id are reported as shared too', e2.deletionReport(sc2).animations);
      e2.deleteNative(sc2, `${J(60)}~2`); ck(e2.deletionReport(sc2).connectors.length === 1 && e2.deletionReport(sc2).connectors[0].shared === false && e2.deletionReport(sc2).animations.every((x) => x.shared === false), 'with both deleted nothing is shared any more');
      const e3 = createEditState(); e3.deleteNative(sc2, J(51)); const c3 = e3.deletionReport(sc2).connectors;
      ck(c3.length === 1 && c3[0].connector === J(52) && c3[0].target === J(51) && c3[0].shared === false, 'deleting alternate content: the connector outside that names its id is reported, and the twin in the other branch (deleted with it) does not make the id shared', c3);
      ck(same(es.deletionReport(sc2), { connectors: [], animations: [], rels: [] }), 'the report is per slide: deletions on slide 1 add nothing to slide 2\'s report'); }

    // ---- commits after a deletion are refused: nothing can point at a deleted element
    { const es = createEditState(); es.deleteNative(sc, I(40)); es.deleteNative(sc, I(2));
      const fw = sc.byId.get(I(40)).world.w / 12700; const fh = sc.byId.get(I(40)).world.h / 12700;
      const out = [es.commit(sc, I(2), 5, 5), es.commit(sc, I(2), 0, 0), es.commitResize(sc, I(2), { w: 100, h: 50, tx: 0, ty: 0 }), es.commitResize(sc, I(2), null), es.commitText(sc, I(40), { paras: [{ p: 0, runs: [{ r: 0, text: 'x' }] }] }), es.commitStyle(sc, I(2), { fill: { hex: '00FF00' } }), es.commitStyle(sc, I(40), { text: { b: true } })];
      ck(out.every((r) => r.ok === false && r.reason === 'deleted'), 'a move, a zero move, a resize, a resize reset, a text edit and two style edits of a deleted element are refused with reason "deleted"', out.map((r) => r.reason));
      ck(es.get(I(2)) === null && es.getResize(I(2)) === null && es.getText(I(40)) === null && es.getStyle(I(2)) === null && es.getStyle(I(40)) === null && es.list().length === 0, 'and nothing was recorded');
      void fw; void fh; }

    // ---- clear, ids, version
    { const es = createEditState(); es.deleteNative(sc, I(40)); const v = es.version;
      const scD = await sceneM.buildScene(N, 0, { deleted: es.deletedFor(P1) }); const a = es.addElement(scD, 'rect');
      ck(a.ok && a.box.xmlId === 41 && a.id === I(41), 'a new element made after deleting the element with the highest id gets the next id above it (41), never the deleted element\'s own id: a connector or animation of the file that names it can never name the new one', a.id);
      { const e5 = createEditState(); e5.deleteNative(sc, I(2)); const v5 = e5.version; e5.clear(); ck(e5.version === v5 + 1 && !e5.isDeleted(I(2)), 'clear() with nothing but a deletion in the state still counts as a change (the content version moves once)'); e5.clear(); ck(e5.version === v5 + 1, 'and clearing an empty state does not'); }
      { const e6 = createEditState(); e6.deleteNative(sc2, J(70)); const r6 = e6.getDeleted(J(70)); ck(r6.slideIndex === 1 && r6.part === P2 && r6.xmlId === '70' && r6.name === 'lone', 'a record made on the second slide says slide index 1 and its own part', r6); }
      es.clear(); ck(!es.isDeleted(I(40)) && es.listDeleted().length === 0 && es.size === 0 && es.version > v && es.deletedFor(P1).length === 0, 'clear() (the dialog closes) forgets every deletion and counts as a change'); es.clear(); }

    // ---- added elements: unchanged behaviour
    { const es = createEditState(); const a = es.addElement(sc, 'rect'); es.commit({ ...sc, byId: new Map([...sc.byId, [a.id, { ...sc.byId.get(I(2)), id: a.id }]]) }, a.id, 3, 3);
      const rm = es.removeAdded(a.id); ck(rm === true && !es.isAdded(a.id) && es.get(a.id) === null && !es.isDeleted(a.id), 'removeAdded still removes an element made in the preview with its records, and leaves no deletion record');
      es.deleteNative(sc, I(2)); ck(es.removeAdded(I(2)) === false && es.isDeleted(I(2)), 'removeAdded refuses an original element (false) and does not undo its deletion'); }

    // ---- the scene: flagged, never dropped
    { const es = createEditState(); for (const id of [I(10), I(5), I(40)]) es.deleteNative(sc, id);
      const gone = es.deletedFor(P1); const scD = await sceneM.buildScene(N, 0, { deleted: gone }); const scE = await sceneM.buildScene(N, 0, { deleted: gone.map((r) => r.id) });
      const flagged = (s) => s.all.filter((e) => e.deleted).map((e) => e.id).join();
      ck(flagged(scD) === gone.map((r) => r.id).sort((a, b) => scD.all.findIndex((e) => e.id === a) - scD.all.findIndex((e) => e.id === b)).join() && flagged(scD) === flagged(scE), 'buildScene flags exactly the deleted elements, given records or plain ids (the group, its children and the connector inside included)', flagged(scD));
      ck(scD.all.length === sc.all.length && scD.elements.length === sc.elements.length && scD.byId.size === sc.byId.size && sceneM.countXmlElements(scD.doc) === scD.elements.length, 'nothing is dropped from the scene: every element is still in byId, elements and all, and still equals the count of elements in the XML');
      ck(!sc.all.some((e) => e.deleted) && sc.byId.get(I(2)).deleted === undefined, 'a scene built without the records has no flag (the flag is not a property of the file)');
      const st = sceneM.sceneStats(scD); const st0 = sceneM.sceneStats(sc);
      ck(st.total === st0.total - gone.length && Object.values(st.byKind).reduce((a, b) => a + b, 0) === st.total, 'sceneStats does not count deleted elements', [st.total, st0.total, gone.length]);
      const odd = await sceneM.buildScene(N, 0, { deleted: ['nope', null, undefined, 42, { id: 'x' }, ...(await sceneM.buildScene(N, 0)).all.filter((e) => e.origin !== 'slide').map((e) => e.id)] });
      ck(!odd.all.some((e) => e.deleted), 'unknown ids, junk and master / layout ids flag nothing'); }

    // ---- rendering, reports, hit-testing, selection (the real renderer on the selection deck)
    { const S = await load(sel); const PS = S.slides[0].part; const K = (n) => `${PS}#${n}`; const es = createEditState();
      const host = document.createElement('div'); host.style.cssText = 'position:fixed;left:0;top:0;width:960px;z-index:99999;background:#888'; document.body.append(host);
      const scA = await sceneM.buildScene(S, 0); const h0 = await rn.renderSlide(scA, host, { width: 960 });
      const norm = (n) => n.outerHTML.replace(/ id="[^"]*"/g, '').replace(/url\(#[^)]*\)/g, 'url(#)').replace(/blob:[^"')]+/g, 'blob:');
      const nodes0 = new Map([...h0.nodes].map(([id, n]) => [id, norm(n)])); const rep0 = h0.report(); const ctl0 = selM.attachSelection(h0, scA, { edits: es, snap: false });
      const cx = (id) => { const w = scA.byId.get(id).world; return [w.cx / 12700, w.cy / 12700]; };
      const pick0 = ctl0.pick(...cx(K(3))); const cnt0 = ctl0.selectableCount; ctl0.dispose(); h0.dispose();
      const kill = [3, 13, 6, 11, 15, 17].map(K); const supports = kill.map((id) => scA.byId.get(id).support);
      for (const id of kill) es.deleteNative(scA, id);
      const scB = await sceneM.buildScene(S, 0, { deleted: es.deletedFor(PS) }); const h1 = await rn.renderSlide(scB, host, { width: 960 });
      const ctl1 = selM.attachSelection(h1, scB, { edits: es, snap: false });
      ck(pick0 === K(3), 'setup: before the deletion a click at the middle of front-rect picks it', pick0);
      ck(kill.every((id) => !h1.nodes.has(id) && !host.querySelector(`[data-id="${CSS.escape(id)}"]`)), 'a deleted shape, a group child, a line, a text box, a picture and a table are not drawn: no node in the handle, none in the DOM');
      const rest = [...nodes0.keys()].filter((id) => !kill.includes(id)); const diff = rest.filter((id) => !h1.nodes.has(id) || norm(h1.nodes.get(id)) !== nodes0.get(id));
      ck(rest.length === nodes0.size - kill.length && diff.length === 0, 'every other element is drawn exactly as before (same markup), nothing else moved or changed', diff);
      const rep1 = h1.report(); const lost = { native: 0, approximated: 0, opaque: 0 }; for (const s of supports) lost[s]++;
      ck(rep1.total === rep0.total - kill.length && ['native', 'approximated', 'opaque'].every((k) => rep1.counts[k] === rep0.counts[k] - lost[k]) && !rep1.issues.some((i) => kill.includes(i.id)), 'the support report no longer counts the deleted elements (total, per level, issues)', [rep0.total, rep1.total, rep0.counts, rep1.counts]);
      ck(Object.entries(rep1.byKind).every(([k, v]) => v.native + v.approximated + v.opaque === (Object.values(rep0.byKind[k] || { a: 0 }).reduce((a, b) => a + b, 0) - scA.all.filter((e) => kill.includes(e.id) && e.kind === k).length)), 'and per kind');
      const at = cx(K(3)); const under = document.elementsFromPoint(at[0], at[1]).map((n) => n.closest?.('.sf-el')?.dataset.id).filter(Boolean);
      ck(!under.includes(K(3)) && under[0] === K(2), 'hit-testing: what the browser finds at the middle of the deleted rectangle is the rectangle beneath it', under.slice(0, 3));
      ck(ctl1.pick(...at) === K(2) && ctl1.pick(...cx(K(6))) !== K(6), 'the selection controller picks what is beneath a deleted element (never the deleted one, also not through the hairline reach of a deleted line)', [ctl1.pick(...at), ctl1.pick(...cx(K(6)))]);
      ck(kill.every((id) => ctl1.select(id) === false) && ctl1.id === null, 'a deleted element cannot be selected (select() refuses all six)');
      ck(ctl1.select(K(2)) === true && ctl1.id === K(2), 'other elements still select');
      ck(ctl1.selectableCount === cnt0 - kill.length, 'the count of elements that can be aligned and snapped to drops by the six', [cnt0, ctl1.selectableCount]);
      const fl = fonts.fontsUsed({ all: [{ deleted: true, text: { paras: [{ runs: [{ text: 'a', font: 'GoneFont' }] }] } }, { text: { paras: [{ runs: [{ text: 'b', font: 'KeptFont' }] }] } }] });
      ck(fl.length === 1 && fl[0].font === 'KeptFont', 'a deleted element\'s fonts are not asked for');
      // the selection has its own guard: a scene that says "deleted" while the slide still draws the element (a stale drawing) still cannot select it
      const h2 = await rn.renderSlide(scA, host, { width: 960 }); const ctl2 = selM.attachSelection(h2, scB, { edits: es, snap: false });
      ck(ctl2.select(K(3)) === false && ctl2.select(K(2)) === true, 'the selection controller refuses an element its scene flags as deleted even if the node is still drawn (second line of defence)');
      ctl2.dispose(); h2.dispose();
      // an element with no position that is deleted (with its group) leaves the unplaced list of the report
      const U = await load(unsup); const scU0 = await sceneM.buildScene(U, 0); const unp = scU0.unplaced.filter((e) => e.kind !== 'group' && e.kind !== 'alt')[0].id;
      const scU1 = await sceneM.buildScene(U, 0, { deleted: [unp] }); const hu0 = await rn.renderSlide(scU0, host, { width: 960 }); const hu1 = await rn.renderSlide(scU1, host, { width: 960 });
      ck(hu0.report().unplaced.includes(unp) && !hu1.report().unplaced.includes(unp) && hu1.report().unplaced.length === hu0.report().unplaced.length - 1 && hu1.report().total === hu0.report().total - 1, 'the report\'s list of elements with no position and its total do not count a deleted one', [hu0.report().unplaced.length, hu1.report().unplaced.length]);
      hu0.dispose(); hu1.dispose();
      ctl1.dispose(); h1.dispose(); host.remove(); }

    // ---- the PPTX, its XML and every parsed document are untouched by everything above
    ck(await zipKey(N.zip) === zip0, 'every part of the PPTX (SHA-256 per part, before and after all of it) is unchanged');
    ck(docsNow() === docs0, 'the parsed XML of both slides, the layout and the master serialises exactly as before all the deletions');
    return R;
  }, { n2: b64(N2), sel: b64(SEL), unsup: b64(UNSUP) });
  for (const [c, m, x] of res) ok(c, m, x);
}

// ======================================================================================================
section('Delete in the real UI (desktop): the file\'s own elements');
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
  await openRendered(ui, 'Native delete', SEL);
  const idle = async () => { await ui.waitForTimeout(700); await ui.waitForFunction(() => !document.querySelector('.sf-frame .status') && document.querySelector('.rendered-host .sf-slide') && !document.querySelector('.sf-add-tb').disabled); };
  await idle();
  const slideBox = () => ui.evaluate(() => { const r = document.querySelector('.rendered-host .sf-slide').getBoundingClientRect(); return { x: r.left, y: r.top, s: r.width / 960 }; });
  const at = async (x, y) => { const b = await slideBox(); return [b.x + x * b.s, b.y + y * b.s]; };
  const els = () => ui.evaluate(() => { const root = document.querySelector('.rendered-host .sf-slide'); const R = root.getBoundingClientRect(); const k = 960 / R.width;
    return [...root.querySelectorAll('.sf-el')].map((n) => { const r = n.getBoundingClientRect(); return { id: n.dataset.id, name: n.dataset.name || '', box: [(r.left - R.left) * k, (r.top - R.top) * k, r.width * k, r.height * k].map((v) => Math.round(v * 10) / 10), outer: n.outerHTML.replace(/ id="[^"]*"/g, '').replace(/url\(#[^)]*\)/g, 'url(#)').replace(/blob:[^"')]+/g, 'blob:').replace(/ ?(touch-action: none;|cursor: move;)/g, '') }; }); });
  const byName = async (n) => (await els()).find((e) => e.name === n);
  const selId = () => ui.evaluate(() => document.querySelector('.rendered-host .sf-sel')?.dataset.for || null);
  const selName = async () => { const id = await selId(); return id ? (await els()).find((e) => e.id === id)?.name || null : null; };
  const status = () => ui.evaluate(() => document.querySelector('.sf-sel-status').textContent);
  const countLine = () => ui.evaluate(() => [...document.querySelectorAll('.rendered p.muted.fine')].map((x) => x.textContent).find((x) => /drawn from the file/.test(x)) || '');
  const acts = () => ui.evaluate(() => ({ dup: document.querySelector('.sf-add-dup').disabled, rm: document.querySelector('.sf-add-rm').disabled }));
  const store = () => ui.evaluate(async () => ({ ls: JSON.stringify({ ...localStorage }), dbs: ((await indexedDB.databases?.()) || []).map((d) => d.name).sort().join() }));
  const clickEl = async (name) => { const e = await byName(name); const b = await slideBox(); await ui.mouse.click(b.x + (e.box[0] + e.box[2] / 2) * b.s, b.y + (e.box[1] + e.box[3] / 2) * b.s); await ui.waitForTimeout(250); };
  const store0 = await store(); const all0 = await els(); const n0 = all0.length;
  ok(n0 === 18 && (await acts()).rm && (await acts()).dup, 'start: the deck\'s 18 elements are drawn; with nothing selected Remove and Duplicate are off', n0);
  const slideCount0 = await countLine(); ok(!/deleted in the preview/.test(slideCount0), 'the count line says nothing about deletions yet', slideCount0);

  // Remove button on a file element
  await clickEl('front-rect'); ok((await selName()) === 'front-rect', 'a file element (front-rect) is selected');
  ok((await acts()).rm === false && (await acts()).dup === false, 'Remove is ON for an element of the file, and so is Duplicate (Native N4: file elements can be duplicated too)', await acts());
  await ui.click('.sf-add-rm'); await idle();
  let now = await els();
  ok(now.length === n0 - 1 && !now.find((e) => e.name === 'front-rect') && (await selId()) === null, 'Remove: front-rect is gone from the drawn slide and nothing is selected');
  ok(now.filter((e) => e.name !== 'front-rect').every((e) => all0.find((a) => a.id === e.id && a.outer === e.outer && JSON.stringify(a.box) === JSON.stringify(e.box))), 'all 17 other elements are drawn exactly as before (markup and place)');
  ok(/^Removed “front-rect” from the preview \(the file is not changed; nothing is saved\)\.$/.test(await status()), 'the status line says what happened and that the file is not changed', await status());
  ok(/17 elements drawn from the file/.test(await countLine()) && /1 element of the file is deleted in the preview \(the file is not changed\)\./.test(await countLine()), 'the count line counts 17 drawn elements and says one element of the file is deleted in the preview', await countLine());
  ok((await acts()).rm === true, 'with nothing selected Remove is off again');
  // hit-testing in the real page: the space where it was
  const [px, py] = await at(300, 200); await ui.mouse.click(px, py); await ui.waitForTimeout(250);
  ok((await selName()) === 'back-rect', 'a click where front-rect was (over back-rect) selects the rectangle beneath', await selName());
  const [qx, qy] = await at(470, 330); await ui.mouse.click(qx, qy); await ui.waitForTimeout(250);
  ok((await selId()) === null, 'a click on the part of the old frame with nothing beneath selects nothing (clears)');

  // Delete key; Backspace; keys while editing text
  await clickEl('circle'); await ui.keyboard.press('Delete'); await idle();
  ok(!(await byName('circle')) && (await selId()) === null && /^Removed “circle” from the preview/.test(await status()), 'the Delete key removes a selected element of the file');
  await clickEl('under-rect'); await ui.keyboard.press('Backspace'); await idle();
  ok(!(await byName('under-rect')) && (await selId()) === null, 'Backspace does too');
  await ui.keyboard.press('Delete'); await ui.waitForTimeout(200); ok((await els()).length === n0 - 3, 'with nothing selected the key does nothing');
  // text edit in progress: the keys belong to the text
  await clickEl('textbox'); { const t = await byName('textbox'); const [tx, ty] = await at(t.box[0] + t.box[2] / 2, t.box[1] + t.box[3] / 2); await ui.mouse.dblclick(tx, ty); await ui.waitForTimeout(600); }
  const txt = () => ui.evaluate(() => { const n = [...document.querySelectorAll('.rendered-host .sf-slide .sf-el')].find((x) => x.dataset.name === 'textbox'); return { editing: !!document.querySelector('.rendered-host .sf-editing'), text: n ? n.textContent : null }; });
  const ed0 = await txt(); await ui.keyboard.press('End'); await ui.keyboard.press('Backspace'); await ui.waitForTimeout(250); const ed1 = await txt();
  ok(ed0.editing && ed0.text && ed1.editing && ed1.text === ed0.text.slice(0, -1) && !!(await byName('textbox')), 'while the text of a file element is being edited, Backspace deletes a letter and not the element', [ed0, ed1]);
  await ui.keyboard.press('Escape'); await ui.waitForTimeout(300); ok(!!(await byName('textbox')), 'Escape ends the edit; the element is still there');
  // an element with committed edits: move, then delete: back at nothing
  await clickEl('diag-line'); const dl = await byName('diag-line'); const [dx0, dy0] = await at(dl.box[0] + dl.box[2] / 2, dl.box[1] + dl.box[3] / 2);
  await ui.mouse.move(dx0, dy0); await ui.mouse.down(); await ui.mouse.move(dx0 + 40, dy0 + 30, { steps: 6 }); await ui.mouse.up(); await ui.waitForTimeout(400);
  ok((await byName('diag-line')).box[0] > dl.box[0] + 5, 'setup: a file line is moved first');
  await ui.click('.sf-add-rm'); await idle(); ok(!(await byName('diag-line')), 'a moved element can be deleted (the button works after a drag)');
  // group children: the group goes when its last child goes
  await clickEl('g-child-a'); await ui.keyboard.press('Delete'); await idle();
  ok(!(await byName('g-child-a')) && !!(await byName('g-child-b')) && !/left empty/.test(await status()), 'deleting one child of the group keeps the other child and says nothing about the group', await status());
  await clickEl('g-child-b'); await ui.keyboard.press('Delete'); await idle();
  ok(!(await byName('g-child-b')) && /^Removed “g-child-b” from the preview \(the file is not changed; nothing is saved\)\. The 1 group it left empty was removed too\.$/.test(await status()), 'deleting the last child removes the group, and the status line says so', await status());
  ok(/6 elements of the file are deleted in the preview \(the file is not changed\)\./.test(await countLine()), 'the count line counts the six elements of the file that were deleted (the emptied group is not an element)', await countLine());

  // duplicate and added elements keep working beside it
  await ui.click('.sf-add [data-shape="rect"]'); await idle(); const mine = await selName();
  ok(/^Rectangle \d+$/.test(mine) && (await acts()).rm === false && (await acts()).dup === false, 'an element added in the preview: Remove and Duplicate are on');
  await ui.keyboard.press('Delete'); await idle(); ok(!(await byName(mine)) && /^Removed “Rectangle \d+”\.$/.test(await status()), 'removing it keeps the old message and behaviour ("Removed “Rectangle n”.")');
  const nHl = (await els()).length; await clickEl('h-line'); await ui.keyboard.press('Control+d'); await ui.waitForTimeout(500);
  ok(!!(await byName('h-line')) && /^Duplicated “h-line” as “h-line \d+”/.test(await status()) && (await els()).length === nHl + 1, 'Ctrl+D on a file element copies it (Native N4)', [await status(), nHl, (await els()).length]);
  await ui.keyboard.press('Delete'); await idle(); ok((await els()).length === nHl && !(await els()).some((e) => /^h-line \d+$/.test(e.name)), 'and Delete removes that copy again (the rest of this test is unchanged)', [nHl, (await els()).length]);

  // navigation: gone stays gone for as long as the deck is open
  const goneNames = ['front-rect', 'circle', 'under-rect', 'diag-line', 'g-child-a', 'g-child-b', 'grp'];
  const stillGone = async () => (await els()).every((e) => !goneNames.includes(e.name));
  await ui.locator('.rendered .film-item').nth(1).click(); await ui.waitForSelector('.rendered-host .sf-slide[data-slide="1"]'); await idle(); ok((await els()).length === 4, 'slide 2 is drawn (4 elements)', (await els()).length);
  await ui.locator('.rendered .film-item').nth(0).click(); await ui.waitForSelector('.rendered-host .sf-slide[data-slide="0"]'); await idle(); ok(await stillGone() && (await els()).length === n0 - 7, 'back on slide 1 the six deleted elements and the group they emptied are still gone', { now: (await els()).map((e) => e.name), start: all0.map((e) => e.name) });
  await ui.click('role=tab[name="Slides"]'); await ui.waitForTimeout(300); await ui.click('role=tab[name="Rendered"]'); await idle();
  ok(await stillGone(), 'after the Slides tab and back they are still gone');
  // select what is left: snapping ignores deleted elements: drag beside the deleted circle's old lines
  ok((await store()).ls === store0.ls && (await store()).dbs === store0.dbs, 'nothing was saved: localStorage and the IndexedDB databases are as they were');
  ok(requests.every((u) => u.startsWith(BASE) || u.startsWith('blob:') || u.startsWith('data:')), 'no request left the app', requests.filter((u) => !u.startsWith(BASE)).slice(0, 5));

  // temporary: closing the dialog ends the deletions; the file in the library is what it was
  await ui.keyboard.press('Escape'); await ui.waitForTimeout(500);
  await ui.click('.tpl:has-text("Native delete") >> text=Preview'); await ui.waitForSelector('.film-item');
  await ui.click('role=tab[name="Rendered"]'); await ui.waitForSelector('.rendered-host .sf-slide .sf-el'); await idle();
  const back = await els(); ok(back.length === n0 && back.every((e) => all0.find((a) => a.id === e.id && a.outer === e.outer)), 'the deletions are temporary: opening the template again shows all 18 elements, drawn as at the start');
  await ui.close();
}

// ======================================================================================================
section('Delete in the real UI: connectors, groups and animations of a deck made for it (n2-delete.pptx)');
{
  const ui = await ctx.newPage(); watch(ui, 'n2: '); await ui.setViewportSize({ width: 1280, height: 1000 });
  await openRendered(ui, 'N2 deck', N2);
  const idle = async () => { await ui.waitForTimeout(700); await ui.waitForFunction(() => !document.querySelector('.sf-frame .status') && document.querySelector('.rendered-host .sf-slide') && !document.querySelector('.sf-add-tb').disabled); };
  await idle();
  const names = () => ui.evaluate(() => [...document.querySelectorAll('.rendered-host .sf-slide .sf-el')].map((n) => n.dataset.name));
  const status = () => ui.evaluate(() => document.querySelector('.sf-sel-status').textContent);
  const clickAt = async (name) => { const p = await ui.evaluate((nm) => { const n = [...document.querySelectorAll('.rendered-host .sf-slide .sf-el')].find((x) => x.dataset.name === nm); const r = n.getBoundingClientRect(); return { x: r.left + r.width / 2, y: r.top + r.height / 2 }; }, name); await ui.mouse.click(p.x, p.y); await ui.waitForTimeout(300); };
  const n0 = await names();
  ok(['box-a', 'box-b', 'conn-ab', 'conn-a-down', 'grp-single', 'single-child', 'note'].every((n) => n0.includes(n)), 'setup: the deck is drawn with its shapes, connectors and groups', n0);
  await clickAt('box-a'); await ui.keyboard.press('Delete'); await idle();
  const n1 = await names();
  ok(!n1.includes('box-a') && n1.includes('conn-ab') && n1.includes('conn-a-down') && n1.length === n0.length - 1, 'deleting a shape that connectors are attached to: the connectors stay drawn where they were', n1);
  ok(/^Removed “box-a” from the preview \(the file is not changed; nothing is saved\)\. 2 connectors that were attached to it stay in place, no longer attached\.$/.test(await status()), 'and the status line says that two connectors were attached to it and now are not', await status());
  await clickAt('box-b'); await ui.keyboard.press('Delete'); await idle();
  ok(/ 2 connectors that were attached to it stay in place/.test(await status()), 'box-b: the first connector (its end) and the second (its start) are counted once each (2 connectors)', await status());
  await clickAt('conn-free'); await ui.keyboard.press('Delete'); await idle();
  ok(!(await names()).includes('conn-free') && !/connector/.test((await status()).replace(/“conn-free”/, '')), 'deleting a connector nothing is attached to says nothing about connectors', await status());
  await clickAt('single-child'); await ui.keyboard.press('Delete'); await idle();
  ok(!(await names()).includes('single-child') && !(await names()).includes('grp-single') && /The 1 group it left empty was removed too\./.test(await status()), 'the only child of a group: the group goes with it, and the status line says so', await status());
  await clickAt('note'); await ui.keyboard.press('Delete'); await idle();
  ok(!(await names()).includes('note') && !/connector|group/.test(await status().then((t) => t.replace(/“note”/, ''))), 'deleting the text box that has an animation and a hyperlink: removed, nothing else said');
  // slide 2: alternate content inside a group
  await ui.locator('.rendered .film-item').nth(1).click(); await ui.waitForSelector('.rendered-host .sf-slide[data-slide="1"]'); await idle();
  const m0 = await names(); ok(m0.includes('lone') && m0.includes('dup-a') && m0.includes('dup-b') && m0.length >= 6, 'slide 2 is drawn', m0);
  await clickAt('dup-a'); await ui.keyboard.press('Delete'); await idle();
  const m1 = await names(); ok(!m1.includes('dup-a') && m1.includes('dup-b') && m1.includes('conn-dup'), 'two elements with one id: deleting one leaves the other and the connector that names the id', m1);
  ok(/1 connector that was attached to it stays in place/.test(await status()), 'the connector is still reported (1 connector)', await status());
  await clickAt('lone'); await ui.keyboard.press('Delete'); await idle();
  ok(/^Removed “lone” from the preview \(the file is not changed; nothing is saved\)\. 1 connector that was attached to it stays in place, no longer attached\.$/.test(await status()) && (await names()).includes('conn-self'), 'a connector attached to the deleted shape at both ends is counted once, and stays drawn', await status());
  await ui.close();
}

// ======================================================================================================
section('Delete on a phone (touch)');
{
  const phone = await browser.newContext({ viewport: { width: 390, height: 844 }, hasTouch: true, isMobile: true, deviceScaleFactor: 2 });
  const ph = await phone.newPage(); watch(ph, 'phone: ');
  await openRendered(ph, 'Phone delete', SEL);
  const idle = async () => { await ph.waitForTimeout(700); await ph.waitForFunction(() => !document.querySelector('.sf-frame .status') && document.querySelector('.rendered-host .sf-slide') && !document.querySelector('.sf-add-tb').disabled); };
  await idle();
  const names = () => ph.evaluate(() => [...document.querySelectorAll('.rendered-host .sf-slide .sf-el')].map((n) => n.dataset.name));
  const n0 = (await names()).length;
  const pt = await ph.evaluate(() => { const n = [...document.querySelectorAll('.rendered-host .sf-slide .sf-el')].find((x) => x.dataset.name === 'rot-rect'); const r = n.getBoundingClientRect(); return { x: r.left + r.width / 2, y: r.top + r.height / 2 }; });
  await ph.touchscreen.tap(pt.x, pt.y); await ph.waitForTimeout(300);
  ok(await ph.evaluate(() => document.querySelector('.rendered-host .sf-sel')?.dataset.for) && (await ph.evaluate(() => document.querySelector('.sf-add-rm').disabled)) === false, 'a tap selects a file element and turns Remove on');
  const rb = await ph.evaluate(() => { const r = document.querySelector('.sf-add-rm').getBoundingClientRect(); return { w: r.width, h: r.height, x: r.left + r.width / 2, y: r.top + r.height / 2 }; });
  ok(rb.h >= 32 && rb.w >= 44, 'the Remove button is a usable touch target', rb);
  await ph.touchscreen.tap(rb.x, rb.y); await idle();
  ok((await names()).length === n0 - 1 && !(await names()).includes('rot-rect'), 'a tap on Remove deletes the element');
  ok(await ph.evaluate(() => document.documentElement.scrollWidth <= window.innerWidth + 1), 'no sideways scroll');
  await phone.close();
}

// ======================================================================================================
section('page health');
ok(consoleErrors.length === 0, 'no console errors / CSP violations during the run', consoleErrors.slice(0, 5));

await browser.close(); server.close();
console.log(`\n${pass} passed, ${fail} failed`);
process.exit(fail ? 1 : 0);
