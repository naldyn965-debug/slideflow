// Native N5 tests: unified Undo / Redo of every change made in the preview, for the elements of the file and the elements made in the preview alike. Run: node tests/undo-redo.mjs   (SF_FAST=1 skips the real-UI parts; SF_NOSTATIC=1 skips the source guards; SF_ONLYUI=1 skips the in-page model part)
// Same setup as tests/native-duplicate.mjs: headless Chromium (playwright) against the app served with the real vercel.json headers (CSP enforced).
// Fixtures: tests/fixtures/n4-duplicate.pptx (flat elements, groups with a scaled / rotated child space, wrapped pictures, connectors, a hidden element, refused kinds, placeholders), p321-selection.pptx and n3-layers.pptx.
// Parts: (1) js/model/history.js in Node (one logical action = one entry, nesting, no-ops, limit, coalescing, annulment, boundaries); (2) static guards; (3) the real modules in the page on real scenes: every operation round-trips
// (undo restores the content EXACTLY, redo restores it exactly), sequences, groups, copies of copies, deletions, connectors and relationships, history boundaries, and the file / the parsed documents / the original scene never touched;
// (4) the real UI on a desktop screen with the real mouse and keyboard; (5) a phone (touch); (6) page health.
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
const ok = (c, msg, extra) => { if (c) { pass++; console.log('  ok   ' + msg); } else { fail++; console.log('FAIL   ' + msg + (extra !== undefined ? '  -> ' + JSON.stringify(extra).slice(0, 900) : '')); } };
const section = (t) => console.log('\n# ' + t);
const b64 = (f) => readFileSync(f).toString('base64');
const N4 = path.join(ROOT, 'tests/fixtures/n4-duplicate.pptx');
const N3 = path.join(ROOT, 'tests/fixtures/n3-layers.pptx');
const read = (f) => readFileSync(path.join(ROOT, f), 'utf8');
const strip = (s) => s.replace(/\/\*[\s\S]*?\*\//g, '').replace(/^\s*\/\/.*$/gm, '').replace(/\s\/\/ .*$/gm, '');
const NOSTATIC = process.env.SF_NOSTATIC === '1'; // the static source guards are switched off in a mutation run (a mutation must then be killed by behaviour)
const FAST = process.env.SF_FAST === '1';
const guard = (c, msg, extra) => ok(NOSTATIC || c, msg, extra);
const near = (a, b, e) => Math.abs(a - b) <= e;

// ======================================================================================================
section('(1) the history engine (js/model/history.js) in Node');
const H = await import(pathToFileURL(path.join(ROOT, 'js/model/history.js')).href);
{
  // a host that is a counter: the snapshot is { v }; every "action" adds to v
  const mk = (limit) => { const st = { v: 0 }; let T = 0; const h = H.createHistory({ capture: () => ({ v: st.v }), restore: (s) => { st.v = s.v; }, same: (a, b) => a.v === b.v, ...(limit ? { limit } : {}), now: () => T, coalesceMs: 1000 }); return { st, h, tick: (ms) => { T += ms; } }; };
  ok(H.HISTORY_LIMIT === 100 && H.COALESCE_MS === 1000, 'the defaults: 100 steps, merging within 1000 ms');
  { const { h } = mk(); ok(!h.canUndo && !h.canRedo && h.undoCount === 0 && h.redoCount === 0 && h.undoLabel === '' && h.redoLabel === '' && h.limit === 100, 'a new history is empty'); const u = h.undo(); const r = h.redo(); ok(!u.ok && u.reason === 'empty' && !r.ok && r.reason === 'empty', 'undo / redo of an empty history are refused with a reason'); }
  { let threw = false; try { H.createHistory({}); } catch (e) { threw = e instanceof TypeError; } ok(threw, 'a history without capture / restore / same is refused'); }
  { const { st, h } = mk(); const v = h.run('Add', () => { st.v += 1; return 'result'; }); ok(v === 'result' && h.undoCount === 1 && h.undoLabel === 'Add' && h.canUndo && !h.canRedo, 'run returns what the action returns and records ONE entry with its label'); }
  { const { st, h } = mk(); h.run('Big', () => { h.run('inner a', () => { st.v += 1; }); h.run('inner b', () => { st.v += 10; h.run('deeper', () => { st.v += 100; }); }); st.v += 1000; }); ok(st.v === 1111 && h.undoCount === 1 && h.undoLabel === 'Big', 'runs inside a run are part of it: four changes, ONE entry, the outer label'); h.undo(); ok(st.v === 0, 'one undo takes all four back'); h.redo(); ok(st.v === 1111, 'one redo puts all four back'); }
  { const { st, h } = mk(); h.run('A', () => { st.v = 1; }); h.undo(); const had = h.canRedo; h.run('no change', () => { /* nothing */ }); ok(had && h.canRedo && h.undoCount === 0 && h.redoCount === 1, 'a run that changes nothing leaves no entry and does NOT clear the redo list'); }
  { const { st, h } = mk(); h.run('A', () => { st.v = 5; }); h.run('there and back', () => { st.v += 3; st.v -= 3; }); ok(h.undoCount === 1, 'an all-or-nothing action that put everything back leaves no entry'); }
  { const { st, h } = mk(); let err = null; try { h.run('Half', () => { st.v = 7; throw new Error('boom'); }); } catch (e) { err = e; } ok(err && err.message === 'boom' && h.undoCount === 1 && h.undoLabel === 'Half', 'an action that throws after changing something is still recorded (the content differs) and the error is rethrown'); h.undo(); ok(st.v === 0, '... and it can be undone'); }
  { const { st, h } = mk(); h.run('A', () => { st.v = 1; }); h.run('B', () => { st.v = 2; }); h.run('C', () => { st.v = 3; }); ok(h.undoLabels().join() === 'A,B,C', 'undoLabels: oldest first'); h.undo(); h.undo(); ok(st.v === 1 && h.undoLabel === 'A' && h.redoLabel === 'B' && h.redoLabels().join() === 'B,C', 'two undos: back at 1, the next redo is B (redoLabels: the next first)'); h.redo(); ok(st.v === 2 && h.undoLabel === 'B', 'redo goes forward one step'); h.run('D', () => { st.v = 9; }); ok(h.redoCount === 0 && !h.canRedo && h.undoLabels().join() === 'A,B,D', 'a new action clears the redo list'); const u = h.undo(); ok(u.ok && st.v === 2 && u.entry.label === 'D', 'undo of D gives back 2 (not the cleared C)'); }
  { const { st, h } = mk(); h.run('first', () => { st.v = 1; }); h.run('second', () => { st.v = 2; }); h.undo(); let inner = null; h.run('A', () => { st.v = 5; inner = [h.undo(), h.redo(), h.busy, h.canUndo, h.canRedo]; }); ok(!inner[0].ok && inner[0].reason === 'busy' && !inner[1].ok && inner[1].reason === 'busy' && inner[2] === true, 'undo / redo inside a run are refused (busy)'); ok(inner[3] === false && inner[4] === false, 'canUndo and canRedo are false while an action is open, even with steps on the lists', inner); ok(!h.busy && h.canUndo && !h.canRedo, 'and afterwards the history is idle again (the new action cleared the redo list)'); }
  { const { st, h } = mk(3); for (let k = 1; k <= 5; k++) h.run(`op${k}`, () => { st.v = k; }); ok(h.undoCount === 3 && h.dropped === 2 && h.limit === 3 && h.undoLabels().join() === 'op3,op4,op5', 'a limit of 3: five actions leave the newest three and count the two that fell off'); let n = 0; while (h.undo().ok) n++; ok(n === 3 && st.v === 2 && h.undo().reason === 'empty', 'undoing all three stops at the boundary: the state after the 2nd action, not the original'); for (let k = 0; k < 3; k++) h.redo(); ok(st.v === 5, 'redo all three: back at the end'); }
  { const { st, h } = mk(2); h.run('a', () => { st.v = 1; }); h.run('b', () => { st.v = 2; }); h.undo(); h.run('c', () => { st.v = 3; }); h.run('d', () => { st.v = 4; }); ok(h.undoLabels().join() === 'c,d' && h.dropped === 1 && h.redoCount === 0, 'the limit counts entries on the undo list; an undone entry is not "dropped" while it waits for a redo'); }
  { const m = mk(); ok(m.h.limit === 100, 'default limit 100'); for (let k = 1; k <= 105; k++) m.h.run('x', () => { m.st.v = k; }); ok(m.h.undoCount === 100 && m.h.dropped === 5, '105 actions with the default limit: 100 kept, 5 dropped'); }
  // coalescing
  { const { st, h, tick } = mk(); const M = { selBefore: { id: 'a' }, selAfter: { id: 'a' } };
    for (let k = 1; k <= 5; k++) { tick(100); h.run('Change fill colour', () => { st.v = k; }, { coalesce: 'fill:a', meta: { ...M, selAfter: { id: `s${k}` } } }); }
    ok(h.undoCount === 1 && st.v === 5, 'five runs with the same key, 100 ms apart, are ONE entry'); h.undo(); ok(st.v === 0, 'one undo goes back to before the first of them'); h.redo(); ok(st.v === 5, 'one redo goes to after the last'); ok(h.undo().entry.meta.selAfter.id === 's5', 'the merged entry carries the newest selAfter'); }
  { const { st, h, tick } = mk(); h.run('c', () => { st.v = 1; }, { coalesce: 'k' }); tick(1000); h.run('c', () => { st.v = 2; }, { coalesce: 'k' }); ok(h.undoCount === 1, 'exactly at the window (1000 ms) still merges'); tick(1001); h.run('c', () => { st.v = 3; }, { coalesce: 'k' }); ok(h.undoCount === 2, 'after a pause longer than the window a new entry starts'); }
  { const { st, h, tick } = mk(); h.run('c', () => { st.v = 1; }, { coalesce: 'k1' }); tick(10); h.run('c', () => { st.v = 2; }, { coalesce: 'k2' }); ok(h.undoCount === 2, 'another key does not merge'); tick(10); h.run('x', () => { st.v = 3; }); tick(10); h.run('c', () => { st.v = 4; }, { coalesce: 'k2' }); ok(h.undoCount === 4, 'an action without a key in between ends the merge (the same key afterwards starts a new entry)', h.undoCount); }
  { const { st, h, tick } = mk(); h.run('c', () => { st.v = 1; }, { coalesce: 'k' }); tick(10); h.undo(); h.redo(); tick(10); h.run('c', () => { st.v = 2; }, { coalesce: 'k' }); ok(h.undoCount === 2, 'nothing merges across an undo / redo'); }
  { const { st, h, tick } = mk(); h.run('c', () => { st.v = 1; }, { coalesce: 'k' }); tick(10); h.breakCoalesce(); h.run('c', () => { st.v = 2; }, { coalesce: 'k' }); ok(h.undoCount === 2, 'breakCoalesce() ends the merge (a selection changed)'); }
  { const { st, h, tick } = mk(); h.run('c', () => { st.v = 1; }, { coalesce: 'k' }); tick(10); h.run('c', () => { st.v = 0; }, { coalesce: 'k' }); ok(h.undoCount === 0 && st.v === 0 && !h.canUndo, 'a merged step that ends where it began is not a step: the entry goes'); }
  { const { st, h, tick } = mk(); h.run('c', () => { st.v = 1; }, { coalesce: 'k' }); tick(10); st.v = 9; h.run('c', () => { st.v = 10; }, { coalesce: 'k' }); ok(h.undoCount === 2, 'a change made outside the history in between (content differs from where the entry ended) does not merge'); }
  { const { st, h } = mk(); h.run('c', () => { st.v = 1; }, { coalesce: 5 }); h.run('c', () => { st.v = 2; }, { coalesce: 5 }); ok(h.undoCount === 2, 'a key that is not a string is ignored'); }
  // annulment
  { const { st, h } = mk(); h.run('Add text box', () => { st.v = 1; }); h.run('Remove empty text box', () => { st.v = 0; }, { annul: true }); ok(h.undoCount === 0 && h.redoCount === 0 && st.v === 0, 'annul: the add and its clean-up cancel (no entry, nothing to redo)'); }
  { const { st, h } = mk(); h.run('Add', () => { st.v = 1; }); h.run('Type', () => { st.v = 2; }); h.undo(); h.run('Remove empty', () => { st.v = 0; }, { annul: true }); ok(h.undoCount === 0 && h.redoCount === 0, 'annul after an undo: the add is removed and the redo list (which referred to it) goes'); }
  { const { st, h } = mk(); h.run('Add', () => { st.v = 1; }); h.run('Other', () => { st.v = 2; }); h.run('Remove', () => { st.v = 0; }, { annul: true }); ok(h.undoCount === 3, 'annul does nothing unless the result is exactly what the top entry began with: otherwise it is an ordinary entry'); }
  // listeners, clear
  { const { st, h } = mk(); let n = 0; const off = h.subscribe(() => { n++; }); h.subscribe(() => { throw new Error('bad listener'); });
    h.run('a', () => { st.v = 1; }); h.undo(); h.redo(); h.run('noop', () => { /* nothing */ }); ok(n === 3, 'a listener hears every recorded change, undo and redo (not a no-op), and a throwing listener breaks nothing', n); off(); h.run('b', () => { st.v = 2; }); ok(n === 3, 'unsubscribe stops it'); h.clear(); ok(n === 3 && !h.canUndo && !h.canRedo && h.dropped === 0, 'clear() empties both lists and resets the count'); }
  { const { st, h } = mk(); h.run('a', () => { st.v = 1; }); let n = 0; h.subscribe(() => n++); h.clear(); ok(n === 1, 'clear() of a history that had steps notifies'); h.clear(); ok(n === 1, '... clear() of an empty one does not'); }
  { const { st, h } = mk(); const meta = { slide: 2, selBefore: { id: 'x' }, selAfter: null }; h.run('a', () => { st.v = 1; }, { meta }); meta.selAfter = { id: 'y' }; const u = h.undo(); u.entry.meta.slide = 99; const r = h.redo(); ok(u.entry.meta.selBefore.id === 'x' && r.entry.meta.selAfter.id === 'y' && r.entry.meta.slide === 2, 'meta is kept by reference (the caller may complete it) and the entries handed out are copies'); }
}

// ======================================================================================================
section('(2) static guards');
{
  const hs = strip(read('js/model/history.js')); const es = strip(read('js/model/edit-state.js')); const rd = strip(read('js/ui/rendered.js')); const sl = strip(read('js/render/selection.js')); const sb = strip(read('js/ui/style-bar.js'));
  guard(!/^\s*import\b/m.test(hs) && !/\b(document|window|localStorage|sessionStorage|indexedDB|fetch|XMLHttpRequest|navigator)\b/.test(hs), 'history.js is pure: no imports, no DOM, no storage, no network');
  guard([...es.matchAll(/^import .* from '(.*)';$/gm)].map((m) => m[1]).join() === './scene.js,./resize-limits.js,./textbox.js,./icons.js,./native-delete.js,./native-layers.js,./native-duplicate.js,./identity.js,./history.js,./transform.js', 'edit-state imports exactly three modules beyond N4: identity.js (E1, the id ledger), history.js (N5) and transform.js (N6-A, pure rotation maths)'); // E2: E1 added identity.js to this list and the test was not updated (the E1 sandbox could not run the browser suites)
  guard(!/\.(world|xfrm|el)\s*[-+*/]?=[^=]|\bdoc\b|\.ownerDocument|byId\.(set|delete|clear)/.test(es), 'edit-state still writes nothing of the scene or the XML (restore only fills its own maps)');
  guard(/Native N5/.test(read('js/model/edit-state.js')) && /UNDO \/ REDO/.test(read('js/model/edit-state.js')) && /Native N5/.test(read('js/model/history.js')), 'edit-state and history.js document Native N5');
  guard(!/\br\.paras\s*=[^=]/.test(es) && /added\.set\(id, \{ \.\.\.r, paras \}\)/.test(es), 'setAddedText replaces the record of a text box and never changes it (a snapshot may hold the old one)');
  guard(/Object\.freeze\(o\)/.test(es) && /const restore = \(snap\) =>/.test(es) && /version\+\+; \};/.test(es.slice(es.indexOf('const restore = (snap) =>'), es.indexOf('const restore = (snap) =>') + 300)), 'records are frozen when a snapshot holds them and restore moves the version forward');
  const tracked = es.slice(es.indexOf('const TRACKED = {'), es.indexOf('for (const [name, label] of Object.entries(TRACKED))'));
  const names = [...tracked.matchAll(/\b(commit|commitResize|commitText|commitStyle|discardText|discardStyle|discardResize|discard|addElement|addTextBox|addIcon|duplicateAdded|duplicateElement|duplicateNative|reorderAdded|reorderElement|placeElement|setAddedText|removeAdded|deleteNative):/g)].map((m) => m[1]);
  guard(names.length === 20 && new Set(names).size === 20, 'the tracked list names all 20 methods that change the content, once each', names);
  guard(/document\.addEventListener\('keydown', onHistoryKey, true\)/.test(rd) && /document\.removeEventListener\('keydown', onHistoryKey, true\)/.test(rd) && /unsubHistory\(\)/.test(rd), 'the page listens for the history keys in the capture phase and stops listening on dispose');
  guard(!/localStorage|sessionStorage|indexedDB|fetch\(|XMLHttpRequest/.test(rd + sl + sb + hs), 'no storage and no network in the N5 code');
  guard((sl.match(/\bhist\(/g) || []).length >= 8 && /hist\('Resize'/.test(sl) && /hist\('Move'/.test(sl) && /hist\('Edit text'/.test(sl) && /hist\(ALIGN_LABEL\[mode\]/.test(sl) && /Distribute horizontally/.test(sl) && /hist\('Reset slide edits'/.test(sl), 'the controller runs every gesture through hist(): move, resize, text, style, align, distribute, reset');
  guard(/'data-dirty'/.test(sb) && /coalesce: true/.test(sb), 'the style bar marks uncommitted typing (data-dirty) and merges colour input events (coalesce)');
  guard(/Ctrl\+Y/.test(rd) && /e\.ctrlKey === e\.metaKey/.test(rd) && /Cmd\+Y is the browser's History/.test(read('js/ui/rendered.js')), 'the key rules are in the code: Ctrl/Cmd+Z, Ctrl/Cmd+Shift+Z, Ctrl+Y only (not Cmd+Y)');
  const html = read('index.html'); guard(!/onclick=|<script>[^<]/.test(html), 'index.html still has no inline handlers or scripts (CSP)');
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

section('(3) the real modules in the page: every operation round-trips exactly (native and added), sequences, groups, copies, deletions, boundaries; the file is never touched');
if (process.env.SF_ONLYUI !== '1') { // (SF_ONLYUI=1: the mutation runner, for a change that only the real UI can see)

  const res = await page.evaluate(async ({ n4 }) => {
    const R = []; const ck = (c, m, x) => R.push([!!c, m, x === undefined ? undefined : JSON.stringify(x).slice(0, 700)]);
    const parser = await import('/js/pptx/parser.js'); const sceneM = await import('/js/model/scene.js'); const { resolveScene } = await import('/js/model/resolve.js');
    const { createEditState } = await import('/js/model/edit-state.js'); const { ICONS } = await import('/js/data/icon-library.js');
    const load = async (b) => parser.parsePptx(Uint8Array.from(atob(b), (c) => c.charCodeAt(0)));
    const sha = async (u8) => [...new Uint8Array(await crypto.subtle.digest('SHA-256', u8))].map((b) => b.toString(16).padStart(2, '0')).join('');
    const zipKey = async (zip) => { const out = []; for (const n of Object.keys(zip.files).sort()) { const f = zip.files[n]; out.push(`${n}:${f.dir ? 'dir' : await sha(await f.async('uint8array'))}`); } return out.join('|'); };
    const ser = (d) => (d ? new XMLSerializer().serializeToString(d) : '');
    const E = 12700;
    const blk = async (name, fn) => { try { await fn(); } catch (err) { ck(false, `${name}: threw ${err && err.message}`, String(err && err.stack).slice(0, 300)); } };
    const build = async (N, i, es) => { const part = N.slides[i].part; const sc = await sceneM.buildScene(N, i, { added: es.addedFor(part), deleted: es.deletedFor(part) }); await resolveScene(sc); return sc; };
    const byName = (sc, name) => sc.all.find((e) => e.origin === 'slide' && e.name === name);
    const world = (es) => JSON.stringify([es.list(), es.listResizes(), es.listTexts(), es.listStyles(), es.listAdded(), es.listDeleted(), es.listStacks()]);
    const describe = (sc) => JSON.stringify(sc.all.map((e) => [e.id, e.kind, e.name, e.hidden, e.deleted, e.world && e.world.corners, e.xfrm && [e.xfrm.x, e.xfrm.y, e.xfrm.w, e.xfrm.h, e.xfrm.rot], e.text && e.text.paras.map((p) => p.runs.map((r) => r.text).join('|')), e.style && e.style.fill && e.style.fill.hex]));
    const icon = ICONS.find((i) => i.id === 'house'); const ICON = { id: icon.id, label: icon.label, vb: icon.vb, d: icon.d };

    const N = await load(n4); const key0 = await zipKey(N.zip); const PART = N.slides.map((s) => s.part); const K = (i, n) => `${PART[i]}#${n}`;
    const scenes0 = []; for (let i = 0; i < N.slides.length; i++) scenes0.push(await build(N, i, createEditState())); const docs0 = scenes0.map((s) => ser(s.doc)).join('\n--\n'); const desc0 = scenes0.map(describe).join('\n--\n');

    // ---- one operation, round-tripped: ONE step, undo restores the content exactly, redo restores it exactly, twice over
    const es = createEditState(); const log = [];
    const trip = async (name, i, op, want = 1) => {
      const sc = await build(N, i, es); const w0 = world(es); const n0 = es.history.undoCount; const lbl0 = es.history.undoLabels().length;
      const r = await op(sc); const w1 = world(es); const n1 = es.history.undoCount; const v1 = es.version;
      ck(w1 !== w0, `${name}: the operation changed the content`, r && r.reason);
      ck(n1 === n0 + want, `${name}: ${want} history step${want > 1 ? 's' : ''}`, [n0, n1, es.history.undoLabels().slice(-3)]);
      let allOk = true; for (let k = 0; k < want; k++) allOk = es.history.undo().ok && allOk;
      const w2 = world(es); const v2 = es.version;
      ck(allOk && w2 === w0, `${name}: undo restores the content EXACTLY (every record, every order)`);
      ck(v2 > v1, `${name}: the content version moves forward on undo`, [v1, v2]);
      for (let k = 0; k < want; k++) es.history.redo();
      ck(world(es) === w1 && es.version > v2, `${name}: redo restores the content exactly`);
      for (let k = 0; k < want; k++) es.history.undo(); for (let k = 0; k < want; k++) es.history.redo();
      ck(world(es) === w1, `${name}: a second undo / redo round trip is identical`);
      log.push(name); return r;
    };
    const mv = (name, dx, dy) => (sc) => es.commit(sc, byName(sc, name).id, dx, dy);
    const rz = (name, dw, dh, tx, ty) => (sc) => { const e = byName(sc, name); return es.commitResize(sc, e.id, { w: e.world.w / E + dw, h: e.world.h / E + dh, tx, ty }); };
    const tx = (name, suffix) => (sc) => { const e = byName(sc, name); let p = -1; let r = -1; e.text.paras.forEach((pp, pi) => pp.runs.forEach((rr, ri) => { if (p < 0 && !rr.br && rr.text) { p = pi; r = ri; } })); return es.commitText(sc, e.id, { paras: [{ p, runs: [{ r, text: e.text.paras[p].runs[r].text + suffix }] }] }); };
    const st = (name, patch) => (sc) => es.commitStyle(sc, byName(sc, name).id, patch);
    const del = (name) => (sc) => es.deleteNative(sc, byName(sc, name).id);
    const dup = (name) => (sc) => es.duplicateElement(sc, byName(sc, name).id);
    const ro = (name, to) => (sc) => es.reorderElement(sc, byName(sc, name).id, to);

    // ======== operations on the ORIGINAL elements (slide 1: flat; slide 2: groups)
    await blk('native move', async () => { await trip('native move of a rotated, flipped shape', 0, mv('s-rect', 30, 20)); await trip('native move of a picture', 0, mv('pic-a', -15, 9)); await trip('native move of a text box', 0, mv('t-text', 12, 40)); });
    await blk('native move in group', async () => { await trip('native move of a child of a scaled, rotated group', 1, mv('g-text', 25, -10)); await trip('native move of a connector inside a group', 1, mv('g-cxn', 5, 5)); });
    await blk('native resize', async () => { await trip('native resize of a flipped ellipse', 0, rz('s-ell', 40, 10, 6, 3)); await trip('native resize of a rotated picture', 0, rz('pic-a', 20, 20, -2, 4)); await trip('native resize of a child of a group', 1, rz('g-rect', 30, 5, 3, 3)); });
    await blk('native text', async () => { await trip('native text edit of a text box', 0, tx('t-text', ' EDITED')); await trip('native text edit of a text in a group', 1, tx('g-text', '!')); });
    await blk('native style', async () => { await trip('native fill colour', 0, st('s-rect', { fill: { hex: 'FF0000' } })); await trip('native text size + bold', 0, st('t-text', { text: { size: 33, b: true } })); await trip('native text colour', 0, st('t-text', { text: { color: '112233' } })); await trip('native style of a child of a group', 1, st('g-rect', { fill: { hex: '00FF00' } })); });
    await blk('native duplicate', async () => {
      await trip('native duplicate of a rotated flipped shape', 0, dup('s-rect')); await trip('native duplicate of a text box with a hyperlink', 0, dup('t-text')); await trip('native duplicate of a cropped picture', 0, dup('pic-a')); await trip('native duplicate of a freeform with a picture fill', 0, dup('pf-free'));
      await trip('native duplicate of an attached connector', 0, dup('cx-ab')); await trip('native duplicate of a picture in a wrapper (copied with the wrapper)', 1, dup('i-sole')); await trip('native duplicate of a child inside a group (copied out to the slide)', 1, dup('g-text'));
      await trip('native duplicate of a whole group', 1, dup('G-flip'));
      await trip('native duplicate through duplicateNative directly', 0, (sc) => es.duplicateNative(sc, byName(sc, 'pic-s1').id));
    });
    await blk('native order', async () => { for (const to of ['front', 'back', 'forward', 'backward']) await trip(`native reorder '${to}'`, 0, ro('pic-s1', to)); await trip('native reorder of a child inside a group', 1, ro('gf-other', 'back')); });
    await blk('native drop', async () => {
      await trip('Layers drop of an original element above a sibling (placeElement)', 0, (sc) => es.placeElement(sc, byName(sc, 'pic-s2').id, byName(sc, 'pic-a').id, 'below'));
      await trip('Layers drop of a child of a group below its sibling', 1, (sc) => es.placeElement(sc, byName(sc, 'tw-b').id, byName(sc, 'tw-a').id, 'below'));
    });

    await blk('native delete', async () => {
      await trip('native delete of a shape', 0, del('s-ell')); await trip('native delete of a picture', 0, del('pic-a')); await trip('native delete of a connector', 0, del('cx-ab'));
      await trip('native delete of a whole group', 1, del('G-fill'));
      await trip('native delete of a child of a group', 1, del('g-pic'));
      const r = await trip('native delete of the only picture in a wrapper group (the emptied wrapper goes too)', 1, del('pf-wrapped')); ck(r.ok && r.records.some((x) => x.role === 'emptied'), 'the wrapper group was recorded as emptied', r.records && r.records.map((x) => x.role));
    });

    // ======== operations on the elements MADE IN THE PREVIEW
    const made = {};
    await blk('added', async () => {
      made.tb = (await trip('add a text box', 0, (sc) => es.addElement(sc, 'textbox'))).id; made.tb2 = (await trip('addTextBox', 0, (sc) => es.addTextBox(sc))).id;
      made.rect = (await trip('add a rectangle', 0, (sc) => es.addElement(sc, 'rect'))).id; made.ell = (await trip('add an ellipse', 0, (sc) => es.addElement(sc, 'ellipse'))).id; made.line = (await trip('add a line', 0, (sc) => es.addElement(sc, 'line'))).id;
      made.icon = (await trip('add an icon', 0, (sc) => es.addIcon(sc, ICON))).id;
      await trip('text of an added text box (setAddedText)', 0, () => es.setAddedText(made.tb, ['First line', 'Second line']));
      await trip('move of an added shape', 0, (sc) => es.commit(sc, made.rect, 22, 33)); await trip('resize of an added shape', 0, (sc) => { const e = sc.byId.get(made.rect); return es.commitResize(sc, made.rect, { w: e.world.w / E + 30, h: e.world.h / E + 12, tx: 2, ty: 1 }); });
      await trip('style of an added shape', 0, (sc) => es.commitStyle(sc, made.rect, { fill: { hex: '336699' } }));
      await trip('style of an added text box', 0, (sc) => es.commitStyle(sc, made.tb, { text: { size: 40, color: 'AA0000' } }));
      await trip('duplicate of an added text box (duplicateAdded)', 0, (sc) => es.duplicateAdded(sc, made.tb)); await trip('duplicate of an added icon (duplicateElement)', 0, (sc) => es.duplicateElement(sc, made.icon));
      for (const to of ['front', 'back', 'forward', 'backward']) await trip(`reorder of an added element '${to}' (reorderElement)`, 0, (sc) => es.reorderElement(sc, made.ell, to));
      await trip('reorderAdded by index', 0, () => es.reorderAdded(made.line, 0)); await trip('Layers drop of an added element', 0, (sc) => es.placeElement(sc, made.line, byName(sc, 's-rect').id, 'above'));
      await trip('remove of an added element (removeAdded)', 0, () => es.removeAdded(made.ell)); await trip('remove of an added text box with its text and style', 0, () => es.removeAdded(made.tb));
    });
    await blk('discard', async () => {
      const e2 = createEditState(); const sc = await build(N, 0, e2); const id = byName(sc, 't-text').id; const rid = byName(sc, 's-rect').id;
      e2.commitText(sc, id, { paras: [{ p: 0, runs: [{ r: 0, text: 'x' }] }] }); e2.commitStyle(sc, rid, { fill: { hex: 'FF0000' } }); e2.commit(sc, rid, 9, 9); e2.commitResize(sc, rid, { w: byName(sc, 's-rect').world.w / E + 20, h: byName(sc, 's-rect').world.h / E, tx: 0, ty: 0 });
      const steps = (fn) => { const n = e2.history.undoCount; const w = world(e2); fn(); const w1 = world(e2); const ok1 = e2.history.undoCount === n + 1 && w1 !== w; e2.history.undo(); const ok2 = world(e2) === w; e2.history.redo(); return ok1 && ok2 && world(e2) === w1; };
      ck(steps(() => e2.discardText(id)), 'discardText: one step, undo / redo exact'); ck(steps(() => e2.discardStyle(rid)), 'discardStyle: one step, undo / redo exact'); ck(steps(() => e2.discardResize(rid)), 'discardResize: one step, undo / redo exact'); ck(steps(() => e2.discard(rid)), 'discard: one step, undo / redo exact');
    });

    // ======== the same operation on a native and an added element behaves the same way
    await blk('consistency', async () => {
      const e3 = createEditState(); const sc = await build(N, 0, e3); const a = e3.addElement(sc, 'rect'); const sc2 = await build(N, 0, e3); const nat = byName(sc2, 's-rect').id; const add = a.id;
      const out = {};
      for (const [k, id] of [['native', nat], ['added', add]]) {
        const labels = []; const n0 = e3.history.undoCount;
        e3.commit(sc2, id, 14, 7); labels.push(e3.history.undoLabel); e3.commitResize(sc2, id, { w: sc2.byId.get(id).world.w / E + 20, h: sc2.byId.get(id).world.h / E + 5, tx: 1, ty: 1 }); labels.push(e3.history.undoLabel); e3.commitStyle(sc2, id, { fill: { hex: '0000FF' } }); labels.push(e3.history.undoLabel);
        e3.reorderElement(sc2, id, 'back'); labels.push(e3.history.undoLabel);
        out[k] = { labels: labels.join('|'), steps: e3.history.undoCount - n0 };
      }
      ck(out.native.labels === out.added.labels && out.native.steps === 4 && out.added.steps === 4, 'move, resize, style and reorder are the same four steps with the same names for a native and an added element', out);
      for (let k = 0; k < 8; k++) e3.history.undo(); ck(e3.list().length === 0 && e3.listResizes().length === 0 && e3.listStyles().length === 0 && e3.listStacks().length === 0 && e3.listAdded().length === 1, 'undoing all eight steps (both elements) leaves only the element that was added first');
    });

    // ======== groups: a copied group comes back whole
    await blk('group copy', async () => {
      const e4 = createEditState(); let sc = await build(N, 1, e4);
      e4.commit(sc, byName(sc, 'g-text').id, 20, 10); e4.commitText(sc, byName(sc, 'g-text').id, { paras: [{ p: 0, runs: [{ r: 0, text: byName(sc, 'g-text').text.paras[0].runs[0].text + '+' }] }] }); e4.commitStyle(sc, byName(sc, 'g-rect').id, { fill: { hex: 'FFAA00' } }); e4.reorderElement(sc, byName(sc, 'g-pic').id, 'back');
      sc = await build(N, 1, e4); const base = world(e4); const nMoves = e4.list().length; const nBefore = e4.history.undoCount;
      const r = e4.duplicateElement(sc, byName(sc, 'G-outer').id); ck(r.ok && r.count > 3 && e4.history.undoCount === nBefore + 1, 'duplicating the scaled, rotated group G-outer: ok, several shapes, ONE step', [r.ok, r.count, r.reason]);
      const after = world(e4); const copy = e4.getAdded(r.id); const ids = copy.ids.slice(); const rels = JSON.stringify(copy.rels); const xml = copy.xml;
      ck(e4.list().length > nMoves && e4.listStyles().length >= 2 && e4.listTexts().length >= 2 && e4.listStacks().length >= 1, 'the edits of the children travelled to the copy (moves, text, style, order are records of the new ids)');
      const sc1 = await build(N, 1, e4); const mapped = Object.values(r.map); ck(mapped.length === ids.length && mapped.every((k) => sc1.byId.has(k)), 'the rebuilt scene has every copied shape under its new id', mapped.length);
      const cx = /<p:cxnSp[\s\S]*?<\/p:cxnSp>/.exec(xml); const gRectCopy = r.map[byName(sc, 'g-rect').id]; const st = cx && /<a:stCxn[^>]*\sid="(\d+)"/.exec(cx[0]);
      ck(cx && st && String(st[1]) === String(gRectCopy.split('#').pop()) && !/<a:endCxn/.test(cx[0]), 'the copy\'s connector is attached to the COPY of g-rect and its connection to a shape outside the copy is gone', [st && st[1], gRectCopy]);
      e4.history.undo(); ck(world(e4) === base && e4.listAdded().length === 0 && e4.list().length === nMoves, 'undo removes the copy AND everything kept for its shapes, the original group\'s edits stay');
      ck(e4.history.undoLabel !== 'Duplicate', 'the step before the copy is the next undo (the copy is gone from the undo list)', e4.history.undoLabel); e4.history.redo();
      const c2 = e4.getAdded(r.id); ck(world(e4) === after && c2 && JSON.stringify(c2.ids) === JSON.stringify(ids) && JSON.stringify(c2.rels) === rels && c2.xml === xml, 'redo restores the copy with the SAME id, the same shape ids, the same relationships and the same XML text');
      const sc2 = await build(N, 1, e4); ck(sc2.rels.size >= sc.rels.size && copy.rels.every((x) => sc2.rels.has(x.rid)), 'the copy\'s relationship ids are in the rebuilt scene again');
      // a copy of the copy, then undo / redo of both
      const sc3 = await build(N, 1, e4); const r2 = e4.duplicateElement(sc3, r.id); const w2 = world(e4); ck(r2.ok && r2.id !== r.id, 'a copy of the copy is made', r2.reason);
      e4.history.undo(); ck(e4.getAdded(r2.id) === null && e4.getAdded(r.id) !== null, 'undo removes only the copy of the copy'); e4.history.undo(); ck(world(e4) === base, 'a second undo removes the first copy: the content is the one from before both'); e4.history.redo(); e4.history.redo(); ck(world(e4) === w2, 'two redos bring both back exactly');
      // ids of the copies are unique after any undo / redo walk
      const allIds = e4.listAdded().flatMap((x) => x.ids || [x.xmlId]); ck(new Set(allIds).size === allIds.length, 'no shape id is used twice by the copies after the walk', allIds);
    });
    await blk('delete last in copy', async () => {
      const e5 = createEditState(); let sc = await build(N, 1, e5); const tw = byName(sc, 'tw-a').parentId; const r = e5.duplicateElement(sc, tw); ck(r.ok && r.count === 3, 'a plain two-child group is copied (group + two shapes)', [r.ok, r.count]);
      const copyIds = Object.values(r.map).filter((k) => k !== r.id); sc = await build(N, 1, e5); const base = world(e5);
      const d1 = e5.deleteNative(sc, copyIds[0]); sc = await build(N, 1, e5); const w1 = world(e5); const d2 = e5.deleteNative(sc, copyIds[1]);
      ck(d1.ok && d2.ok && d2.removedCopy === true && e5.getAdded(r.id) === null, 'deleting the last shape inside the copy removes the copy', [d1.ok, d2.ok, d2.removedCopy]);
      e5.history.undo(); ck(world(e5) === w1 && e5.getAdded(r.id) !== null, 'undo brings the copy back with one child still deleted'); e5.history.undo(); ck(world(e5) === base && e5.listDeleted().length === 0, 'undo again: both children are back');
      e5.history.redo(); e5.history.redo(); ck(e5.getAdded(r.id) === null, 'redo twice removes the copy again');
    });
    await blk('delete rel', async () => {
      const e6 = createEditState(); let sc = await build(N, 0, e6); const rep0 = JSON.stringify(e6.deletionReport(sc)); e6.deleteNative(sc, byName(sc, 's-rect').id); sc = await build(N, 0, e6); const rep1 = JSON.stringify(e6.deletionReport(sc)); const dl = JSON.stringify(e6.listDeleted());
      ck(rep1 !== rep0, 'deleting the shape that the connector is attached to shows up in the deletion report');
      e6.history.undo(); sc = await build(N, 0, e6); ck(JSON.stringify(e6.deletionReport(sc)) === rep0 && e6.listDeleted().length === 0 && !byName(sc, 's-rect').deleted, 'undo: the report is what it was, the shape is drawn again, the connector\'s attachment is intact');
      e6.history.redo(); sc = await build(N, 0, e6); ck(JSON.stringify(e6.deletionReport(sc)) === rep1 && JSON.stringify(e6.listDeleted()) === dl && byName(sc, 's-rect').deleted, 'redo: the same deletion records and the same report');
    });

    // ======== a sequence of 60 mixed operations on both slides: every intermediate content is reproduced on the way down and on the way up
    await blk('sequence', async () => {
      const e7 = createEditState(); let seed = 20261208; const rnd = () => { seed = (seed * 1103515245 + 12345) & 0x7fffffff; return seed / 0x7fffffff; }; const pick = (a) => a[Math.floor(rnd() * a.length)];
      const W = [world(e7)]; const L = []; let tries = 0; let deletes = 0;
      while (W.length < 61 && tries++ < 400) {
        const i = rnd() < 0.55 ? 0 : 1; const sc = await build(N, i, e7); const live = sc.all.filter((e) => e.origin === 'slide' && !e.deleted && !e.hidden && e.world && e.kind !== 'alt' && !String(e.id).includes('~'));
        const leaf = live.filter((e) => e.kind !== 'group'); const added = live.filter((e) => e.added); const n0 = e7.history.undoCount;
        const kind = pick(['move', 'move', 'resize', 'style', 'text', 'delete', 'dup', 'dup', 'add', 'add', 'addtext', 'reorder', 'reorder', 'remove', 'place']);
        if (kind === 'move' && leaf.length) e7.commit(sc, pick(leaf).id, Math.round(rnd() * 80 - 40), Math.round(rnd() * 80 - 40));
        else if (kind === 'resize') { const e = pick(leaf.filter((x) => x.world.w / E > 25 && x.world.h / E > 25 && x.kind !== 'line')); if (e) e7.commitResize(sc, e.id, { w: e.world.w / E + Math.round(rnd() * 40), h: e.world.h / E + Math.round(rnd() * 40), tx: Math.round(rnd() * 6), ty: Math.round(rnd() * 6) }); }
        else if (kind === 'style') { const e = pick(leaf.filter((x) => x.tag === 'sp' && x.kind === 'shape' && x.style && x.style.fill && x.style.fill.type !== 'image')); if (e) e7.commitStyle(sc, e.id, { fill: { hex: pick(['FF0000', '00FF00', '0000FF', '123456', 'ABCDEF']) } }); }
        else if (kind === 'text') { const e = pick(leaf.filter((x) => x.tag === 'sp' && x.kind === 'shape' && x.text && x.text.paras.some((p) => p.runs.some((r) => !r.br && r.text)) && !x.added)); if (e) { let p = -1; let r = -1; e.text.paras.forEach((pp, pi) => pp.runs.forEach((rr, ri) => { if (p < 0 && !rr.br && rr.text) { p = pi; r = ri; } })); e7.commitText(sc, e.id, { paras: [{ p, runs: [{ r, text: e.text.paras[p].runs[r].text + String.fromCharCode(97 + Math.floor(rnd() * 26)) }] }] }); } }
        else if (kind === 'delete' && deletes < 5) { const e = pick(live.filter((x) => !x.added)); if (e && e7.deleteNative(sc, e.id).ok) deletes++; }
        else if (kind === 'dup' && live.length) { const e = pick(live); e7.duplicateElement(sc, e.id); }
        else if (kind === 'add') e7.addElement(sc, pick(['rect', 'ellipse', 'line', 'arrow', 'roundRect']));
        else if (kind === 'addtext') e7.history.run('Add text box with text', () => { const a = e7.addElement(sc, 'textbox'); if (a.ok) e7.setAddedText(a.id, [`Box ${W.length}`]); });
        else if (kind === 'reorder' && live.length) e7.reorderElement(sc, pick(live).id, pick(['front', 'back', 'forward', 'backward']));
        else if (kind === 'remove' && added.length) e7.removeAdded(pick(added).id);
        else if (kind === 'place' && live.length > 1) { const a = pick(live); const b = pick(live.filter((x) => x.id !== a.id && x.parentId === a.parentId)); if (b) e7.placeElement(sc, a.id, b.id, pick(['above', 'below'])); }
        if (e7.history.undoCount > n0) { W.push(world(e7)); L.push(e7.history.undoLabel); }
      }
      ck(W.length >= 40, `a sequence of ${W.length - 1} recorded operations was made`, W.length); ck(new Set(L).size >= 6, `... of ${new Set(L).size} different kinds`, [...new Set(L)]);
      const vs = [e7.version]; let bad = 0; let k = W.length - 1;
      while (e7.history.canUndo) { e7.history.undo(); k--; vs.push(e7.version); if (world(e7) !== W[k]) bad++; }
      ck(k === 0 && bad === 0, 'undoing the whole sequence step by step reproduces every intermediate content', [k, bad]);
      ck(vs.every((v, n) => n === 0 || v > vs[n - 1]), 'the content version only ever moves forward through the undo walk');
      let bad2 = 0; while (e7.history.canRedo) { e7.history.redo(); k++; if (world(e7) !== W[k]) bad2++; }
      ck(k === W.length - 1 && bad2 === 0, 'redoing the whole sequence reproduces every intermediate content again', [k, bad2]);
      // undo half, then a new action: the rest of the redo list is gone and the new action is undoable
      for (let n = 0; n < 10; n++) e7.history.undo(); const sc = await build(N, 0, e7); const wHalf = world(e7); const r = e7.addElement(sc, 'rect'); ck(r.ok && e7.history.redoCount === 0 && !e7.history.canRedo, 'a new operation after ten undos discards the redo list'); e7.history.undo(); ck(world(e7) === wHalf, '... and undoing it returns to the content from before it');
      const sc9 = await build(N, 0, e7); const sc9b = await build(N, 1, e7); ck(!!sc9 && !!sc9b, 'scenes can still be built from the content after the whole walk');
    });

    // ======== refusals and no-ops leave no step; the boundaries of the history
    await blk('boundaries', async () => {
      const e8 = createEditState(); const sc = await build(N, 0, e8); const id = byName(sc, 's-rect').id;
      e8.commit(sc, id, 0, 0); e8.commit(sc, 'no#such', 5, 5); e8.commitResize(sc, 'no#such', { w: 10, h: 10, tx: 0, ty: 0 }); e8.commitStyle(sc, 'no#such', { fill: { hex: 'FF0000' } }); e8.commitText(sc, id, { paras: [] }); e8.deleteNative(sc, 'no#such'); e8.duplicateElement(sc, 'no#such'); e8.reorderElement(sc, 'no#such', 'front'); e8.removeAdded('no#such'); e8.addElement(sc, 'bogus-kind'); e8.setAddedText('no#such', ['x']); e8.placeElement(sc, id, id, 'above');
      ck(e8.history.undoCount === 0 && !e8.history.canUndo && e8.version === 0, 'refused calls and no-ops (zero move, unknown element, wrong kind, a drop on itself, an empty text draft) leave no step and do not touch the version', [e8.history.undoCount, e8.version]);
      e8.deleteNative(sc, id); const n = e8.history.undoCount; e8.deleteNative(sc, id); ck(e8.history.undoCount === n && n === 1, 'deleting an element that is already deleted is refused: no second step');
      e8.history.undo(); ck(!e8.history.canUndo && e8.history.undo().reason === 'empty', 'undo at the start of the history is refused; nothing changes'); e8.history.redo(); ck(!e8.history.canRedo && e8.history.redo().reason === 'empty' && e8.isDeleted(id), 'redo at the end is refused; the deletion stays');
      e8.history.undo(); const sc2 = await build(N, 0, e8); e8.commit(sc2, id, 5, 5); ck(!e8.history.canRedo && e8.history.redoCount === 0, 'a new operation after an undo discards the redo list');
      // the limit
      const e9 = createEditState({ historyLimit: 6 }); const s9 = await build(N, 0, e9); const rid = byName(s9, 's-rect').id; const snaps = [world(e9)];
      for (let k = 1; k <= 10; k++) { e9.commit(s9, rid, k * 3, k * 2); snaps.push(world(e9)); }
      ck(e9.history.undoCount === 6 && e9.history.dropped === 4 && e9.history.limit === 6, 'a limit of 6: ten moves leave six steps and count four dropped', [e9.history.undoCount, e9.history.dropped]);
      let n9 = 0; while (e9.history.undo().ok) n9++; ck(n9 === 6 && world(e9) === snaps[4] && e9.history.undo().reason === 'empty', 'undoing to the boundary stops at the content after the fourth move (the oldest steps are not recoverable), never an inconsistent one');
      for (let k = 0; k < 6; k++) e9.history.redo(); ck(world(e9) === snaps[10], 'redo goes all the way back to the last content');
      // clear: the deck is closing
      const v = e9.version; e9.clear(); ck(!e9.history.canUndo && !e9.history.canRedo && e9.history.dropped === 0 && e9.list().length === 0 && e9.version > v, 'clear() (the deck closing) empties the content and the history');
      const e10 = createEditState(); const s10 = await build(N, 0, e10); e10.commit(s10, byName(s10, 's-ell').id, 3, 3); e10.history.undo(); e10.clear(); ck(!e10.history.canRedo, 'clear() also drops the redo list');
    });
    await blk('coalesce through the edit-state', async () => {
      let T = 0; const e = createEditState({ now: () => T, coalesceMs: 1000 }); const sc = await build(N, 0, e); const id = byName(sc, 's-rect').id; const w0 = world(e); const meta = { slide: 0, selBefore: { id }, selAfter: { id } };
      for (let k = 0; k < 20; k++) { T += 40; e.history.run('Change fill colour', () => e.commitStyle(sc, id, { fill: { hex: (0x100000 + k * 4099).toString(16).toUpperCase().padStart(6, '0') } }), { coalesce: `style:${id}:fill`, meta }); }
      ck(e.history.undoCount === 1 && e.listStyles().length === 1, 'twenty colour changes dragged in a picker are ONE step and one record'); e.history.undo(); ck(world(e) === w0, 'one undo puts the original fill back'); e.history.redo(); ck(e.getStyle(id).fill.hex === (0x100000 + 19 * 4099).toString(16).toUpperCase().padStart(6, '0'), 'one redo restores the LAST colour');
    });

    // ======== snapshots are compared by CONTENT; records are immutable; every tracked method names its step
    await blk('rollback', async () => {
      const e = createEditState(); const sc = await build(N, 0, e); const id = byName(sc, 's-rect').id; e.commit(sc, id, 5, 5); const n = e.history.undoCount; const w = world(e);
      e.history.run('All or nothing', () => { e.commit(sc, id, 40, 40); e.commit(sc, id, 5, 5); });
      ck(e.history.undoCount === n && world(e) === w, 'a batch that ends on an EQUAL record (a new object with the same content) leaves no step: snapshots are compared by content', [n, e.history.undoCount]);
      e.history.run('Wipe and make again', () => { e.commit(sc, id, 0, 0); e.commit(sc, id, 5, 5); }); ck(e.history.undoCount === n && world(e) === w, 'a record removed and made again with the same content is not a change');
    });
    await blk('immutable', async () => {
      const e = createEditState(); const sc = await build(N, 0, e); const seen = []; const set0 = Map.prototype.set;
      Map.prototype.set = function (k, v) { if (v && typeof v === 'object' && Object.getPrototypeOf(v) === Object.prototype) seen.push(v); return set0.call(this, k, v); };
      try { const a = e.addElement(sc, 'textbox'); e.setAddedText(a.id, ['one', 'two']); e.commit(sc, byName(sc, 's-rect').id, 3, 4); e.commitStyle(sc, byName(sc, 's-rect').id, { fill: { hex: 'FF0000' } }); e.reorderElement(sc, byName(sc, 'pic-s1').id, 'front'); e.deleteNative(sc, byName(sc, 's-ell').id); } finally { Map.prototype.set = set0; }
      ck(seen.length >= 6 && seen.every((v) => Object.isFrozen(v)), 'every record the edit-state keeps (move, style, added, stack, deletion) is frozen once the step is recorded', seen.filter((v) => !Object.isFrozen(v)).length);
      const ad = seen.find((v) => v.kind === 'textbox' && v.paras); ck(ad && Object.isFrozen(ad.paras) && ad.paras.every((p) => Object.isFrozen(p)), 'and frozen all the way down (the paragraphs of a text box)');
      const throws = (() => { 'use strict'; try { ad.paras[0].text = 'changed'; return false; } catch { return true; } })(); ck(throws, 'a write into a kept record throws instead of silently changing an old step');
      e.history.undo(); e.history.undo(); e.history.undo(); e.history.undo(); e.history.undo(); e.history.undo(); ck(e.listAdded().length === 0 && e.list().length === 0 && e.listStyles().length === 0 && e.listStacks().length === 0 && e.listDeleted().length === 0, 'six undos empty every list (nothing was left behind by an in-place change)');
    });
    await blk('labels', async () => {
      const e = createEditState(); const sc = await build(N, 0, e); const rs = byName(sc, 's-rect').id; const tt = byName(sc, 't-text'); const L = []; const rec = () => L.push(e.history.undoLabel);
      e.commit(sc, rs, 5, 5); rec(); e.commitResize(sc, rs, { w: byName(sc, 's-rect').world.w / E + 20, h: byName(sc, 's-rect').world.h / E, tx: 0, ty: 0 }); rec(); e.commitText(sc, tt.id, { paras: [{ p: 0, runs: [{ r: 0, text: 'T' }] }] }); rec();
      e.commitStyle(sc, rs, { fill: { hex: 'FF0000' } }); rec(); e.commitStyle(sc, tt.id, { text: { size: 30, b: true } }); rec();
      e.discardText(tt.id); rec(); e.discardStyle(rs); rec(); e.discardResize(rs); rec(); e.discard(rs); rec();
      const a = e.addElement(sc, 'textbox'); rec(); e.addElement(sc, 'rect'); rec(); e.addTextBox(sc); rec(); e.addIcon(sc, ICON); rec(); e.setAddedText(a.id, ['x']); rec();
      const sc2 = await build(N, 0, e); const pid = byName(sc2, 'pic-s1').id; e.reorderElement(sc2, pid, 'back'); rec(); e.reorderElement(sc2, pid, 'forward'); rec(); e.reorderElement(sc2, pid, 'front'); rec(); e.reorderElement(sc2, pid, 'backward'); rec();
      e.placeElement(sc2, byName(sc2, 'pic-s2').id, byName(sc2, 'pic-a').id, 'below'); rec(); e.reorderAdded(a.id, 2); rec();
      e.duplicateElement(sc2, rs); rec(); e.duplicateNative(sc2, pid); rec(); e.duplicateAdded(sc2, a.id); rec(); e.removeAdded(a.id); rec(); e.deleteNative(sc2, byName(sc2, 's-ell').id); rec();
      ck(L.join('|') === 'Move|Resize|Edit text|Change fill colour|Change style|Reset text|Reset style|Reset size|Reset element|Add text box|Add shape|Add text box|Add icon|Edit text|Send to back|Bring forward|Bring to front|Send backward|Move layer|Change layer order|Duplicate|Duplicate|Duplicate|Delete|Delete', 'every tracked method names its step (Move, Resize, Edit text, the style names, Reset ..., Add ..., the four arrange words, Move layer, Duplicate, Delete)', L.join('|'));
    });

    // ======== the real controller (js/render/selection.js) on a drawn slide: its runs, its merge, its reset()
    await blk('controller', async () => {
      const rn = await import('/js/render/render.js'); const sl = await import('/js/render/selection.js');
      const host = document.createElement('div'); host.style.cssText = 'position:fixed;left:0;top:0;width:960px;z-index:99999;background:#888'; document.body.append(host);
      const e = createEditState(); const sc = await build(N, 0, e); const hnd = await rn.renderSlide(sc, host, { width: 960 }); const sel = sl.attachSelection(hnd, sc, { snap: false, edits: e });
      try {
        const id = byName(sc, 's-rect').id; ck(sel.select(id), 'the controller selects the rectangle of the file');
        const ra = sel.align('left'); ck(ra && ra.ok && e.history.undoLabel === 'Align left' && e.history.undoCount === 1, 'sel.align is ONE step named "Align left"', [ra && ra.ok, e.history.undoLabel]);
        await sel.style(id, { fill: { hex: 'FF0000' } }); ck(e.history.undoLabel === 'Change fill colour' && e.history.undoCount === 2, 'sel.style is one step named after the property');
        const t0 = e.history.undoCount; for (const c of ['112233', '223344', '334455']) await sel.style(id, { fill: { hex: c } }, { coalesce: true }); ck(e.history.undoCount === t0 + 1, 'three sel.style calls with { coalesce: true } are ONE step (the colour box of the style bar)', [t0, e.history.undoCount]);
        const t1 = e.history.undoCount; for (const c of ['445566', '556677']) await sel.style(id, { fill: { hex: c } }); ck(e.history.undoCount === t1 + 2, 'the same calls without { coalesce: true } are one step each');
        const t2 = e.history.undoCount; await sel.style(id, { text: { color: '123456' } }, { coalesce: true }); await sel.style(id, { fill: { hex: '0A0B0C' } }, { coalesce: true }); ck(e.history.undoCount === t2 + 2, 'two different colour boxes are two steps even when merging is on');
        const n = e.history.undoCount; const wBefore = world(e); sel.reset();
        ck(e.history.undoCount === n + 1 && e.history.undoLabel === 'Reset slide edits' && e.list().length === 0 && e.listStyles().length === 0, 'reset() discards a move and a style in ONE step named "Reset slide edits"', [e.history.undoCount - n, e.history.undoLabel, e.list().length, e.listStyles().length]);
        e.history.undo(); ck(world(e) === wBefore, 'one Undo gives back everything reset() discarded');
        const u = e.history.undo(); ck(u.ok && u.entry.meta.slide === 0 && u.entry.meta.selBefore && u.entry.meta.selBefore.id === id && u.entry.meta.selAfter && u.entry.meta.selAfter.id === id, 'a step made by the controller carries its slide and the selected element (what the page restores)', u.entry && u.entry.meta);
      } finally { sel.dispose(); host.remove(); }
    });

    // ======== the API classification: nothing that changes the content can be left out of the history
    await blk('api', async () => {
      const e = createEditState(); const MUT = ['commit', 'commitResize', 'commitText', 'commitStyle', 'discardText', 'discardStyle', 'discardResize', 'discard', 'addElement', 'addTextBox', 'addIcon', 'duplicateAdded', 'duplicateElement', 'duplicateNative', 'reorderAdded', 'reorderElement', 'placeElement', 'setAddedText', 'removeAdded', 'deleteNative', 'commitRotation', 'commitFlip', 'discardRotation'];
      const READ = ['idLedger', 'wasIssued', 'contentSnapshot', 'canRotate', 'getRotation', 'hasRotation', 'rotationsFor', 'listRotations', 'get', 'has', 'forSlide', 'list', 'getResize', 'hasResize', 'resizesForSlide', 'listResizes', 'frame', 'getText', 'hasText', 'textsForSlide', 'listTexts', 'effectiveText', 'getStyle', 'hasStyle', 'stylesForSlide', 'listStyles', 'effectiveStyle', 'effectiveStyledText', 'addedLook', 'isAddedText', 'isAdded', 'getAdded', 'addedFor', 'listAdded', 'layerOrder', 'layerTree', 'layerInfo', 'layerZ', 'stacksFor', 'listStacks', 'hasStack', 'arrangeUnit', 'moveReport', 'isDeleted', 'getDeleted', 'deletedFor', 'listDeleted', 'deletionReport', 'size', 'version']; // E2: idLedger and wasIssued (E1) and contentSnapshot (E2) only read
      const OTHER = ['clear', 'history', 'styleLabel', 'applyContent']; const keys = Object.keys(e); // E2: applyContent (E2) records its own history step (history.run), it is not the `tracked` wrapper
      ck(keys.every((k) => MUT.includes(k) || READ.includes(k) || OTHER.includes(k)), 'every method of the edit-state is classified (a new one must be put in the history or declared read-only)', keys.filter((k) => !MUT.includes(k) && !READ.includes(k) && !OTHER.includes(k)));
      ck(MUT.every((k) => keys.includes(k) && typeof e[k] === 'function' && e[k].name === 'tracked'), 'all 20 content-changing methods are the history-tracked wrappers'); ck(READ.filter((k) => k !== 'size' && k !== 'version').every((k) => e[k].name !== 'tracked'), 'no read-only method is wrapped');
      const st = styleLabelCheck(await import('/js/model/edit-state.js'));
      function styleLabelCheck(m) { return [m.styleLabel({ fill: { hex: 'FF0000' } }), m.styleLabel({ line: { hex: 'FF0000' } }), m.styleLabel({ text: { color: '111111' } }), m.styleLabel({ text: { size: 3 } }), m.styleLabel({ text: { font: 'Arial' } }), m.styleLabel({ text: { b: true } }), m.styleLabel({ text: { i: true } }), m.styleLabel({ text: null, fill: null, line: null }), m.styleLabel({ text: { size: 3 }, fill: { hex: 'FF0000' } }), m.styleLabel(null)].join('|'); }
      ck(st === 'Change fill colour|Change outline colour|Change text colour|Change text size|Change font|Change bold|Change italic|Reset style|Change style|Change style', 'style steps are named after what changed', st);
    });

    // ======== the source is never touched: the file, the parsed documents, the original scene
    const key1 = await zipKey(N.zip); ck(key1 === key0, 'the PPTX (every part of the zip) is byte-identical after all of this');
    const scenes1 = []; for (let i = 0; i < N.slides.length; i++) scenes1.push(await build(N, i, createEditState()));
    ck(scenes1.map((s) => ser(s.doc)).join('\n--\n') === docs0, 'every slide document, rebuilt from the parsed deck, serialises exactly as it did at the start'); ck(scenes1.map(describe).join('\n--\n') === desc0 && scenes0.map(describe).join('\n--\n') === desc0 && scenes0.map((s) => ser(s.doc)).join('\n--\n') === docs0, 'the scenes built at the start are unchanged (ids, kinds, names, world frames, text, fill) and equal to scenes built now');
    ck(log.length >= 55, `${log.length} operation round trips were run`, log.length);
    return R;
  }, { n4: b64(N4) });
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
const S1 = (n) => `ppt/slides/slide1.xml#${n}`; const S2 = (n) => `ppt/slides/slide2.xml#${n}`; const S4 = (n) => `ppt/slides/slide4.xml#${n}`;

if (!FAST) {
section('(4) Undo / Redo in the real UI (desktop): the real mouse and keyboard, the file\'s own elements and the added ones');
{
  const ui = await ctx.newPage(); watch(ui, 'desktop: '); await ui.setViewportSize({ width: 1280, height: 1000 });
  const requests = []; ui.on('request', (r) => requests.push(r.url()));
  await openRendered(ui, 'Undo redo');
  const idle = async () => { await ui.waitForTimeout(700); await ui.waitForFunction(() => !document.querySelector('.sf-frame .status') && document.querySelector('.rendered-host .sf-slide') && !document.querySelector('.sf-add-tb').disabled); };
  await idle();
  const slideBox = () => ui.evaluate(() => { const r = document.querySelector('.rendered-host .sf-slide').getBoundingClientRect(); return { x: r.left, y: r.top, s: r.width / 960 }; });
  const els = () => ui.evaluate(() => { const root = document.querySelector('.rendered-host .sf-slide'); const R = root.getBoundingClientRect(); const k = 960 / R.width;
    return [...root.querySelectorAll('.sf-el')].map((n) => { const r = n.getBoundingClientRect(); return { id: n.dataset.id, name: n.dataset.name || '', box: r.width === 0 && r.height === 0 ? null : [(r.left - R.left) * k, (r.top - R.top) * k, r.width * k, r.height * k].map((v) => Math.round(v * 10) / 10), // (an element that is not drawn, like the hidden one, has no box: its rectangle would only follow the scroll)
     html: n.innerHTML.replace(/ id="[^"]*"/g, '').replace(/url\(#[^)]*\)/g, 'url(#)').replace(/blob:[^"')]+/g, 'blob:'), text: n.textContent }; }); });
  const rows = () => ui.evaluate(() => [...document.querySelectorAll('.sf-layer')].map((r) => r.dataset.id));
  const selId = () => ui.evaluate(() => document.querySelector('.rendered-host .sf-sel')?.dataset.for || null);
  const layerSel = () => ui.evaluate(() => document.querySelector('.sf-layer-pick[aria-current="true"]')?.closest('.sf-layer')?.dataset.id || null);
  const status = () => ui.evaluate(() => document.querySelector('.sf-sel-status').textContent);
  const S = async () => JSON.stringify([await els(), await rows()]); // what the slide shows and the Layers panel lists
  const dif = (a, b) => { const A = JSON.parse(a); const B = JSON.parse(b); const out = []; A[0].forEach((e, n) => { const f = B[0][n]; if (!f || JSON.stringify(e) !== JSON.stringify(f)) out.push([n, e.id, f && f.id, e.box, f && f.box]); }); if (A[0].length !== B[0].length) out.push(['count', A[0].length, B[0].length]); if (JSON.stringify(A[1]) !== JSON.stringify(B[1])) out.push(['rows', A[1].map((x) => x.slice(-3)).join(), B[1].map((x) => x.slice(-3)).join()]); return out.slice(0, 4); };
  const hb = () => ui.evaluate(() => { const u = document.querySelector('.sf-hist-undo'); const r = document.querySelector('.sf-hist-redo'); return { u: !u.disabled, r: !r.disabled, ut: u.title, rt: r.title }; });
  const press = async (k) => { await ui.keyboard.press(k); await idle(); };
  const centerOf = async (id) => { const e = (await els()).find((x) => x.id === id); const b = await slideBox(); return [b.x + (e.box[0] + e.box[2] / 2) * b.s, b.y + (e.box[1] + e.box[3] / 2) * b.s]; };
  const pick = async (id) => { await ui.evaluate(() => document.querySelector('.rendered-host .sf-slide').scrollIntoView({ block: 'center' })); await ui.waitForTimeout(80); await ui.mouse.click(...(await centerOf(id))); await ui.waitForTimeout(350); };
  const clickEmpty = async () => { await ui.evaluate(() => document.querySelector('.rendered-host .sf-slide').scrollIntoView({ block: 'center' })); const b = await slideBox(); await ui.mouse.click(b.x + 3 * b.s, b.y + 537 * b.s); await ui.waitForTimeout(500); };
  const dragBy = async (id, dx, dy) => { const [cx, cy] = await centerOf(id); const b = await slideBox(); await ui.keyboard.down('Alt'); await ui.mouse.move(cx, cy); await ui.mouse.down(); await ui.mouse.move(cx + dx * b.s, cy + dy * b.s, { steps: 6 }); await ui.mouse.up(); await ui.keyboard.up('Alt'); await ui.waitForTimeout(450); };
  const goSlide = async (i) => { await ui.click(`.rendered .film-item >> nth=${i}`); await idle(); };
  const curSlide = () => ui.evaluate(() => [...document.querySelectorAll('.rendered .film-item')].findIndex((b) => b.getAttribute('aria-current') === 'true'));
  const store = () => ui.evaluate(async () => ({ ls: JSON.stringify({ ...localStorage }), dbs: ((await indexedDB.databases?.()) || []).map((d) => d.name).sort().join() }));
  const store0 = await store(); const nReq0 = requests.length;
  const T = (label) => `Undo: ${label} (Ctrl+Z, or Cmd+Z on a Mac)`;
  const initAll = []; for (let n = 0; n < 4; n++) { await goSlide(n); initAll.push(await S()); } await goSlide(0); // (every slide as the file has it, for the end of the session)

  // ---- A. a fresh deck
  const base1 = await S(); let h = await hb();
  ok(!h.u && !h.r && h.ut === 'Nothing to undo' && h.rt === 'Nothing to redo', 'a fresh deck: Undo and Redo are both off and say there is nothing to do', h);
  await press('Control+z'); ok(/Nothing to undo/.test(await status()) && (await S()) === base1, 'Ctrl+Z with an empty history says so and changes nothing', await status());
  await press('Control+Shift+z'); ok(/Nothing to redo/.test(await status()) && (await S()) === base1, 'Ctrl+Shift+Z with nothing to redo says so and changes nothing');

  // ---- B. move of an element of the FILE; every key combination; the buttons
  await pick(S1(3)); ok((await selId()) === S1(3), 'the rotated, flipped rectangle of the file is selected');
  await dragBy(S1(3), 70, 45); const m1 = await S(); h = await hb();
  ok(m1 !== base1 && h.u && !h.r && h.ut === T('Move'), 'dragging it is one step, named "Move"; Undo is on, Redo is off', h);
  await press('Control+z'); h = await hb();
  ok((await S()) === base1 && (await selId()) === S1(3) && /Undid “Move” \(preview only: not saved\)/.test(await status()) && !h.u && h.r && h.rt === `Redo: Move (Ctrl+Shift+Z, Ctrl+Y, or Cmd+Shift+Z on a Mac)`, 'Ctrl+Z puts it back exactly (every element, every layer row), keeps it selected, says what was undone and turns Redo on', [await status(), h]);
  await press('Control+Shift+z'); ok((await S()) === m1 && (await selId()) === S1(3), 'Ctrl+Shift+Z redoes it exactly and keeps it selected');
  await press('Control+z'); await press('Control+y'); ok((await S()) === m1, 'Ctrl+Y redoes too');
  await press('Meta+z'); ok((await S()) === base1, 'Cmd+Z (Meta) undoes'); await press('Meta+y'); ok((await S()) === base1, 'Cmd+Y is NOT a redo (it is the browser\'s History on a Mac)'); await press('Meta+Shift+z'); ok((await S()) === m1, 'Cmd+Shift+Z redoes');
  await press('Control+Alt+z'); ok((await S()) === m1, 'Ctrl+Alt+Z is not Undo'); await press('z'); ok((await S()) === m1, 'a bare Z (no Ctrl / Cmd) is not Undo, with a step to undo'); await press('Shift+z'); ok((await S()) === m1, 'Shift+Z is not Redo or Undo'); await press('Control+Meta+z'); ok((await S()) === m1, 'Ctrl+Cmd+Z together is not Undo');
  { // other keyboard layouts: the letter a key TYPES decides; only a layout without Latin letters falls back to the key's place
    const key = (o) => ui.evaluate((o) => { document.body.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, cancelable: true, ctrlKey: true, ...o })); }, o).then(() => idle());
    await key({ key: 'y', code: 'KeyZ' }); ok((await S()) === m1 && /Nothing to redo/.test(await status()), 'QWERTZ: the key that types Y (at the Z place) is Ctrl+Y = Redo, not Undo', await status());
    await key({ key: 'z', code: 'KeyY' }); ok((await S()) === base1, 'QWERTZ: the key that types Z (at the Y place) is Undo');
    await key({ key: 'y', code: 'KeyZ' }); ok((await S()) === m1, 'QWERTZ: Ctrl+Y (typed y, at the Z place) redoes');
    await key({ key: 'я', code: 'KeyZ' }); ok((await S()) === base1, 'a layout without Latin letters (Cyrillic): the key at the Z place undoes');
    await key({ key: 'Я', code: 'KeyZ', shiftKey: true }); ok((await S()) === m1, 'and with Shift redoes');
    await key({ key: 'я', code: 'KeyZ' }); await key({ key: 'ы', code: 'KeyY' }); ok((await S()) === m1, 'a layout without Latin letters: Ctrl+ the key at the Y place (no Shift) is Redo (Ctrl+Y)');
  }
  await ui.click('.sf-hist-undo'); await idle(); ok((await S()) === base1, 'the Undo button undoes'); await ui.click('.sf-hist-redo'); await idle(); ok((await S()) === m1 && !(await hb()).r, 'the Redo button redoes (and Redo is off again at the end of the list)');

  // ---- C. resize of an element of the FILE with the real handle
  await pick(S1(4)); const r0 = await S(); const hdl = await ui.evaluate(() => { const n = document.querySelector('.rendered-host .sf-sel .sf-hdl[data-h="se"]'); const r = n.getBoundingClientRect(); return [r.left + r.width / 2, r.top + r.height / 2]; });
  await ui.keyboard.down('Alt'); await ui.mouse.move(hdl[0], hdl[1]); await ui.mouse.down(); await ui.mouse.move(hdl[0] + 40, hdl[1] + 25, { steps: 6 }); await ui.mouse.up(); await ui.keyboard.up('Alt'); await ui.waitForTimeout(450);
  const r1 = await S(); h = await hb(); ok(r1 !== r0 && h.ut === T('Resize'), 'resizing the ellipse of the file with its handle is one step, named "Resize"', h);
  await press('Control+z'); ok((await S()) === r0 && (await selId()) === S1(4), 'Undo restores its size exactly and keeps it selected'); await press('Control+Shift+z'); ok((await S()) === r1, 'Redo restores the new size exactly');

  // ---- D. text edit of an element of the FILE (slide 4); the browser keeps Ctrl+Z while the text is being edited
  await goSlide(3); const d0 = await S(); await pick(S4(2)); const [tx, ty] = await centerOf(S4(2)); await ui.mouse.dblclick(tx, ty); await ui.waitForTimeout(500);
  ok(/Editing|edit/i.test(await status()) && (await ui.evaluate(() => !!document.querySelector('[contenteditable]:not([contenteditable="false"])'))), 'a double click starts editing the title of the file', await status());
  await ui.keyboard.press('Control+a'); await ui.keyboard.insertText('Hello undo'); await ui.waitForTimeout(150);
  const hEdit = await hb(); await ui.keyboard.press('Control+z'); await ui.waitForTimeout(250);
  ok((await ui.evaluate(() => !!document.querySelector('[contenteditable]:not([contenteditable="false"])'))) && JSON.stringify(await hb()) === JSON.stringify(hEdit) && !/Undid/.test(await status()), 'Ctrl+Z while the text is being edited is the browser\'s own text undo: the edit goes on and the history is not touched', [await status(), hEdit, await hb()]);
  await ui.keyboard.press('Control+Shift+z'); await ui.keyboard.press('Control+a'); await ui.keyboard.insertText('Hello undo'); await clickEmpty(); await idle();
  const d1 = await S(); h = await hb(); ok(d1 !== d0 && (await els()).some((e) => e.id === S4(2) && /Hello undo/.test(e.text)) && h.ut === T('Edit text'), 'ending the edit is one step, named "Edit text"', h);
  await press('Control+z'); ok((await S()) === d0 && (await selId()) === S4(2), 'Undo gives the original text back (the title is selected again)'); await press('Control+y'); ok((await S()) === d1 && /Hello undo/.test((await els()).find((e) => e.id === S4(2)).text), 'Redo puts the new text back');


  // ---- D2. the Undo BUTTON while the text is being edited: the draft is kept as its own step first, so Undo takes the typing back
  await pick(S4(2)); const [tx2, ty2] = await centerOf(S4(2)); await ui.mouse.dblclick(tx2, ty2); await ui.waitForTimeout(500); await ui.keyboard.press('Control+a'); await ui.keyboard.insertText('Button undo'); await ui.waitForTimeout(150);
  await ui.click('.sf-hist-undo'); await idle(); const d2 = await els(); const t2 = d2.find((e) => e.id === S4(2)).text; h = await hb();
  ok(/Hello undo/.test(t2) && !/Button undo/.test(t2) && !(await ui.evaluate(() => !!document.querySelector('[contenteditable]:not([contenteditable="false"])'))) && h.r && h.rt.startsWith('Redo: Edit text'), 'clicking Undo while editing ends the edit, keeps the draft as a step and undoes THAT step (the typing): the earlier text is back, Redo has the typing', [t2, h]);
  await ui.click('.sf-hist-redo'); await idle(); ok(/Button undo/.test((await els()).find((e) => e.id === S4(2)).text), 'Redo gives the typing back'); await press('Control+z'); ok(/Hello undo/.test((await els()).find((e) => e.id === S4(2)).text), 'and Undo takes it away again');

  // ---- E. style: colours dragged in a picker are ONE step; the size box
  await goSlide(0); await pick(S1(3)); const e0 = await S();
  await ui.evaluate(() => { const i = document.querySelector('.sf-style-bar [data-ctl="fill"]'); for (const c of ['#112233', '#223344', '#334455', '#445566', '#556677']) { i.value = c; i.dispatchEvent(new Event('input', { bubbles: true })); } }); await ui.waitForTimeout(700);
  const e1 = await S(); h = await hb(); ok(e1 !== e0 && /556677/i.test((await els()).find((e) => e.id === S1(3)).html) && h.ut === T('Change fill colour'), 'five colours on the way through the picker are ONE step, named "Change fill colour", ending on the last colour', h);
  await press('Control+z'); ok((await S()) === e0, 'ONE Undo takes all five back to the original fill'); const hAfter = await hb(); ok(hAfter.ut === T('Edit text') && hAfter.r, 'and the step before it is the previous operation (the text edit): the colour drag left no other step behind', hAfter);
  await press('Control+Shift+z'); ok((await S()) === e1, 'Redo restores the last colour');

  // ---- E2. every colour box merges ITS OWN drags only
  const drag3 = (ctl, cols) => ui.evaluate(({ ctl, cols }) => { const i = document.querySelector(`.sf-style-bar [data-ctl="${ctl}"]`); for (const c of cols) { i.value = c; i.dispatchEvent(new Event('input', { bubbles: true })); } }, { ctl, cols });
  await clickEmpty(); await idle(); await pick(S1(2)); const c0 = await S(); await drag3('text-color', ['#102030', '#203040', '#304050']); await ui.waitForTimeout(500); h = await hb();
  ok((await S()) !== c0 && h.ut === T('Change text colour'), 'three text colours dragged in the picker are ONE step, named "Change text colour"', h); await press('Control+z'); ok((await S()) === c0, 'ONE Undo takes them all back'); await press('Control+Shift+z');
  await pick(S1(11)); const c1 = await S(); await drag3('line', ['#aa00aa', '#bb11bb', '#cc22cc']); await ui.waitForTimeout(500); h = await hb();
  ok((await S()) !== c1 && h.ut === T('Change outline colour'), 'three outline colours are ONE step, named "Change outline colour"', h); await press('Control+z'); ok((await S()) === c1, 'ONE Undo takes them all back'); await press('Control+Shift+z');
  await pick(S1(2)); const c2 = await hb(); await drag3('fill', ['#111111', '#222222']); await drag3('text-color', ['#333333', '#444444']); await ui.waitForTimeout(400); const c3 = await hb();
  await press('Control+z'); const c4 = await hb(); await press('Control+z'); const c5 = await hb();
  ok(c3.ut === T('Change text colour') && c4.ut === T('Change fill colour') && c5.ut === c2.ut, 'a fill drag and a text-colour drag one after the other (within a second) are TWO steps, not one: a merge needs the same element AND the same property', [c3.ut, c4.ut, c5.ut, c2.ut]);
  await press('Control+Shift+z'); await press('Control+Shift+z');
  { const before = (await hb()).ut; await clickEmpty(); await pick(S1(2)); const [px, py] = await centerOf(S1(2)); const [ox, oy] = await centerOf(S1(4)); const eb = await slideBox();
    // (fast on purpose: both colour drags and the selection changes between them must fall inside the one-second merge window, or the test could not tell a break from a pause)
    const run = async (viaEmpty) => { const t0 = Date.now(); await drag3('fill', ['#555555']); if (viaEmpty) await ui.mouse.click(eb.x + 3 * eb.s, eb.y + 537 * eb.s); else await ui.mouse.click(ox, oy); await ui.waitForTimeout(60); await ui.mouse.click(px, py); await ui.waitForTimeout(80); await drag3('fill', ['#666666']); const span = Date.now() - t0; await ui.waitForTimeout(300);
      await press('Control+z'); const u1 = await hb(); await press('Control+z'); const u2 = await hb(); await press('Control+Shift+z'); await press('Control+Shift+z'); return { span, u1: u1.ut, u2: u2.ut }; };
    const viaSelect = await run(false); ok(viaSelect.span < 900 && viaSelect.u1 === T('Change fill colour') && viaSelect.u2 === before, 'selecting ANOTHER element ends a merge: the same colour box on the same element, with a click on a different element and a click back between (all inside one second), is two steps', [viaSelect, before]);
    await press('Control+z'); await press('Control+z'); await clickEmpty(); await pick(S1(2));
    const viaEmpty = await run(true); ok(viaEmpty.span < 900 && viaEmpty.u1 === T('Change fill colour') && viaEmpty.u2 === before, 'deselecting ends a merge too (a click on the empty slide and a new pick between, inside one second): two steps', [viaEmpty, before]); }
  await pick(S1(2)); const s0 = await S(); await ui.fill('.sf-style-bar [data-ctl="size"]', '31'); await ui.keyboard.press('Enter'); await idle(); const s1 = await S(); h = await hb();
  ok(s1 !== s0 && h.ut === T('Change text size'), 'a new text size is one step, named "Change text size"', h);
  await ui.focus('.sf-style-bar [data-ctl="size"]'); await press('Control+z'); ok((await S()) === s0, 'Ctrl+Z in the size box once its value is committed is the history\'s Undo');
  await ui.fill('.sf-style-bar [data-ctl="size"]', '45'); const hTyped = await hb(); await ui.keyboard.press('Control+z'); await ui.waitForTimeout(300);
  ok((await S()) === s0 && JSON.stringify(await hb()) === JSON.stringify(hTyped), 'Ctrl+Z in the size box while it holds typing that is not committed is the browser\'s own: the history is not touched', [hTyped, await hb()]);
  await ui.keyboard.press('Escape'); await ui.waitForTimeout(200);

  // ---- F. an element MADE in the preview: add, type, undo, redo
  await clickEmpty(); const f0 = await S(); const hF0 = await hb();
  await ui.click('.sf-add-tb'); await ui.waitForTimeout(700); const added = (await els()).filter((e) => !(JSON.parse(f0)[0].some((x) => x.id === e.id))); const tbId = added[0] && added[0].id;
  ok(added.length === 1 && tbId, 'Add text box makes one element and starts editing it', added.length);
  await ui.keyboard.insertText('abc'); await ui.waitForTimeout(150); await clickEmpty(); await idle(); const f1 = await S(); h = await hb();
  ok(/abc/.test((await els()).find((e) => e.id === tbId).text) && h.ut === T('Edit text'), 'the typed text is one step ("Edit text") after the add step', h);
  await press('Control+z'); ok(!/abc/.test((await els()).find((e) => e.id === tbId).text) && (await selId()) === tbId && (await hb()).ut === T('Add text box'), 'Undo takes the text back; the (empty) box stays and is selected', [await selId(), await hb()]);
  await press('Control+z'); ok((await S()) === f0 && (await selId()) === null && (await hb()).ut === hF0.ut && (await hb()).u === hF0.u, 'Undo again takes the whole box away: the slide is exactly as before, nothing selected, the previous step is next', [await hb(), hF0]);
  await press('Control+y'); await press('Control+y'); ok((await S()) === f1 && (await els()).some((e) => e.id === tbId && /abc/.test(e.text)), 'two Redos bring the box back with its text AND THE SAME ID');

  // ---- G. an empty new text box that is left again is not a step at all
  const hG0 = await hb(); const g0 = await S();
  await ui.click('.sf-add-tb'); await ui.waitForTimeout(600); ok((await els()).length === JSON.parse(g0)[0].length + 1, 'a second new text box is there, in edit mode');
  await clickEmpty(); await idle(); await ui.waitForTimeout(500);
  ok((await S()) === g0 && JSON.stringify(await hb()) === JSON.stringify(hG0), 'leaving it empty removes it again and leaves NO step (the add and the clean-up cancel): same slide, same Undo / Redo state', [await hb(), hG0]);
  await ui.click('.sf-hist-undo'); await idle(); ok((await els()).some((e) => e.id === tbId && !/abc/.test(e.text)), 'the next Undo is the previous step (the typing of the first box: the box is still there, without its text), not a phantom add');
  await ui.click('.sf-hist-redo'); await idle();
  // ---- H. an element MADE in the preview: add, move, colour; every step back and forward
  await goSlide(0); await clickEmpty(); const hh0 = await S(); const hH0 = await hb();
  await ui.click('.sf-add-sh[data-shape="rect"]'); await idle(); const rectId = await selId(); const hh1 = await S();
  ok(rectId && !JSON.parse(hh0)[0].some((e) => e.id === rectId) && (await hb()).ut === T('Add rectangle'), 'Add rectangle: one step, named "Add rectangle"; the new shape is selected', [rectId, await hb()]);
  await dragBy(rectId, 60, 40); const hh2 = await S();
  await ui.evaluate(() => { const i = document.querySelector('.sf-style-bar [data-ctl="fill"]'); for (const c of ['#aa0000', '#bb1111', '#cc2222']) { i.value = c; i.dispatchEvent(new Event('input', { bubbles: true })); } }); await ui.waitForTimeout(600); const hh3 = await S();
  ok(hh1 !== hh2 && hh2 !== hh3 && (await hb()).ut === T('Change fill colour'), 'moving it and colouring it are two more steps (the three colours are one)');
  await press('Control+z'); ok((await S()) === hh2 && (await selId()) === rectId, 'Undo 1: the colour is back; the added shape is still selected');
  await press('Control+z'); ok((await S()) === hh1 && (await selId()) === rectId, 'Undo 2: the shape is back where it was added');
  await press('Control+z'); ok((await S()) === hh0 && (await selId()) === null && (await hb()).ut === hH0.ut, 'Undo 3: the shape is gone, nothing is selected, the previous step is next', await hb());
  await press('Control+Shift+z'); ok((await S()) === hh1 && (await selId()) === rectId, 'Redo 1: the shape is back, selected'); await press('Control+Shift+z'); ok((await S()) === hh2, 'Redo 2: the move'); await press('Control+Shift+z'); ok((await S()) === hh3 && (await els()).some((e) => e.id === rectId), 'Redo 3: the colour; the shape has the SAME id as before');

  // ---- I. Duplicate: a shape of the file with Ctrl+D, a group from the Layers panel
  await pick(S1(3)); const i0 = await S(); await press('Control+d'); const copyId = await selId(); const i1 = await S();
  ok(copyId && copyId !== S1(3) && (await hb()).ut === T('Duplicate'), 'Ctrl+D copies the file\'s rectangle: one step, named "Duplicate"; the copy is selected', copyId);
  await press('Control+z'); ok((await S()) === i0 && (await selId()) === S1(3), 'Undo removes the copy (the slide is exactly as before) and selects the original again');
  await press('Control+Shift+z'); ok((await S()) === i1 && (await selId()) === copyId, 'Redo brings the copy back with the same id and selects it');
  await goSlide(1); const gp0 = await S();
  await ui.evaluate(() => document.querySelector('.sf-layer-list').scrollIntoView({ block: 'center' })); await ui.click(`.sf-layer[data-id$="#20"] .sf-layer-pick`); await ui.waitForTimeout(300);
  await ui.click('.sf-add-dup'); await idle(); const gp1 = await S(); const copyRow = await layerSel();
  ok(gp1 !== gp0 && copyRow && copyRow !== S2(20) && (await hb()).ut === T('Duplicate') && JSON.parse(gp1)[0].length > JSON.parse(gp0)[0].length + 3, 'the Duplicate button copies the whole group G-outer (all its shapes) as one step', [copyRow, JSON.parse(gp1)[0].length, JSON.parse(gp0)[0].length]);
  await press('Control+z'); ok((await S()) === gp0 && (await layerSel()) === S2(20), 'Undo removes the whole copy and chooses the original group on the Layers panel again');
  await press('Control+Shift+z'); ok((await S()) === gp1 && (await layerSel()) === copyRow, 'Redo restores the whole copy, the same group, chosen on the Layers panel');
  await goSlide(0); await press('Control+z'); ok((await curSlide()) === 1 && (await S()) === gp0 && (await layerSel()) === S2(20), 'Undo of the group copy from ANOTHER slide shows slide 2 and chooses the original group on the Layers panel there', [await curSlide(), await layerSel()]);
  await goSlide(0); await press('Control+Shift+z'); ok((await curSlide()) === 1 && (await S()) === gp1 && (await layerSel()) === copyRow, 'Redo from another slide shows slide 2 again with the copy chosen on the Layers panel', [await curSlide(), await layerSel()]);

  // ---- J. Delete: a picture of the file, a picture in a wrapper (the emptied wrapper goes too), an added shape
  await goSlide(0); await pick(S1(5)); const j0 = await S(); await press('Delete'); const j1 = await S();
  ok(!(await els()).some((e) => e.id === S1(5)) && (await hb()).ut === T('Delete'), 'Delete removes the picture of the file: one step, named "Delete"');
  await press('Control+z'); ok((await S()) === j0 && (await selId()) === S1(5), 'Undo brings the picture back exactly and selects it'); await press('Control+Shift+z'); ok((await S()) === j1 && (await selId()) === null, 'Redo deletes it again');
  await press('Control+z');
  await goSlide(1); await pick(S2(34)); const j2 = await S(); await press('Delete'); const j3 = await S();
  ok(j3 !== j2 && !(await els()).some((e) => e.id === S2(34)), 'Delete of the only picture in a wrapper group removes the picture (and the emptied wrapper)');
  await press('Control+z'); ok((await S()) === j2 && (await selId()) === S2(34), 'Undo restores the picture AND its wrapper (the slide and the Layers rows are exactly as before)'); await press('Control+Shift+z'); ok((await S()) === j3, 'Redo removes both again'); await press('Control+z');
  await goSlide(0); await pick(rectId); const j4 = await S(); await press('Delete'); const j5 = await S(); ok(j5 !== j4 && !(await els()).some((e) => e.id === rectId), 'Delete removes the shape made in the preview');
  await press('Control+z'); ok((await S()) === j4 && /cc2222/i.test((await els()).find((e) => e.id === rectId).html) && (await selId()) === rectId, 'Undo restores it with its colour, its move and its id, selected'); await press('Control+Shift+z'); ok((await S()) === j5, 'Redo removes it again'); await press('Control+z');

  // ---- K. the Layers panel: a drop, then Ctrl+Z with the focus in the panel; an arrange button
  const prep = () => ui.evaluate(() => { const l = document.querySelector('.sf-layer-list'); l.style.maxHeight = 'none'; l.scrollIntoView({ block: 'center' }); });
  const rectOf = (id) => ui.evaluate((s) => { const r = document.querySelector(`.sf-layer[data-id="${s}"]`).getBoundingClientRect(); return { y: r.top, h: r.height }; }, id);
  const gripC = (id) => ui.evaluate((s) => { const g = document.querySelector(`.sf-layer[data-id="${s}"] .sf-layer-grip`).getBoundingClientRect(); return { x: g.left + g.width / 2, y: g.top + g.height / 2 }; }, id);
  const dragRow = async (id, targetId, f) => { await prep(); const g = await gripC(id); const t = await rectOf(targetId); const y = t.y + t.h * f; await ui.mouse.move(g.x, g.y); await ui.mouse.down(); await ui.mouse.move(g.x, g.y + (y > g.y ? 6 : -6), { steps: 2 }); await ui.mouse.move(g.x + 3, y, { steps: 8 }); await ui.mouse.up(); await idle(); };
  await goSlide(0); await clickEmpty(); const k0 = await S(); const rowsB = await rows(); const moving = S1(10); const top = rowsB[0];
  await dragRow(moving, top, 0.25); const k1 = await S(); const rowsA = await rows();
  ok(k1 !== k0 && rowsA[0] === moving && (await hb()).ut === T('Move layer'), 'dragging a row of the Layers panel to the top is one step, named "Move layer"', [rowsA.slice(0, 3), await hb()]);
  await ui.click(`.sf-layer[data-id="${S1(2)}"] .sf-layer-pick`); await ui.waitForTimeout(300); const inPanel = await ui.evaluate(() => !!document.activeElement.closest('.sf-layers'));
  await press('Control+z'); const kU = await S(); ok(inPanel && kU === k0 && JSON.stringify(await rows()) === JSON.stringify(rowsB), 'Ctrl+Z with the focus inside the Layers panel (which keeps its other keys) undoes the drop: the rows and the stacking are exactly as before', [inPanel, dif(kU, k0)]);
  await press('Control+Shift+z'); ok((await S()) === k1 && (await rows())[0] === moving, 'Redo drops it again');
  await press('Control+z');
  await ui.click(`.sf-layer[data-id="${S1(2)}"] .sf-layer-pick`); await ui.waitForTimeout(300); await ui.click('.sf-layer-op[data-op="front"]'); await idle(); const k2 = await S(); const kh = await hb();
  ok(k2 !== k0 && kh.ut === T('Bring to front'), 'the "Bring to front" button is one step, named "Bring to front"', kh); await press('Control+z'); const kV = await S(); ok(kV === k0 && (await selId()) === S1(2), 'Undo puts the stacking back and keeps the element selected', [dif(kV, k0), await selId()]); await press('Control+Shift+z'); ok((await S()) === k2 && (await selId()) === S1(2), 'Redo brings it to the front again and selects the element', await selId()); await press('Control+z');

  // ---- L. Align and Distribute: several elements, ONE step
  await pick(S1(3)); const lSel = await selId(); const l0 = await S(); await ui.click('.sf-align-op[data-mode="left"]'); await idle(); const l1 = await S(); h = await hb();
  ok(l1 !== l0 && h.ut === T('Align left'), 'Align left is one step, named "Align left"', h); await press('Control+z'); const lU = await S(); ok(lU === l0 && lSel && (await selId()) === lSel, 'Undo puts the element back and keeps the element that was aligned selected (the click picked the topmost one: the copy made earlier)', [dif(lU, l0), await selId(), lSel]); await press('Control+Shift+z'); const lR = await S(); ok(lR === l1, 'Redo aligns it again', dif(lR, l1)); await press('Control+z');
  await clickEmpty(); await ui.click('.sf-add-sh[data-shape="ellipse"]'); await idle(); const ellId = await selId(); await dragBy(ellId, 0, 250); const lAdd = await S(); const hD0 = await hb();
  await ui.click('.sf-align-op[data-axis="vertical"]'); await idle(); const lD = await S(); const hD = await hb();
  ok(lD !== lAdd && hD.ut === T('Distribute vertically'), 'Distribute vertically moves the elements added to the slide and is ONE step, named "Distribute vertically"', [hD, (await status())]);
  await press('Control+z'); ok((await S()) === lAdd && (await hb()).ut === hD0.ut, 'ONE Undo puts every distributed element back (the step before it is next)'); await press('Control+Shift+z'); ok((await S()) === lD, 'ONE Redo distributes them again'); await press('Control+z');

  // ---- M. another slide: Undo goes back to the slide of the step
  await goSlide(0); await pick(S1(2)); const x0 = await S(); await dragBy(S1(2), 30, 25); const x1 = await S(); await goSlide(1); const onTwo = await curSlide();
  await press('Control+z'); ok(onTwo === 1 && (await curSlide()) === 0 && (await S()) === x0 && (await selId()) === S1(2), 'Ctrl+Z on another slide shows the slide of the step, undoes it there and selects the element', [onTwo, await curSlide()]);
  await goSlide(2); await press('Control+Shift+z'); ok((await curSlide()) === 0 && (await S()) === x1 && (await selId()) === S1(2), 'Ctrl+Shift+Z from yet another slide goes back to that slide too'); await press('Control+z');

  // ---- N. the Icons search box keeps Ctrl+Z; the history survives panels; nothing was saved or fetched
  await ui.click('.sf-lib-toggle'); await ui.waitForTimeout(400); const hLib = await hb(); await ui.focus('.sf-lib-q'); await ui.keyboard.type('hou'); await ui.keyboard.press('Control+z'); await ui.waitForTimeout(300);
  ok(JSON.stringify(await hb()) === JSON.stringify(hLib), 'Ctrl+Z in the icon search box is the browser\'s text undo: the history is untouched'); await ui.click('.sf-lib-toggle'); await ui.waitForTimeout(300);

  // ---- O. the whole session: undo everything, every slide as it was; redo everything, every slide as it ended
  await goSlide(0); await clickEmpty();
  const allS = async () => { const out = []; for (let n = 0; n < 4; n++) { await goSlide(n); out.push(await S()); } return out; };
  while ((await hb()).r) await press('Control+Shift+z'); // (the last section left one step to redo)
  const finalAll = await allS(); let nUndo = 0; while ((await hb()).u && nUndo < 80) { await press('Control+z'); nUndo++; }
  const backAll = await allS(); ok(nUndo === 20 && !(await hb()).u && JSON.stringify(backAll) === JSON.stringify(initAll), `Ctrl+Z ${nUndo} times undoes the whole session (native and added, four slides): every slide and its Layers rows are exactly as when the deck was opened`, [nUndo, backAll.map((x, n) => x === initAll[n])]);
  let nRedo = 0; while ((await hb()).r && nRedo < 80) { await press('Control+Shift+z'); nRedo++; }
  const againAll = await allS(); ok(nRedo === nUndo && !(await hb()).r && JSON.stringify(againAll) === JSON.stringify(finalAll), `Ctrl+Shift+Z ${nRedo} times redoes it all: every slide is exactly as it ended`, [nRedo, againAll.map((x, n) => x === finalAll[n])]);

  // ---- P. closing the preview forgets the history; nothing was saved or fetched
  await ui.keyboard.press('Escape'); await ui.waitForTimeout(500); await ui.click('.tpl:has-text("Undo redo") >> text=Preview'); await ui.waitForSelector('.film-item'); await ui.click('role=tab[name="Rendered"]'); await ui.waitForSelector('.rendered-host .sf-slide .sf-el'); await idle();
  h = await hb(); ok(!h.u && !h.r && (await S()) === initAll[0], 'after closing and reopening the preview the history is empty and the slide is the file\'s', h);
  const store1 = await store(); ok(JSON.stringify(store1) === JSON.stringify(store0), 'nothing was written to localStorage or IndexedDB by any of it', [store0, store1]);
  ok(requests.slice(nReq0).every((u) => u.startsWith(BASE) || u.startsWith('blob:') || u.startsWith('data:')), 'no network request left the app', requests.slice(nReq0).filter((u) => !u.startsWith(BASE) && !u.startsWith('blob:') && !u.startsWith('data:')));
}
}

section('(5) Undo / Redo on a phone (390 x 844, touch)');
if (!FAST) {
  const mctx = await browser.newContext({ viewport: { width: 390, height: 844 }, hasTouch: true, isMobile: true, deviceScaleFactor: 2 });
  const ph = await mctx.newPage(); watch(ph, 'phone: ');
  await openRendered(ph, 'Undo redo phone'); await ph.waitForTimeout(900);
  const info = () => ph.evaluate(() => { const root = document.querySelector('.rendered-host .sf-slide'); const u = document.querySelector('.sf-hist-undo'); const r = document.querySelector('.sf-hist-redo'); return { n: root.querySelectorAll('.sf-el').length, sel: document.querySelector('.rendered-host .sf-sel')?.dataset.for || null, st: document.querySelector('.sf-sel-status').textContent, u: !u.disabled, r: !r.disabled, bu: u.getBoundingClientRect().height, bw: u.getBoundingClientRect().width }; });
  await ph.evaluate(() => document.querySelector('.rendered-host .sf-slide').scrollIntoView({ block: 'center' })); await ph.waitForTimeout(200);
  const i0 = await info(); ok(!i0.u && !i0.r && i0.bu >= 28 && i0.bw >= 40, 'on a phone Undo and Redo are visible buttons of a finger-sized height and start off', [i0.u, i0.r, i0.bu, i0.bw]);
  const target = await ph.evaluate(() => { const n = [...document.querySelectorAll('.rendered-host .sf-el')].find((x) => x.dataset.name === 's-ell'); const r = n.getBoundingClientRect(); return { x: r.left + r.width / 2, y: r.top + r.height / 2 }; });
  await ph.touchscreen.tap(target.x, target.y); await ph.waitForTimeout(400); await ph.locator('.sf-add-dup').scrollIntoViewIfNeeded(); await ph.tap('.sf-add-dup'); await ph.waitForTimeout(1000);
  const i2 = await info(); ok(i2.n === i0.n + 1 && i2.u && !i2.r, 'a tap on Duplicate makes a copy and turns Undo on', i2);
  await ph.locator('.sf-hist-undo').scrollIntoViewIfNeeded(); await ph.tap('.sf-hist-undo'); await ph.waitForTimeout(1000); const i3 = await info();
  ok(i3.n === i0.n && /#4$/.test(i3.sel || '') && !i3.u && i3.r && /Undid “Duplicate”/.test(i3.st), 'a tap on Undo removes the copy, selects the original again and turns Redo on', i3);
  await ph.tap('.sf-hist-redo'); await ph.waitForTimeout(1000); const i4 = await info(); ok(i4.n === i0.n + 1 && i4.sel && !/#4$/.test(i4.sel) && i4.u && !i4.r, 'a tap on Redo brings the copy back, selected', i4);
  ok(await ph.evaluate(() => document.documentElement.scrollWidth <= window.innerWidth + 1), 'no horizontal overflow on the phone with the two new buttons');
  await mctx.close();
}


// ======================================================================================================
section('page health');
ok(consoleErrors.length === 0, 'no console errors / CSP violations during the run', consoleErrors);
await browser.close(); server.close();
console.log(`\n${pass} passed, ${fail} failed`);
process.exit(fail ? 1 : 0);
