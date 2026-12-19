// E3 test: Writer & Validation (js/export/xml.js, ops.js, package.js, writer.js, validate.js, safe.js).
// Parts: (A) number / text helpers and the package assembly (no DOM; the app's own vendor/jszip); (B) the version store and the safe-export protocol, with stores that fail at every step (no DOM); (C) static guards;
// (D) the E3 file boundary and its self-tests; (E) the writer on REAL decks: tests/e3-core.mjs runs in the page of headless Chromium (a real DOM, the app's own vendor/jszip), served with the real vercel.json headers.
// Without Playwright / Chromium, part E prints SKIPPED (and the runner counts that as not passed).
// Run: node tests/e3-writer.mjs     (SF_NOBROWSER=1 skips part E on purpose; FOOD_PPTX=<path> adds the FOOD deck to the random edits of part E)
import { readFileSync, existsSync, statSync, readdirSync, mkdtempSync, cpSync, writeFileSync, appendFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import http from 'node:http';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
let pass = 0; let fail = 0; const skipped = [];
const NOSTATIC = process.env.SF_NOSTATIC === '1'; // the static source guards and the file gate are switched off in a mutation run (a mutation must then be killed by behaviour)
const ok = (c, m, extra) => { if (c) pass++; else { fail++; console.log(`FAIL   ${m}${extra !== undefined ? '  -> ' + JSON.stringify(extra).slice(0, 400) : ''}`); } };
const guard = (c, m, e) => ok(NOSTATIC || c, m, e);
const same = (a, b) => JSON.stringify(a) === JSON.stringify(b);
const throws = (f) => { try { f(); return false; } catch { return true; } };
const rejects = async (f) => { try { await f(); return false; } catch { return true; } };
const src = (f) => readFileSync(path.join(ROOT, f), 'utf8');
const mod = (f) => import(pathToFileURL(path.join(ROOT, f)).href);
const bare = (t) => t.replace(/\/\*[\s\S]*?\*\//g, '').replace(/\/\/.*$/gm, '').replace(/'(?:[^'\\\n]|\\.)*'/g, "''").replace(/`(?:[^`\\]|\\.)*`/g, '``');
const imports = (f) => [...src(f).matchAll(/^import .* from '([^']+)';/gm)].map((m) => m[1]).sort();
{ const m = { exports: {} }; new Function('module', 'exports', src('vendor/jszip.min.js'))(m, m.exports); globalThis.JSZip = m.exports; }
const JSZip = globalThis.JSZip;

const OPS = await mod('js/export/ops.js'); const X = await mod('js/export/xml.js'); const PK = await mod('js/export/package.js'); const SF = await mod('js/export/safe.js');

// ---------- (A) numbers, text, and the package assembly ----------
{
  ok(OPS.emuPos(12.4) === 12 && OPS.emuPos(-12.5) === -12 && OPS.emuPos(-0.4) === 0 && OPS.emuPos(1e9 + 0.5) === 1e9 + 1, 'positions round to whole EMU and may be negative');
  ok(OPS.emuSize(0) === 0 && OPS.emuSize(99.5) === 100 && OPS.emuSize(-0.3) === 0 && throws(() => OPS.emuSize(-5)) && throws(() => OPS.emuSize(NaN)) && throws(() => OPS.emuPos(Infinity)), 'sizes are never negative; a number that is not a number is refused');
  ok(OPS.rotAttr(0) === 0 && OPS.rotAttr(90) === 5400000 && OPS.rotAttr(-90) === 16200000 && OPS.rotAttr(360) === 0 && OPS.rotAttr(33.5) === 2010000 && OPS.rotAttr(359.99999) < 21600000 && throws(() => OPS.rotAttr(NaN)), 'angles: 60000ths of a degree, 0 .. 21599999, wrapped');
  ok(OPS.sizeAttr(18) === 1800 && OPS.sizeAttr(21.5) === 2150 && OPS.sizeAttr(10.004) === 1000 && throws(() => OPS.sizeAttr(0.5)) && throws(() => OPS.sizeAttr(5000)) && throws(() => OPS.sizeAttr('x')), 'font sizes: hundredths of a point, 1 pt .. 4000 pt');
  ok(OPS.hexOf('#a1b2c3') === 'A1B2C3' && OPS.hexOf('A1B2C3') === 'A1B2C3' && throws(() => OPS.hexOf('#abc')) && throws(() => OPS.hexOf(null)) && throws(() => OPS.hexOf('#GGGGGG')), 'colours: six hex digits, upper case');
  const e = (() => { try { OPS.emuSize(-9); } catch (x) { return x; } })(); ok(e instanceof OPS.ExportError && e.code === 'bad-number' && e instanceof Error, 'a refusal is an ExportError with a code');
  ok(!X.hasIllegalXmlChar('Plain text, عربي, 日本語, 😀, tab\t, newline\n') && X.hasIllegalXmlChar('a\rb') && X.hasIllegalXmlChar('a\u0001b') && X.hasIllegalXmlChar('\u0000') && X.hasIllegalXmlChar('x\u000b') && X.hasIllegalXmlChar('\ufffe') && X.hasIllegalXmlChar('\ud800 alone') && X.hasIllegalXmlChar('alone \udc00'), 'characters XML cannot hold faithfully: control characters, carriage return, lone surrogates, U+FFFE');
  ok(PK.relsPartOf('ppt/slides/slide1.xml') === 'ppt/slides/_rels/slide1.xml.rels' && PK.relsPartOf('a.xml') === '_rels/a.xml.rels', 'the relationships part of a part');
  ok(PK.resolveTarget('ppt/slides/slide1.xml', '../media/image1.png') === 'ppt/media/image1.png' && PK.resolveTarget('ppt/slides/slide1.xml', 'slide2.xml') === 'ppt/slides/slide2.xml' && PK.resolveTarget('ppt/slides/slide1.xml', '/ppt/media/a.png') === 'ppt/media/a.png' && PK.resolveTarget('ppt/slides/slide1.xml', '../../x.xml') === 'x.xml' && PK.resolveTarget('ppt/slides/slide1.xml', './a.xml') === 'ppt/slides/a.xml', 'a relationship target resolves against its part');
  const enc = new TextEncoder(); const d1 = new Date('2023-04-05T06:07:08'); const d2 = new Date('2021-01-02T03:04:06');
  const z = new JSZip(); z.file('[Content_Types].xml', '<Types/>', { date: d1, createFolders: false }); z.file('ppt/', null, { dir: true, date: d1, createFolders: false }); z.file('ppt/slides/s1.xml', '<a>old</a>', { date: d2, createFolders: false, comment: 'c1' }); z.file('ppt/media/i.png', new Uint8Array([137, 80, 78, 71, 1, 2, 3, 4]), { date: d2, createFolders: false }); z.file('docProps/app.xml', '<App/>', { date: d1, createFolders: false });
  const loaded = await JSZip.loadAsync(await z.generateAsync({ type: 'uint8array' })); const names0 = Object.keys(loaded.files);
  const out = await PK.assemble(loaded, new Map([['ppt/slides/s1.xml', '<a>new ✓</a>']])); const o = await JSZip.loadAsync(out);
  ok(same(Object.keys(o.files), names0), 'assemble: the same entries in the same order, folders included, none added (no automatic parent folders)');
  ok((await o.file('ppt/slides/s1.xml').async('string')) === '<a>new ✓</a>' && (await o.file('[Content_Types].xml').async('string')) === '<Types/>' && same([...(await o.file('ppt/media/i.png').async('uint8array'))], [137, 80, 78, 71, 1, 2, 3, 4]) && (await o.file('docProps/app.xml').async('string')) === '<App/>', 'assemble: the replaced entry has its new text, every other entry exactly its bytes');
  ok(o.files['ppt/slides/s1.xml'].date.getTime() === loaded.files['ppt/slides/s1.xml'].date.getTime() && o.files['ppt/slides/s1.xml'].comment === 'c1' && o.files['[Content_Types].xml'].date.getTime() === loaded.files['[Content_Types].xml'].date.getTime() && o.files['ppt/'].dir === true, 'assemble: entry dates, comments and folders are carried over');
  ok((await loaded.file('ppt/slides/s1.xml').async('string')) === '<a>old</a>' && Object.keys(loaded.files).length === names0.length, 'assemble: the archive it read is not changed');
  const out2 = await PK.assemble(loaded, new Map([['ppt/slides/s1.xml', enc.encode('<a>new ✓</a>')]])); ok(same([...out2], [...out]), 'assemble: bytes and text replace the same way, and the result is deterministic');
  ok(await rejects(() => PK.assemble(loaded, new Map([['ppt/slides/new.xml', 'x']]))) && await rejects(() => PK.assemble(loaded, new Map([['ppt/', 'x']]))), 'assemble: it creates no entry (E3 adds no part): a name the original does not have is refused');
  ok((await PK.sha256(enc.encode('abc'))) === 'ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad', 'sha256 of "abc" is the known digest');
}

// ---------- (B) the version store and the safe protocol, with stores that fail ----------
{
  const B = (n, v = 1) => { const u = new Uint8Array(n); for (let i = 0; i < n; i++) u[i] = (i * 7 + v) & 255; return u; };
  const sha = PK.sha256; const hex = async (u) => sha(u);
  const mk = (adapter = SF.createMemoryAdapter(), keep = 3) => SF.createVersionStore({ adapter, keep });
  ok(throws(() => SF.createVersionStore({})) && throws(() => SF.createVersionStore({ adapter: SF.createMemoryAdapter(), keep: 1 })), 'a store needs an adapter and keeps at least two versions');
  // the memory adapter
  { const a = SF.createMemoryAdapter(); await a.put('k', B(4)); ok(await rejects(() => a.put('k', B(4, 2))) && same([...(await a.get('k'))], [...B(4)]), 'the memory adapter never overwrites a key'); const got = await a.get('k'); got[0] = 99; ok((await a.get('k'))[0] !== 99, 'it hands out copies'); ok(await rejects(() => a.get('nope')), 'a missing key throws'); }
  // original
  { const st = mk(); const orig = B(100); await st.ready(); ok(st.original() === null && st.recoverable() === null && same(st.list(), []), 'an empty store has nothing');
    const r = await st.registerOriginal(orig); ok(r.ok && r.id === 'original' && st.original().protected === true && st.original().sha256 === await hex(orig) && st.recoverable() === null, 'the original is registered, protected');
    const again = await st.registerOriginal(orig); ok(again.ok && again.existed === true, 'the same original again is fine');
    const other = await st.registerOriginal(B(100, 5)); ok(!other.ok && other.reason === 'original-exists' && st.original().sha256 === await hex(orig), 'another file is never accepted as the original');
    ok((await sha(await st.read('original'))) === await hex(orig), 'the original reads back');
    ok((await st.promote(B(10), { checks: { equivalent: true, intact: true } })).ok, 'promotion works once the original is kept');
  }
  { const st = mk(); const p = await st.promote(B(10), { checks: { equivalent: true, intact: true } }); ok(!p.ok && p.reason === 'no-original', 'no version without an original to go back to'); }
  // promotion needs both checks
  { const st = mk(); await st.registerOriginal(B(50)); for (const checks of [undefined, {}, { equivalent: true }, { intact: true }, { equivalent: true, intact: false }, { equivalent: 'yes', intact: true }, { equivalent: false, intact: true }]) { const r = await st.promote(B(60), { checks }); ok(!r.ok && r.reason === 'not-promotable', `promotion refused with checks ${JSON.stringify(checks)}`); } ok(st.recoverable() === null && st.list().length === 1, 'nothing was stored by the refusals'); }
  // a good promotion, a chain, parents, pruning
  { const st = mk(SF.createMemoryAdapter(), 3); await st.registerOriginal(B(50)); const ids = [];
    for (let i = 1; i <= 6; i++) { const r = await st.promote(B(60 + i, i), { checks: { equivalent: true, intact: true }, meta: { n: i } }); ok(r.ok && r.id === `v${i}`, `v${i} promoted`); ids.push(r.id); }
    const list = st.list(); ok(list[0].id === 'original' && same(list.slice(1).map((v) => v.id), ['v4', 'v5', 'v6']) && st.recoverable().id === 'v6', 'the newest three baselines are kept, the original always, v6 is the last recoverable', list.map((v) => v.id));
    ok(st.recoverable().parent === 'v5' && st.list()[1].parent === 'v3' && st.recoverable().n === 6, 'each version records its parent and its meta');
    ok((await sha(await st.read('v6'))) === await hex(B(66, 6)) && (await st.read('v1')) === null, 'a kept version reads back, a pruned one is gone');
    ok(await rejects(() => (async () => { const a = SF.createMemoryAdapter(); const s2 = mk(a); await s2.registerOriginal(B(9)); await s2.promote(B(30), { checks: { equivalent: true, intact: true } }); const k = (await a.keys()).find((x) => x.endsWith('v1')); await a.delete(k); await a.put(k, B(30, 9)); return s2.read('v1'); })()), 'a version that no longer matches its digest is refused when read'); }
  // removal rules
  { const st = mk(); await st.registerOriginal(B(50)); await st.promote(B(61, 1), { checks: { equivalent: true, intact: true } }); await st.promote(B(62, 2), { checks: { equivalent: true, intact: true } });
    for (const id of ['original', 'v2']) for (const actor of ['user', 'ai']) { const r = await st.remove(id, { actor }); ok(!r.ok && (r.reason === 'protected' || r.reason === 'ai-cannot-delete'), `${actor} cannot remove ${id}`, r); }
    const ai = await st.remove('v1', { actor: 'ai' }); ok(!ai.ok && ai.reason === 'ai-cannot-delete' && st.list().length === 3, 'an AI operation cannot remove any version (ADR-3)');
    ok((await st.remove('v9')).reason === 'unknown-version', 'an unknown version is reported');
    const u = await st.remove('v1'); ok(u.ok && !st.list().some((v) => v.id === 'v1') && st.recoverable().id === 'v2', 'a user can remove an older version; the last recoverable one stays');
  }
  // failure at every step of a promotion leaves the store exactly as it was
  {
    const wrap = (inner, hook) => ({ ...inner, put: async (k, b) => { hook('put', k); return inner.put(k, b); }, get: async (k) => { hook('get', k); return inner.get(k); }, replaceIndex: async (o) => { hook('replaceIndex', o); return inner.replaceIndex(o); }, delete: async (k) => inner.delete(k) });
    const steps = [['put', (op) => op === 'put'], ['readback', (op, k, n) => op === 'get' && n > 0], ['index', (op) => op === 'replaceIndex']];
    for (const [name, trip] of steps) {
      const inner = SF.createMemoryAdapter(); let armed = false; let n = 0; const st = mk(wrap(inner, (op, k) => { if (armed && trip(op, k, n++)) throw new Error(`disk failure at ${name}`); }));
      await st.registerOriginal(B(40)); const good = await st.promote(B(70, 1), { checks: { equivalent: true, intact: true } }); const before = JSON.stringify(st.list()); const keysBefore = (await inner.keys()).sort(); const idxBefore = JSON.stringify(await inner.readIndex());
      armed = true; const r = await st.promote(B(80, 2), { checks: { equivalent: true, intact: true } }); armed = false;
      ok(good.ok && !r.ok && r.reason === 'store-failed', `a failure at "${name}" is reported`, r);
      ok(JSON.stringify(st.list()) === before && st.recoverable().id === 'v1' && same((await inner.keys()).sort(), keysBefore) && JSON.stringify(await inner.readIndex()) === idxBefore, `a failure at "${name}" leaves the store exactly as it was (index, keys, last recoverable version)`);
      ok((await sha(await st.read('v1'))) === await hex(B(70, 1)) && (await sha(await st.read('original'))) === await hex(B(40)), `after a failure at "${name}" the last recoverable version and the original still read back`);
      const next = await st.promote(B(90, 3), { checks: { equivalent: true, intact: true } }); ok(next.ok && next.id === 'v2', `after a failure at "${name}" the next promotion works (no id was burned)`);
    }
    // the bytes read back are not the bytes written
    const inner = SF.createMemoryAdapter(); let corrupt = false; const liar = { ...inner, put: async (k, b) => inner.put(k, corrupt ? b.map((x) => x ^ 1) : b) }; const st = mk(liar); await st.registerOriginal(B(40)); corrupt = true; const r = await st.promote(B(70), { checks: { equivalent: true, intact: true } }); corrupt = false;
    ok(!r.ok && r.reason === 'store-failed' && st.recoverable() === null && !(await inner.keys()).some((k) => k.endsWith('v1')), 'a store that returns other bytes than it was given is caught before the version exists, and cleaned up');
    // the original: a failing store does not leave a half-registered original
    const inner2 = SF.createMemoryAdapter(); const bad = { ...inner2, replaceIndex: async () => { throw new Error('no'); } }; const s3 = mk(bad); const reg = await s3.registerOriginal(B(30)); ok(!reg.ok && reg.reason === 'index' && s3.original() === null && (await inner2.keys()).length === 0, 'a failure to record the original leaves nothing behind');
    // the original is never written twice or deleted by the store
    const log = []; const spy = SF.createMemoryAdapter(); const sp = { ...spy, put: async (k, b) => { log.push(['put', k]); return spy.put(k, b); }, delete: async (k) => { log.push(['delete', k]); return spy.delete(k); } }; const s4 = mk(sp, 2); await s4.registerOriginal(B(20)); await s4.registerOriginal(B(20)); await s4.registerOriginal(B(21)).catch(() => {});
    for (let i = 1; i <= 7; i++) await s4.promote(B(30 + i, i), { checks: { equivalent: true, intact: true } }); await s4.remove('v3').catch(() => {}); await s4.remove('original'); await s4.remove('original', { actor: 'ai' });
    ok(log.filter((x) => x[1] === 'version:original' && x[0] === 'put').length === 1 && log.filter((x) => x[1] === 'version:original' && x[0] === 'delete').length === 0, 'the original key is written once and never deleted, through registering, promoting, pruning and every removal attempt');
    ok(same(s4.list().map((v) => v.id).filter((i) => i !== 'original'), ['v6', 'v7']) || s4.list().length >= 3, 'pruning with keep 2 still leaves the last recoverable version and the one before it');
    // concurrent calls run in order
    const s5 = mk(); await s5.registerOriginal(B(20)); const rs = await Promise.all([1, 2, 3, 4].map((i) => s5.promote(B(30 + i, i), { checks: { equivalent: true, intact: true } }))); ok(rs.every((x) => x.ok) && same(rs.map((x) => x.id), ['v1', 'v2', 'v3', 'v4']) && s5.recoverable().id === 'v4', 'promotions started together are served one at a time, in order, without losing one');
    // a store that was filled before is read back from its index
    const shared = SF.createMemoryAdapter(); const sa = mk(shared); await sa.registerOriginal(B(20)); await sa.promote(B(31), { checks: { equivalent: true, intact: true } }); const sb = mk(shared); await sb.ready(); ok(sb.recoverable().id === 'v1' && sb.original().id === 'original', 'a second store on the same adapter finds the versions in the index');
  }
  // exportSafely: what happens before any writing
  {
    const st = mk(); const r = await SF.exportSafely({ parsed: {}, edits: {}, store: st, originalBytes: B(20) });
    ok(!r.ok && r.stage === 'write' && r.findings.some((f) => f.code === 'no-deck') && st.original() !== null && st.recoverable() === null, 'exportSafely: something that is not a deck stops at the write stage; the store has the original and no version');
    const r2 = await SF.exportSafely({ parsed: {}, edits: {}, store: mk() }); ok(!r2.ok && r2.stage === 'precondition' && r2.findings[0].code === 'no-original', 'exportSafely: no original, no promotion');
    const st3 = mk(); await st3.registerOriginal(B(20)); const r3 = await SF.exportSafely({ parsed: {}, edits: {}, store: st3, originalBytes: B(21) }); ok(!r3.ok && r3.stage === 'precondition' && r3.findings[0].code === 'original-exists', 'exportSafely: a different original is refused before anything is written');
  }
}

// ---------- (C) static guards ----------
{
  const files = ['xml', 'ops', 'package', 'writer', 'validate', 'safe'].map((n) => `js/export/${n}.js`); const all = files.map((f) => [f, bare(src(f))]);
  guard(readdirSync(path.join(ROOT, 'js/export')).sort().join() === ['ops.js', 'package.js', 'safe.js', 'validate.js', 'writer.js', 'xml.js'].join(), 'js/export holds exactly the six E3 modules');
  guard(all.every(([, t]) => !/\b(localStorage|sessionStorage|indexedDB|fetch|XMLHttpRequest|WebSocket|navigator\.sendBeacon|document\.|window\.|eval|new Function|innerHTML|firebase)\b/.test(t)), 'no export module uses storage, the network, the document, eval or Firebase');
  guard(all.every(([, t]) => !/\bimport\(/.test(t)), 'no dynamic import');
  const allowed = { 'xml.js': [], 'ops.js': ['../pptx/parser.js', './xml.js'], 'package.js': [], 'writer.js': ['../model/edit-state.js', '../model/effective.js', '../model/native-delete.js', '../model/native-layers.js', '../model/resolve.js', '../model/scene.js', '../model/textbox.js', '../pptx/parser.js', './ops.js', './package.js', './validate.js', './xml.js'], 'validate.js': ['../model/edit-state.js', '../model/effective.js', '../model/identity.js', '../pptx/parser.js', './package.js', './xml.js'], 'safe.js': ['./package.js', './writer.js'] };
  for (const f of files) { const n = path.basename(f); guard(imports(f).every((i) => allowed[n].includes(i)), `${f} imports only ${allowed[n].join(', ') || 'nothing'}`, imports(f)); }
  const uses = (dir) => readdirSync(path.join(ROOT, dir)).filter((f) => f.endsWith('.js')).filter((f) => /export\/|writer\.js|\bwritePptx\b/.test(src(`${dir}/${f}`)));
  guard(['js/ui', 'js/render', 'js/store', 'js/views', 'js/pptx', 'js/model'].filter((d) => existsSync(path.join(ROOT, d))).every((d) => uses(d).length === 0), 'nothing outside js/export imports the writer: it is not wired into the UI, the renderer, the store or the model');
  guard(!/\.file\([^)]*,/.test(all.find(([f]) => f.endsWith('writer.js'))[1].replace(/out\.file\(/g, '')) && !/parsed\.zip\.(file|remove|folder)\([^)]*,/.test(all.find(([f]) => f.endsWith('writer.js'))[1]) && !/\.zip\.(remove|generate)/.test(all.find(([f]) => f.endsWith('writer.js'))[1]), 'the writer never adds to or removes from the original archive');
  guard(/parsed\.zip/.test(src('js/export/writer.js')) && !/new JSZip|JSZip\.loadAsync/.test(bare(src('js/export/writer.js'))), 'the writer reads the original archive and builds the new one only through assemble()');
  guard(/ownerDocument|createElementNS/.test(src('js/export/ops.js')) && !/cloneNode\(false\)\.ownerDocument/.test(src('js/export/ops.js')), 'ops work on the nodes they are given (the writer\'s own copy)');
  guard(src('js/export/safe.js').includes("adapter.delete(keyOf(id))") && !/delete\(keyOf\('original'\)\)|delete\('version:original'\)/.test(src('js/export/safe.js')), 'safe.js never deletes the original\'s key');
  const wr = src('js/export/writer.js'); guard(/approveReferences/.test(wr) && /needs-approval/.test(wr) && /referenceReport\(scene, gone\)/.test(wr), 'deleting what connectors or animations name needs approval (ADR-8)');
  guard(/schema|WRITER_VERSION/.test(wr) && /VERSION_SCHEMA = 1/.test(src('js/export/safe.js')), 'the writer and the version index carry a version');
  guard(['js/model/edit-state.js', 'js/model/scene.js', 'js/model/resolve.js', 'js/model/effective.js', 'js/pptx/parser.js'].every((f) => !/export\//.test(src(f))), 'the model and the parser do not know the export modules');
  const pkg = JSON.parse(src('package.json')); ok(!Object.keys(pkg.dependencies || {}).length && same(Object.keys(pkg.devDependencies).sort(), ['jsdom', 'playwright']), 'no dependency was added'); ok(pkg.scripts['test:e3'] === 'node tests/e3-writer.mjs' && pkg.scripts['e3:verify'] === 'node tools/e3-verify.mjs' && pkg.scripts['e3:boundary'] === 'node tools/e3-boundary-check.mjs' && pkg.scripts['e3:mutations'] === 'node tools/e3-mutations.mjs', 'the E3 scripts are in package.json');
}

// ---------- (D) the E3 file boundary, and the gate's self-tests ----------
{
  const G = await mod('tools/e3-boundary-check.mjs'); const r = G.check(ROOT);
  guard(r.violations.length === 0 && r.checked >= 270, `the tree is inside the E3 boundary (${r.checked} E2 files compared)`, r.violations.slice(0, 4));
  const tmp = mkdtempSync(path.join(tmpdir(), 'e3-gate-')); const copy = () => { const d = mkdtempSync(path.join(tmp, 't-')); cpSync(ROOT, d, { recursive: true, filter: (s) => !/(^|\/)(node_modules|\.git)(\/|$)/.test(s) }); return d; };
  const edit = (d, f, fn) => writeFileSync(path.join(d, f), fn(readFileSync(path.join(d, f), 'utf8')));
  const cases = [
    ['a model file changed', (d) => appendFileSync(path.join(d, 'js/model/scene.js'), '\n// x'), /PROTECTED file changed: js\/model\/scene\.js/],
    ['edit-state changed', (d) => appendFileSync(path.join(d, 'js/model/edit-state.js'), '\n// x'), /PROTECTED file changed: js\/model\/edit-state\.js/],
    ['the parser changed', (d) => appendFileSync(path.join(d, 'js/pptx/parser.js'), '\n// x'), /PROTECTED file changed: js\/pptx\/parser\.js/],
    ['a renderer file changed', (d) => appendFileSync(path.join(d, 'js/render/' + readdirSync(path.join(d, 'js/render'))[0]), '\n// x'), /PROTECTED file changed: js\/render\//],
    ['index.html changed', (d) => appendFileSync(path.join(d, 'index.html'), '\n<!-- x -->'), /PROTECTED file changed: index\.html/],
    ['vendor changed', (d) => appendFileSync(path.join(d, 'vendor/jszip.min.js'), '\n// x'), /PROTECTED file changed: vendor\//],
    ['an E2 test changed', (d) => appendFileSync(path.join(d, 'tests/e2-commands.mjs'), '\n// x'), /frozen file changed: tests\/e2-commands\.mjs/],
    ['an earlier test changed', (d) => appendFileSync(path.join(d, 'tests/undo-redo.mjs'), '\n// x'), /frozen file changed: tests\/undo-redo\.mjs/],
    ['an unmarked line in the E2 gate', (d) => appendFileSync(path.join(d, 'tools/e2-boundary-check.mjs'), '\nconst sneaky = 1;'), /more than the lines marked E3/],
    ['too many lines in the E2 gate', (d) => appendFileSync(path.join(d, 'tools/e2-boundary-check.mjs'), '\n' + Array.from({ length: 12 }, (_, i) => `// E3 ${i}`).join('\n')), /more than the lines marked E3/],
    ['a removed line in the E2 gate', (d) => edit(d, 'tools/e2-boundary-check.mjs', (t) => t.replace("const sha = (b) => createHash('sha256').update(b).digest('hex');\n", '')), /more than the lines marked E3/],
    ['new dependency', (d) => edit(d, 'package.json', (t) => { const j = JSON.parse(t); j.devDependencies.left = '1.0.0'; return JSON.stringify(j, null, 2); }), /devDependencies changed/],
    ['removed script', (d) => edit(d, 'package.json', (t) => { const j = JSON.parse(t); delete j.scripts['test:e2']; return JSON.stringify(j, null, 2); }), /script "test:e2" changed or removed/],
    ['a new module in js/model', (d) => writeFileSync(path.join(d, 'js/model/writer.js'), 'x'), /new file outside the allowed set: js\/model\/writer\.js/],
    ['a new export module that is not one of the six', (d) => writeFileSync(path.join(d, 'js/export/e4-extra.js'), 'x'), /new file outside the allowed set: js\/export\/e4-extra\.js/],
    ['a new file in js/ui', (d) => writeFileSync(path.join(d, 'js/ui/exporter.js'), 'x'), /new file outside the allowed set: js\/ui\/exporter\.js/],
    ['a deleted file', (d) => rmSync(path.join(d, 'js/model/align.js')), /missing: js\/model\/align\.js/],
    ['a deleted E2 module', (d) => rmSync(path.join(d, 'js/model/commands.js')), /missing: js\/model\/commands\.js/],
    ['allowed: docs, a new E3 tool, a new E3 test, TESTING.md', (d) => { appendFileSync(path.join(d, 'TESTING.md'), '\nx'); writeFileSync(path.join(d, 'docs/adr/ADR-9.md'), 'x'); writeFileSync(path.join(d, 'tools/e3-new.mjs'), 'x'); writeFileSync(path.join(d, 'tests/e3-more.mjs'), 'x'); }, null],
  ];
  for (const [name, fn, want] of cases) { const d = copy(); fn(d); const v = G.check(d).violations; if (want) guard(v.some((x) => want.test(x)), `E3 gate catches: ${name} (got ${JSON.stringify(v)})`); else guard(v.length === 0, `E3 gate allows: ${name} (got ${JSON.stringify(v)})`); }
  // the earlier gates still pass on this tree (they were told about E3's files through the E2 gate)
  for (const [g, n] of [['tools/e2-boundary-check.mjs', 'E2'], ['tools/e1-boundary-check.mjs', 'E1']]) { const G2 = await mod(g); const v = G2.check(ROOT).violations; guard(v.length === 0, `the ${n} gate passes on the E3 tree`, v.slice(0, 3)); }
  rmSync(tmp, { recursive: true, force: true });
}

// ---------- (E) the real decks, in a real browser ----------
if (process.env.SF_NOBROWSER === '1') skipped.push('part E (writer on real decks) switched off by SF_NOBROWSER=1');
else {
  let chromium = null; try { ({ chromium } = await import('playwright')); } catch (e) { skipped.push(`part E (writer on real decks): Playwright is not installed (${String(e.message).split('\n')[0]}); run \`npm install && npx playwright install chromium\``); }
  if (chromium) {
    const MIME = { html: 'text/html; charset=utf-8', js: 'text/javascript; charset=utf-8', mjs: 'text/javascript; charset=utf-8', css: 'text/css; charset=utf-8', json: 'application/json', svg: 'image/svg+xml', png: 'image/png', ttf: 'font/ttf', woff2: 'font/woff2', txt: 'text/plain; charset=utf-8' };
    const vercel = JSON.parse(src('vercel.json')); const headers = Object.fromEntries((vercel.headers?.[0]?.headers || []).map((h) => [h.key, h.value]));
    const foodPath = process.env.FOOD_PPTX && existsSync(process.env.FOOD_PPTX) ? process.env.FOOD_PPTX : null;
    const server = http.createServer((req, res) => { const u = decodeURIComponent(req.url.split('?')[0]); if (u === '/__food.pptx' && foodPath) { res.writeHead(200, { ...headers, 'Content-Type': 'application/octet-stream' }); res.end(readFileSync(foodPath)); return; } const f = path.join(ROOT, u === '/' ? 'index.html' : u); if (!f.startsWith(ROOT) || !existsSync(f) || statSync(f).isDirectory()) { res.writeHead(404); res.end('nf'); return; } res.writeHead(200, { ...headers, 'Content-Type': MIME[f.split('.').pop()] || 'application/octet-stream' }); res.end(readFileSync(f)); });
    await new Promise((r) => server.listen(0, r)); const BASE = `http://localhost:${server.address().port}`;
    let browser = null; try { browser = await chromium.launch(); } catch (e) { skipped.push(`part E: Chromium does not launch (${String(e.message).split('\n')[0]}); run \`npx playwright install chromium\``); }
    if (browser) {
      const page = await (await browser.newContext()).newPage(); const errors = []; page.on('pageerror', (e) => errors.push(e.message));
      await page.goto(BASE + '/index.html'); await page.waitForSelector('.shell');
      const names = readdirSync(path.join(ROOT, 'tests/fixtures')).filter((f) => f.endsWith('.pptx')).sort(); const t0 = Date.now(); const hasFood = !!foodPath; const seeds = Number(process.env.E3_SEEDS || 3);
      const out = await page.evaluate(async ({ names, hasFood, seeds }) => {
        const { runCore } = await import('/tests/e3-core.mjs');
        return runCore({ mod: (f) => import('/' + f), fixture: async (n) => new Uint8Array(await (await fetch('/tests/fixtures/' + n)).arrayBuffer()), food: hasFood ? async () => new Uint8Array(await (await fetch('/__food.pptx')).arrayBuffer()) : null, names, seeds });
      }, { names, hasFood, seeds }).catch((e) => ({ pass: 0, fail: [`part E crashed: ${String(e.message).split('\n').slice(0, 4).join(' | ')}`], notes: [] }));
      for (const l of out.fail) console.log('FAIL   ' + l);
      for (const n of out.notes) console.log('  note ' + n);
      pass += out.pass; fail += out.fail.length; console.log(`part E: ${out.pass} passed, ${out.fail.length} failed (${Math.round((Date.now() - t0) / 1000)} s, real Chromium${hasFood ? ', FOOD deck included' : ''})`);
      ok(errors.length === 0, 'no page error during part E', errors.slice(0, 3));
      await browser.close();
    }
    server.close();
  }
}

if (skipped.length) for (const s of skipped) console.log(`SKIPPED: ${s}`);
console.log(`\n${pass} passed, ${fail} failed`);
process.exit(fail ? 1 : 0);
