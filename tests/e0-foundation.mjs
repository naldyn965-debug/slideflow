// E0 foundation test. Node only (no browser). Parts: (A) file-boundary gate and its self-tests, (B) static module guards,
// (C) design.js export compatibility, (D) golden equivalence with the N6-A design.js on every deck (needs a DOM: jsdom, see tests/harness.mjs).
// Run: node tests/e0-foundation.mjs      (FOOD_PPTX=/path/FOOD.pptx adds the FOOD deck)
import { readFileSync, readdirSync, existsSync, mkdtempSync, mkdirSync, cpSync, writeFileSync, appendFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { createHash } from 'node:crypto';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { check } from '../tools/e0-protected-check.mjs';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
let pass = 0; let fail = 0; const skipped = [];
const ok = (c, m) => { if (c) pass++; else { fail++; console.log(`FAIL   ${m}`); } };
const src = (f) => readFileSync(path.join(ROOT, f), 'utf8');
const M = JSON.parse(src('tools/e0-n6a-manifest.json'));

// ---------- (A) boundary gate ----------
{
  // From E1 on, the tree is no longer the E0 tree: the files E1 may change or add (tools/e1-boundary-check.mjs, which has its own gate and test) are not counted against the E0 boundary.
  const e1 = existsSync(path.join(ROOT, 'tools/e1-boundary-check.mjs')) ? await import(pathToFileURL(path.join(ROOT, 'tools/e1-boundary-check.mjs'))) : null;
  const e1Owns = (v) => { if (!e1) return false; const f = v.slice(v.lastIndexOf(': ') + 2).replace(/ \(.*$/, ''); return e1.E1_CHANGED.includes(f) || e1.E1_NEW_OK.some((re) => re.test(f)) || e1.ownsLater(f); }; // E2: and what the phase after E1 owns
  const fromE0 = (c) => c.violations.filter((v) => !e1Owns(v));
  const r = check(ROOT); const base = new Set(fromE0(r));
  ok(base.size === 0, `tree respects Section 9: ${[...base].join(' | ')}`);
  ok(r.checked === M.fileCount && M.fileCount === 238, 'the manifest covers the 238 files of the N6-A tree');
  ok(M.treeManifest === 'ee8989fc4e950162da6c2983d8336f8a80e7a5e53de7cb9526de8d892fad09a9', 'manifest identity equals the N6-A tree manifest pinned in baseline.yml');

  // self-tests: the gate must bite. Each case edits a throw-away copy and expects a specific violation (or none).
  const tmp = mkdtempSync(path.join(tmpdir(), 'e0-gate-'));
  const copy = () => { const d = mkdtempSync(path.join(tmp, 'c-')); for (const f of readdirSync(ROOT)) if (!['node_modules', '.git', '.github'].includes(f)) cpSync(path.join(ROOT, f), path.join(d, f), { recursive: true }); return d; };
  const cases = [
    ['protected model file', (d) => appendFileSync(path.join(d, 'js/model/transform.js'), '\n// x'), /PROTECTED file changed: js\/model\/transform\.js/],
    ['protected history.js', (d) => appendFileSync(path.join(d, 'js/model/history.js'), '\n// x'), /PROTECTED file changed: js\/model\/history\.js/],
    ['file under js/ui', (d) => appendFileSync(path.join(d, 'js/ui/rendered.js'), '\n// x'), /PROTECTED file changed: js\/ui\/rendered\.js/],
    ['new file under js/store', (d) => { mkdirSync(path.join(d, 'js/store'), { recursive: true }); writeFileSync(path.join(d, 'js/store/x.js'), ''); }, /new file outside the allowed set: js\/store\/x\.js/],
    ['css', (d) => appendFileSync(path.join(d, 'css/styles.css'), '\n/* x */'), /PROTECTED file changed: css\//],
    ['index.html', (d) => appendFileSync(path.join(d, 'index.html'), '\n<!-- x -->'), /PROTECTED file changed: index\.html/],
    ['vercel.json', (d) => appendFileSync(path.join(d, 'vercel.json'), '\n'), /PROTECTED file changed: vercel\.json/],
    ['vendor', (d) => appendFileSync(path.join(d, 'vendor/jszip.min.js'), '\n// x'), /PROTECTED file changed: vendor\//],
    ['frozen unlisted file', (d) => appendFileSync(path.join(d, 'js/pptx/parser.js'), '\n// x'), /frozen file changed: js\/pptx\/parser\.js/],
    ['scene.js logic line', (d) => appendFileSync(path.join(d, 'js/model/scene.js'), '\nconst x = 1;'), /scene\.js: a line other than the import lines changed/],
    ['resolve.js logic line', (d) => { const f = path.join(d, 'js/model/resolve.js'); writeFileSync(f, readFileSync(f, 'utf8').replace('export ', 'export  ')); }, /resolve\.js: a line other than the import lines changed/],
    ['selection.mjs fourth line', (d) => appendFileSync(path.join(d, 'tests/selection.mjs'), "\nok(true, 'x');"), /selection\.mjs: more than the three guard lines changed/],
    ['new file in js/ui', (d) => writeFileSync(path.join(d, 'js/ui/new.js'), ''), /new file outside the allowed set: js\/ui\/new\.js/],
    ['new file in js/model', (d) => writeFileSync(path.join(d, 'js/model/new.js'), ''), /new file outside the allowed set: js\/model\/new\.js/],
    ['new dependency', (d) => { const f = path.join(d, 'package.json'); const j = JSON.parse(readFileSync(f, 'utf8')); j.devDependencies.left = '1.0.0'; writeFileSync(f, JSON.stringify(j, null, 2)); }, /devDependencies changed/],
    ['removed script', (d) => { const f = path.join(d, 'package.json'); const j = JSON.parse(readFileSync(f, 'utf8')); delete j.scripts[Object.keys(j.scripts)[0]]; writeFileSync(f, JSON.stringify(j, null, 2)); }, /script ".*" changed or removed/],
    ['deleted file', (d) => rmSync(path.join(d, 'js/model/align.js')), /missing: js\/model\/align\.js/],
    ['allowed: docs and new tool', (d) => { appendFileSync(path.join(d, 'TESTING.md'), '\nx'); writeFileSync(path.join(d, 'docs/adr/ADR-9.md'), 'x'); writeFileSync(path.join(d, 'tools/new-tool.mjs'), 'x'); }, null],
  ];
  for (const [name, edit, want] of cases) {
    const d = copy(); edit(d);
    const r2 = { violations: fromE0(check(d)).filter((v) => !base.has(v)) };
    if (want) ok(r2.violations.some((v) => want.test(v)), `gate catches: ${name} (got ${JSON.stringify(r2.violations)})`);
    else ok(r2.violations.length === 0, `gate allows: ${name} (got ${JSON.stringify(r2.violations)})`);
  }
  rmSync(tmp, { recursive: true, force: true });
}

// ---------- (B) static module guards ----------
{
  const util = src('js/pptx/util.js'); const res = src('js/pptx/resolver.js'); const design = src('js/pptx/design.js');
  const bare = (t) => t.replace(/\/\/.*$/gm, '').replace(/'(?:[^'\\\n]|\\.)*'/g, "''").replace(/`(?:[^`\\]|\\.)*`/g, '``');
  const importsOf = (t) => [...t.matchAll(/^import .* from '([^']+)';/gm)].map((m) => m[1]);
  ok(importsOf(util).length === 0 && !/\bimport\s*\(/.test(util), 'util.js has no imports');
  ok(!/\b(document|window|localStorage|sessionStorage|fetch|XMLHttpRequest|DOMParser|indexedDB|firebase)\b/.test(bare(util)), 'util.js touches no DOM, storage or network');
  ok(!/\b(document|window|localStorage|sessionStorage|fetch|XMLHttpRequest|DOMParser|indexedDB|firebase)\b/.test(bare(res)), 'resolver.js touches no DOM globals, storage or network');
  ok(JSON.stringify(importsOf(res).sort()) === JSON.stringify(['./parser.js', './util.js']), 'resolver.js imports only parser.js and util.js');
  ok(JSON.stringify(importsOf(design).sort()) === JSON.stringify(['./parser.js', './resolver.js', './util.js']), 'design.js imports parser.js, resolver.js and util.js (and nothing imports design.js from them: no cycle)');
  ok(!/design\.js/.test(util.replace(/\/\/.*$/gm, '')) && !/design\.js/.test(res.replace(/\/\/.*$/gm, '')), 'util.js and resolver.js do not import design.js');
  ok(!/\b(setStyle|commitStyle|effectiveStyle|stylesForSlide|discardStyle)\b/.test(util + res), 'util.js and resolver.js do not use the style API (same rule as design.js)');
  const sceneImp = [...src('js/model/scene.js').matchAll(/^import \{([^}]*)\} from '\.\.\/pptx\/(design|resolver|util)\.js';/gm)].map((m) => `${m[2]}:${m[1].split(',').map((s) => s.trim()).sort().join(',')}`).sort();
  ok(JSON.stringify(sceneImp) === JSON.stringify(['design:loadLayout,loadMaster', 'resolver:clrMapOf,hidesMasterShapes,phShape', 'util:DEFAULT_CLRMAP,EMPTY_THEME']), `scene.js imports (${sceneImp.join(' ')})`);
  const resImp = [...src('js/model/resolve.js').matchAll(/^import \{([^}]*)\} from '\.\.\/pptx\/(design|resolver|util)\.js';/gm)].map((m) => `${m[2]}:${m[1].split(',').map((s) => s.trim()).sort().join(',')}`).sort();
  ok(JSON.stringify(resImp) === JSON.stringify(['resolver:alignOf,runStyle', 'util:RTL']), `resolve.js imports (${resImp.join(' ')})`);
  ok(readdirSync(path.join(ROOT, 'js')).length > 0 && !/pptx\/(resolver|util)\.js/.test(Object.keys(M.files).join('\n')), 'util.js and resolver.js are new modules (not in the N6-A tree)');
  // the new modules are listed in the protected style guards of selection.mjs (three guard lines)
  ok((src('tests/selection.mjs').match(/'js\/pptx\/resolver\.js', 'js\/pptx\/util\.js'/g) || []).length === 3, 'the three style-API guards in selection.mjs list resolver.js and util.js');

  // no logic was edited: the code lines of design.js + util.js + resolver.js equal those of the N6-A design.js (comments, blanks, imports and re-exports excluded)
  const ref = readFileSync(path.join(ROOT, 'tests/golden/ref/design.n6a.js'), 'utf8');
  const code = (t) => t.split('\n').map((l) => l.replace(/^export (?!\{)/, '').trimEnd()).filter((l) => l.trim() && !l.trim().startsWith('//') && !l.startsWith('import ') && !/^export \{.*\} from /.test(l));
  const ms = (a) => { const m = new Map(); for (const x of a) m.set(x, (m.get(x) || 0) + 1); return m; };
  const diff = (a, b) => { const mb = ms(b); const out = []; for (const x of a) { const n = mb.get(x) || 0; if (n) mb.set(x, n - 1); else out.push(x); } return out; };
  const after = [...code(design), ...code(util), ...code(res)]; const before = code(ref);
  ok(diff(after, before).length === 0 && diff(before, after).length === 0, `code lines moved unchanged (differences: ${diff(after, before).slice(0, 2).join(' || ')} / ${diff(before, after).slice(0, 2).join(' || ')})`);
  // the reference is the N6-A design.js (hash of the original with its import path restored)
  const restored = ref.split('\n').slice(1).join('\n').replace("from '../../../js/pptx/parser.js';", "from './parser.js';");
  ok(createHash('sha256').update(restored).digest('hex') === M.files['js/pptx/design.js'], 'tests/golden/ref/design.n6a.js is the N6-A design.js');
}

// ---------- (C) export compatibility ----------
let current; let reference;
{
  const NAMES = ['CLASSES', 'DEFAULT_CLRMAP', 'DESIGN_VERSION', 'EMPTY_THEME', 'RTL', 'alignOf', 'clrMapOf', 'colorOf', 'contrast', 'extractDesign', 'fillOf', 'fontName',
    'hidesMasterShapes', 'loadLayout', 'loadMaster', 'phShape', 'readBg', 'readTheme', 'runStyle', 'sizeFloors', 'sizeScale'];
  current = await import(pathToFileURL(path.join(ROOT, 'js/pptx/design.js')));
  reference = await import(pathToFileURL(path.join(ROOT, 'tests/golden/ref/design.n6a.js')));
  ok(JSON.stringify(Object.keys(current).sort()) === JSON.stringify(NAMES), 'design.js exports exactly the 21 names it exported in N6-A');
  ok(JSON.stringify(Object.keys(reference).sort()) === JSON.stringify(NAMES), 'the reference exports the same 21 names');
  ok(NAMES.every((n) => typeof current[n] === typeof reference[n]), 'every export has the same type as in N6-A');
  const util = await import(pathToFileURL(path.join(ROOT, 'js/pptx/util.js'))); const res = await import(pathToFileURL(path.join(ROOT, 'js/pptx/resolver.js')));
  ok(['DEFAULT_CLRMAP', 'RTL', 'EMPTY_THEME', 'CLASSES', 'sizeScale', 'sizeFloors', 'contrast'].every((n) => current[n] === util[n]), 'design.js re-exports the util.js values (same objects)');
  ok(['clrMapOf', 'hidesMasterShapes', 'colorOf', 'readTheme', 'fillOf', 'readBg', 'phShape', 'fontName', 'runStyle', 'alignOf'].every((n) => current[n] === res[n]), 'design.js re-exports the resolver.js functions (same functions)');
  ok(JSON.stringify([current.DESIGN_VERSION, current.DEFAULT_CLRMAP, current.EMPTY_THEME, current.CLASSES, String(current.RTL)]) === JSON.stringify([reference.DESIGN_VERSION, reference.DEFAULT_CLRMAP, reference.EMPTY_THEME, reference.CLASSES, String(reference.RTL)]), 'constants equal N6-A');
  const sizes = [[12192000, 6858000], [9144000, 6858000], [18288000, 10287000], [4000000, 9000000], [0, 5], [30000000, 1000000]];
  ok(sizes.every(([w, h]) => JSON.stringify(current.sizeScale(w, h)) === JSON.stringify(reference.sizeScale(w, h)) && JSON.stringify(current.sizeFloors(w, h)) === JSON.stringify(reference.sizeFloors(w, h))), 'sizeScale / sizeFloors equal N6-A on six slide sizes');
  const pairs = [['FFFFFF', '000000'], ['336699', 'FFCC00'], ['777777', '888888'], ['0A0A0A', 'F5F5F5']];
  ok(pairs.every(([a, b]) => current.contrast(a, b) === reference.contrast(a, b)), 'contrast equals N6-A');
  ok(['+mj-lt', '+mn-ea', '+mn-cs', 'Arial', null].every((f) => current.fontName(f, { fonts: { major: { latin: 'A', ea: 'B', cs: 'C' }, minor: { latin: 'D', ea: 'E', cs: 'F' } } }) === reference.fontName(f, { fonts: { major: { latin: 'A', ea: 'B', cs: 'C' }, minor: { latin: 'D', ea: 'E', cs: 'F' } } })), 'fontName equals N6-A');
}

// ---------- (D) golden equivalence on every deck ----------
{
  if (!globalThis.DOMParser) { try { await import('./harness.mjs'); } catch (e) { skipped.push(`part D (design equivalence on real decks): no DOM available (${String(e.message).split('\n')[0]}); run \`npm i\` first`); } }
  if (globalThis.DOMParser && globalThis.JSZip) {
    const { parsePptx } = await import(pathToFileURL(path.join(ROOT, 'js/pptx/parser.js')));
    const dirs = ['tests/fixtures', 'tests/real'].map((d) => path.join(ROOT, d)).filter(existsSync);
    const decks = dirs.flatMap((d) => readdirSync(d).filter((f) => f.endsWith('.pptx')).sort().map((f) => path.join(d, f)));
    if (process.env.FOOD_PPTX && existsSync(process.env.FOOD_PPTX)) decks.push(process.env.FOOD_PPTX);
    else skipped.push('FOOD deck not set (FOOD_PPTX): the FOOD equivalence check was not run');
    const norm = (d) => JSON.stringify(d, (k, v) => (k === 'analyzedAt' ? undefined : v));
    let compared = 0; let bothRejected = 0;
    for (const f of decks) {
      const buf = new Uint8Array(readFileSync(f));
      const run = async (mod) => { try { return norm(await mod.extractDesign(await parsePptx(buf))); } catch (e) { return `ERROR:${e && e.code || ''}:${String(e && e.message || e).slice(0, 80)}`; } };
      const a = await run(reference); const b = await run(current);
      ok(a === b, `design of ${path.basename(f)} equals N6-A`);
      if (a.startsWith('ERROR:')) bothRejected++; else compared++;
    }
    ok(compared >= 50, `at least 50 decks analysed (got ${compared}; ${bothRejected} rejected identically by both)`);
  }
}

if (skipped.length) for (const s of skipped) console.log(`SKIPPED: ${s}`);
console.log(`\n${pass} passed, ${fail} failed`);
process.exit(fail ? 1 : 0);
