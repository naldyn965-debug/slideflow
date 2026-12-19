// E2 file-boundary gate. Compares a project tree with the E1 tree (tools/e2-e1-manifest.json: sha256 of its 260 files) and fails on any change outside what E2 needs.
// No dependencies, no network.   Usage (project root):  node tools/e2-boundary-check.mjs [root]
//
// The E2 work order, the roadmap and the E2 file boundary were not available to the author, so the boundary is the E1 one narrowed to what commands, patches and the journal need:
//   CHANGED, within limits:  js/model/edit-state.js (ONLY added lines, every one marked E2: two new methods, contentSnapshot and applyContent; nothing removed or changed), tools/e1-boundary-check.mjs and
//                            tests/e0-foundation.mjs (a few lines marked E2: the earlier gates must not count what E2 owns), tests/undo-redo.mjs, tests/elements.mjs, tests/native-delete.mjs (one to three lines each, marked E2:
//                            assertions that pin an import list, the API or a source line that E1 / N6-A changed on purpose and that were never updated, because those browser suites could not be run;
//                            see docs/PHASE-E2-COMMANDS-PATCHES.md, "Existing tests that were already failing"), package.json (scripts only), README.md, PROJECT_HANDOVER.md, TESTING.md, docs/adr/README.md.
//   NEW:                     js/model/{patch,command-registry,command-set,commands}.js, tests/e2-*.mjs, tools/e2-*, docs/.
//   Everything else of the E1 tree (history.js, effective.js, identity.js, scene.js, resolve.js, parser.js, all of js/render, js/ui, js/store, css, vendor, index.html, vercel.json, the other tests ...) is byte-identical.
import { readFileSync, readdirSync, statSync, existsSync } from 'node:fs';
import { createHash } from 'node:crypto';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const sha = (b) => createHash('sha256').update(b).digest('hex');

/** The files of the E1 tree that E2 may change (the gates of E0 and E1 read this list through tools/e1-boundary-check.mjs). */
export const E2_CHANGED = ['js/model/edit-state.js', 'tools/e1-boundary-check.mjs', 'tests/e0-foundation.mjs', 'tests/undo-redo.mjs', 'tests/elements.mjs', 'tests/native-delete.mjs', 'package.json', 'README.md', 'PROJECT_HANDOVER.md', 'TESTING.md', 'docs/adr/README.md'];
const WHOLE = new Set(['README.md', 'PROJECT_HANDOVER.md', 'TESTING.md', 'docs/adr/README.md']);
export const E2_NEW_OK = [/^js\/model\/(patch|command-registry|command-set|commands)\.js$/, /^tests\/e2-[^/]+\.mjs$/, /^tools\/e2-/, /^docs\//];
const SKIP = /^(\.git|node_modules|\.github|\.vercel|\.firebase)(\/|$)/;
const LIMITS = { 'js/model/edit-state.js': { added: 24, removed: 0 }, 'tools/e1-boundary-check.mjs': { added: 12, removed: 5 }, 'tests/e0-foundation.mjs': { added: 4, removed: 2 }, 'tests/undo-redo.mjs': { added: 4, removed: 3 }, 'tests/elements.mjs': { added: 2, removed: 2 }, 'tests/native-delete.mjs': { added: 2, removed: 2 } };
/** The files E2 may change in a few lines marked E2 (the E1 gate asks `limitedProblem` before it lets a later phase's change of one of them pass). */
export const LIMITED = Object.keys(LIMITS);

const E3 = existsSync(new URL('./e3-boundary-check.mjs', import.meta.url)) ? await import(new URL('./e3-boundary-check.mjs', import.meta.url).href) : null; // E3: the gate of the phase after this one says which files it owns
if (E3) { for (const f of E3.E3_CHANGED) if (!E2_CHANGED.includes(f)) E2_CHANGED.push(f); E2_NEW_OK.push(...E3.E3_NEW_OK); } // E3: they are not counted against the E2 boundary (the earlier gates read these lists too)
const walk = (root, rel = '') => readdirSync(path.join(root, rel)).flatMap((f) => { const r = rel ? `${rel}/${f}` : f; if (SKIP.test(r)) return []; return statSync(path.join(root, r)).isDirectory() ? walk(root, r) : [r]; });
const lineH = (t) => t.split('\n').map((l) => sha(Buffer.from(l, 'utf8')));
const minus = (a, b) => { const m = new Map(); for (const x of b) m.set(x, (m.get(x) || 0) + 1); const out = []; for (const x of a) { const n = m.get(x) || 0; if (n) m.set(x, n - 1); else out.push(x); } return out; };

/** null when the only changes of `text` (the content of file `p`) against the E1 version are lines marked E2 and within the limit; else a sentence. */
export function limitedProblem(p, text, M = JSON.parse(readFileSync(path.join(HERE, 'e2-e1-manifest.json'), 'utf8'))) {
  const cur = lineH(text); const orig = M.lines[p]; const byHash = new Map(text.split('\n').map((l) => [sha(Buffer.from(l, 'utf8')), l])); const lim = LIMITS[p];
  const added = minus(cur, orig); const removed = minus(orig, cur); const bad = added.filter((x) => !/\bE2\b/.test(byHash.get(x)));
  return bad.length || added.length > lim.added || removed.length > lim.removed ? `${p}: more than the lines marked E2 changed (added ${added.length}, removed ${removed.length}${bad.length ? ', e.g. ' + byHash.get(bad[0]).slice(0, 70) : ''})` : null;
}

/** Returns { violations, notes, checked }. */
export function check(root = path.resolve(HERE, '..'), manifestPath = path.join(HERE, 'e2-e1-manifest.json')) {
  const M = JSON.parse(readFileSync(manifestPath, 'utf8')); const violations = []; const notes = []; let checked = 0;
  const now = walk(root); const nowSet = new Set(now);
  for (const [p, h] of Object.entries(M.files)) {
    checked++;
    if (!nowSet.has(p)) { violations.push(`missing: ${p} (a file of the E1 tree was removed)`); continue; }
    const buf = readFileSync(path.join(root, p)); if (sha(buf) === h) continue;
    if (WHOLE.has(p)) { notes.push(`changed (allowed): ${p}`); continue; }
    if (p === 'package.json') {
      const cur = JSON.parse(buf.toString('utf8'));
      for (const k of ['dependencies', 'devDependencies']) if (JSON.stringify(cur[k] || {}) !== JSON.stringify(M.package[k] || {})) violations.push(`package.json: ${k} changed (E2 adds no dependency)`);
      for (const [k, v] of Object.entries(M.package.scripts || {})) if ((cur.scripts || {})[k] !== v) violations.push(`package.json: script "${k}" changed or removed`);
      notes.push('changed (allowed): package.json (scripts added, dependencies unchanged)'); continue;
    }
    if (LIMITS[p]) {
      const bad = limitedProblem(p, buf.toString('utf8'), M);
      if (bad) violations.push(bad); else { const text = buf.toString('utf8'); const a = minus(lineH(text), M.lines[p]).length; const r = minus(M.lines[p], lineH(text)).length; notes.push(`${p}: only lines marked E2 changed (${r} replaced, ${a} written)`); }
      continue;
    }
    violations.push(`${/^(js\/(render|ui|store)\/|css\/|vendor\/)/.test(p) || ['index.html', 'vercel.json'].includes(p) ? 'PROTECTED' : 'frozen'} file changed: ${p}`);
  }
  for (const p of now) { if (M.files[p] !== undefined || p === 'package-lock.json') continue; if (!E2_NEW_OK.some((re) => re.test(p))) violations.push(`new file outside the allowed set: ${p}`); }
  return { violations, notes, checked };
}

if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const root = path.resolve(process.argv[2] || path.join(HERE, '..'));
  if (!existsSync(path.join(root, 'index.html'))) { console.error(`not a project root: ${root}`); process.exit(2); }
  const r = check(root); for (const n of r.notes) console.log('  ok   ' + n); for (const v of r.violations) console.log('FAIL   ' + v);
  console.log(`\n${r.checked} E1 files compared, ${r.violations.length} violation(s)`); process.exit(r.violations.length ? 1 : 0);
}
