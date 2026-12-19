// E1 file-boundary gate. Compares a project tree with the E0 tree (tools/e1-e0-manifest.json: sha256 of its 252 files) and fails on any change outside what E1 needs.
// No dependencies, no network.   Usage (project root):  node tools/e1-boundary-check.mjs [root]
//
// The E1 work order was not available to the author, so the boundary is the E0 one narrowed to what identity and the effective state need:
//   CHANGED, within limits:  js/model/edit-state.js (only the lines of the id ledger: 5 N6-A lines replaced / added around makeAdded, the copy path and the API), tests/native-layers.mjs (ONE line:
//                            the setup that asserted an id is reissued after a removal), package.json (scripts only), tests/e0-foundation.mjs (its gate reads the E1 boundary too), README.md,
//                            PROJECT_HANDOVER.md, TESTING.md, docs/adr/README.md.
//   NEW:                     js/model/identity.js, js/model/effective.js, tests/e1-*.mjs, tools/, docs/.
//   Everything else of the E0 tree (every protected file of E0 except edit-state.js, js/render, js/ui, js/store, css, vendor, index.html, vercel.json, scene.js, resolve.js, parser.js ...) is byte-identical.
import { readFileSync, readdirSync, statSync, existsSync } from 'node:fs';
import { createHash } from 'node:crypto';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url'; // E2

const HERE = path.dirname(fileURLToPath(import.meta.url));
const sha = (b) => createHash('sha256').update(b).digest('hex');
const E2 = existsSync(path.join(HERE, 'e2-boundary-check.mjs')) ? await import(pathToFileURL(path.join(HERE, 'e2-boundary-check.mjs')).href) : null; // E2: the gate of the phase after this one says which files it owns; they are not counted against the E1 boundary
/** E2: whether a LATER phase's gate owns this file (a file it may change or add). */
export const ownsLater = (f) => !!E2 && (E2.E2_CHANGED.includes(f) || E2.E2_NEW_OK.some((re) => re.test(f))); // E2

/** The files of the E0 tree that E1 may change (the gate of E0 reads this list: tests/e0-foundation.mjs). */
export const E1_CHANGED = ['js/model/edit-state.js', 'tests/native-layers.mjs', 'tests/e0-foundation.mjs', 'package.json', 'README.md', 'PROJECT_HANDOVER.md', 'TESTING.md', 'docs/adr/README.md'];
const WHOLE = new Set(['tests/e0-foundation.mjs', 'README.md', 'PROJECT_HANDOVER.md', 'TESTING.md', 'docs/adr/README.md']);
export const E1_NEW_OK = [/^js\/model\/(identity|effective)\.js$/, /^tools\//, /^tests\/e1-[^/]+\.mjs$/, /^docs\//];
const SKIP = /^(\.git|node_modules|\.github|\.vercel|\.firebase)(\/|$)/;
const LEDGER = /(E1|ledger|Ledger|wasIssued|idLedger|parseId)/;

const walk = (root, rel = '') => readdirSync(path.join(root, rel)).flatMap((f) => { const r = rel ? `${rel}/${f}` : f; if (SKIP.test(r)) return []; return statSync(path.join(root, r)).isDirectory() ? walk(root, r) : [r]; });
const lineH = (t) => t.split('\n').map((l) => sha(Buffer.from(l, 'utf8')));
const minus = (a, b) => { const m = new Map(); for (const x of b) m.set(x, (m.get(x) || 0) + 1); const out = []; for (const x of a) { const n = m.get(x) || 0; if (n) m.set(x, n - 1); else out.push(x); } return out; };

/** Returns { violations, notes, checked }. */
export function check(root = path.resolve(HERE, '..'), manifestPath = path.join(HERE, 'e1-e0-manifest.json')) {
  const M = JSON.parse(readFileSync(manifestPath, 'utf8')); const violations = []; const notes = []; let checked = 0;
  const now = walk(root); const nowSet = new Set(now);
  for (const [p, h] of Object.entries(M.files)) {
    checked++;
    if (!nowSet.has(p)) { violations.push(`missing: ${p} (a file of the E0 tree was removed)`); continue; }
    const buf = readFileSync(path.join(root, p)); if (sha(buf) === h) continue;
    if (WHOLE.has(p)) { notes.push(`changed (allowed): ${p}`); continue; }
    if (p === 'package.json') {
      const cur = JSON.parse(buf.toString('utf8'));
      for (const k of ['dependencies', 'devDependencies']) if (JSON.stringify(cur[k] || {}) !== JSON.stringify(M.package[k] || {})) violations.push(`package.json: ${k} changed (E1 adds no dependency)`);
      for (const [k, v] of Object.entries(M.package.scripts || {})) if ((cur.scripts || {})[k] !== v) violations.push(`package.json: script "${k}" changed or removed`);
      notes.push('changed (allowed): package.json (scripts added, dependencies unchanged)'); continue;
    }
    if (p === 'js/model/edit-state.js' || p === 'tests/native-layers.mjs') {
      const text = buf.toString('utf8'); const cur = lineH(text); const orig = M.lines[p]; const byHash = new Map(text.split('\n').map((l) => [sha(Buffer.from(l, 'utf8')), l]));
      const added = minus(cur, orig).filter((x) => !(E2 && /\bE2\b/.test(byHash.get(x)))); const removed = minus(orig, cur); // E2: the lines of the later phase (marked E2) are checked by its own gate
      if (p === 'js/model/edit-state.js') {
        const bad = added.filter((x) => !LEDGER.test(byHash.get(x)));
        if (bad.length || added.length > 14 || removed.length > 6) violations.push(`${p}: more than the id-ledger lines changed (added ${added.length}, removed ${removed.length}${bad.length ? ', e.g. ' + byHash.get(bad[0]).slice(0, 70) : ''})`);
        else notes.push(`${p}: only the id-ledger lines changed (${removed.length} replaced, ${added.length} written)`);
      } else if (added.length === 1 && removed.length === 1 && /E1/.test(byHash.get(added[0]))) notes.push(`${p}: exactly one line changed (the id-reuse setup)`);
      else violations.push(`${p}: more than the one setup line changed (added ${added.length}, removed ${removed.length})`);
      continue;
    }
    if (E2 && E2.LIMITED.includes(p) && E2.limitedProblem(p, buf.toString('utf8')) === null) { notes.push(`${p}: only lines marked E2 changed (checked by the E2 gate)`); continue; } // E2
    violations.push(`${/^(js\/(render|ui|store)\/|css\/|vendor\/)/.test(p) || ['index.html', 'vercel.json'].includes(p) ? 'PROTECTED' : 'frozen'} file changed: ${p}`);
  }
  for (const p of now) { if (M.files[p] !== undefined || p === 'package-lock.json') continue; if (!E1_NEW_OK.some((re) => re.test(p)) && !ownsLater(p)) violations.push(`new file outside the allowed set: ${p}`); } // E2
  return { violations, notes, checked };
}

if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const root = path.resolve(process.argv[2] || path.join(HERE, '..'));
  if (!existsSync(path.join(root, 'index.html'))) { console.error(`not a project root: ${root}`); process.exit(2); }
  const r = check(root); for (const n of r.notes) console.log('  ok   ' + n); for (const v of r.violations) console.log('FAIL   ' + v);
  console.log(`\n${r.checked} E0 files compared, ${r.violations.length} violation(s)`); process.exit(r.violations.length ? 1 : 0);
}
