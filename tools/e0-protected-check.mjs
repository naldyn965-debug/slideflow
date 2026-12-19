// E0 file-boundary gate (Section 9). Compares a project tree with the N6-A manifest (tools/e0-n6a-manifest.json) and fails on any change
// outside the allowed set. No dependencies, no network.   Usage (project root):  node tools/e0-protected-check.mjs [root]
//
// PROTECTED (byte-identical to N6-A): js/model/{edit-state,history,transform,native-delete,native-layers,native-duplicate,align,textbox,icons,resize-limits}.js,
//   everything under js/render/, js/ui/, js/store/, css/, vendor/, and index.html, vercel.json.
// ALLOWED: js/pptx/design.js; new js/pptx/resolver.js and js/pptx/util.js; the import lines of js/model/scene.js and js/model/resolve.js;
//   three guard lines in tests/selection.mjs; new tooling (tools/), golden / E0 tests (tests/golden/, tests/e0-*.mjs), documentation
//   (docs/, README.md, PROJECT_HANDOVER.md, TESTING.md) and package.json (scripts only; dependencies unchanged).
// Every other file of the N6-A tree is frozen too: it is not named in Section 9, so E0 does not touch it.
import { readFileSync, readdirSync, statSync, existsSync } from 'node:fs';
import { createHash } from 'node:crypto';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const sha = (buf) => createHash('sha256').update(buf).digest('hex');

export const PROTECTED_FILES = ['js/model/edit-state.js', 'js/model/history.js', 'js/model/transform.js', 'js/model/native-delete.js', 'js/model/native-layers.js',
  'js/model/native-duplicate.js', 'js/model/align.js', 'js/model/textbox.js', 'js/model/icons.js', 'js/model/resize-limits.js', 'index.html', 'vercel.json'];
export const PROTECTED_DIRS = ['js/render/', 'js/ui/', 'js/store/', 'css/', 'vendor/'];
const ALLOWED_WHOLE = new Set(['js/pptx/design.js', 'README.md', 'PROJECT_HANDOVER.md', 'TESTING.md']); // may differ from N6-A
const ALLOWED_LINES = new Set(['js/model/scene.js', 'js/model/resolve.js', 'tests/selection.mjs']);       // only specific lines may differ
const ALLOWED_NEW = [/^js\/pptx\/(resolver|util)\.js$/, /^tools\//, /^tests\/golden\//, /^tests\/e0-[^/]+\.mjs$/, /^docs\//];
const SKIP = /^(\.git|node_modules|\.github|\.vercel|\.firebase)(\/|$)/;

const walk = (root, rel = '') => readdirSync(path.join(root, rel)).flatMap((f) => {
  const r = rel ? `${rel}/${f}` : f;
  if (SKIP.test(r)) return [];
  return statSync(path.join(root, r)).isDirectory() ? walk(root, r) : [r];
});
const isProtected = (p) => PROTECTED_FILES.includes(p) || PROTECTED_DIRS.some((d) => p.startsWith(d));
const lineHashes = (text) => text.split('\n').map((l) => sha(Buffer.from(l, 'utf8')));
const multiset = (a) => { const m = new Map(); for (const x of a) m.set(x, (m.get(x) || 0) + 1); return m; };
const minus = (a, b) => { const mb = multiset(b); const out = []; for (const x of a) { const n = mb.get(x) || 0; if (n) mb.set(x, n - 1); else out.push(x); } return out; };

/** Returns { violations: string[], notes: string[], checked: number }. */
export function check(root = path.resolve(HERE, '..'), manifestPath = path.join(HERE, 'e0-n6a-manifest.json')) {
  const M = JSON.parse(readFileSync(manifestPath, 'utf8'));
  const violations = []; const notes = []; let checked = 0;
  const now = walk(root);
  const nowSet = new Set(now);

  for (const [p, h] of Object.entries(M.files)) {
    checked++;
    if (!nowSet.has(p)) { violations.push(`missing: ${p} (a file of the N6-A tree was removed)`); continue; }
    const buf = readFileSync(path.join(root, p));
    if (sha(buf) === h) continue;
    if (isProtected(p)) { violations.push(`PROTECTED file changed: ${p}`); continue; }
    if (ALLOWED_WHOLE.has(p)) { notes.push(`changed (allowed): ${p}`); continue; }
    if (p === 'package.json') {
      const cur = JSON.parse(buf.toString('utf8'));
      for (const k of ['dependencies', 'devDependencies']) if (JSON.stringify(cur[k] || {}) !== JSON.stringify(M.package[k] || {})) violations.push(`package.json: ${k} changed (E0 adds no dependency)`);
      for (const [k, v] of Object.entries(M.package.scripts || {})) if ((cur.scripts || {})[k] !== v) violations.push(`package.json: script "${k}" changed or removed`);
      notes.push('changed (allowed): package.json (scripts added, dependencies unchanged)');
      continue;
    }
    if (ALLOWED_LINES.has(p)) {
      const orig = M.lines[p]; const cur = lineHashes(buf.toString('utf8'));
      const added = minus(cur, orig); const removed = minus(orig, cur);
      const curLines = buf.toString('utf8').split('\n'); const curByHash = new Map(curLines.map((l) => [sha(Buffer.from(l, 'utf8')), l]));
      if (p === 'tests/selection.mjs') {
        // exactly the three guard lines, each equal to an N6-A line plus the two new module paths in the file list
        const EXTRA = ", 'js/pptx/resolver.js', 'js/pptx/util.js'";
        const back = added.map((h) => sha(Buffer.from(curByHash.get(h).split(EXTRA).join(''), 'utf8')));
        const okLines = added.length === 3 && removed.length === 3 && added.every((h) => curByHash.get(h).includes(EXTRA)) && minus(removed, back).length === 0;
        if (!okLines) violations.push(`${p}: more than the three guard lines changed (added ${added.length}, removed ${removed.length})`);
        else notes.push(`${p}: exactly three guard lines changed`);
      } else {
        const importHashes = new Set(M.importLines[p]);
        const nonImportAdded = added.filter((h) => !curByHash.get(h).startsWith('import '));
        const nonImportRemoved = removed.filter((h) => !importHashes.has(h));
        if (nonImportAdded.length || nonImportRemoved.length) violations.push(`${p}: a line other than the import lines changed`);
        else notes.push(`${p}: only import lines changed (${removed.length} removed, ${added.length} added)`);
      }
      continue;
    }
    violations.push(`frozen file changed: ${p} (not named in Section 9)`);
  }

  for (const p of now) {
    if (M.files[p] !== undefined) continue;
    if (p === 'package-lock.json') continue; // created by npm install, not part of the tree
    if (!ALLOWED_NEW.some((re) => re.test(p))) violations.push(`new file outside the allowed set: ${p}`);
  }
  return { violations, notes, checked };
}

if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const root = path.resolve(process.argv[2] || path.join(HERE, '..'));
  if (!existsSync(path.join(root, 'index.html'))) { console.error(`not a project root: ${root}`); process.exit(2); }
  const r = check(root);
  for (const n of r.notes) console.log('  ok   ' + n);
  for (const v of r.violations) console.log('FAIL   ' + v);
  console.log(`\n${r.checked} N6-A files compared, ${r.violations.length} violation(s)`);
  process.exit(r.violations.length ? 1 : 0);
}
