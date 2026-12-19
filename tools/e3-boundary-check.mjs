// E3 file-boundary gate. Compares a project tree with the E2 tree (tools/e3-e2-manifest.json: sha256 of its files) and fails on any change outside what E3 needs.
// No dependencies, no network.   Usage (project root):  node tools/e3-boundary-check.mjs [root]
//
// The E3 work order and the roadmap were not available to the author, so the boundary is the E2 one narrowed to what a writer and its validation need:
//   NEW:      js/export/*.js (the writer: xml, ops, package, writer, validate, safe), tests/e3-*.mjs, tools/e3-*, docs/.
//   CHANGED:  tools/e2-boundary-check.mjs (ONLY a few added lines, every one marked E3: it passes the E3 gate's file lists on to the earlier gates), package.json (scripts only; no dependency),
//             README.md, PROJECT_HANDOVER.md, TESTING.md, docs/adr/README.md (documentation).
//   Everything else of the E2 tree (js/model/*, js/pptx/*, js/render, js/ui, js/store, css, vendor, index.html, vercel.json, every other test and tool) is byte-identical: E3 changes no existing source file.
import { readFileSync, readdirSync, statSync, existsSync } from 'node:fs';
import { createHash } from 'node:crypto';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const sha = (b) => createHash('sha256').update(b).digest('hex');

/** The files of the E2 tree that E3 may change. */
export const E3_CHANGED = ['tools/e2-boundary-check.mjs', 'package.json', 'README.md', 'PROJECT_HANDOVER.md', 'TESTING.md', 'docs/adr/README.md'];
const WHOLE = new Set(['README.md', 'PROJECT_HANDOVER.md', 'TESTING.md', 'docs/adr/README.md']);
export const E3_NEW_OK = [/^js\/export\/(xml|ops|package|writer|validate|safe)\.js$/, /^tests\/e3-[^/]+\.mjs$/, /^tools\/e3-/, /^docs\//];
const SKIP = /^(\.git|node_modules|\.github|\.vercel|\.firebase)(\/|$)/;
const LIMITS = { 'tools/e2-boundary-check.mjs': { added: 10, removed: 0 } };
export const LIMITED = Object.keys(LIMITS);

const walk = (root, rel = '') => readdirSync(path.join(root, rel)).flatMap((f) => { const r = rel ? `${rel}/${f}` : f; if (SKIP.test(r)) return []; return statSync(path.join(root, r)).isDirectory() ? walk(root, r) : [r]; });
const lineH = (t) => t.split('\n').map((l) => sha(Buffer.from(l, 'utf8')));
const minus = (a, b) => { const m = new Map(); for (const x of b) m.set(x, (m.get(x) || 0) + 1); const out = []; for (const x of a) { const n = m.get(x) || 0; if (n) m.set(x, n - 1); else out.push(x); } return out; };

/** null when the only changes of `text` (the content of file `p`) against the E2 version are lines marked E3 and within the limit; else a sentence. */
export function limitedProblem(p, text, M = JSON.parse(readFileSync(path.join(HERE, 'e3-e2-manifest.json'), 'utf8'))) {
  const cur = lineH(text); const orig = M.lines[p]; const byHash = new Map(text.split('\n').map((l) => [sha(Buffer.from(l, 'utf8')), l])); const lim = LIMITS[p];
  const added = minus(cur, orig); const removed = minus(orig, cur); const bad = added.filter((x) => !/\bE3\b/.test(byHash.get(x)));
  return bad.length || added.length > lim.added || removed.length > lim.removed ? `${p}: more than the lines marked E3 changed (added ${added.length}, removed ${removed.length}${bad.length ? ', e.g. ' + byHash.get(bad[0]).slice(0, 70) : ''})` : null;
}

/** Returns { violations, notes, checked }. */
export function check(root = path.resolve(HERE, '..'), manifestPath = path.join(HERE, 'e3-e2-manifest.json')) {
  const M = JSON.parse(readFileSync(manifestPath, 'utf8')); const violations = []; const notes = []; let checked = 0;
  const now = walk(root); const nowSet = new Set(now);
  for (const [p, h] of Object.entries(M.files)) {
    checked++;
    if (!nowSet.has(p)) { violations.push(`missing: ${p} (a file of the E2 tree was removed)`); continue; }
    const buf = readFileSync(path.join(root, p)); if (sha(buf) === h) continue;
    if (WHOLE.has(p)) { notes.push(`changed (allowed): ${p}`); continue; }
    if (p === 'package.json') {
      const cur = JSON.parse(buf.toString('utf8'));
      for (const k of ['dependencies', 'devDependencies']) if (JSON.stringify(cur[k] || {}) !== JSON.stringify(M.package[k] || {})) violations.push(`package.json: ${k} changed (E3 adds no dependency)`);
      for (const [k, v] of Object.entries(M.package.scripts || {})) if ((cur.scripts || {})[k] !== v) violations.push(`package.json: script "${k}" changed or removed`);
      notes.push('changed (allowed): package.json (scripts added, dependencies unchanged)'); continue;
    }
    if (LIMITS[p]) {
      const bad = limitedProblem(p, buf.toString('utf8'), M);
      if (bad) violations.push(bad); else { const text = buf.toString('utf8'); const a = minus(lineH(text), M.lines[p]).length; const r = minus(M.lines[p], lineH(text)).length; notes.push(`${p}: only lines marked E3 changed (${r} replaced, ${a} written)`); }
      continue;
    }
    violations.push(`${/^(js\/(render|ui|store|model|pptx)\/|css\/|vendor\/)/.test(p) || ['index.html', 'vercel.json'].includes(p) ? 'PROTECTED' : 'frozen'} file changed: ${p}`);
  }
  for (const p of now) { if (M.files[p] !== undefined || p === 'package-lock.json') continue; if (!E3_NEW_OK.some((re) => re.test(p))) violations.push(`new file outside the allowed set: ${p}`); }
  return { violations, notes, checked };
}

if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const root = path.resolve(process.argv[2] || path.join(HERE, '..'));
  if (!existsSync(path.join(root, 'index.html'))) { console.error(`not a project root: ${root}`); process.exit(2); }
  const r = check(root); for (const n of r.notes) console.log('  ok   ' + n); for (const v of r.violations) console.log('FAIL   ' + v);
  console.log(`\n${r.checked} E2 files compared, ${r.violations.length} violation(s)`); process.exit(r.violations.length ? 1 : 0);
}
