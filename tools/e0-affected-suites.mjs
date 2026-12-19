// Usage (from the project root): node tools/e0-affected-suites.mjs js/model/edit-state.js js/ui/rendered.js ...
// Prints the suites whose recorded results are no longer valid for a change to the given files, and the ones that stay reusable.
// Rule: a suite is affected when its source names a changed module, or a module that (transitively) imports a changed module; e2e always runs.
// Limit: the match is by file name in the suite's source. A suite that drives the whole app in the browser can in principle also be reached
// through a module it never names; for an E0 change to js/app.js, js/config.js or js/store/*, run all browser suites.
import { readFileSync, readdirSync, statSync } from 'node:fs';
import path from 'node:path';

const walk = (d) => readdirSync(d).flatMap((f) => { const p = path.join(d, f); return statSync(p).isDirectory() ? walk(p) : p.endsWith('.js') ? [p] : []; });
const mods = walk('js').map((p) => p.split(path.sep).join('/'));
const importers = new Map(mods.map((m) => [m, new Set()]));
for (const m of mods) {
  const src = readFileSync(m, 'utf8');
  for (const [, spec] of src.matchAll(/(?:from\s+|import\s*\(\s*)['"](\.[^'"]+)['"]/g)) {
    const target = path.posix.normalize(path.posix.join(path.posix.dirname(m), spec));
    if (importers.has(target)) importers.get(target).add(m);
  }
}
const changed = process.argv.slice(2).map((p) => p.replace(/^\.\//, ''));
const bad = changed.filter((c) => !importers.has(c));
if (!changed.length || bad.length) { console.error(bad.length ? `not a js module: ${bad.join(', ')}` : 'give the changed js files'); process.exit(2); }
const affectedMods = new Set(changed);
for (let grew = true; grew;) { grew = false; for (const m of [...affectedMods]) for (const i of importers.get(m)) if (!affectedMods.has(i)) { affectedMods.add(i); grew = true; } }

const SUITES = 'e2e render selection undo-redo rotation-flip align elements duplicate-delete native-duplicate native-layers manual-layers layers native-delete layers-drag native-layers-images native-layers-wrapped layers-touch analysis'.split(' ');
const affected = [], reusable = [];
for (const s of SUITES) {
  let t = readFileSync(`tests/${s}.mjs`, 'utf8');
  // a suite that goes through tests/harness.mjs (analysis) depends on what the harness loads
  if (/\.\/harness\.mjs/.test(t)) t += readFileSync('tests/harness.mjs', 'utf8');
  const hit = [...affectedMods].filter((m) => t.includes(path.posix.basename(m)));
  if (hit.length) affected.push(`${s}  (${hit.map((m) => path.posix.basename(m)).join(', ')})`);
  else if (s === 'e2e') affected.push(`${s}  (always: page-health gate)`);
  else reusable.push(s);
}
console.log(`changed: ${changed.join(', ')}\nmodules affected through imports: ${affectedMods.size}\n\nRUN (recorded result no longer valid):\n  ${affected.join('\n  ') || '-'}\n\nREUSE (recorded result stays valid; report as "reused, not re-run"):\n  ${reusable.join('\n  ') || '-'}`);
