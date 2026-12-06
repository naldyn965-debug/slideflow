// Mutation checks of the wrapped-picture fix (the unit the four buttons move; the diagnostics). Run: node tests/mutations-N3-wrapped.mjs [--jobs N] [--only id,id]
// Each mutation changes ONE thing in a copy of the project (a production file: a wrong constant, a flipped condition, a removed call), runs tests/native-layers-wrapped.mjs on the copy and expects it to FAIL ("killed").
// A mutation that survives is a test gap (or an equivalent mutation: one that changes nothing observable; the reason is written in the list). The real project is never touched; the copies are in the system temp directory.
import { cpSync, mkdtempSync, readFileSync, writeFileSync, rmSync, symlinkSync, existsSync } from 'node:fs';
import { spawn } from 'node:child_process';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const withSel = false; const noStatic = false;
const onlyArg = process.argv.indexOf('--only') > 0 ? process.argv[process.argv.indexOf('--only') + 1].split(',') : null;
const jobs = Number(process.argv[process.argv.indexOf('--jobs') + 1]) || 3;
const NL = 'js/model/native-layers.js'; const E = 'js/model/edit-state.js'; const R = 'js/ui/rendered.js';
const M = (id, file, from, to, why) => ({ id, file, from, to, why });

const MUTATIONS = [
  // ---- arrangeUnit (js/model/native-layers.js)
  M('u-multi', NL, "p.childIds.length !== 1 ||", "p.childIds.length < 1 ||", 'the climb also goes through a group that has other children (the picture would leave M / G-mix)'),
  M('u-never', NL, "for (let n = 0; n < MAX_DEPTH && cur.parentId != null; n++) {\n    const p = scene.byId.get(cur.parentId);\n    if (!p || p.origin", "for (let n = 0; n < 0 && cur.parentId != null; n++) {\n    const p = scene.byId.get(cur.parentId);\n    if (!p || p.origin", 'no group ever stands for its only child (the defect itself)'),
  M('u-one-level', NL, "    cur = p;\n  }\n  return cur.id;", "    cur = p; break;\n  }\n  return cur.id;", 'the climb stops after one level (a wrapper in a wrapper)'),
  M('u-kind', NL, "p.kind !== 'group' || !Array.isArray(p.childIds)", "!Array.isArray(p.childIds)", 'the climb also goes into a parent that is not a group (alternate content)'),
  // ---- moveReport (diagnostics)
  M('d-own', NL, "const own = planMove(scene, id, to, ctx); if (!own.ok) return refuse(own.reason);\n  const plan = unit === id ? own", "const own = { ok: true }; \n  const plan = unit === id ? planMove(scene, id, to, ctx)", "the element's own refusal (deleted, hidden, alternate content) is not reported first"),
  M('d-noop-peer', NL, "rep.noop = !peers.length ? 'no-peer' : (to === 'front' || to === 'forward') ? 'top' : 'bottom';", "rep.noop = (to === 'front' || to === 'forward') ? 'top' : 'bottom';", 'a level without peers is reported as top / bottom'),
  M('d-noop-dir', NL, "rep.noop = !peers.length ? 'no-peer' : (to === 'front' || to === 'forward') ? 'top' : 'bottom';", "rep.noop = !peers.length ? 'no-peer' : 'top';", 'the lowest unit is reported as the top one'),
  M('d-via', NL, "viaGroup: unit !== id,", "viaGroup: false,", 'the report does not say a group moves'),
  M('d-peers', NL, "const peers = plan.current.filter((k) => k !== unit && participates(scene, k, gone));", "const peers = plan.current.filter((k) => k !== unit);", 'units that do not take part (deleted, hidden) count as peers'),
  // ---- edit-state
  M('e-own', E, "return own.ok ? arrangeUnit(scene, id) : id;", "return arrangeUnit(scene, id);", 'a picture that is refused on its own (deleted) is arranged through its group and gets the group\'s reason'),
  M('e-off', E, "return own.ok ? arrangeUnit(scene, id) : id;", "return id;", 'the edit-state never resolves a unit'),
  M('e-report-ctx', E, "moveReport(scene, id, to) { const part = scene && scene.part; return moveReport(scene, id, to, { gone: goneOf(part), addedIds: new Set(addedIdsOf(part)), saved: savedOf(part) }); },", "moveReport(scene, id, to) { return moveReport(scene, id, to, {}); },", 'the diagnostics ignore what is deleted in the preview'),
  // ---- the page (js/ui/rendered.js)
  M('r-target', R, "const target = word || drop ? edits.arrangeUnit(scene, id) : id;", "const target = id;", 'the buttons move the picture itself, not its group'),
  M('r-uinfo', R, "const uinfo = unit && unit !== cur && info && info.ok ? edits.layerInfo(scene, unit) : info;", "const uinfo = info;", 'the buttons follow the picture, not its group (they stay off)'),
  M('r-uinfo-cur', R, "edits.layerInfo(scene, unit) : info;", "edits.layerInfo(scene, cur) : info;", 'the buttons follow the picture again (they stay off)'),
  M('r-note', R, "if (target !== id) said += ' together with its group';", "", 'the status line does not say the group moved'),
];

const only = onlyArg ? MUTATIONS.filter((m) => onlyArg.includes(m.id)) : MUTATIONS;
const run = (cwd, script) => new Promise((resolve) => {
  const p = spawn(process.execPath, [script], { cwd, stdio: ['ignore', 'pipe', 'pipe'], env: { ...process.env, ...(noStatic ? { SF_NOSTATIC: '1' } : {}) } }); let out = '';
  const t = setTimeout(() => { p.kill('SIGKILL'); resolve({ code: 124, out }); }, 300000);
  p.stdout.on('data', (d) => { out += d; }); p.stderr.on('data', (d) => { out += d; });
  p.on('close', (code) => { clearTimeout(t); resolve({ code, out }); });
});
const copy = () => {
  const dir = mkdtempSync(path.join(os.tmpdir(), 'sf-mut-'));
  cpSync(ROOT, dir, { recursive: true, filter: (s) => !/(^|\/)(node_modules|\.git)(\/|$)/.test(path.relative(ROOT, s)) });
  if (existsSync(path.join(ROOT, 'node_modules'))) symlinkSync(path.join(ROOT, 'node_modules'), path.join(dir, 'node_modules'));
  return dir;
};

const results = []; let next = 0;
async function worker() {
  while (next < only.length) {
    const m = only[next++]; const dir = copy();
    try {
      const f = path.join(dir, m.file); const src = readFileSync(f, 'utf8'); const n = src.split(m.from).length - 1;
      if (n !== 1) { results.push({ ...m, status: `BAD MUTATION (the text occurs ${n} times)` }); continue; }
      writeFileSync(f, src.replace(m.from, () => m.to));
      const r = await run(dir, 'tests/native-layers-wrapped.mjs'); const fails = (r.out.match(/^FAIL/gm) || []).length;
      let status = r.code !== 0 ? `killed by native-layers-wrapped (${fails ? fails + ' failing checks' : 'crash / timeout'})` : 'SURVIVED native-layers-wrapped';
      results.push({ ...m, status }); console.log(`${m.id.padEnd(18)} ${status}`);
    } finally { rmSync(dir, { recursive: true, force: true }); }
  }
}
await Promise.all(Array.from({ length: jobs }, worker));
results.sort((a, b) => MUTATIONS.findIndex((m) => m.id === a.id) - MUTATIONS.findIndex((m) => m.id === b.id));
const killed = results.filter((r) => /^killed/.test(r.status)).length; const equiv = results.filter((r) => !/^killed/.test(r.status) && /EQUIVALENT/.test(r.why)).length;
console.log(`\n${killed} of ${results.length} mutations killed; ${equiv} survive as documented EQUIVALENT mutations (no observable change), ${results.length - killed - equiv} real survivors`);
for (const r of results) console.log(`${/^killed/.test(r.status) ? '  killed  ' : /EQUIVALENT/.test(r.why) ? '  equiv   ' : '  !!      '}${r.id.padEnd(18)} ${r.why} -> ${r.status}`);
process.exit(killed + equiv === results.length ? 0 : 1);
