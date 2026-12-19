// E3 verification. One command, from the root of the E3 project (the unpacked slideflow-E3.zip), after `npm install` and `npx playwright install chromium`:
//
//     FOOD_PPTX=/path/to/Brown_and_Green_Modern_Food_Presentation.pptx node tools/e3-verify.mjs          (E3_MUTATIONS=1 adds the mutation run, ~30 minutes on one core)
//
// Before it runs anything it checks: the FOOD deck's SHA-256, the real jsdom, Playwright, and that Chromium actually launches. Then it runs the E3, E2 and E1 boundary gates,
// e3-writer (359 checks; with the FOOD deck added to its random edits), e2-commands, e1-identity (124 checks), e0-foundation (113), analysis (237) and the 17 existing suites, compares every count with the recorded one, and writes e3-verify-report.md and a log per suite
// into OUT_DIR (default: <temp dir>/slideflow-e3-verify, never inside the project, so a second run sees the same tree).
// Exit code 0 only when everything passes with nothing skipped. No dependency, no network, no file of the project is changed.
import { spawnSync } from 'node:child_process';
import { readFileSync, writeFileSync, mkdirSync, existsSync, statSync } from 'node:fs';
import { createHash } from 'node:crypto';
import os from 'node:os';
import { createRequire } from 'node:module';
import path from 'node:path';

const FOOD_SHA256 = 'c7930694156e91a1e871b7ca699c334a679a75e4e7f6ac43de90bb350d9fc2ff';
const FOOD_BYTES = 27197204;
const E2_CHECKS = 331; // recorded count of tests/e2-commands.mjs (129 of them run without a browser)
const E3_CHECKS = 359; // recorded count of tests/e3-writer.mjs (114 of them run without a browser)
// recorded N6-A counts (TESTING.md); e0-foundation is the new E0 suite
const SUITES = [['e3-writer', E3_CHECKS], ['e2-commands', E2_CHECKS], ['e1-identity', 124], ['e0-foundation', 113], ['analysis', 237], ['e2e', 108], ['render', 699], ['selection', 1297], ['undo-redo', 583], ['rotation-flip', 481], ['align', 263], ['elements', 189],
  ['duplicate-delete', 176], ['native-duplicate', 150], ['native-layers', 283], ['manual-layers', 171], ['layers', 147], ['native-delete', 140], ['layers-drag', 90],
  ['native-layers-images', 88], ['native-layers-wrapped', 61], ['layers-touch', 34]];

const out = path.resolve(process.env.OUT_DIR || path.join(os.tmpdir(), 'slideflow-e3-verify')); mkdirSync(path.join(out, 'shots'), { recursive: true });
const abort = (m) => { console.error('ABORT: ' + m); process.exit(2); };
const run = (args, env = {}) => spawnSync(process.execPath, args, { encoding: 'utf8', maxBuffer: 1 << 29, env: { ...process.env, SHOTS: path.join(out, 'shots'), ...env } });

if (!existsSync('index.html') || !existsSync('tools/e3-boundary-check.mjs')) abort('run this from the root of the E3 project');
const food = process.env.FOOD_PPTX;
if (!food || !existsSync(food)) abort('set FOOD_PPTX to the FOOD deck (Brown_and_Green_Modern_Food_Presentation.pptx)');
const sha = createHash('sha256').update(readFileSync(food)).digest('hex');
if (sha !== FOOD_SHA256 || statSync(food).size !== FOOD_BYTES) abort(`FOOD deck is not the pinned one (sha256 ${sha}, expected ${FOOD_SHA256})`);
const req = createRequire(path.resolve('package.json'));
let jsdomVersion; let playwrightVersion;
try { jsdomVersion = req('jsdom/package.json').version; } catch { try { jsdomVersion = JSON.parse(readFileSync('node_modules/jsdom/package.json', 'utf8')).version; } catch { abort('jsdom is not installed: run `npm install`'); } }
try { playwrightVersion = JSON.parse(readFileSync('node_modules/playwright/package.json', 'utf8')).version; } catch { abort('playwright is not installed: run `npm install && npx playwright install chromium`'); }

const pre = spawnSync(process.execPath, ['--input-type=module', '-e', "const { chromium } = await import('playwright'); const b = await chromium.launch(); await b.close();"], { encoding: 'utf8' });
if (pre.status !== 0) abort('Chromium does not launch (' + (String(pre.stderr).split('\n').find((l) => /Error/.test(l)) || String(pre.stderr).split('\n').find((l) => l.trim()) || 'no message').trim() + '): run `npx playwright install chromium` (on Linux: `npx playwright install --with-deps chromium`)');
const rows = []; const lines = [];
for (const [name, file] of [['E3 boundary gate', 'tools/e3-boundary-check.mjs'], ['E2 boundary gate (on the E3 tree)', 'tools/e2-boundary-check.mjs'], ['E1 boundary gate (on the E3 tree)', 'tools/e1-boundary-check.mjs']]) {
  const g = run([file]); writeFileSync(`${out}/${path.basename(file, '.mjs')}.log`, g.stdout + g.stderr); const line = (g.stdout.trim().split('\n').pop() || '').trim();
  rows.push({ suite: name, expected: '0 violations', got: line, status: g.status === 0 && /, 0 violation/.test(line) ? 'PASSED' : 'FAILED', secs: 0 });
}
if (process.env.E3_MUTATIONS === '1') {
  const t0 = Date.now(); const m = run(['tools/e3-mutations.mjs']); writeFileSync(`${out}/mutations.log`, m.stdout + m.stderr); const line = (m.stdout.match(/^\d+ mutants:.*$/m) || ['(no summary)'])[0];
  rows.push({ suite: 'E3 mutation run', expected: '85 mutants, 0 survived (6 documented equivalent)', got: line, status: /^85 mutants: \d+ killed, 0 survived, 6 equivalent/.test(line) ? 'PASSED' : 'FAILED', secs: Math.round((Date.now() - t0) / 1000) });
} else rows.push({ suite: 'E3 mutation run', expected: 'run', got: 'E3_MUTATIONS=1 not set', status: 'DIFFERS/SKIPPED', why: 'not run', secs: 0 });

for (const [suite, expected] of SUITES) {
  const t0 = Date.now(); const r = run([`tests/${suite}.mjs`], { FOOD_PPTX: food });
  const text = r.stdout + r.stderr; writeFileSync(`${out}/${suite}.log`, text);
  const m = [...text.matchAll(/^(\d+) passed, (\d+) failed$/gm)].pop();
  const pass = m ? Number(m[1]) : null; const fail = m ? Number(m[2]) : null;
  const skipped = (text.match(/^SKIPPED/gm) || []).length; const failLines = text.split('\n').filter((l) => /^FAIL/.test(l));
  const why = [];
  if (pass === null) why.push('no summary line (crashed or timed out)');
  else { if (pass !== expected) why.push(`passed ${pass}, recorded ${expected}`); if (fail !== 0) why.push(`${fail} failed`); }
  if (r.status !== 0) why.push(`exit ${r.status}`);
  if (skipped) why.push(`${skipped} SKIPPED line(s)`);
  const status = why.length === 0 ? 'PASSED' : (fail || r.status || pass === null) ? 'FAILED' : 'DIFFERS/SKIPPED';
  rows.push({ suite, expected, got: pass === null ? 'n/a' : `${pass} passed, ${fail} failed`, status, why: why.join('; '), failLines: failLines.slice(0, 15), secs: Math.round((Date.now() - t0) / 1000) });
  console.log(`${suite}: ${rows.at(-1).got}, exit ${r.status}, SKIPPED ${skipped}, ${rows.at(-1).secs} s -> ${status}${why.length ? ' (' + why.join('; ') + ')' : ''}`);
}

const bad = rows.filter((r) => r.status !== 'PASSED');
const md = ['# E3 verification', '', `- node ${process.version}, jsdom ${jsdomVersion}, playwright ${playwrightVersion}`, `- FOOD deck sha256 ${sha} (pinned, matches)`, `- date ${new Date().toISOString()}, ${process.platform} ${os.release()}`, '',
  '| Suite | Recorded / required | Result | Status | Seconds |', '|---|---|---|---|---|',
  ...rows.map((r) => `| ${r.suite} | ${r.expected} | ${r.got} | ${r.status}${r.why ? ' (' + r.why + ')' : ''} | ${r.secs} |`), '',
  bad.length ? `**${bad.length} item(s) not passed.**` : '**All items passed, nothing skipped.**'];
for (const r of bad) if (r.failLines && r.failLines.length) md.push('', `### ${r.suite}: first FAIL lines`, '```', ...r.failLines.map((l) => l.slice(0, 300)), '```');
writeFileSync(path.join(out, 'e3-verify-report.md'), md.join('\n') + '\n');
console.log('\n' + md.slice(0, 12 + rows.length).join('\n') + `\n\nReport: ${path.join(out, 'e3-verify-report.md')}   Logs: ${out}`);
process.exit(bad.length ? 1 : 0);
