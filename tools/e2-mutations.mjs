// E2 mutation run: breaks the E2 code in specific ways, one at a time, on a temporary copy of the project, and checks that tests/e2-commands.mjs notices. A mutant that is NOT caught means a test is missing (or the
// mutated line is defensive and cannot be reached: those are listed as such in docs/PHASE-E2-COMMANDS-PATCHES.md). The source files are never changed.
// Usage: node tools/e2-mutations.mjs [--only <number>]      (needs Playwright + Chromium: part F of the test is part of what kills mutants; ~8 s per mutant)
import { readFileSync, writeFileSync, readdirSync, cpSync, mkdtempSync, rmSync, symlinkSync, existsSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { spawnSync } from 'node:child_process';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const MUTANTS = [
  // patch.js: the algebra
  ['js/model/patch.js', "for (const o of ops) if (made(o)) out.push(o.key);", "for (const o of ops) if (made(o)) out.unshift(o.key);", 'created keys go to the front instead of the end'],
  ['js/model/patch.js', "o.before === null ? have !== undefined : have === undefined || canon(have) !== canon(o.before)", "o.before === null ? have !== undefined : have === undefined", 'the "before" record is not compared when applying'],
  ['js/model/patch.js', "o.before === null ? have !== undefined :", "o.before === null ? false :", 'a creation does not check that the key is free'],
  ['js/model/patch.js', "if (s.order && !sameList(s.order.before, keys))", "if (false)", 'the order precondition is not checked'],
  ['js/model/patch.js', "order: { before: [...s.order.after], after: [...s.order.before] }", "order: { before: [...s.order.before], after: [...s.order.after] }", 'the inverse does not swap the two orders'],
  ['js/model/patch.js', "const ledger = ledgerNew(ledgerA, ledgerB);", "const ledger = {};", 'the ids issued are not recorded in the patch'],
  ['js/model/patch.js', "if (ops.length || !natural) slots[slot]", "if (ops.length) slots[slot]", 'a pure reordering is not a change'],
  ['js/model/patch.js', "if (checksum(canon(bodyOf(p))) !== p.digest)", "if (false)", 'the patch checksum is not verified'],
  ['js/model/patch.js', "else if (rec.id !== key) return 'id does not match the key';", "", 'a record need not carry the key it is stored under'],
  ['js/model/patch.js', "if (doc.schema > current)", "if (false)", 'a newer schema is read instead of refused'],
  ['js/model/patch.js', "for (const k of Object.keys(p)) if (!['schema', 'kind', 'slots', 'ledger', 'digest'].includes(k)) return no('malformed', `unknown field ${k}`);", "", 'unknown fields in a patch are accepted'],
  ['js/model/patch.js', "const natural = sameList(naturalKeys(ka, ops), kb) && sameList(naturalKeys(kb, ops, 'back'), ka);", "const natural = sameList(naturalKeys(ka, ops), kb);", 'the order needed for the UNDO of a deletion is not recorded'],
  // command-registry.js
  ['js/model/command-registry.js', "if (!(k in fields)) return { ok: false", "if (false) return { ok: false", 'unknown arguments are accepted'],
  ['js/model/command-registry.js', "if (typeof v !== 'number' || !Number.isFinite(v)) return bad('must be a finite number');", "if (typeof v !== 'number') return bad('must be a finite number');", 'NaN and Infinity are accepted as numbers'],
  ['js/model/command-registry.js', "if (defs.has(def.name)) throw new Error(`command ${def.name} is already registered`);", "", 'a name can be registered twice'],
  // commands.js: the execution layer
  ['js/model/commands.js', "if (!P.sameContent(cur, before)) return refuse('conflict'", "if (false) return refuse('conflict'", 'a change made by someone else while a command runs is not noticed'],
  ['js/model/commands.js', "entries.length = cursor; entries.push(deepFreeze(entry));", "entries.push(deepFreeze(entry));", 'a new step does not end the redo branch'],
  ['js/model/commands.js', "if (P.contentDigest(cur) !== need) return refuse('conflict'", "if (false) return refuse('conflict'", 'undo does not check that the content is what the step ended with'],
  ['js/model/commands.js', "if (sig !== e.effective.after) return refuse('diverged'", "if (false) return refuse('diverged'", 'replay does not compare the effective signature'],
  ['js/model/commands.js', "if (P.contentDigest(copy.contentSnapshot()) !== journal.base.content) return refuse('base-mismatch'", "if (false) return refuse('base-mismatch'", 'a journal replays on a deck that is not in its starting state'],
  ['js/model/commands.js', "if (journal.ledger) copy.applyContent({}, journal.ledger, 'seed');", "", 'the ids of undone steps are not kept issued by a replay'],
  ['js/model/commands.js', "write(ap.content, ap.slots, patch.ledger, label);", "write(ap.content, ap.slots, null, label);", 'the ids a command issues do not reach the deck\'s ledger'],
  ['js/model/commands.js', "const queue = (fn) => { const p = chain.then(fn, fn); chain = p.catch(() => {}); return p; };", "const queue = (fn) => fn();", 'calls are not queued'],
  ['js/model/commands.js', "if (e.digest.before !== prev) return no('broken-chain'", "if (false) return no('broken-chain'", 'the checksum chain of the journal is not checked'],
  ['js/model/commands.js', "if (P.contentDigest(ap.content) !== e.digest.after) return refuse('diverged'", "if (false) return refuse('diverged'", 'replay does not check the content after each step'],
  ['js/model/commands.js', "const ap = P.applyPatch(cur, e.patch, dir);", "const ap = P.applyPatch(cur, e.patch, 'forward');", 'undo applies the patch forward'],
  // command-set.js
  ['js/model/command-set.js', "const slotBox = (el) => boxFrom(el.bounds.x / E, el.bounds.y / E, el.bounds.w / E, el.bounds.h / E);", "const slotBox = (el) => boxFrom(el.box.x / E, el.box.y / E, el.box.w / E, el.box.h / E);", 'align measures the unrotated box instead of the drawn bounds of the effective state'],
  ['js/model/command-set.js', "return ed.commit(sc, a.id, r3((m ? m.slideDelta.dx : 0) + a.dx), r3((m ? m.slideDelta.dy : 0) + a.dy)); }),", "return ed.commit(sc, a.id, a.dx, a.dy); }),", 'a nudge is not relative'],
  ['js/model/command-set.js', "if (!r.ok) return fail('op-failed',", "if (!r.ok) continue; if (false) return fail('op-failed',", 'a batch goes on after a refused op'],
  ['js/model/command-set.js', "if (new Set(t.els.map((e) => e.slideIndex)).size !== 1) return fail('mixed-slides');", "", 'distribute accepts elements of different slides'],
  ['js/model/command-set.js', "if (NOT_MOVABLE.has(el.kind)) return { fail: fail('not-movable', id) };", "", 'align accepts groups', 'equivalent: edit-state.commit refuses a group with the same reason (not-movable), so the second line of defence gives the same answer'],
  // edit-state.js: the two E2 methods
  ['js/model/edit-state.js', "for (const k of names) { const m = maps[k]; m.clear(); for", "for (const k of names) { const m = maps[k]; for", 'applyContent does not empty a slot before filling it'],
  ['js/model/edit-state.js', "        version++; // E2", "        // E2", 'applyContent does not move the content version'],
  ['js/model/edit-state.js', " || new Set(l.map((x) => x[0])).size !== l.length) return bad; } // E2", ") return bad; } // E2", 'applyContent accepts a key twice in a slot'],
  ['js/model/edit-state.js', "for (const n of l) ledger.issueRel(p, n); } // E2", "} // E2", 'applyContent does not issue relationship numbers'],
  ['js/model/edit-state.js', "o[k] = [...maps[k]].map(([id, r]) => [id, JSON.parse(JSON.stringify(r))]);", "o[k] = [...maps[k]].map(([id, r]) => [id, r]);", 'contentSnapshot shares the state\'s records'],
  ['js/model/edit-state.js', "if (!slots || typeof slots !== 'object' || Array.isArray(slots)) return bad; // E2", "if (false) return bad; // E2", 'applyContent does not check its argument'],
  ['js/model/edit-state.js', "if (issued != null) { if (typeof issued !== 'object' || Array.isArray(issued) || Array.isArray(issued.shapes) || Array.isArray(issued.rels)) return bad; try {", "if (issued != null) { try {", 'applyContent accepts a malformed ledger argument'],
];

const only = process.argv.includes('--only') ? Number(process.argv[process.argv.indexOf('--only') + 1]) : null;
const tmp = mkdtempSync(path.join(tmpdir(), 'e2-mut-')); const results = [];
const copy = () => { const d = mkdtempSync(path.join(tmp, 'm-')); for (const f of readdirSync(ROOT)) if (!['node_modules', '.git', '.github'].includes(f)) cpSync(path.join(ROOT, f), path.join(d, f), { recursive: true }); if (existsSync(path.join(ROOT, 'node_modules'))) symlinkSync(path.join(ROOT, 'node_modules'), path.join(d, 'node_modules')); return d; };
const base = spawnSync('node', ['tests/e2-commands.mjs'], { cwd: ROOT, env: { ...process.env, SF_NOSTATIC: '1' }, encoding: 'utf8' });
if (base.status !== 0) { console.log('the unmutated tree does not pass; nothing to mutate:\n' + base.stdout.split('\n').slice(-6).join('\n')); process.exit(2); }
console.log(`unmutated tree: ${base.stdout.trim().split('\n').pop()}`);
MUTANTS.forEach(([file, from, to, what, equivalent], i) => {
  if (only !== null && only !== i + 1) return;
  const d = copy(); const f = path.join(d, file); const t = readFileSync(f, 'utf8'); const n = t.split(from).length - 1;
  if (n !== 1) { results.push({ i: i + 1, what, status: `NOT APPLICABLE (the text occurs ${n} times)` }); console.log(`  ${String(i + 1).padStart(2)}  n/a   ${what}`); rmSync(d, { recursive: true, force: true }); return; }
  writeFileSync(f, t.replace(from, () => to));
  const r = spawnSync('node', ['tests/e2-commands.mjs'], { cwd: d, env: { ...process.env, SF_NOSTATIC: '1' }, encoding: 'utf8', timeout: 180000 });
  const caught = r.status !== 0; const first = (r.stdout.split('\n').find((l) => l.startsWith('FAIL')) || (r.stderr || '').split('\n')[0] || '').slice(0, 110);
  const status = caught ? 'killed' : equivalent ? 'equivalent' : 'SURVIVED'; results.push({ i: i + 1, what, status }); console.log(`  ${String(i + 1).padStart(2)}  ${caught ? 'killed  ' : equivalent ? 'equivalent' : 'SURVIVED'} ${what}${caught ? '   <- ' + first : equivalent ? `   (${equivalent})` : ''}`);
  rmSync(d, { recursive: true, force: true });
});
rmSync(tmp, { recursive: true, force: true });
const killed = results.filter((r) => r.status === 'killed').length; const surv = results.filter((r) => r.status === 'SURVIVED'); const na = results.filter((r) => r.status.startsWith('NOT')); const eqv = results.filter((r) => r.status === 'equivalent').length;
console.log(`\n${results.length} mutants: ${killed} killed, ${surv.length} survived, ${eqv} equivalent (documented), ${na.length} not applicable`);
process.exit(surv.length || na.length ? 1 : 0);
