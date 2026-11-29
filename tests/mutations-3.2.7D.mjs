// Mutation checks of Phase 3.2.7-D (Duplicate & Delete). Run: node tests/mutations-3.2.7D.mjs [--selection] [--jobs N] [--only id,id]
// Each mutation changes ONE thing in a copy of the project (a production file: a wrong constant, a flipped condition, a removed call), runs tests/duplicate-delete.mjs on the copy and expects it to FAIL ("killed").
// A mutation that survives is a test gap (or an equivalent mutation: one that changes nothing observable; the reason is written in the list). With --selection the survivors are also run against tests/selection.mjs.
// The real project is never touched; the copies are in the system temp directory and are removed afterwards.
import { cpSync, mkdtempSync, readFileSync, writeFileSync, rmSync, symlinkSync, existsSync } from 'node:fs';
import { spawn } from 'node:child_process';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const withSel = process.argv.includes('--selection');
const onlyArg = process.argv.indexOf('--only') > 0 ? process.argv[process.argv.indexOf('--only') + 1].split(',') : null; // --only id,id: run just these mutations
const jobs = Number(process.argv[process.argv.indexOf('--jobs') + 1]) || 3;

const M = (id, file, from, to, why) => ({ id, file, from, to, why });
const E = 'js/model/edit-state.js'; const R = 'js/ui/rendered.js';
const MUTATIONS = [
  // --- the model: duplicateAdded
  M('offset-size', E, 'Math.min(scene.width, scene.height) * 0.04)', 'Math.min(scene.width, scene.height) * 0.08)', 'the offset is 8% instead of 4% of the shorter side'),
  M('offset-zero', E, 'const d = Math.max(1, Math.round(', 'const d = Math.max(0, Math.round(0 * ', 'the copy sits exactly on the original (no offset)'),
  M('reflect-x', E, 'const dx = x + d + w <= scene.width ? d : -d;', 'const dx = d;', 'at the right edge the copy runs off the slide'),
  M('reflect-y', E, 'const dy = y + d + h <= scene.height ? d : -d;', 'const dy = d;', 'at the bottom edge the copy runs off the slide'),
  M('reflect-flip', E, 'const dx = x + d + w <= scene.width ? d : -d;', 'const dx = x + d + w <= scene.width ? -d : d;', 'the offset goes the wrong way round'),
  M('frame-move', E, 'const x = fr ? fr.x : r.x; const y = fr ? fr.y : r.y;', 'const x = r.x; const y = r.y;', 'a moved original is copied from where it was made, not where it is'),
  M('frame-size', E, 'const w = fr && fr.w != null ? fr.w : r.w; const h = fr && fr.h != null ? fr.h : r.h;', 'const w = r.w; const h = r.h;', 'a resized original is copied at its made size'),
  M('copy-style', E, 'const st = styles.get(id); if (st) styles.set(', 'const st = styles.get(id); if (false) styles.set(', 'the copy loses the colours / text style of the original'),
  M('copy-style-shared', E, '{ ...copySt(st), id: m.id }', '{ ...st, id: m.id }', 'the copy shares the original\'s nested style objects (EQUIVALENT: commitStyle always builds a new record and the getters hand out copies, so no object is ever changed in place)'),
  M('copy-paras', E, "{ name: `${label} ${xmlId - 1}`, ...own }", "{ name: `${label} ${xmlId - 1}` }", 'the copy of a text box / icon has none of the original\'s content'),
  M('copy-paras-shared', E, 'const own = r.kind === \'textbox\' ? { paras: r.paras.map((p) => ({ ...p })) }', 'const own = r.kind === \'textbox\' ? { paras: r.paras }', 'the copy shares the original\'s paragraph objects (EQUIVALENT: setAddedText replaces the whole array, never a paragraph in place)'),
  M('copy-name', E, "{ name: `${label} ${xmlId - 1}`, ...own }", "{ name: `${label}`, ...own }", 'copies are not numbered (names not unique)'),
  M('guard-blank', E, "if (r.kind === 'textbox' && isBlankText(r.paras.map((p) => p.text))) return { ok: false, reason: 'empty-text-box' };", '', 'an empty text box can be duplicated'),
  M('guard-slide', E, "if (scene.part !== r.part) return { ok: false, reason: 'wrong-slide' };", '', 'an element can be copied from another slide\'s scene'),
  M('guard-noscene', E, "if (!scene || !scene.part || !(scene.width > 0) || !(scene.height > 0)) return { ok: false, reason: 'no-slide' };", '', 'no scene: the model throws instead of refusing'),
  M('result-from', E, 'return { ok: true, id: m.id, box: m.box, from: id, offset: { dx, dy } };', 'return { ok: true, id: m.id, box: m.box };', 'the result does not say which element it was made from'),
  // --- the page: the buttons
  M('btn-guard-file', R, "if (!edits.isAdded(id)) return refuse('The elements of the file cannot be duplicated", "if (false) return refuse('The elements of the file cannot be duplicated", 'a file element reaches the model (which refuses it, but with the wrong message)'),
  M('btn-select-copy', R, 'picked = { slide: index, id: r.id }; autoEdit = null; pendingNote = `Duplicated', 'autoEdit = null; pendingNote = `Duplicated', 'the copy is not selected afterwards'),
  M('btn-note', R, 'pendingNote = `Duplicated', 'void `Duplicated', 'no status note after a copy'),
  M('btn-end-edit', R, "const name = scene.byId.get(id)?.name; sel.endEdit('api');", 'const name = scene.byId.get(id)?.name;', 'a text box being edited keeps its draft out of the copy'),
  M('btn-enable', R, 'removeBtn.disabled = !on; dupBtn.disabled = !on;', 'removeBtn.disabled = !on; dupBtn.disabled = false;', 'Duplicate is enabled with nothing of the preview\'s own selected'),
  M('btn-off-while-drawing', R, 'removeBtn.disabled = true; dupBtn.disabled = true; }', 'removeBtn.disabled = true; }', 'Duplicate stays on while the slide is being drawn'),
  M('btn-aria', R, "'aria-keyshortcuts': 'Control+D Meta+D', ", '', 'the Duplicate button does not announce its shortcut'),
  M('btn-aria-remove', R, "'aria-keyshortcuts': 'Delete Backspace'", "'aria-keyshortcuts': 'Delete'", 'the Remove button announces only Delete'),
  // --- the page: the keys
  M('key-defaultprevented', R, 'if (e.defaultPrevented || e.isComposing ||', 'if (e.isComposing ||', 'a key another handler already took is used again'),
  M('key-composing', R, 'if (e.defaultPrevented || e.isComposing ||', 'if (e.defaultPrevented ||', 'a key during IME composition acts'),
  M('key-pressing', R, '!handle || pressing || !sel', '!handle || !sel', 'keys act in the middle of a drag'),
  M('key-editing', R, '!sel.id || sel.editing != null) return;', '!sel.id) return;', 'Delete / Ctrl+D act while text is being edited'),
  M('key-visible', R, 'if (e.defaultPrevented || e.isComposing || !visible ||', 'if (e.defaultPrevented || e.isComposing ||', 'keys act while the Rendered tab is hidden'),
  M('key-host', R, "if (!host || !el.isConnected || el.hidden) return;", "if (!host) return;", 'keys act while the panel is hidden or detached (EQUIVALENT: `visible` already covers it; defence in depth)'),
  M('key-outside', R, 'if (t !== document.body && !host.contains(t)) return;', '', 'keys aimed at something outside the dialog act'),
  M('key-fields', R, "t.closest('input, textarea, select, [contenteditable], .sf-lib, .sf-style-bar')", "t.closest('.sf-lib, .sf-style-bar')", 'keys typed in inputs / textareas / selects / editable text act'),
  M('key-contenteditable', R, "select, [contenteditable], .sf-lib", "select, .sf-lib", 'keys typed in editable text act'),
  M('key-library', R, "[contenteditable], .sf-lib, .sf-style-bar", "[contenteditable], .sf-style-bar", 'keys typed in the library panel act'),
  M('key-stylebar', R, "[contenteditable], .sf-lib, .sf-style-bar", "[contenteditable], .sf-lib", 'keys typed in the style bar act'),
  M('key-alt', R, '(e.ctrlKey || e.metaKey) && !e.altKey && !e.shiftKey &&', '(e.ctrlKey || e.metaKey) && !e.shiftKey &&', 'Ctrl+Alt+D duplicates'),
  M('key-shift', R, '(e.ctrlKey || e.metaKey) && !e.altKey && !e.shiftKey &&', '(e.ctrlKey || e.metaKey) && !e.altKey &&', 'Ctrl+Shift+D duplicates'),
  M('key-no-meta', R, '(e.ctrlKey || e.metaKey) && !e.altKey && !e.shiftKey &&', 'e.ctrlKey && !e.altKey && !e.shiftKey &&', 'Cmd+D does not duplicate'),
  M('key-plain-d', R, '(e.ctrlKey || e.metaKey) && !e.altKey && !e.shiftKey &&', '(e.ctrlKey || e.metaKey || true) && !e.altKey && !e.shiftKey &&', 'a plain D duplicates'),
  M('key-code', R, "|| e.code === 'KeyD')", ')', 'Ctrl+D on a layout without a Latin D (Arabic) does not duplicate'),
  M('key-del-only', R, "(e.key === 'Delete' || e.key === 'Backspace') &&", "(e.key === 'Delete') &&", 'Backspace does not remove'),
  M('key-bksp-only', R, "(e.key === 'Delete' || e.key === 'Backspace') &&", "(e.key === 'Backspace') &&", 'Delete does not remove'),
  M('key-del-ctrl', R, "&& !e.ctrlKey && !e.metaKey && !e.altKey && !e.shiftKey;\n    if (!dup", "&& !e.altKey && !e.shiftKey;\n    if (!dup", 'Ctrl/Cmd+Delete removes'),
  M('key-del-alt', R, "&& !e.ctrlKey && !e.metaKey && !e.altKey && !e.shiftKey;\n    if (!dup", "&& !e.ctrlKey && !e.metaKey && !e.shiftKey;\n    if (!dup", 'Alt+Backspace removes'),
  M('key-del-shift', R, "&& !e.ctrlKey && !e.metaKey && !e.altKey && !e.shiftKey;\n    if (!dup", "&& !e.ctrlKey && !e.metaKey && !e.altKey;\n    if (!dup", 'Shift+Delete removes'),
  M('key-prevent', R, 'e.preventDefault(); // (Ctrl+D would', '// (Ctrl+D would', 'the browser\'s own Ctrl+D (bookmark) / Backspace (back) still happens'),
  M('key-repeat', R, 'if (dup) { if (!e.repeat) duplicateSelected(); return; }', 'if (dup) { duplicateSelected(); return; }', 'a key held down makes many copies'),
  M('key-del-file', R, "if (edits.isAdded(sel.id)) removeSelected(); else if (!addBtns[0].disabled) refuse('The elements of the file cannot be removed", "if (edits.isAdded(sel.id)) removeSelected(); else if (false) refuse('The elements of the file cannot be removed", 'Delete on a file element says nothing'),
  M('key-dispose', R, "document.removeEventListener('keydown', onKey); el.removeEventListener('pointerdown'", "el.removeEventListener('pointerdown'", 'the key listener outlives the dialog'),
  M('key-listen', R, "document.addEventListener('keydown', onKey);", "el.addEventListener('keydown', onKey);", 'the listener is on the panel: keys with the focus elsewhere in the dialog are lost'),
];

const run = (cwd, script) => new Promise((resolve) => {
  const p = spawn(process.execPath, [script], { cwd, stdio: ['ignore', 'pipe', 'pipe'] }); let out = '';
  const t = setTimeout(() => { p.kill('SIGKILL'); resolve({ code: 124, out }); }, 900000);
  p.stdout.on('data', (d) => { out += d; }); p.stderr.on('data', (d) => { out += d; });
  p.on('close', (code) => { clearTimeout(t); resolve({ code, out }); });
});
const copy = () => {
  const dir = mkdtempSync(path.join(os.tmpdir(), 'sf-mut-'));
  cpSync(ROOT, dir, { recursive: true, filter: (s) => !/(^|\/)(node_modules|\.git)(\/|$)/.test(path.relative(ROOT, s)) });
  if (existsSync(path.join(ROOT, 'node_modules'))) symlinkSync(path.join(ROOT, 'node_modules'), path.join(dir, 'node_modules'));
  return dir;
};

if (onlyArg) { for (let i = MUTATIONS.length - 1; i >= 0; i--) if (!onlyArg.includes(MUTATIONS[i].id)) MUTATIONS.splice(i, 1); }
const results = []; let next = 0;
async function worker() {
  while (next < MUTATIONS.length) {
    const m = MUTATIONS[next++]; const dir = copy();
    try {
      const f = path.join(dir, m.file); const src = readFileSync(f, 'utf8'); const n = src.split(m.from).length - 1;
      if (n !== 1) { results.push({ ...m, status: `BAD MUTATION (the text occurs ${n} times)` }); continue; }
      writeFileSync(f, src.replace(m.from, () => m.to));
      const r = await run(dir, 'tests/duplicate-delete.mjs'); const fails = (r.out.match(/^FAIL/gm) || []).length;
      let status = r.code !== 0 ? `killed by duplicate-delete (${fails ? fails + ' failing checks' : 'crash / timeout'})` : 'SURVIVED duplicate-delete';
      if (r.code === 0 && withSel) { const s = await run(dir, 'tests/selection.mjs'); status = s.code !== 0 ? `killed by selection (${(s.out.match(/^FAIL/gm) || []).length} failing checks)` : 'SURVIVED duplicate-delete and selection'; }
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
