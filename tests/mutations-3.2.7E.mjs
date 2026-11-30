// Mutation checks of Phase 3.2.7-E (Layers & Ordering). Run: node tests/mutations-3.2.7E.mjs [--selection] [--jobs N] [--only id,id]
// Each mutation changes ONE thing in a copy of the project (a production file: a wrong constant, a flipped condition, a removed call), runs tests/layers.mjs on the copy and expects it to FAIL ("killed").
// A mutation that survives is a test gap (or an equivalent mutation: one that changes nothing observable; the reason is written in the list, marked EQUIVALENT). With --selection the survivors are also run against tests/selection.mjs.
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
const E = 'js/model/edit-state.js'; const R = 'js/ui/rendered.js'; const L = 'js/ui/layers.js'; const C = 'css/styles.css';
const MUTATIONS = [
  // --- the model: reorderAdded / layerOrder
  M('front-off-by-one', E, "to === 'front' ? n - 1 :", "to === 'front' ? n - 2 :", 'Bring to front stops one short of the top'),
  M('back-off-by-one', E, "to === 'back' ? 0 :", "to === 'back' ? 1 :", 'Send to back stops one above the bottom'),
  M('forward-two', E, 'Math.min(from + 1, n - 1)', 'Math.min(from + 2, n - 1)', 'Bring forward goes two steps'),
  M('backward-two', E, 'Math.max(from - 1, 0)', 'Math.max(from - 2, 0)', 'Send backward goes two steps'),
  M('forward-noclamp', E, 'Math.min(from + 1, n - 1)', 'from + 1', 'Bring forward on the topmost runs past the end'),
  M('backward-noclamp', E, 'Math.max(from - 1, 0)', 'from - 1', 'Send backward on the lowest runs past the start'),
  M('index-past-end', E, 'Number.isInteger(to) && to >= 0 && to < n ? to : null', 'Number.isInteger(to) && to >= 0 ? to : null', 'an index past the end is accepted'),
  M('index-negative', E, 'Number.isInteger(to) && to >= 0 && to < n ? to : null', 'Number.isInteger(to) && to < n ? to : null', 'a negative index is accepted'),
  M('index-fraction', E, 'Number.isInteger(to) && to >= 0', "typeof to === 'number' && to >= 0", 'a fractional index is accepted'),
  M('bad-position-guard', E, "if (at === null) return { ok: false, reason: 'bad-position' };", '', 'an unknown word / bad index is not refused'),
  M('not-added-guard', E, "const rec = added.get(id); if (!rec) return { ok: false, reason: 'not-added' };", 'const rec = added.get(id);', 'an element of the file / an unknown id throws instead of being refused'),
  M('unchanged-flag', E, 'if (at === from) return done(false, mine.map((r) => r.id));', '', 'a reorder to the place it already has counts as a change (and moves the version)'),
  M('version', E, '      version++;\n      return done(true,', '      return done(true,', 'a reorder does not count as a change of the content'),
  M('changed-flag', E, 'return done(true, next.map((r) => r.id));', 'return done(false, next.map((r) => r.id));', 'a real reorder says changed: false'),
  M('stale-order', E, 'return done(true, next.map((r) => r.id));', 'return done(true, mine.map((r) => r.id));', 'the result carries the order from before the change'),
  M('cross-slide', E, 'const mine = all.filter((r) => r.part === rec.part); const n = mine.length;', 'const mine = all; const n = mine.length;', 'the order is worked out over the elements of every slide'),
  M('slots-reversed', E, '(r.part === rec.part ? next[k++] : r))', '(r.part === rec.part ? next[next.length - 1 - k++] : r))', 'the slide\'s records are written back in reverse'),
  M('other-slides-lost', E, '(r.part === rec.part ? next[k++] : r))', '(r.part === rec.part ? next[k++]  : null)).filter(Boolean)', 'the other slides\' records are dropped when one slide is reordered'),
  M('layer-all-slides', E, 'layerOrder(part) { return [...added.values()].filter((r) => r.part === part).map((r) => r.id); },', 'layerOrder(part) { return [...added.values()].map((r) => r.id); },', 'layerOrder lists the elements of every slide'),
  M('layer-reversed', E, 'layerOrder(part) { return [...added.values()].filter((r) => r.part === part).map((r) => r.id); },', 'layerOrder(part) { return [...added.values()].filter((r) => r.part === part).map((r) => r.id).reverse(); },', 'layerOrder lists topmost first (the scene draws the other way)'),
  // --- the page: the actions
  M('p-redraw', R, 'draw(i); // the scene is built again with the new order; the element stays selected', '// (no redraw)', 'a reorder does not redraw the slide'),
  M('p-reselect', R, 'picked = { slide: i, id }; autoEdit = null;\n    if (!r.changed)', 'autoEdit = null;\n    if (!r.changed)', 'the reordered element is not selected afterwards'),
  M('p-note', R, 'pendingNote = `${said} (preview only: not saved).`;', 'void said;', 'no status line after a reorder'),
  M('p-note-front', R, 'front: `Brought ${q} to the front`', 'front: `Sent ${q} to the front`', 'the status line for Bring to front is wrong'),
  M('p-note-drop', R, '`Moved ${q} to layer ${r.count - r.to} of ${r.count} from the top`', '`Moved ${q} to layer ${r.to + 1} of ${r.count} from the top`', 'a drop reports its place counted from the bottom'),
  M('p-endedit', R, "sel.endEdit('api'); // a text box being edited keeps its draft first\n    const r = edits.reorderAdded", 'const r = edits.reorderAdded', 'a text box being edited is not told to stop before it is reordered (EQUIVALENT: the redraw disposes the selection controller, which keeps the draft on that exit, and the box is drawn again from its record; the test types, reorders by a script click and finds the text still there)'),
  M('p-unchanged', R, 'if (!r.changed) { // already there', 'if (false) { // already there', 'a reorder that changes nothing redraws the slide anyway'),
  M('p-unchanged-msg', R, "'in front of the others' : to === 'back' || to === 'backward' ? 'behind the others'", "'behind the others' : to === 'back' || to === 'backward' ? 'in front of the others'", 'the "already" message names the wrong end'),
  M('p-guard-busy', R, "if (!visible || !handle || !scene || addBtns[0].disabled || !sel || !edits.isAdded(id)) return;\n    const name", "if (!visible || !handle || !scene || !sel || !edits.isAdded(id)) return;\n    const name", 'a reorder is accepted while the slide is being drawn (EQUIVALENT in practice: the buttons and rows are off then, and a request made in that moment cannot be told apart in the finished page)'),
  M('p-guard-file', R, "|| !sel || !edits.isAdded(id)) return;\n    const name", "|| !sel) return;\n    const name", 'a file element reaches the model (EQUIVALENT: the model refuses it with not-added and the page then returns)'),
  M('p-select-guard', R, "|| addBtns[0].disabled || !edits.isAdded(id)) return;\n    sel.select(id);", "|| addBtns[0].disabled) return;\n    sel.select(id);", 'a layer that is not an added element can be selected (EQUIVALENT: the panel lists added elements only)'),
  M('p-select-noop', R, '    sel.select(id); // (ends a text edit', '    // (ends a text edit', 'choosing a row selects nothing'),
  M('p-sync-change', R, 'setActs(id); syncLayers(i, id); say(', 'setActs(id); say(', 'the panel does not follow a selection made on the slide'),
  M('p-sync-draw', R, 'setActs(sel.id); syncLayers(i, sel.id);', 'setActs(sel.id);', 'the panel is not filled after the slide is drawn'),
  M('p-clear-slide', R, 'if (layersFor !== i) { layers.clear(); layersFor = -1; }', '', 'the rows of the old slide stay while another slide is drawn'),
  M('p-off-drawing', R, 'layers.setEnabled(!off); if (off)', 'if (off)', 'the panel stays on while a slide is being drawn'),
  M('p-hold-height', R, "if (held) frame.style.setProperty('min-height', `${held}px`);", '', 'the slide collapses while it is drawn again (the panel under it jumps)'),
  M('p-release-height', R, 'fit(); frame.style.removeProperty(\'min-height\');', 'fit();', 'the held height is never released'),
  M('p-mark-still', R, 'mark(i, true); addOff(true);', 'mark(i); addOff(true);', 'every redraw scrolls the dialog back up to the slide strip'),
  M('p-hint-text', R, "const t = r.paras.map((p) => p.text).join(' ')", "const t = r.paras.map((p) => p.text).join('')", 'the text hint joins paragraphs without a space'),
  // --- the panel: rows, buttons, drag, keys
  M('l-reverse', L, 'items.slice().reverse().map', 'items.slice().map', 'the list shows the lowest first'),
  M('l-hidden', L, 'el.hidden = items.length === 0;', 'el.hidden = false;', 'an empty panel is shown'),
  M('l-ops-swapped', L, "(op === 'front' || op === 'forward' ? k < top : k > 0)", "(op === 'front' || op === 'forward' ? k > 0 : k < top)", 'the up buttons are off where the down buttons should be'),
  M('l-ops-edge', L, "(op === 'front' || op === 'forward' ? k < top : k > 0)", "(op === 'front' || op === 'forward' ? k <= top : k > 0)", 'Bring to front stays on for the topmost'),
  M('l-ops-edge-down', L, "(op === 'front' || op === 'forward' ? k < top : k > 0)", "(op === 'front' || op === 'forward' ? k < top : k >= 0)", 'Send to back stays on for the lowest'),
  M('l-ops-busy', L, 'const on = enabled && k >= 0 && (', 'const on = k >= 0 && (', 'the buttons stay on while the slide is being drawn'),
  M('l-ops-file', L, 'const on = enabled && k >= 0 && (', 'const on = enabled && (', 'the buttons are on with a file element selected'),
  M('l-ask-guard', L, 'if (!enabled || disposed || selected == null || idx(selected) < 0) return; want', 'if (!enabled || disposed) return; want', 'a button asks to reorder with no added element selected (EQUIVALENT: the buttons are off then, and the page refuses a file element)'),
  M('l-move-threshold', L, 'const MOVE_PX = 4;', 'const MOVE_PX = 4000;', 'a drag never starts'),
  M('l-slot-half', L, 'if (y > b.top + b.height / 2) k++; else break;', 'if (y > b.top) k++; else break;', 'the drop slot changes at the top edge of a row instead of its middle'),
  M('l-drop-index', L, 'const to = slot > from ? slot - 1 : slot;', 'const to = slot;', 'dropping below the row\'s own place is off by one'),
  M('l-drop-flip', L, 'onMove(id, n - 1 - to);', 'onMove(id, to);', 'the drop counts from the top, the model from the bottom'),
  M('l-drop-same', L, 'if (to === from) return; // dropped where it was', '', 'dropping where it was asks for a reorder'),
  M('l-esc', L, "if (drag && e.key === 'Escape') {", "if (drag && e.key === 'Escape' && false) {", 'Escape does not cancel a drag'),
  M('l-esc-capture', L, "document.addEventListener('keydown', esc, true);", '', 'the Escape listener is never added'),
  M('l-esc-stop', L, 'e.preventDefault(); e.stopPropagation(); endDrag(); } }; // Escape drops', 'e.preventDefault(); endDrag(); } }; // Escape drops', 'Escape during a drag also reaches other key listeners (EQUIVALENT: preventDefault is what keeps the native dialog from closing, and the only other listener, the page\'s Delete / Ctrl+D handler, ignores Escape; stopPropagation is hygiene)'),
  M('l-button-right', L, "(e.pointerType === 'mouse' && e.button !== 0) || idx(id) < 0", 'idx(id) < 0', 'a right-button press drags'),
  M('l-cancel', L, "grip.addEventListener('pointercancel', lost);", '', 'a cancelled pointer does not end the drag (EQUIVALENT while lostpointercapture also ends it)'),
  M('l-stop-keys', L, "if (e.key !== 'Escape' && e.key !== 'Tab') e.stopPropagation();", '', 'keys typed in the panel reach the dialog (arrows change the slide)'),
  M('l-alt-swap', L, "onOrder(id, e.key === 'ArrowUp' ? 'forward' : 'backward'); return;", "onOrder(id, e.key === 'ArrowUp' ? 'backward' : 'forward'); return;", 'Alt+Up sends backward'),
  M('l-alt-only', L, "(e.key === 'ArrowUp' || e.key === 'ArrowDown') && e.altKey && !e.ctrlKey && !e.metaKey && !e.shiftKey", "(e.key === 'ArrowUp' || e.key === 'ArrowDown') && e.altKey", 'Alt+Shift+Up / Ctrl+Alt+Up reorder'),
  M('l-mods', L, 'if (e.altKey || e.ctrlKey || e.metaKey || e.shiftKey) return;\n    const go', 'const go', 'Shift+Up / Ctrl+Up move the focus'),
  M('l-arrows', L, "{ ArrowUp: k - 1, ArrowDown: k + 1, Home: 0, End: all.length - 1 }[e.key]", "{ ArrowUp: k + 1, ArrowDown: k - 1, Home: 0, End: all.length - 1 }[e.key]", 'Up moves down the list'),
  M('l-restore-focus', L, 'if (enabled) restoreFocus();', '', 'the focus is lost after every redraw'),
  M('l-focus-row', L, 'want = { id: it.id }; onSelect(it.id);', 'onSelect(it.id);', 'the chosen row loses the focus'),
  M('l-focus-btn', L, "want = { act: `layer-${op}` };", "want = null;", 'a button loses the focus after use'),
  M('l-current', L, "'aria-current': String(on)", "'aria-current': 'false'", 'the selected row is not announced'),
  M('l-selected', L, "'data-selected': String(on)", "'data-selected': 'false'", 'the selected row is not marked'),
  M('l-count', L, "items.length === 1 ? '1 layer' : `${items.length} layers`", "`${items.length} layers`", '"1 layers"'),
  M('l-pick-busy', L, 'onclick: () => { if (enabled && !disposed) { want', 'onclick: () => { if (!disposed) { want', 'a row can be chosen while the slide is being drawn (EQUIVALENT in practice: the redraw that follows re-syncs the selection)'),
  M('l-down-busy', L, 'if (!enabled || disposed || drag || !e.isPrimary', 'if (disposed || drag || !e.isPrimary', 'a drag can start while the slide is being drawn (EQUIVALENT in practice: sync() ends it when the draw finishes)'),
  // --- the stylesheet
  M('c-hidden', C, '.sf-layers[hidden] { display: none; }', '', 'a hidden panel is still shown (its display rule wins over [hidden])'),
  M('c-touch', C, 'cursor: grab; user-select: none; -webkit-user-select: none; touch-action: none;', 'cursor: grab; user-select: none; -webkit-user-select: none;', 'a finger on the grip scrolls the page instead of dragging'),
  M('c-drop-line', C, '.sf-layer[data-drop="before"]::before { top: -3px; }', '.sf-layer[data-drop="before"]::before { top: 40px; }', 'the drop line is drawn in the wrong place'),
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
      if (n !== 1) { results.push({ ...m, status: `BAD MUTATION (the text occurs ${n} times)` }); console.log(`${m.id.padEnd(18)} BAD MUTATION (${n} times)`); continue; }
      writeFileSync(f, src.replace(m.from, () => m.to));
      const r = await run(dir, 'tests/layers.mjs'); const fails = (r.out.match(/^FAIL/gm) || []).length;
      let status = r.code !== 0 ? `killed by layers (${fails ? fails + ' failing checks' : 'crash / timeout'})` : 'SURVIVED layers';
      if (r.code === 0 && withSel) { const s = await run(dir, 'tests/selection.mjs'); status = s.code !== 0 ? `killed by selection (${(s.out.match(/^FAIL/gm) || []).length} failing checks)` : 'SURVIVED layers and selection'; }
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
