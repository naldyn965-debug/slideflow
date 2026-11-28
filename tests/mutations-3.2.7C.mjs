// Mutation checks of Phase 3.2.7-C (the Element Library). Run: node tests/mutations-3.2.7C.mjs [--selection] [--jobs N]
// Each mutation changes ONE thing in a copy of the project (a production file: a wrong constant, a flipped condition, a removed call), runs tests/elements.mjs on the copy and expects it to FAIL ("killed").
// A mutation that survives is a test gap (or an equivalent mutation: one that changes nothing observable; the reason is written in the list). With --selection the survivors are also run against tests/selection.mjs.
// The real project is never touched; the copies are in the system temp directory and are removed afterwards.
import { cpSync, mkdtempSync, readFileSync, writeFileSync, rmSync, symlinkSync, existsSync } from 'node:fs';
import { spawn } from 'node:child_process';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const withSel = process.argv.includes('--selection');
const jobs = Number(process.argv[process.argv.indexOf('--jobs') + 1]) || 3;

const M = (id, file, from, to, why) => ({ id, file, from, to, why });
const MUTATIONS = [
  M('scale', 'js/model/icons.js', 'export const ICON_SCALE = 100;', 'export const ICON_SCALE = 10;', 'path coordinates ten times too coarse'),
  M('arc-sweep', 'js/model/icons.js', 'if (!sweep && dt > 0) dt -= 2 * Math.PI;', 'if (sweep && dt > 0) dt -= 2 * Math.PI;', 'arcs drawn the wrong way round'),
  M('arc-large', 'js/model/icons.js', '(large === sweep ? -1 : 1)', '(large !== sweep ? -1 : 1)', 'large-arc flag ignored (the other centre)'),
  M('arc-pieces', 'js/model/icons.js', 'Math.abs(dt) / (Math.PI / 4)', 'Math.abs(dt) / (Math.PI / 2)', 'arc pieces of 90 degrees instead of 45 (less accurate circles)'),
  M('smooth-s', 'js/model/icons.js', "const [r1x, r1y] = prev === 'C' ? [2 * x - cx2, 2 * y - cy2] : [x, y];", 'const [r1x, r1y] = [x, y];', 'S does not reflect the previous control point'),
  M('relative', 'js/model/icons.js', 'const ox = rel ? x : 0; const oy = rel ? y : 0;', 'const ox = 0; const oy = 0;', 'relative commands treated as absolute'),
  M('after-close', 'js/model/icons.js', "if (closed) { out.push(['M', sx, sy]); closed = false; }", 'if (closed) { closed = false; }', 'no move after a close (DrawingML would continue the old subpath)'),
  M('rounding', 'js/model/icons.js', 'const r = (v) => Math.round(v * ICON_SCALE);', 'const r = (v) => Math.floor(v * ICON_SCALE);', 'coordinates cut instead of rounded'),
  M('label-length', 'js/model/icons.js', 'label.length > 80', 'label.length > 8000', 'labels of any length accepted'),
  M('frame-size', 'js/model/icons.js', 'Math.min(slideW, slideH) * 0.2); const k', 'Math.min(slideW, slideH) * 0.25); const k', 'new icons 25% instead of 20%'),
  M('search-and', 'js/model/icons.js', 'if (!s) { total = 0; break; }', 'if (!s) continue;', 'a query matches when ANY word matches'),
  M('search-inside', 'js/model/icons.js', 'else if (t.length >= 3 && hay.includes(t)) s = 1;', 'else if (hay.includes(t)) s = 1;', 'two letters also match inside words'),
  M('search-category', 'js/model/icons.js', 'icons.filter((ic) => ic.cats.includes(category))', 'icons', 'the category filter does nothing'),
  M('search-punct', 'js/model/icons.js', 'if (!toks.length) return []; ', 'if (!toks.length) return pool.slice(); ', 'only punctuation typed: everything matches'),
  M('fill-colour', 'js/model/textbox.js', "scheme(doc, 'accent1'), ln); sp.append(nv, pr);", "scheme(doc, 'accent2'), ln); sp.append(nv, pr);", 'icon not in the deck\'s accent 1'),
  M('no-outline', 'js/model/textbox.js', "const ln = mk(doc, 'a:ln'); ln.append(mk(doc, 'a:noFill'));\n  pr.append(xf, cg", "const ln = mk(doc, 'a:ln'); ln.append(mk(doc, 'a:noFill'));\n  ln.removeChild(ln.firstChild); pr.append(xf, cg", 'icon with an empty outline (default line)'),
  M('alt-text', 'js/model/textbox.js', 'name: rec.name, descr: rec.label }', 'name: rec.name }', 'no alternative text'),
  M('one-path', 'js/model/textbox.js', "for (const cmds of spec.paths) { // (one <a:path> per part: see parsePathGroups)\n    const path = mk(doc, 'a:path', { w: spec.w, h: spec.h });", "const path = mk(doc, 'a:path', { w: spec.w, h: spec.h });\n  for (const cmds of spec.paths) {", 'all parts in one <a:path> (the fill rule would matter)'),
  M('frame-offset', 'js/model/edit-state.js', 'iconFrame(v.vb, scene.width, scene.height, n)', 'iconFrame(v.vb, scene.width, scene.height, 0)', 'every icon at the same place'),
  M('icon-name', 'js/model/edit-state.js', '({ name: `${v.label} ${xmlId - 1}`, icon', '({ name: `${v.label}`, icon', 'icon names not numbered (not unique)'),
  M('rendered-enable', 'js/ui/rendered.js', 'lib.setEnabled(!off)', 'void 0', 'Icons button stays on while the slide is drawn'),
  M('rendered-select', 'js/ui/rendered.js', "picked = { slide: i, id: r.id }; autoEdit = null;\n    draw(i); // the scene is built again with the new icon in it", "autoEdit = null;\n    draw(i); // the scene is built again with the new icon in it", 'the new icon is not selected'),
  M('lib-stop-keys', 'js/ui/element-library.js', "panel.addEventListener('keydown', (e) => {\n    e.stopPropagation();", "panel.addEventListener('keydown', (e) => {", 'keys typed in the panel reach the dialog'),
  M('lib-stay-open', 'js/ui/element-library.js', 'close(false); onInsert(icon);', 'onInsert(icon);', 'the panel stays open after an insert'),
  M('lib-eager', 'js/ui/element-library.js', 'return {\n    button, panel, open,', 'queueMicrotask(() => ensure());\n  return {\n    button, panel, open,', 'the icon data is loaded at start, not on first open'),
  M('lib-escape', 'js/ui/element-library.js', "q.value = ''; query = ''; rover = 0; refresh(); } else close(true); return; }", 'close(true); return; }', 'Escape closes the panel even when there is a search to clear'),
  M('lib-tile-parts', 'js/ui/element-library.js', "for (const d of ic.d.split('|')) {", "for (const d of [ic.d]) {", 'tiles of multi-part icons get invalid path data'),
  M('lib-fit', 'js/ui/element-library.js', 'fit(); ensure();', 'ensure();', 'the panel can run past the bottom of the dialog'),
  M('lib-enter', 'js/ui/element-library.js', "else if (e.key === 'Enter' && shown.length) { e.preventDefault(); choose(shown[0]); }", "else if (e.key === 'Enter' && shown.length) { e.preventDefault(); }", 'Enter in the search box inserts nothing'),
  M('lib-rel-noopener', 'js/ui/element-library.js', "h('a', { href: ICON_SOURCE.licenseUrl, target: '_blank', rel: 'noopener noreferrer' }", "h('a', { href: ICON_SOURCE.licenseUrl, target: '_blank' }", 'licence link without noopener'),
  M('css-float', 'css/styles.css', '.sf-lib { position: absolute;', '.sf-lib { position: static;', 'the open panel pushes the page around'),
  M('css-font', 'css/styles.css', 'color: var(--ink); font-size: 16px; } /* 16 px: iOS', 'color: var(--ink); font-size: 14px; } /* 16 px: iOS', 'search box below 16 px (iOS zooms)'),
  M('css-tile', 'css/styles.css', 'repeat(auto-fill, minmax(48px, 1fr)); } }', 'repeat(auto-fill, minmax(24px, 1fr)); } }', 'icon tiles too narrow to touch on a phone'),
  M('data-license', 'js/data/icon-library.js', '"license": "CC BY 4.0"', '"license": "MIT"', 'the licence is misdeclared'),
  M('data-parts', 'js/data/icon-library.js', '{"id":"check-double","label":"Check Double","cats":["symbols"]', '{"id":"check-double","label":"Check Double","cats":["nope"]', 'an icon in a category that does not exist'),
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

const results = []; let next = 0;
async function worker() {
  while (next < MUTATIONS.length) {
    const m = MUTATIONS[next++]; const dir = copy();
    try {
      const f = path.join(dir, m.file); const src = readFileSync(f, 'utf8'); const n = src.split(m.from).length - 1;
      if (n !== 1) { results.push({ ...m, status: `BAD MUTATION (the text occurs ${n} times)` }); continue; }
      writeFileSync(f, src.replace(m.from, () => m.to));
      const r = await run(dir, 'tests/elements.mjs'); const fails = (r.out.match(/^FAIL/gm) || []).length;
      let status = r.code !== 0 ? `killed by elements (${fails ? fails + ' failing checks' : 'crash / timeout'})` : 'SURVIVED elements';
      if (r.code === 0 && withSel) { const s = await run(dir, 'tests/selection.mjs'); status = s.code !== 0 ? `killed by selection (${(s.out.match(/^FAIL/gm) || []).length} failing checks)` : 'SURVIVED elements and selection'; }
      results.push({ ...m, status }); console.log(`${m.id.padEnd(18)} ${status}`);
    } finally { rmSync(dir, { recursive: true, force: true }); }
  }
}
await Promise.all(Array.from({ length: jobs }, worker));
results.sort((a, b) => MUTATIONS.findIndex((m) => m.id === a.id) - MUTATIONS.findIndex((m) => m.id === b.id));
const killed = results.filter((r) => /^killed/.test(r.status)).length;
console.log(`\n${killed} of ${results.length} mutations killed`);
for (const r of results) console.log(`${/^killed/.test(r.status) ? '  killed  ' : '  !!      '}${r.id.padEnd(18)} ${r.why} -> ${r.status}`);
process.exit(killed === results.length ? 0 : 1);
