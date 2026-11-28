// Checks js/data/icon-library.js against the Font Awesome files it was made from (run after tools/make_icon_library.py; needs Playwright's Chromium):
//   node tools/check_icon_library.mjs --fa node_modules/@fortawesome/fontawesome-free [--write-exclude out.json]
// For every icon: (1) each part is the same under the non-zero and the even-odd fill rule, (2) all parts drawn one over the other look like the original icon drawn non-zero. A difference is counted in pixels of
// a 128 px picture (for the original: the summed difference of the coverage, so that the tiny error of replacing arcs by curves does not count); more than TOL pixels is a failure (the failing ids can be written to a JSON file that make_icon_library.py takes with --exclude-file).
import { chromium } from 'playwright';
import { readFileSync, writeFileSync } from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
const arg = (n) => { const i = process.argv.indexOf(n); return i > 0 ? process.argv[i + 1] : null; };
const fa = arg('--fa'); if (!fa) { console.error('--fa <@fortawesome/fontawesome-free> is required'); process.exit(2); }
const { ICONS } = await import(path.join(path.dirname(fileURLToPath(import.meta.url)), '../js/data/icon-library.js'));
const orig = Object.fromEntries(ICONS.map((ic) => [ic.id, readFileSync(path.join(fa, 'svgs/solid', ic.id + '.svg'), 'utf8').match(/\sd="([^"]+)"/)[1]]));
const b = await chromium.launch(); const pg = await b.newPage();
const TOL = 150;
const res = await pg.evaluate(({ icons, orig, TOL }) => {
  const S = 128; const c = document.createElement('canvas'); c.width = S; c.height = S; const g = c.getContext('2d', { willReadFrequently: true });
  const svg = document.createElementNS('http://www.w3.org/2000/svg', 'svg'); const pe = document.createElementNS('http://www.w3.org/2000/svg', 'path'); svg.append(pe); document.body.append(svg);
  // a glyph that reaches outside its own view box was moved inside by the generator (tools/make_icon_library.py): the original is moved the same way
  const shift = (d) => { pe.setAttribute('d', d); const b = pe.getBBox(); return [b.x < -0.05 ? -b.x + 0.1 : 0, b.y < -0.05 ? -b.y + 0.1 : 0]; };
  const raster = (ic, ds, rule, off = [0, 0]) => { g.setTransform(1, 0, 0, 1, 0, 0); g.clearRect(0, 0, S, S); const k = S / Math.max(ic.vb[0], ic.vb[1]); g.setTransform(k, 0, 0, k, off[0] * k, off[1] * k); for (const d of ds) g.fill(new Path2D(d), rule); const a = g.getImageData(0, 0, S, S).data; const m = new Uint8Array(S * S); for (let i = 0; i < m.length; i++) m[i] = a[i * 4 + 3]; return m; };
  const diff = (a, b) => { let n = 0; for (let i = 0; i < a.length; i++) n += Math.abs(a[i] - b[i]); return Math.round(n / 255); };
  const fails = [];
  for (const ic of icons) {
    const parts = ic.d.split('|'); let worst = 0;
    for (const d of parts) worst = Math.max(worst, diff(raster(ic, [d], 'nonzero'), raster(ic, [d], 'evenodd')));
    const vs = diff(raster(ic, parts, 'nonzero'), raster(ic, [orig[ic.id]], 'nonzero', shift(orig[ic.id])));
    if (worst > TOL || vs > TOL) fails.push([ic.id, worst, vs]);
  }
  return fails;
}, { icons: ICONS, orig, TOL });
await b.close();
console.log(`${ICONS.length} icons checked, ${res.length} failing (rule difference inside a part, difference from the original): ${JSON.stringify(res)}`);
const out = arg('--write-exclude'); if (out) writeFileSync(out, JSON.stringify(res.map((r) => r[0])));
process.exit(res.length ? 1 : 0);
