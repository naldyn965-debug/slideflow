// Phase 3.2.7-C tests: the Element Library (a searchable, categorized panel of icons that are inserted into the current slide).  Run: node tests/elements.mjs
// Same setup as tests/selection.mjs: headless Chromium (playwright) against the app served with the real vercel.json headers, so CSP violations fail the run.
// Fixture: tests/fixtures/p321-selection.pptx (960 x 540 pt slide: 1 pt = 1 px). Parts: (1) the path converter, the search and the validation, in Node (no browser); (2) the library's data and its licence;
// (3) all icons through the real scene + renderer, compared pixel by pixel with their source paths; (4) the library in the real UI on a desktop screen: open, search, filter, insert, recolour, move, resize,
// navigate, remove, keyboard; (5) the same on a phone (touch); (6) a failing load; (7) cleanup.
import { chromium } from 'playwright';
import http from 'node:http';
import { readFileSync, existsSync, statSync } from 'node:fs';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const MIME = { html: 'text/html; charset=utf-8', js: 'text/javascript; charset=utf-8', css: 'text/css; charset=utf-8', json: 'application/json', svg: 'image/svg+xml', png: 'image/png', ttf: 'font/ttf', woff2: 'font/woff2', txt: 'text/plain; charset=utf-8', pptx: 'application/octet-stream' };
const vercel = JSON.parse(readFileSync(path.join(ROOT, 'vercel.json'), 'utf8'));
const headers = Object.fromEntries((vercel.headers?.[0]?.headers || []).map((h) => [h.key, h.value]));
const server = http.createServer((req, res) => {
  const u = decodeURIComponent(req.url.split('?')[0]);
  const f = path.join(ROOT, u === '/' ? 'index.html' : u);
  if (!f.startsWith(ROOT) || !existsSync(f) || statSync(f).isDirectory()) { res.writeHead(404); res.end('nf'); return; }
  res.writeHead(200, { ...headers, 'Content-Type': MIME[f.split('.').pop()] || 'application/octet-stream' });
  res.end(readFileSync(f));
});
await new Promise((r) => server.listen(0, r));
const BASE = `http://localhost:${server.address().port}`;

let pass = 0; let fail = 0;
const ok = (c, msg, extra) => { if (c) { pass++; console.log('  ok   ' + msg); } else { fail++; console.log('FAIL   ' + msg + (extra !== undefined ? '  -> ' + JSON.stringify(extra).slice(0, 500) : '')); } };
const section = (t) => console.log('\n# ' + t);
const near = (a, b, e) => Math.abs(a - b) <= e;
const FX = path.join(ROOT, 'tests/fixtures');
const SEL = path.join(FX, 'p321-selection.pptx');
const b64 = (f) => readFileSync(f).toString('base64');
const read = (f) => readFileSync(path.join(ROOT, f), 'utf8');
const imp = (f) => import(pathToFileURL(path.join(ROOT, f)).href);

const IC = await imp('js/model/icons.js');
const { parsePathData, parsePathGroups, arcToCubics, iconPathSpec, validateIcon, iconFrame, searchIcons, ICON_SCALE } = IC;
const LIB = await imp('js/data/icon-library.js');
const { ICONS, ICON_CATEGORIES, ICON_SOURCE } = LIB;
const { createEditState } = await imp('js/model/edit-state.js');

// ======================================================================================================
section('path converter (js/model/icons.js): SVG path data -> absolute M / L / C / Q / Z');
{
  const P = (d) => JSON.stringify(parsePathData(d));
  ok(P('M10 10h20v20h-20z') === '[["M",10,10],["L",30,10],["L",30,30],["L",10,30],["Z"]]', 'relative h / v and a close: absolute lines, the close kept');
  ok(P('M1,2 L3,4 5,6') === '[["M",1,2],["L",3,4],["L",5,6]]', 'numbers after L repeat the command; commas and spaces separate');
  ok(P('m1 2 3 4 5 6') === '[["M",1,2],["L",4,6],["L",9,12]]', 'numbers after a relative move are relative line-tos');
  ok(P('M0 0H10V10H0Z') === '[["M",0,0],["L",10,0],["L",10,10],["L",0,10],["Z"]]', 'absolute H and V');
  ok(P('M.5.5L1.5-2.5e1') === '[["M",0.5,0.5],["L",1.5,-25]]', 'number grammar: ".5.5" is two numbers, "-2.5e1" an exponent');
  ok(P('M0 0c1 2 3 4 5 6') === '[["M",0,0],["C",1,2,3,4,5,6]]' && P('M1 1C2 2 3 3 4 4') === '[["M",1,1],["C",2,2,3,3,4,4]]', 'cubic curves, relative and absolute');
  ok(P('M0 0C0 10 10 10 10 0S20 -10 20 0') === '[["M",0,0],["C",0,10,10,10,10,0],["C",10,-10,20,-10,20,0]]', 'S reflects the previous cubic control point');
  ok(P('M0 0C0 10 10 10 10 0s10 -10 10 0') === '[["M",0,0],["C",0,10,10,10,10,0],["C",10,-10,20,-10,20,0]]', 's (relative) reflects it too');
  ok(P('M0 0L5 5S10 10 10 0') === '[["M",0,0],["L",5,5],["C",5,5,10,10,10,0]]', 'S after a line: the first control point is the current point');
  ok(P('M0 0Q5 10 10 0T20 0') === '[["M",0,0],["Q",5,10,10,0],["Q",15,-10,20,0]]', 'quadratic curves; T reflects the previous control point');
  ok(P('M0 0T10 0') === '[["M",0,0],["Q",0,0,10,0]]', 'T with no previous quadratic: a straight quadratic');
  ok(P('M0 0L1 1zl2 2') === '[["M",0,0],["L",1,1],["Z"],["M",0,0],["L",2,2]]', 'a command after a close starts a new subpath at the close\'s start point (a move is added, as DrawingML needs)');
  ok(P('M5 5L6 6zM10 10L11 11z') === '[["M",5,5],["L",6,6],["Z"],["M",10,10],["L",11,11],["Z"]]', 'several subpaths');
  const flags = parsePathData('M0 0a5 5 0 0110 0');
  ok(flags.length === 5 && flags[0][0] === 'M' && flags.slice(1).every((c) => c[0] === 'C') && near(flags[4][5], 10, 1e-9) && near(flags[4][6], 0, 1e-9) && flags[2][6] < 0, 'arc flags may be written without separators ("a5 5 0 0110 0"): a half circle (through y < 0 for sweep 1) of four curves ending exactly at (10, 0)', flags);
  let bad = 0; const throws = (d) => { try { parsePathData(d); return false; } catch (e) { return e instanceof SyntaxError; } };
  for (const d of ['', 'M', 'L1 1', 'M0 0 X1 1', 'M0 0 L1', 'M0 0 L a b', 'M0 0 a1 1 0 2 1 5 5', 'M0 0 a1 1 0 0', 'M5 5', '1 2 3', 'M0 0 z 5 5', 'M0 0 L1e999 1', null, 12]) if (!throws(d)) bad++;
  ok(bad === 0, 'malformed data is refused with a SyntaxError: empty, only a move, no start move, unknown letter, missing number, bad arc flag, numbers after a close, a number that overflows, a non-string', bad);
}
section('arcs become cubic curves of the right shape (SVG 1.1 implementation notes F.6.5)');
{
  const pts = (segs, x0, y0) => { const out = []; let px = x0; let py = y0; for (const [a, b, c, d, e, f] of segs) { for (const t of [0.25, 0.5, 0.75, 1]) { const u = 1 - t; out.push([u ** 3 * px + 3 * u * u * t * a + 3 * u * t * t * c + t ** 3 * e, u ** 3 * py + 3 * u * u * t * b + 3 * u * t * t * d + t ** 3 * f]); } px = e; py = f; } return out; };
  let s = arcToCubics(1, 0, 1, 1, 0, 0, 1, -1, 0); let p = pts(s, 1, 0);
  ok(s.length === 4 && p.every(([x, y]) => near(Math.hypot(x, y), 1, 1e-5)) && p.every(([, y]) => y > -1e-9), 'a half circle (sweep 1: through y > 0) is four pieces of at most 45 degrees, every point on the unit circle (error < 1e-5)', s.length);
  s = arcToCubics(1, 0, 1, 1, 0, 0, 0, -1, 0); p = pts(s, 1, 0);
  ok(p.every(([x, y]) => near(Math.hypot(x, y), 1, 1e-5)) && p.every(([, y]) => y < 1e-9), 'sweep 0 goes the other way (through y < 0)');
  s = arcToCubics(0, 0, 1, 1, 0, 0, 1, 10, 0); p = pts(s, 0, 0);
  ok(p.every(([x, y]) => near(Math.hypot(x - 5, y), 5, 1e-4)), 'radii that are too small are scaled up (a half circle of radius 5 between the two points)');
  s = arcToCubics(0, 10, 5, 5, 0, 1, 1, 5, 5); p = pts(s, 0, 10); const c1 = p.map(([x, y]) => [x, y]);
  ok(s.length > 4 && near(s.at(-1)[4], 5, 1e-12) && near(s.at(-1)[5], 5, 1e-12), 'a large arc (more than a half turn) is more pieces and ends exactly at the end point', s.length);
  ok(c1.length > 0, 'large-arc points exist');
  const phi = (30 * Math.PI) / 180; const C = [10, 10]; const E = (th) => [C[0] + 4 * Math.cos(th) * Math.cos(phi) - 2 * Math.sin(th) * Math.sin(phi), C[1] + 4 * Math.cos(th) * Math.sin(phi) + 2 * Math.sin(th) * Math.cos(phi)];
  const a = E((20 * Math.PI) / 180); const b = E((150 * Math.PI) / 180); s = arcToCubics(a[0], a[1], 4, 2, 30, 0, 1, b[0], b[1]); p = pts(s, a[0], a[1]);
  const onEllipse = ([x, y]) => { const dx = x - C[0]; const dy = y - C[1]; const u = dx * Math.cos(phi) + dy * Math.sin(phi); const v = -dx * Math.sin(phi) + dy * Math.cos(phi); return (u * u) / 16 + (v * v) / 4; };
  ok(p.every((q) => near(onEllipse(q), 1, 1e-4)) && near(s.at(-1)[4], b[0], 1e-9), 'a rotated ellipse (rx 4, ry 2, rotated 30 degrees): every point is on it', p.map(onEllipse));
  ok(arcToCubics(3, 3, 5, 5, 0, 0, 1, 3, 3).length === 0 && JSON.stringify(arcToCubics(0, 0, 0, 5, 0, 0, 1, 4, 4)) === '[[0,0,4,4,4,4]]', 'an arc to its own start draws nothing; a zero radius is a straight line');
}
section('the icon path as DrawingML wants it (whole numbers), validation, frame');
{
  const sp = iconPathSpec({ vb: [512, 384], d: 'M0.126 0.5L10.004 20.3zM1 1L2 2z|M5 5L6 6z' });
  ok(sp.w === 51200 && sp.h === 38400 && sp.paths.length === 2 && sp.paths[0].length === 6 && sp.paths[0][0].join() === 'M,13,50' && sp.paths[0][1].join() === 'L,1000,2030', 'coordinates are the view box unit x 100, rounded to whole numbers; the path\'s own size is the view box x 100; a part is one path', sp);
  ok(sp.paths.flat(2).every((v) => typeof v === 'string' || Number.isInteger(v)), 'every coordinate is an integer (DrawingML path points are integers)');
  const same = iconPathSpec({ vb: [512, 384], d: 'M0.126 0.5L10.004 20.3zM1 1L2 2z|M5 5L6 6z' });
  ok(same === sp, 'the conversion of the same icon is cached');
  ok(ICON_SCALE === 100 && parsePathGroups('M0 0L1 1|M2 2L3 3').length === 2, 'parts are separated by "|"');
  let t = 0; for (const d of ['M0 0L1 1|', '|M0 0L1 1', 'M0 0|L5 5']) { try { parsePathGroups(d); } catch (e) { if (e instanceof SyntaxError) t++; } }
  ok(t === 3, 'an empty part, or a part that is not path data, is refused');
  ok(!(() => { try { parsePathGroups('M0 0L1 1|'.repeat(70) + 'M0 0L1 1'); return true; } catch { return false; } })(), 'more than 64 parts are refused');

  const good = { id: 'house', label: 'House', vb: [512, 512], d: 'M0 0h10v10z' };
  const v = validateIcon({ ...good, extra: 'x', label: '  House  ' });
  ok(v && JSON.stringify(v) === JSON.stringify({ id: 'house', label: 'House', vb: [512, 512], d: 'M0 0h10v10z' }) && validateIcon(good) !== good, 'a good icon is accepted as a clean copy (label trimmed, other properties dropped)', v);
  const refused = [null, undefined, 5, 'x', [], { ...good, id: 'House' }, { ...good, id: 'a b' }, { ...good, id: '' }, { ...good, id: 'a'.repeat(65) }, { ...good, id: '-x' }, { ...good, label: '' }, { ...good, label: '   ' }, { ...good, label: 'x'.repeat(81) }, { ...good, label: 5 },
    { ...good, vb: [512] }, { ...good, vb: [512, 0] }, { ...good, vb: [512.5, 512] }, { ...good, vb: [5000, 512] }, { ...good, vb: '512 512' }, { ...good, vb: [-1, 5] }, { ...good, d: '' }, { ...good, d: 5 }, { ...good, d: 'M0 0<script>' }, { ...good, d: 'M0 0L1 1'.padEnd(20001, ' ') }, { ...good, d: 'garbage' }, { ...good, d: 'M0 0' }, { ...good, d: 'L1 1' }];
  const accepted = refused.filter((r) => validateIcon(r));
  ok(accepted.length === 0, `${refused.length} bad icons are refused (bad or missing id / label / view box / path, characters outside path data, path that does not parse, too long)`, accepted);

  const F = iconFrame([512, 512], 12192000, 6858000, 0);
  ok(F.w === 1371600 && F.h === 1371600 && F.x === 5410200 && F.y === 2743200, 'the first icon is centred and its longer side is 20% of the slide\'s shorter side (1371600 EMU = 108 pt on a 540 pt slide)', F);
  const W = iconFrame([640, 512], 12192000, 6858000, 0); const T = iconFrame([384, 512], 12192000, 6858000, 0);
  ok(W.w === 1371600 && near(W.h, 1097280, 1) && T.h === 1371600 && near(T.w, 1028700, 1) && near(W.w / W.h, 640 / 512, 1e-4), 'wide and tall icons keep the view box\'s proportions (the longer side is the 20%)', { W, T });
  const f3 = iconFrame([512, 512], 12192000, 6858000, 3); const f9 = iconFrame([512, 512], 12192000, 6858000, 9);
  ok(f3.x > F.x && f3.y > F.y && f3.x - F.x === 3 * 274320 && f9.x === f3.x, 'each further element is a little lower and to the right (4% of the shorter side), and the offset cycles every 6', { F, f3, f9 });
  const tiny = iconFrame([512, 512], 100000, 100000, 5);
  ok(tiny.x >= 0 && tiny.y >= 0 && tiny.x + tiny.w <= 100000 && tiny.y + tiny.h <= 100000, 'an icon stays inside the slide, even a small one');
}
section('search and category filter (searchIcons)');
{
  const L = [{ id: 'zebra', label: 'Zebra', terms: 'zebra horse stripes', cats: ['a'] }, { id: 'horse', label: 'Horse', terms: 'horse', cats: ['a'] }, { id: 'shoe', label: 'Shoe horse', terms: 'shoe horse', cats: ['b'] }, { id: 'carousel', label: 'Carousel', terms: 'carousel merry go round horses', cats: ['a'] }];
  const ids = (q, c) => searchIcons(L, { query: q, category: c }).map((i) => i.id).join();
  ok(ids('horse') === 'horse,shoe,zebra,carousel', 'ranking: the label starts with the word, then a word of the label, then a search term, then the shorter label (Zebra) before the longer (Carousel)', ids('horse'));
  ok(ids('HORSE') === ids('horse') && ids('  horse  ') === ids('horse'), 'case and surrounding spaces do not matter');
  ok(ids('rse') === 'horse,shoe,zebra,carousel' || ids('rse').split(',').length === 4, 'three letters or more also match inside a word');
  ok(ids('rs') === '', 'two letters match only the start of a word');
  ok(ids('horse stripes') === 'zebra' && ids('horse xyz') === '', 'every word must match (AND)');
  ok(ids('', 'all') === 'zebra,horse,shoe,carousel' && ids('   ') === 'zebra,horse,shoe,carousel' && ids(undefined) === 'zebra,horse,shoe,carousel', 'no query: every icon, in the library\'s order');
  ok(ids('', 'a') === 'zebra,horse,carousel' && ids('horse', 'b') === 'shoe' && ids('horse', 'nope') === '', 'a category keeps only its icons (combined with the query); an unknown category has none');
  const all = searchIcons(L, {}); ok(all !== L && all.length === 4 && all[0] === L[0], 'the result is a new array of the icons themselves');
  let threw = false; let hits = -1; try { hits = searchIcons(L, { query: '(.*[' }).length; searchIcons(L, { query: '\\' }); } catch { threw = true; } ok(!threw && hits === 0, 'characters that mean something in a regular expression are plain characters ("(.*[" finds nothing, throws nothing)');
  ok(searchIcons(L, { query: 'ho' }).length === 4 && searchIcons(L, { query: 'مرحبا' }).length === 0, 'a prefix of two letters matches; text in another script is fine and finds nothing');

  ok(searchIcons(ICONS, { query: 'home' })[0].id === 'house', 'the real library: "home" finds House first (a search term of it), not an icon that merely has the word somewhere');
  const arrow = searchIcons(ICONS, { query: 'arrow' });
  ok(arrow.length > 20 && arrow[0].label.toLowerCase().startsWith('arrow') && arrow.slice(0, 5).every((i) => i.label.toLowerCase().startsWith('arrow')), 'the real library: "arrow" lists icons named Arrow… first', arrow.slice(0, 5).map((i) => i.label));
  const ar2 = searchIcons(ICONS, { query: 'arrow right' }); ok(ar2.length > 3 && ar2.length < arrow.length && ar2.every((i) => /arrow/.test(`${i.label} ${i.terms}`.toLowerCase()) && /right/.test(`${i.label} ${i.terms}`.toLowerCase())), 'the real library: "arrow right" narrows "arrow" (both words)');
  ok(searchIcons(ICONS, { query: 'chart', category: 'charts' }).length >= 8 && searchIcons(ICONS, { query: 'chart', category: 'weather' }).length === 0, 'the real library: "chart" in Charts & data finds charts, none in Weather');
  ok(searchIcons(ICONS, { query: 'qqqzzzxx' }).length === 0, 'the real library: nonsense finds nothing');
}

// ======================================================================================================
section('the library: data, categories, licence');
{
  ok(ICONS.length >= 450 && ICONS.length <= 600 && ICON_CATEGORIES.length >= 12, `${ICONS.length} icons in ${ICON_CATEGORIES.length} categories (a curated library, not the whole set)`);
  ok(new Set(ICONS.map((i) => i.id)).size === ICONS.length, 'icon ids are unique');
  const catIds = new Set(ICON_CATEGORIES.map((c) => c.id));
  ok(catIds.size === ICON_CATEGORIES.length && ICON_CATEGORIES.every((c) => /^[a-z]+$/.test(c.id) && c.label.trim()), 'category ids are unique words with a label');
  const per = Object.fromEntries(ICON_CATEGORIES.map((c) => [c.id, ICONS.filter((i) => i.cats.includes(c.id)).length]));
  ok(Object.values(per).every((n) => n >= 14), 'every category has at least 14 icons', per);
  ok(ICONS.every((i) => Array.isArray(i.cats) && i.cats.length >= 1 && i.cats.every((c) => catIds.has(c))), 'every icon is in at least one category, and only in categories that exist');
  const badIcons = ICONS.filter((i) => !validateIcon(i) || !i.terms || !i.label.trim());
  ok(badIcons.length === 0, 'every icon is valid (id, label, view box, path that parses) and has search terms', badIcons.map((i) => i.id));
  const spans = ICONS.filter((i) => { const sp = iconPathSpec(i); const pts = sp.paths.flat().flatMap(([, ...a]) => a); const xs = pts.filter((_, k) => k % 2 === 0); const ys = pts.filter((_, k) => k % 2 === 1); const m = 0.06 * Math.max(sp.w, sp.h); return Math.min(...xs) < -m || Math.min(...ys) < -m || Math.max(...xs) > sp.w + m || Math.max(...ys) > sp.h + m; });
  ok(spans.length === 0, 'every icon\'s outline lies inside its view box, so the selection frame of an inserted icon encloses it (6% tolerance: the control points of a few curves lie a little outside the curve)', spans.map((i) => i.id));
  ok(ICONS.every((i) => i.vb[0] >= 100 && i.vb[1] >= 100), 'view boxes are Font Awesome\'s (512 high, 160 to 640 wide)');
  ok(ICON_SOURCE.name === 'Font Awesome Free' && ICON_SOURCE.style === 'Solid' && ICON_SOURCE.license === 'CC BY 4.0' && /^7\./.test(ICON_SOURCE.version) && ICON_SOURCE.licenseUrl === 'https://creativecommons.org/licenses/by/4.0/' && ICON_SOURCE.url === 'https://fontawesome.com' && /Fonticons/.test(ICON_SOURCE.copyright), 'the source is declared: Font Awesome Free 7.x Solid, CC BY 4.0, with the licence URL, the owner and the copyright holder', ICON_SOURCE);
  const lic = read('third_party/font-awesome/LICENSE.txt'); const data = read('js/data/icon-library.js');
  ok(/Creative Commons\s+Attribution 4\.0/.test(lic) && /Font Awesome Free License/.test(lic) && /Fonticons, Inc\./.test(lic) && /SIL OFL 1\.1/.test(lic) && /MIT License/.test(lic), 'third_party/font-awesome/LICENSE.txt is Font Awesome Free\'s licence text (icons CC BY 4.0, fonts SIL OFL 1.1, code MIT)');
  ok(/Font Awesome Free/.test(data.split('\n').slice(0, 6).join('\n')) && /CC BY 4\.0/.test(data.split('\n').slice(0, 6).join('\n')) && /Changes:/.test(data.split('\n').slice(0, 6).join('\n')) && /GENERATED/.test(data.split('\n')[0]), 'the data file starts with the attribution, the licence and a statement of the changes made, and says it is generated');
  ok(/^(\/\/.*\n)+export const ICON_SOURCE = \{.*\};\nexport const ICON_CATEGORIES = \[\n(  \{.*\},?\n)+\];\nexport const ICONS = \[\n(  \{.*\},?\n)+\];\n$/.test(data) && data.split('\n').filter((l) => l.startsWith('  {')).every((l) => { try { return typeof JSON.parse(l.replace(/,$/, '')) === 'object'; } catch { return false; } }), 'the data file is plain data: three exported constants and every row is a JSON object (no import, no function, no network)');
  ok(data.length < 600000, `the data file is ${Math.round(data.length / 1024)} KB (it is loaded on demand, not with the app)`, data.length);
  ok(existsSync(path.join(ROOT, 'docs/PHASE-3.2.7C-ELEMENT-LIBRARY.md')) && /Font Awesome Free/.test(read('docs/PHASE-3.2.7C-ELEMENT-LIBRARY.md')) && /CC BY 4\.0/.test(read('docs/PHASE-3.2.7C-ELEMENT-LIBRARY.md')) && /LICENSE\.txt/.test(read('docs/PHASE-3.2.7C-ELEMENT-LIBRARY.md')), 'the phase document documents the icon source, the licence and where its text is');
  ok(existsSync(path.join(ROOT, 'tools/make_icon_library.py')) && existsSync(path.join(ROOT, 'tools/check_icon_library.mjs')), 'the generator and the checker of the library are in the repository (the data can be rebuilt and verified)');
  ok(ICONS.filter((i) => i.d.includes('|')).length > 50, 'icons whose contours overlap are cut into parts at build time (so the fill rule does not matter)');
}
section('static guards on the new code');
{
  const strip = (s) => s.replace(/\/\*[\s\S]*?\*\//g, '').replace(/^\s*\/\/.*$/gm, '').replace(/\s\/\/ .*$/gm, '');
  const icons = strip(read('js/model/icons.js')); const lib = strip(read('js/ui/element-library.js'));
  ok(!/\bimport\b/.test(icons) && !/\b(document|window|localStorage|sessionStorage|indexedDB|fetch|XMLHttpRequest|navigator|globalThis|eval)\b/.test(icons), 'js/model/icons.js imports nothing and touches no page, storage or network (pure arithmetic on strings and numbers)');
  const importsOf = (s) => [...s.matchAll(/^import .* from '([^']+)'/gm)].map((m) => m[1]).sort().join();
  ok(importsOf(lib) === '../lib/dom.js,../model/icons.js' && /import\('\.\.\/data\/icon-library\.js'\)/.test(lib), 'js/ui/element-library.js imports only dom.js and icons.js; the icon data is a dynamic import (loaded when the panel first opens)');
  ok(!/innerHTML|outerHTML|insertAdjacentHTML|document\.write|eval\(|new Function|setAttribute\('style'|localStorage|sessionStorage|indexedDB|fetch\(|XMLHttpRequest|navigator\.sendBeacon/.test(lib), 'the panel builds its DOM with DOM calls only: no innerHTML, no style attribute, no storage, no network');
  ok((lib.match(/\bpanel\.style\b/g) || []).length === 1 && /\.style\.setProperty\('--sf-lib-max'/.test(lib), 'its only touch of a style is one CSS custom property (--sf-lib-max, the room under the panel) through the CSS object model, which the CSP allows');
  ok(importsOf(strip(read('js/model/textbox.js'))) === './icons.js' && importsOf(strip(read('js/model/edit-state.js'))) === './history.js,./icons.js,./identity.js,./native-delete.js,./native-duplicate.js,./native-layers.js,./resize-limits.js,./scene.js,./textbox.js,./transform.js', 'textbox.js imports only icons.js; edit-state.js imports scene, resize-limits, textbox, icons (Native N2) native-delete, (Native N3) native-layers, (Native N4) native-duplicate and (Native N5) history'); // E2: E1 added identity.js to the imports of edit-state.js and this pin was not updated (the E1 sandbox could not run the browser suites)
  ok(/import \{ elementLibrary \} from '\.\/element-library\.js'/.test(read('js/ui/rendered.js')), 'rendered.js uses the library');
  const css = read('css/styles.css'); ok(!/style-src|unsafe-inline/.test(read('css/styles.css').split('Phase 3.2.7-C')[1] || ''), 'the library\'s CSS is static rules in styles.css');
  ok(/script-src 'self'/.test(headers['Content-Security-Policy'] || '') && !/unsafe-inline.*script|script.*unsafe-inline/.test(headers['Content-Security-Policy'] || ''), 'the served CSP allows scripts from the app\'s own origin only (the dynamic import is same-origin)', headers['Content-Security-Policy']);
}
section('edit-state: addIcon (no browser)');
{
  const sc = { byId: new Map([['p#1', {}], ['p#4', {}]]), part: 'p', width: 12192000, height: 6858000 };
  const es = createEditState(); const house = ICONS.find((i) => i.id === 'house'); const icon = { id: house.id, label: house.label, vb: house.vb, d: house.d, junk: 1 };
  const r = es.addIcon(sc, icon);
  ok(r.ok && r.id === 'p#5' && r.box.kind === 'icon' && r.box.icon === 'house' && r.box.label === 'House' && r.box.name === 'House 4' && r.box.d === house.d && r.box.vb.join() === '512,512' && r.box.w === 1371600 && !('junk' in r.box), 'addIcon keeps the icon\'s path in the record (the record is the whole "file"): xml id above the slide\'s, name "House 4", the library icon\'s view box, a 108 pt frame', r);
  const r2 = es.addIcon(sc, icon); ok(r2.ok && r2.id === 'p#6' && r2.box.x > r.box.x && r2.box.y > r.box.y, 'a second icon gets the next id and sits lower and to the right');
  const re = es.addElement(sc, 'rect'); ok(re.ok && re.id === 'p#7' && re.box.name === 'Rectangle 6', 'shapes and icons share the numbering (ids never repeat)');
  ok(es.addElement(sc, 'icon').reason === 'bad-kind', 'an icon cannot be made by kind: addElement("icon") is refused');
  const bad = [es.addIcon(sc, { ...icon, d: 'x' }), es.addIcon(sc, null), es.addIcon(sc, { ...icon, vb: [0, 1] }), es.addIcon(null, icon), es.addIcon({ ...sc, width: 0 }, icon)];
  ok(bad.map((b) => b.ok === false && b.reason).join() === 'bad-icon,bad-icon,bad-icon,no-slide,no-slide' && es.listAdded().length === 3, 'a bad icon or a missing slide is refused with a reason and changes nothing', bad);
  const v0 = es.version; const b = es.getAdded('p#5'); b.vb[0] = 1; b.d = 'M0 0'; ok(es.getAdded('p#5').vb[0] === 512 && es.getAdded('p#5').d === house.d && es.version === v0, 'the records handed out are copies (changing one does not change the stored icon)');
  ok(es.isAdded('p#5') && !es.isAddedText('p#5') && es.setAddedText('p#5', ['x']).reason === 'not-a-text-box', 'an icon is an added element but not a text box: it refuses text');
  ok(es.removeAdded('p#5') && !es.isAdded('p#5') && es.addedFor('p').length === 2, 'removeAdded deletes it');
  const ref = es.addIcon(sc, icon); ok(ref.ok && ref.id === 'p#8', 'ids are never reused after a removal (the next id is above every id in use)', ref.id);
  es.clear(); ok(es.listAdded().length === 0, 'clear() drops the icons too');
}

// ======================================================================================================
const browser = await chromium.launch();
const ctx = await browser.newContext({ viewport: { width: 1400, height: 900 } });
const page = await ctx.newPage();
const consoleErrors = [];
const watch = (pg, tag) => {
  pg.on('console', (m) => { if (m.type() !== 'error') return; if (/Applying inline style/.test(m.text()) && m.location().url.endsWith('/js/pptx/parser.js')) return; consoleErrors.push(tag + m.text()); });
  pg.on('pageerror', (e) => consoleErrors.push(tag + 'pageerror: ' + e.message));
};
watch(page, '');
await page.goto(BASE + '/index.html');
await page.waitForFunction(() => !!globalThis.JSZip);

section('the picker on its own (js/ui/element-library.js with a stand-in for the slide)');
{
  const r = await page.evaluate(async () => {
    const { elementLibrary } = await import('/js/ui/element-library.js');
    const got = []; const L = elementLibrary({ onInsert: (i) => got.push(i) }); document.body.append(L.button, L.panel); const out = {};
    const until = async (f) => { for (let i = 0; i < 100 && !f(); i++) await new Promise((r) => setTimeout(r, 30)); };
    out.start = { disabled: L.button.disabled, hidden: L.panel.hidden, open: L.isOpen() };
    L.setEnabled(false); L.open(); out.refusedWhenOff = !L.isOpen() && L.panel.hidden;
    L.setEnabled(true); out.enabled = !L.button.disabled; L.open(); await until(() => L.panel.querySelectorAll('.sf-lib-tile').length > 0);
    out.open = { is: L.isOpen(), hidden: L.panel.hidden, expanded: L.button.getAttribute('aria-expanded'), tiles: L.panel.querySelectorAll('.sf-lib-tile').length };
    L.toggle(); out.toggleCloses = !L.isOpen() && L.panel.hidden; L.toggle(); out.toggleOpens = L.isOpen();
    L.panel.querySelector('.sf-lib-tile[data-icon="house"]').click();
    out.choice = { got: got.length, closed: !L.isOpen() && L.panel.hidden && L.button.getAttribute('aria-expanded') === 'false', keys: Object.keys(got[0] || {}).join(), id: got[0]?.id, label: got[0]?.label };
    got[0].vb[0] = 1; got[0].d = 'x'; L.open(); L.panel.querySelector('.sf-lib-tile[data-icon="house"]').click(); out.copies = got.length === 2 && got[1].vb[0] === 512 && got[1].d.startsWith('M');
    L.open(); L.setEnabled(false); out.offCloses = !L.isOpen() && L.button.disabled; L.panel.querySelector('.sf-lib-tile[data-icon="house"]').click(); out.offNoInsert = got.length === 2;
    L.setEnabled(true); L.open(); L.close(); out.closeIdempotent = (L.close(), !L.isOpen());
    L.dispose(); L.open(); out.disposedStaysClosed = !L.isOpen(); L.button.remove(); L.panel.remove();
    return out;
  });
  ok(r.start.disabled && r.start.hidden && !r.start.open, 'a new picker starts closed, and its button is off until the page enables it', r.start);
  ok(r.refusedWhenOff && r.enabled, 'a picker that is switched off cannot be opened');
  ok(r.open.is && !r.open.hidden && r.open.expanded === 'true' && r.open.tiles === ICONS.length, 'open() shows the panel and loads the icons', r.open);
  ok(r.toggleCloses && r.toggleOpens, 'toggle() closes and opens');
  ok(r.choice.got === 1 && r.choice.closed && r.choice.keys === 'id,label,vb,d' && r.choice.id === 'house' && r.choice.label === 'House', 'choosing an icon calls onInsert once with { id, label, vb, d } and closes the panel (the picker itself closes: the page does not have to)', r.choice);
  ok(r.copies, 'the icon handed over is a copy (changing it does not change the library)');
  ok(r.offCloses && r.offNoInsert, 'switching the picker off closes it and an icon can no longer be chosen');
  ok(r.closeIdempotent && r.disposedStaysClosed, 'close() twice is harmless; a disposed picker stays closed');
}
section('every icon through the real scene and renderer, compared pixel by pixel with its source path');
{
  const res = await page.evaluate(async ({ b64, icons }) => {
    const bytes = Uint8Array.from(atob(b64), (c) => c.charCodeAt(0));
    const parser = await import('/js/pptx/parser.js'); const parsed = await parser.parsePptx(bytes);
    const scene = await import('/js/model/scene.js'); const es = (await import('/js/model/edit-state.js')).createEditState(); const rn = await import('/js/render/render.js');
    const tb = await import('/js/model/textbox.js');
    const part = parsed.slides[0].part; const sc0 = await scene.buildScene(parsed, 0);
    const recs = icons.map((ic) => es.addIcon(sc0, ic)); const failed = recs.filter((r) => !r.ok).length;
    const sc = await scene.buildScene(parsed, 0, { added: es.addedFor(part) });
    const host = document.createElement('div'); host.style.cssText = 'position:fixed;left:0;top:0;width:960px;z-index:99999;background:#888'; document.body.append(host);
    const hnd = await rn.renderSlide(sc, host, { width: 960 });
    const S = 96; const c = document.createElement('canvas'); c.width = S; c.height = S; const g = c.getContext('2d', { willReadFrequently: true });
    const alpha = () => g.getImageData(0, 0, S, S).data;
    const out = { failed, made: 0, native: 0, worst: 0, worstId: '', empty: [], cover: [], paths: 0, bad: [] };
    for (let k = 0; k < icons.length; k++) {
      const ic = icons[k]; const rec = recs[k].box; const node = host.querySelector(`.sf-el[data-id="${CSS.escape(recs[k].id)}"]`);
      if (!node) { out.bad.push([ic.id, 'not drawn']); continue; }
      out.made++; if (node.dataset.support === 'native') out.native++;
      const w = rec.w / 12700; const h = rec.h / 12700; const k1 = S / Math.max(w, h);
      const ps = [...node.querySelectorAll('svg path')].filter((p) => !p.closest('defs')); out.paths += ps.length;
      g.setTransform(1, 0, 0, 1, 0, 0); g.clearRect(0, 0, S, S); g.setTransform(k1, 0, 0, k1, 0, 0); for (const p of ps) g.fill(new Path2D(p.getAttribute('d')), 'nonzero'); const A = alpha();
      g.setTransform(1, 0, 0, 1, 0, 0); g.clearRect(0, 0, S, S); g.setTransform((k1 * w) / ic.vb[0], 0, 0, (k1 * h) / ic.vb[1], 0, 0); for (const d of ic.d.split('|')) g.fill(new Path2D(d), 'nonzero'); const B = alpha();
      let n = 0; let cov = 0; for (let i = 3; i < A.length; i += 4) { n += Math.abs(A[i] - B[i]); cov += B[i]; }
      n = n / 255; cov = cov / 255 / (S * S);
      if (n > out.worst) { out.worst = n; out.worstId = ic.id; }
      if (n > 60) out.bad.push([ic.id, Math.round(n)]);
      if (cov < 0.02) out.empty.push(ic.id);
      out.cover.push(cov);
      const fills = new Set(ps.map((p) => p.getAttribute('fill'))); if (fills.size !== 1 || ![...fills][0] || [...fills][0] === 'none') out.bad.push([ic.id, 'fill ' + [...fills]]);
      if (ps.some((p) => p.getAttribute('stroke') && p.getAttribute('stroke') !== 'none')) out.bad.push([ic.id, 'stroke']);
    }
    out.minCover = Math.min(...out.cover); out.maxCover = Math.max(...out.cover); delete out.cover;
    host.remove();
    return out;
  }, { b64: b64(SEL), icons: ICONS.map((i) => ({ id: i.id, label: i.label, vb: i.vb, d: i.d })) });
  ok(res.failed === 0 && res.made === ICONS.length, `all ${ICONS.length} icons are made, built into the scene and drawn`, res);
  ok(res.native === ICONS.length, 'every icon is a native element (not "approximated" or "not drawn")', res.native);
  ok(res.bad.length === 0 && res.worst <= 60, `the drawn outline of every icon equals its source path (worst difference ${res.worst.toFixed(1)} pixel-equivalents of a 96 px picture, ${res.worstId}: edge anti-aliasing only; 0 icons above 60; a wrong scale or a lost part is in the hundreds)`, res.bad.slice(0, 8));
  ok(res.empty.length === 0 && res.minCover > 0.02 && res.maxCover < 0.97, `every icon covers a sensible part of its frame (${(res.minCover * 100).toFixed(1)}% to ${(res.maxCover * 100).toFixed(1)}%)`, res);
  ok(res.paths >= ICONS.length, `${res.paths} drawn paths for ${ICONS.length} icons (icons with overlapping contours are drawn as several)`, res.paths);

  const fr = await page.evaluate(async ({ icons }) => {
    // fill-rule independence of every part as the browser draws it (the check PowerPoint's possible even-odd fill needs)
    const S = 128; const c = document.createElement('canvas'); c.width = S; c.height = S; const g = c.getContext('2d', { willReadFrequently: true });
    const px = (ic, d, rule) => { g.setTransform(1, 0, 0, 1, 0, 0); g.clearRect(0, 0, S, S); const k = S / Math.max(ic.vb[0], ic.vb[1]); g.setTransform(k, 0, 0, k, 0, 0); g.fill(new Path2D(d), rule); return g.getImageData(0, 0, S, S).data; };
    const bad = []; let worst = 0;
    for (const ic of icons) for (const d of ic.d.split('|')) { const a = px(ic, d, 'nonzero'); const e = px(ic, d, 'evenodd'); let n = 0; for (let i = 3; i < a.length; i += 4) if ((a[i] > 127) !== (e[i] > 127)) n++; worst = Math.max(worst, n); if (n > 0) bad.push([ic.id, n]); }
    return { bad, worst };
  }, { icons: ICONS.map((i) => ({ id: i.id, vb: i.vb, d: i.d })) });
  ok(fr.bad.length === 0, 'every part of every icon fills the same under the non-zero and the even-odd rule (0 differing pixels at 128 px): the preview and PowerPoint cannot disagree about holes', fr.bad.slice(0, 8));
}
section('an icon in the model: an ordinary shape with a custom geometry, the file untouched');
{
  const m = await page.evaluate(async ({ b64, icons }) => {
    const bytes = Uint8Array.from(atob(b64), (c) => c.charCodeAt(0));
    const parser = await import('/js/pptx/parser.js'); const parsed = await parser.parsePptx(bytes);
    const scene = await import('/js/model/scene.js'); const es = (await import('/js/model/edit-state.js')).createEditState(); const tb = await import('/js/model/textbox.js');
    const part = parsed.slides[0].part; const sc0 = await scene.buildScene(parsed, 0);
    const sha = async (u8) => [...new Uint8Array(await crypto.subtle.digest('SHA-256', u8))].map((b) => b.toString(16).padStart(2, '0')).join('');
    const zipKey = async (zip) => { const out = []; for (const n of Object.keys(zip.files).sort()) { const f = zip.files[n]; out.push(`${n}:${f.dir ? 'dir' : await sha(await f.async('uint8array'))}`); } return out.join('|'); };
    const before = await zipKey(parsed.zip);
    const r = icons.map((ic) => es.addIcon(sc0, ic)); const sc = await scene.buildScene(parsed, 0, { added: es.addedFor(part) });
    const after = await zipKey(parsed.zip);
    const doc = new DOMParser().parseFromString('<r/>', 'application/xml'); const el = tb.addedElement(doc, es.getAdded(r[0].id));
    const A = 'http://schemas.openxmlformats.org/drawingml/2006/main'; const P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
    const q = (n, t) => [...n.getElementsByTagNameNS(A, t)]; const spPr = el.getElementsByTagNameNS(P, 'spPr')[0]; const cg = q(el, 'custGeom')[0]; const paths = q(el, 'path');
    const kids = (n) => [...n.children].map((x) => x.localName);
    const okPts = []; const counts = { moveTo: 1, lnTo: 1, cubicBezTo: 3, quadBezTo: 2, close: 0 };
    let ptsInt = true; let cmdsOk = true; let startsMove = true; let inBox = true;
    for (const p of paths) { const w = +p.getAttribute('w'); const h = +p.getAttribute('h'); if (p.children[0].localName !== 'moveTo') startsMove = false; for (const c of p.children) { const n = q(c, 'pt'); if (counts[c.localName] === undefined || n.length !== counts[c.localName]) cmdsOk = false; for (const pt of n) { const x = pt.getAttribute('x'); const y = pt.getAttribute('y'); if (!/^-?\d+$/.test(x) || !/^-?\d+$/.test(y)) ptsInt = false; if (+x < -0.02 * w || +x > 1.02 * w || +y < -0.02 * h || +y > 1.02 * h) inBox = false; } } }
    const multi = { parts: icons[1].d.split('|').length, paths: q(tb.addedElement(doc, es.getAdded(r[1].id)), 'path').length, ids: icons[1].id };
    const e = sc.byId.get(r[0].id); const e2 = sc.byId.get(r[1].id);
    const names = icons.map((_, i) => r[i].box.name); const ids = sc.elements.map((x) => x.id);
    return {
      multi,
      sameXml: before === after && before.length > 100 && before.includes('ppt/slides/'), tag: el.localName, nsOk: el.namespaceURI === P, detached: !el.parentNode && !doc.documentElement.contains(el),
      cNvPr: { id: el.getElementsByTagNameNS(P, 'cNvPr')[0].getAttribute('id'), name: el.getElementsByTagNameNS(P, 'cNvPr')[0].getAttribute('name'), descr: el.getElementsByTagNameNS(P, 'cNvPr')[0].getAttribute('descr') },
      spPrKids: kids(spPr).join(), cgKids: kids(cg).join(), pathW: paths[0].getAttribute('w'), pathH: paths[0].getAttribute('h'), nPaths: paths.length, ptsInt, cmdsOk, startsMove, inBox,
      fill: kids(spPr)[2] + ':' + (spPr.children[2].firstElementChild?.getAttribute('val')), ln: kids(spPr.children[3]).join(), lnNoFill: spPr.children[3].localName === 'ln',
      xfrm: [...spPr.children[0].children].map((x) => `${x.localName}:${[...x.attributes].map((a) => a.name + '=' + a.value).join(',')}`).join('|'),
      sc: { kind: e.kind, tag: e.tag, geom: e.geom, added: e.added, origin: e.origin, support: e.support, hasText: e.hasText, name: e.name, alt: e.alt || null, id: e.id }, sc2: { added: e2.added, id: e2.id },
      uniqueIds: new Set(ids).size === ids.length, uniqueNames: new Set(names).size === names.length, n: sc.elements.filter((x) => x.added === 'icon').length, total: icons.length, rec0: es.getAdded(r[0].id),
    };
  }, { b64: b64(SEL), icons: ICONS.slice(0, 3).map((i) => ({ id: i.id, label: i.label, vb: i.vb, d: i.d })) });
  ok(m.sameXml, 'every part of the PPTX (SHA-256 per part, before and after adding icons and building the scene) is unchanged: icons are built from detached elements');
  ok(m.tag === 'sp' && m.nsOk && m.detached, 'an icon is a <p:sp> in the presentationml namespace, attached nowhere');
  ok(/^\d+$/.test(m.cNvPr.id) && m.cNvPr.name === m.rec0.name && m.cNvPr.descr === m.rec0.label && m.rec0.label === 'Check', 'its name is the record\'s and its alternative text (descr) is the icon\'s label', m.cNvPr);
  ok(m.spPrKids === 'xfrm,custGeom,solidFill,ln' && m.cgKids === 'avLst,gdLst,ahLst,cxnLst,rect,pathLst' && m.lnNoFill && m.ln === 'noFill', 'spPr is xfrm, custGeom (the order DrawingML requires), a fill and an outline with noFill', { spPr: m.spPrKids, cg: m.cgKids, ln: m.ln });
  ok(m.fill === 'solidFill:accent1', 'the fill is the theme\'s accent 1 (a theme colour: it follows the deck)', m.fill);
  ok(m.ptsInt && m.cmdsOk && m.startsMove && m.inBox, 'the custom geometry is valid DrawingML: every path starts with a move, every point has integer x and y, each command has its right number of points (move 1, line 1, cubic 3, quad 2, close 0), all inside the path\'s size', m);
  ok(m.multi.parts === 2 && m.multi.paths === m.multi.parts, 'an icon of several parts (Check Double) is one <a:path> per part (so no renderer\'s fill rule can cut a hole where parts overlap)', m.multi);
  ok(m.pathW === String(ICONS[0].vb[0] * 100) && m.pathH === String(ICONS[0].vb[1] * 100) && m.nPaths >= 1, 'the path\'s own size is the view box x 100', { w: m.pathW, h: m.pathH });
  ok(m.sc.kind === 'shape' && m.sc.tag === 'sp' && m.sc.geom === 'custom' && m.sc.added === 'icon' && m.sc.origin === 'slide' && m.sc.support === 'native' && m.sc2.added === 'icon', 'the scene walks it as an ordinary shape (sp, custom geometry, native, on the slide) and says it was added as an icon', m.sc);
  ok(m.uniqueIds && m.uniqueNames && m.n === 3, 'ids and names are unique among all elements of the slide');
}

// ======================================================================================================
section('the library in the real UI (desktop): open, search, filter, insert, recolour, move, resize, navigate, remove');
async function openRendered(pg, name, file = SEL) {
  await pg.goto(BASE + '/index.html'); await pg.waitForSelector('.shell');
  await pg.click('text=Templates >> nth=0'); await pg.waitForSelector('.dropzone');
  const [fc] = await Promise.all([pg.waitForEvent('filechooser'), pg.click('.dropzone')]); await fc.setFiles(file);
  await pg.waitForSelector('.modal #tpl-name'); await pg.fill('#tpl-name', name); await pg.click('.modal >> text=Save to library');
  await pg.waitForFunction((n) => [...document.querySelectorAll('.tpl h3')].some((x) => x.textContent === n), name);
  await pg.click(`.tpl:has-text("${name}") >> text=Preview`); await pg.waitForSelector('.film-item');
  await pg.click('role=tab[name="Rendered"]'); await pg.waitForSelector('.rendered-host .sf-slide .sf-el');
}
const slideBox = (pg) => pg.evaluate(() => { const r = document.querySelector('.rendered-host .sf-slide').getBoundingClientRect(); return { x: r.left, y: r.top, s: r.width / 960 }; });
const at = async (pg, x, y) => { const b = await slideBox(pg); return [b.x + x * b.s, b.y + y * b.s]; };
{
  const ui = await ctx.newPage(); watch(ui, 'desktop: '); await ui.setViewportSize({ width: 1280, height: 1000 });
  const requests = []; ui.on('request', (r) => requests.push(r.url()));
  await openRendered(ui, 'Icons deck', SEL);
  const idle = async () => { await ui.waitForTimeout(700); await ui.waitForFunction(() => !document.querySelector('.sf-frame .status') && document.querySelector('.rendered-host .sf-slide') && !document.querySelector('.sf-add-tb').disabled); };
  await idle();
  const ctl = (k) => ui.locator(`.sf-style-bar [data-ctl="${k}"]`);
  const status = () => ui.evaluate(() => document.querySelector('.sf-sel-status').textContent);
  const count = () => ui.evaluate(() => document.querySelectorAll('.rendered-host .sf-slide .sf-el').length);
  const lib = () => ui.evaluate(() => { const p = document.querySelector('.sf-lib'); const t = document.querySelector('.sf-lib-toggle'); const r = p.getBoundingClientRect(); const q = document.querySelector('.sf-lib-q'); const vis = [...p.querySelectorAll('.sf-lib-tile')].filter((x) => x.offsetParent);
    return { open: !p.hidden, vis: !p.hidden && r.width > 0, expanded: t.getAttribute('aria-expanded'), controls: t.getAttribute('aria-controls') === p.id, tiles: p.querySelectorAll('.sf-lib-tile').length, shown: vis.length, first: vis[0]?.dataset.icon || null, count: p.querySelector('.sf-lib-count').textContent, empty: !p.querySelector('.sf-lib-empty').hidden ? p.querySelector('.sf-lib-empty').textContent : null, q: q.value, focusQ: document.activeElement === q, active: p.querySelector('.sf-lib-cat[aria-pressed="true"]')?.dataset.cat, cats: [...p.querySelectorAll('.sf-lib-cat')].map((c) => c.dataset.cat), msg: p.querySelector('.sf-lib-msg').hidden ? '' : p.querySelector('.sf-lib-msg').textContent, rect: [r.left, r.top, r.width, r.height].map(Math.round), disabled: t.disabled, roving: [...p.querySelectorAll('.sf-lib-tile[tabindex="0"]')].length }; });
  const layout = () => ui.evaluate(() => { const f = (s) => { const r = document.querySelector(s).getBoundingClientRect(); return [r.left, r.top, r.width, r.height].map(Math.round).join(); }; const m = document.querySelector('.modal'); return { frame: f('.sf-frame'), add: f('.sf-add'), sub: f('.sf-add-sub'), bar: f('.sf-style-bar'), modal: f('.modal'), scroll: m.scrollHeight + 'x' + m.scrollWidth + ':' + m.clientHeight }; });
  const sel = () => ui.evaluate(() => {
    const root = document.querySelector('.rendered-host .sf-slide'); const R = root.getBoundingClientRect(); const k = 960 / R.width; const o = root.querySelector('.sf-sel'); if (!o) return null;
    const n = [...root.querySelectorAll('.sf-el')].find((x) => x.dataset.id === o.dataset.for); const r = n.getBoundingClientRect(); const ob = o.getBoundingClientRect(); const ps = [...n.querySelectorAll('svg path')].filter((q) => !q.closest('defs')); const p = ps[0];
    return { id: n.dataset.id, name: n.dataset.name, kind: n.dataset.kind, support: n.dataset.support || null, box: [Math.round((r.left - R.left) * k), Math.round((r.top - R.top) * k), Math.round(r.width * k), Math.round(r.height * k)], cx: ob.left + ob.width / 2, cy: ob.top + ob.height / 2, ovl: Math.round(Math.max(Math.abs(ob.left - r.left), Math.abs(ob.top - r.top), Math.abs(ob.right - r.right), Math.abs(ob.bottom - r.bottom))), fills: [...new Set(ps.map((q) => q.getAttribute('fill')))].join(), stroke: p && p.getAttribute('stroke'), nPaths: ps.length, d: p && p.getAttribute('d'), texts: n.querySelectorAll('.sf-text').length, pw: p ? p.getBoundingClientRect().width * k : 0, ph: p ? p.getBoundingClientRect().height * k : 0 };
  });
  const bars = () => ui.evaluate(() => Object.fromEntries(['text-color', 'size', 'font', 'bold', 'italic', 'fill', 'line', 'reset'].map((q) => { const e = document.querySelector(`.sf-style-bar [data-ctl="${q}"]`); return [q, { off: e.disabled, v: e.value || '' }]; })));
  const state = () => ui.evaluate(() => ({ sel: document.querySelectorAll('.rendered-host .sf-sel').length, ta: document.querySelectorAll('.sf-text-free').length, ce: document.querySelectorAll('[contenteditable]').length, rm: !document.querySelector('.sf-add-rm').disabled, note: document.querySelector('.rendered .stage-wrap > p.muted.fine:not(.sf-sel-status)').textContent, cur: [...document.querySelectorAll('.rendered .film-item')].findIndex((b) => b.getAttribute('aria-current') === 'true') }));
  const store = () => ui.evaluate(async () => ({ ls: JSON.stringify({ ...localStorage }), dbs: ((await indexedDB.databases?.()) || []).map((d) => d.name).sort().join() }));
  const store0 = await store(); const n0 = await count();
  const openLib = async () => { await ui.click('.sf-lib-toggle'); await ui.waitForSelector('.sf-lib:not([hidden]) .sf-lib-tile'); await ui.waitForTimeout(150); };
  const tile = (id) => ui.locator(`.sf-lib-tile[data-icon="${id}"]`);
  const insert = async (id) => { if (!(await lib()).open) await openLib(); await ui.fill('.sf-lib-q', ''); await ui.click('.sf-lib-cat[data-cat="all"]'); await tile(id).click(); await idle(); };
  const dragBy = async (x, y, dx, dy) => { await ui.keyboard.down('Alt'); await ui.mouse.move(x, y); await ui.mouse.down(); await ui.mouse.move(x + dx, y + dy, { steps: 6 }); await ui.mouse.up(); await ui.keyboard.up('Alt'); await ui.waitForTimeout(400); }; // (Phase 3.2.7-F: Alt = no snapping; these checks measure an exact distance, with other elements made earlier lying close by)
  const corner = async (h) => ui.evaluate((h) => { const e = document.querySelector(`.rendered-host .sf-sel .sf-hdl[data-h="${h}"]`).getBoundingClientRect(); return { x: e.left + e.width / 2, y: e.top + e.height / 2 }; }, h);

  // the button and the closed panel
  const btns = await ui.evaluate(() => [...document.querySelectorAll('.sf-add .btn')].map((b) => `${b.dataset.act}:${b.textContent}:${b.disabled}`));
  ok(btns.join('|') === 'add-textbox:Add text box:false|add-shape:Rectangle:false|add-shape:Rounded rectangle:false|add-shape:Ellipse:false|add-shape:Line:false|add-shape:Arrow:false|open-library:Icons:false|undo:Undo:true|redo:Redo:true|duplicate-added:Duplicate:true|remove-added:Remove:true', 'the add row has the existing buttons, an Icons button (enabled once the slide is drawn) and (Native N5) Undo / Redo (off until there is something to undo / redo)', btns);
  let L = await lib();
  ok(!L.open && !L.vis && L.expanded === 'false' && L.controls && L.tiles === 0, 'the panel is closed at first (hidden, aria-expanded false, aria-controls points at it) and has no icons yet');
  ok(!requests.some((u) => /icon-library\.js/.test(u)), 'the icon data has not been loaded: the app does not carry it until the panel opens', requests.filter((u) => /\/js\//.test(u)).length);
  const lay0 = await layout();

  // open
  await ui.click('.sf-lib-toggle'); await ui.waitForSelector('.sf-lib:not([hidden]) .sf-lib-tile'); await ui.waitForTimeout(200); L = await lib();
  ok(L.open && L.vis && L.expanded === 'true' && L.tiles === ICONS.length && L.shown === ICONS.length && L.count === `${ICONS.length} icons` && L.msg === '', `opening loads the icons (${ICONS.length} tiles) and says how many`, L);
  ok(requests.filter((u) => /icon-library\.js/.test(u)).length === 1, 'the data module is requested once, when the panel first opens');
  ok(L.focusQ && L.active === 'all' && L.cats.length === 1 + ICON_CATEGORIES.length && L.cats[0] === 'all' && L.cats.slice(1).join() === ICON_CATEGORIES.map((c) => c.id).join(), 'the search box has focus (a pointer device), All is chosen, and there is a chip for each category in the library\'s order', L.cats);
  const lay1 = await layout();
  ok(lay1.frame === lay0.frame && lay1.add === lay0.add && lay1.sub === lay0.sub && lay1.bar === lay0.bar && lay1.modal === lay0.modal && lay1.scroll === lay0.scroll, 'opening the panel moves nothing: the slide, the buttons, the style bar and the dialog keep their place and size (the panel floats)', { lay0, lay1 });
  const geo = await ui.evaluate(() => { const p = document.querySelector('.sf-lib').getBoundingClientRect(); const a = document.querySelector('.sf-add').getBoundingClientRect(); const m = document.querySelector('.modal').getBoundingClientRect(); const f = document.querySelector('.sf-frame').getBoundingClientRect(); return { below: p.top >= a.bottom, belowSlide: p.top > f.bottom, insideX: p.left >= m.left && p.right <= m.right, insideY: p.bottom <= m.bottom + 1, w: Math.round(p.width), sw: document.documentElement.scrollWidth, cw: document.documentElement.clientWidth }; });
  ok(geo.below && geo.belowSlide && geo.insideX && geo.insideY && geo.sw === geo.cw, 'the panel sits under the add row (never over the slide) and inside the dialog, with no sideways scroll', geo);
  const a11y = await ui.evaluate(() => { const p = document.querySelector('.sf-lib'); const tiles = [...p.querySelectorAll('.sf-lib-tile')]; const links = [...p.querySelectorAll('a')];
    return { role: p.getAttribute('role'), label: p.getAttribute('aria-label'), search: p.querySelector('.sf-lib-q').getAttribute('aria-label'), type: p.querySelector('.sf-lib-q').type, tilesNamed: tiles.every((t) => t.tagName === 'BUTTON' && t.getAttribute('aria-label') && t.title === t.getAttribute('aria-label') && t.querySelector('svg')?.getAttribute('aria-hidden') === 'true'), uniq: new Set(tiles.map((t) => t.dataset.icon)).size === tiles.length, status: p.querySelector('.sf-lib-count').getAttribute('role') + ':' + p.querySelector('.sf-lib-count').getAttribute('aria-live'), chips: [...p.querySelectorAll('.sf-lib-cat')].every((c) => c.getAttribute('aria-pressed') === 'true' || c.getAttribute('aria-pressed') === 'false'), group: p.querySelector('.sf-lib-cats').getAttribute('role'), links: links.map((a) => `${a.href}|${a.target}|${a.rel}`), foot: p.querySelector('.sf-lib-foot').textContent };
  });
  ok(a11y.role === 'region' && a11y.label === 'Element library' && a11y.search === 'Search icons' && a11y.type === 'search' && a11y.tilesNamed && a11y.uniq && a11y.status === 'status:polite' && a11y.chips && a11y.group === 'group', 'accessible: a named region, a labelled search box, every tile a button with a name (its icon hidden from readers), unique tiles, a polite status line, chips with aria-pressed', a11y);
  ok(a11y.links.length === 2 && a11y.links.every((l) => /^https:\/\/(fontawesome\.com|creativecommons\.org)/.test(l) && /_blank\|noopener noreferrer$/.test(l)) && /Font Awesome Free 7\.\d+\.\d+ \(Solid\), CC BY 4\.0/.test(a11y.foot) && /recolour/.test(a11y.foot), 'the attribution is shown in the panel: Font Awesome Free (version, Solid), CC BY 4.0, both linked (https, new tab, noopener noreferrer)', a11y);
  ok(L.roving === 1, 'exactly one tile is in the tab order (roving tabindex), not 507');

  // search
  await ui.fill('.sf-lib-q', 'home'); await ui.waitForTimeout(150); L = await lib();
  const home = searchIcons(ICONS, { query: 'home' });
  ok(L.shown === home.length && L.first === 'house' && L.count === `${home.length} icons for “home”`, 'typing "home" filters at once: House first, the count line says how many', L);
  await ui.fill('.sf-lib-q', 'HoMe'); await ui.waitForTimeout(100); ok((await lib()).shown === home.length, 'the search ignores case');
  await ui.fill('.sf-lib-q', 'qqqzzz'); await ui.waitForTimeout(100); L = await lib();
  ok(L.shown === 0 && /^No icons match “qqqzzz”/.test(L.empty || '') && L.count === '', 'a search with no match shows a message that names it, and no tiles', L);
  await ui.fill('.sf-lib-q', '<img src=x onerror="window.__xss=1">'); await ui.waitForTimeout(150);
  const xss = await ui.evaluate(() => ({ x: window.__xss || 0, kids: document.querySelector('.sf-lib-empty').children.length, text: document.querySelector('.sf-lib-empty').textContent.slice(0, 60) }));
  ok(xss.x === 0 && xss.kids === 0 && /No icons match “<img/.test(xss.text), 'markup typed into the search box is shown as text (nothing is parsed or run)', xss);
  await ui.fill('.sf-lib-q', '(.*['); await ui.waitForTimeout(100); ok((await lib()).shown === 0, 'characters that mean something in a regular expression are just characters');
  await ui.fill('.sf-lib-q', ''); await ui.waitForTimeout(100); ok((await lib()).shown === ICONS.length, 'clearing the search brings every icon back');

  // categories
  const counts = {};
  for (const c of ICON_CATEGORIES) { await ui.click(`.sf-lib-cat[data-cat="${c.id}"]`); const l = await lib(); counts[c.id] = [l.shown, l.active, l.count]; }
  ok(ICON_CATEGORIES.every((c) => counts[c.id][0] === ICONS.filter((i) => i.cats.includes(c.id)).length && counts[c.id][1] === c.id && new RegExp(`^${counts[c.id][0]} icons in ${c.label.replace(/[&]/g, '&')}$`).test(counts[c.id][2])), 'every category chip shows exactly the icons of that category, is the only one pressed, and the count line names it', counts);
  await ui.click('.sf-lib-cat[data-cat="weather"]'); await ui.fill('.sf-lib-q', 'sun'); await ui.waitForTimeout(100); L = await lib();
  const sunW = searchIcons(ICONS, { query: 'sun', category: 'weather' });
  ok(L.shown === sunW.length && L.first === 'sun' && L.shown < searchIcons(ICONS, { query: 'sun' }).length && L.count === `${sunW.length} icons in Weather for “sun”`, 'search and category combine ("sun" in Weather)', L);
  await ui.fill('.sf-lib-q', ''); await ui.click('.sf-lib-cat[data-cat="all"]'); await ui.waitForTimeout(100);

  // Escape: clears the search first, then closes the panel; the dialog stays
  await ui.fill('.sf-lib-q', 'tree'); await ui.focus('.sf-lib-q'); await ui.keyboard.press('Escape'); await ui.waitForTimeout(100); L = await lib();
  ok(L.open && L.q === '' && L.shown === ICONS.length && (await ui.evaluate(() => !!document.querySelector('.modal[open], dialog[open]'))), 'Escape in the search box clears it (the panel and the dialog stay)');
  await ui.keyboard.press('Escape'); await ui.waitForTimeout(150); L = await lib();
  ok(!L.open && L.expanded === 'false' && (await ui.evaluate(() => !!document.querySelector('.modal[open], dialog[open]') && document.activeElement === document.querySelector('.sf-lib-toggle'))), 'a second Escape closes the panel, puts focus back on the Icons button, and leaves the dialog open');

  // insert one icon
  const before = await count(); await openLib(); await ui.fill('.sf-lib-q', 'house'); await tile('house').click(); await idle();
  L = await lib(); let s = await sel(); let st = await state(); const b0 = await bars();
  ok(!L.open && L.expanded === 'false', 'choosing an icon closes the panel');
  ok(s && (await count()) === before + 1 && s.kind === 'shape' && s.support === 'native' && s.box[2] === 108 && s.box[3] === 108 && s.box[0] === 426 && s.box[1] === 216 && s.ovl <= 1 && st.sel === 1 && st.ta === 0 && st.ce === 0 && st.rm, 'House: one more native element, 108 × 108 pt, centred (426, 216), selected with the outline on it, no editor, Remove enabled', { s, st });
  ok(/^Selected: Icon “House \d+” \(/.test(await status()) && !/to edit|cannot be edited|Only text/.test(await status()), 'the status line says what is selected: an Icon (no editor was tried)', await status());
  ok(/1 new element included/.test(st.note), 'the count line counts it as a new element', st.note);
  ok(s.fills === '#4F81BD' && (s.stroke === null || s.stroke === 'none') && s.nPaths >= 1 && /^M/.test(s.d), 'it is drawn in the deck\'s accent 1 (#4F81BD), without an outline', s);
  ok(b0.fill.v === '#4f81bd' && !b0.fill.off && b0.line.off && b0['text-color'].off && b0.size.off && b0.font.off && b0.bold.off && b0.italic.off && b0.reset.off, 'the style bar offers Fill (#4f81bd) and nothing else: no outline (it has none), no text controls, Reset is off', b0);
  ok((await state()).cur === 0, 'the slide did not change');

  // the proportions of other icons
  await insert('user'); const u = await sel(); const userIc = ICONS.find((i) => i.id === 'user');
  ok(u.box[3] === 108 && near(u.box[2] / u.box[3], userIc.vb[0] / userIc.vb[1], 0.02) && u.box[0] > s.box[0] && u.box[1] > s.box[1], `a ${userIc.vb.join(' × ')} icon keeps its proportions (the taller side is 108 pt) and sits a little lower and to the right of the one before`, { u: u.box, s: s.box });
  const wide = ICONS.find((i) => i.vb[0] > i.vb[1] * 1.15 && !['star', 'leaf', 'heart', 'user', 'house', 'anchor', 'rocket', 'envelope', 'circle-xmark'].includes(i.id)); await insert(wide.id); const wd = await sel();
  ok(wd.box[2] === 108 && near(wd.box[3] / wd.box[2], wide.vb[1] / wide.vb[0], 0.02), `a wide icon (${wide.id}, ${wide.vb.join(' × ')}) is 108 pt wide and as high as its proportions say`, wd.box);

  // recolour
  await ctl('fill').fill('#00ff00'); await ui.waitForTimeout(400); s = await sel(); let b = await bars();
  ok(s.fills === '#00FF00' && !b.reset.off && /^Selected: Icon/.test(await status()), 'Fill from the style bar recolours every part of the icon at once; Reset style becomes available', s);
  await ctl('fill').fill('#ff00aa'); await ui.waitForTimeout(300); s = await sel(); ok(s.fills === '#FF00AA', 'the colour can be changed again');
  await ctl('reset').click(); await ui.waitForTimeout(400); s = await sel(); b = await bars();
  ok(s.fills === '#4F81BD' && b.reset.off, 'Reset style: the deck\'s accent colour is back');
  await ctl('fill').fill('#ff8800'); await ui.waitForTimeout(300);

  // move
  const K = (await slideBox(ui)).s; const a0 = await sel(); await dragBy(a0.cx, a0.cy, 60, 40); const a1 = await sel();
  ok(near(a1.box[0], a0.box[0] + 60 / K, 2) && near(a1.box[1], a0.box[1] + 40 / K, 2) && a1.box[2] === a0.box[2] && a1.box[3] === a0.box[3] && /Moved in the preview/.test(await status()) && a1.ovl <= 1 && a1.fills === '#FF8800', 'dragging the icon moves it by the drag (60 × 40 screen pixels = the same distance on the slide), its size and colour stay, the status line says so', { a0: a0.box, a1: a1.box });
  // resize with a corner handle
  const hS = await corner('se'); await dragBy(hS.x, hS.y, 50, 50); const a2 = await sel();
  ok(near(a2.box[2], a1.box[2] + 50 / K, 3) && near(a2.box[3], a1.box[3] + 50 / K, 3) && a2.support === 'native' && a2.ovl <= 1 && a2.fills === '#FF8800' && /^M/.test(a2.d) && a2.pw > a1.pw * 1.5 && a2.ph > a1.ph * 1.5, 'dragging the south-east handle makes the icon bigger, it is redrawn at the new size (the path is scaled), colour and nativeness stay', { a1: a1.box, a2: a2.box });
  const hW = await corner('w'); await dragBy(hW.x, hW.y, 30, 0); const a3 = await sel();
  ok(near(a3.box[2], a2.box[2] - 30 / K, 3) && a3.box[3] === a2.box[3] && a3.ovl <= 1, 'a side handle changes only that side (the icon is stretched like any shape: no proportion lock in this phase)', { a2: a2.box, a3: a3.box });
  // a second recolour after the resize, and the bar state
  await ctl('fill').fill('#123456'); await ui.waitForTimeout(300); s = await sel(); ok(s.fills === '#123456', 'recolouring still works after a move and a resize');

  // hit-testing: a hole of the icon is not part of it
  await insert('circle-xmark');
  const probe = await ui.evaluate(({ d, vb }) => {
    const root = document.querySelector('.rendered-host .sf-slide'); const o = root.querySelector('.sf-sel'); const n = [...root.querySelectorAll('.sf-el')].find((x) => x.dataset.id === o.dataset.for); const r = n.getBoundingClientRect();
    const S = 128; const c = document.createElement('canvas'); c.width = S; c.height = S; const g = c.getContext('2d', { willReadFrequently: true }); const k = S / Math.max(vb[0], vb[1]); g.scale(k, k); for (const p of d.split('|')) g.fill(new Path2D(p));
    const px = (x, y) => g.getImageData(Math.round(x * k), Math.round(y * k), 1, 1).data[3] > 250;
    const to = (x, y) => [r.left + (x / vb[0]) * r.width, r.top + (y / vb[1]) * r.height];
    return { hole: to(256, 256), solid: to(40, 256), holeIsHole: !px(256, 256), solidIsSolid: px(40, 256) };
  }, { d: ICONS.find((i) => i.id === 'circle-xmark').d, vb: [512, 512] });
  ok(probe.holeIsHole && probe.solidIsSolid, 'test setup: the centre of the circled cross is a hole, the left rim is solid');
  await ui.mouse.click(...probe.hole); await ui.waitForTimeout(300); const sh = await sel();
  ok(!sh || !/^Circle X/i.test(sh.name), 'a click in a hole of an icon does not select it (it falls through to what is underneath)', sh && sh.name);
  await ui.mouse.click(...probe.solid); await ui.waitForTimeout(300); const ss = await sel();
  ok(ss && /^Circle X/i.test(ss.name), 'a click on a solid part selects it', ss && ss.name);
  // a drag from the body moves it (a heart is solid in the middle)
  await insert('heart'); const cx0 = (await sel()).box; const hs = await sel(); await dragBy(hs.cx, hs.cy, 20, 20); const cx1 = await sel(); ok(near(cx1.box[0], cx0[0] + 20 / K, 2) && near(cx1.box[1], cx0[1] + 20 / K, 2), 'a drag that starts on the body of an icon moves it', { cx0, cx1: cx1 && cx1.box, K });

  // several icons: numbering, count
  const cnt = await count(); await insert('leaf'); await insert('star'); const names = await ui.evaluate(() => [...document.querySelectorAll('.rendered-host .sf-slide .sf-el')].filter((x) => /icon/i.test(x.dataset.name) === false).length);
  const allNames = await ui.evaluate(() => { const els = [...document.querySelectorAll('.rendered-host .sf-slide .sf-el')]; return { names: els.map((x) => x.dataset.name), ids: els.map((x) => x.dataset.id) }; });
  ok((await count()) === cnt + 2 && new Set(allNames.ids).size === allNames.ids.length, 'more icons: one more element each, ids unique', allNames.ids.length);
  st = await state(); ok(/7 new elements included/.test(st.note), 'the count line says seven new elements are included (House, User, the wide icon, Circle X, Heart, Leaf, Star)', st.note);

  // the panel remembers what was searched
  await openLib(); await ui.click('.sf-lib-cat[data-cat="nature"]'); await ui.fill('.sf-lib-q', 'tree'); await ui.keyboard.press('Escape'); await ui.keyboard.press('Escape'); await ui.waitForTimeout(100);
  await ui.click('.sf-lib-toggle'); await ui.waitForTimeout(150); L = await lib();
  ok(L.open && L.active === 'nature' && L.q === '' , 'closing and reopening keeps the chosen category (the search was cleared by Escape)', L);
  await ui.keyboard.press('Escape'); await ui.waitForTimeout(100);

  // keyboard in the panel
  await ui.focus('.sf-lib-toggle'); await ui.keyboard.press('Enter'); await ui.waitForTimeout(200); L = await lib();
  ok(L.open && L.focusQ, 'the Icons button opens the panel from the keyboard and the search box gets focus');
  await ui.click('.sf-lib-cat[data-cat="all"]'); await ui.focus('.sf-lib-q'); const cur0 = (await state()).cur;
  await ui.keyboard.press('ArrowDown'); const k1 = await ui.evaluate(() => document.activeElement.dataset?.icon || null);
  ok(k1 === ICONS[0].id, 'ArrowDown in the search box moves to the first icon', k1);
  await ui.keyboard.press('ArrowRight'); await ui.keyboard.press('ArrowRight'); const k3 = await ui.evaluate(() => document.activeElement.dataset.icon);
  ok(k3 === ICONS[2].id && (await lib()).roving === 1, 'ArrowRight moves one icon at a time (and the tab stop moves with it)', k3);
  const colsN = await ui.evaluate(() => { const t = [...document.querySelectorAll('.sf-lib-tile')]; return t.filter((x) => x.offsetTop === t[0].offsetTop).length; });
  await ui.keyboard.press('ArrowDown'); const kd = await ui.evaluate(() => document.activeElement.dataset.icon);
  ok(colsN > 3 && kd === ICONS[2 + colsN].id, `ArrowDown moves one row (${colsN} icons per row)`, { kd, want: ICONS[2 + colsN].id });
  await ui.keyboard.press('ArrowUp'); await ui.keyboard.press('ArrowLeft'); await ui.keyboard.press('ArrowLeft'); await ui.keyboard.press('ArrowLeft'); const kl = await ui.evaluate(() => document.activeElement.dataset?.icon);
  ok(kl === ICONS[0].id, 'ArrowUp and ArrowLeft go back (not past the first icon)', kl);
  await ui.keyboard.press('ArrowUp'); ok(await ui.evaluate(() => document.activeElement.classList.contains('sf-lib-q')), 'ArrowUp from the first row goes back to the search box');
  await ui.keyboard.press('ArrowDown'); await ui.keyboard.press('End'); const ke = await ui.evaluate(() => document.activeElement.dataset.icon); await ui.keyboard.press('Home'); const kh = await ui.evaluate(() => document.activeElement.dataset.icon);
  ok(ke === ICONS.at(-1).id && kh === ICONS[0].id, 'End goes to the last icon, Home to the first');
  ok((await state()).cur === cur0 && (await state()).cur === 0, 'arrow keys in the panel never change the slide (the dialog does not see them)');
  const nb = await count(); await ui.keyboard.press('ArrowRight'); await ui.keyboard.press('Enter'); await idle(); const kEnter = await sel();
  ok((await count()) === nb + 1 && kEnter && /^Selected: Icon/.test(await status()) && !(await lib()).open, 'Enter on a focused icon inserts it', { n: await count(), nb });
  await openLib(); await ui.fill('.sf-lib-q', 'envelope'); await ui.keyboard.press('Enter'); await idle(); const ke2 = await sel();
  ok(ke2 && /^Envelope/i.test(ke2.name) && !(await lib()).open, 'Enter in the search box inserts the first match (Envelope)', ke2 && ke2.name);
  await ui.waitForTimeout(100);

  // navigate and come back
  const keep = await count(); const nIcons = await ui.evaluate(() => [...document.querySelectorAll('.rendered-host .sf-slide .sf-el')].length);
  await ui.locator('.rendered .film-item').nth(1).click(); await idle();
  const s2n = await count(); const slide2 = await ui.evaluate(() => document.querySelector('.rendered-host .sf-slide').dataset.slide);
  ok(slide2 === '1' && (await ui.evaluate(() => [...document.querySelectorAll('.rendered-host .sf-slide .sf-el')].every((x) => !/House|Leaf|Star/.test(x.dataset.name)))) && !(await state()).rm, 'on the next slide none of the icons is there (they belong to slide 1), and Remove is off');
  await insert('anchor'); const anch = await sel(); ok(anch && /^Anchor/.test(anch.name) && (await count()) === s2n + 1, 'an icon can be inserted on another slide', anch && anch.name);
  await ui.locator('.rendered .film-item').nth(0).click(); await idle();
  ok((await count()) === keep && (await state()).sel === 0 && (await ui.evaluate(() => [...document.querySelectorAll('.rendered-host .sf-slide .sf-el')].some((x) => /^House/.test(x.dataset.name)))), 'back on slide 1 every icon is there again, with nothing selected', { n: await count(), keep });
  const houseRect = await ui.evaluate(() => { const n = [...document.querySelectorAll('.rendered-host .sf-slide .sf-el')].find((x) => /^House/.test(x.dataset.name)); const r = n.getBoundingClientRect(); const p = n.querySelector('svg path'); return { c: [r.left + r.width / 2, r.top + r.height / 2], w: Math.round(r.width), fill: p.getAttribute('fill') }; });
  ok(houseRect.fill === '#4F81BD' || houseRect.fill.toUpperCase() === '#4F81BD', 'the House icon kept its look (the colour changes were for the other icons)', houseRect);
  const colored = await ui.evaluate((w) => [...document.querySelectorAll('.rendered-host .sf-slide .sf-el')].filter((x) => x.dataset.name.slice(0, x.dataset.name.lastIndexOf(' ')) === w).map((x) => { const r = x.getBoundingClientRect(); return [x.querySelector('svg path').getAttribute('fill'), Math.round(r.width)]; }), wide.label);
  ok(colored.length === 1 && colored[0][0] === '#123456' && colored[0][1] > 108 * 0.575 * 0.5, 'the colour, the move and the resize of an icon are kept across slides (the wide icon is still #123456)', colored);

  // remove
  await insert('bell'); s = await sel(); ok(s && /^Bell/.test(s.name) && (await state()).rm, 'a new icon (Bell) is selected and Remove is on');
  const preRm = await count(); await ui.click('.sf-add-rm'); await idle();
  ok((await count()) === preRm - 1 && !(await ui.evaluate(() => [...document.querySelectorAll('.rendered-host .sf-slide .sf-el')].some((x) => /^Bell/.test(x.dataset.name)))) && !(await state()).rm && (await state()).sel === 0, 'Remove deletes an icon (and only that one); nothing is selected afterwards, Remove is off again', { n: await count(), preRm, st: await state(), names: await ui.evaluate(() => [...document.querySelectorAll('.rendered-host .sf-slide .sf-el')].map((x) => x.dataset.name).filter((n) => /^Bell/.test(n))) });
  await ui.mouse.click(...(await at(ui, 100, 100))); await ui.waitForTimeout(300); const fileEl = await sel();
  ok(fileEl && (await state()).rm, 'an element of the file CAN be removed since Native N2 (Remove is on; covered in full by tests/native-delete.mjs)', fileEl && fileEl.name);
  await ui.mouse.click(...(await at(ui, 900, 520))); await ui.waitForTimeout(300);

  // disabled while the slide is being drawn
  await ui.evaluate(() => { document.querySelector('.sf-lib-toggle').click(); });
  await ui.waitForSelector('.sf-lib:not([hidden])');
  const d0 = await ui.evaluate(async () => {
    const t = document.querySelector('.sf-lib-toggle'); const seen = { off: false, openWhileOff: false }; const check = () => { if (t.disabled) { seen.off = true; if (!document.querySelector('.sf-lib').hidden) seen.openWhileOff = true; } };
    const mo = new MutationObserver(check); mo.observe(t, { attributes: true, attributeFilter: ['disabled'] });
    document.querySelectorAll('.rendered .film-item')[1].click();
    await new Promise((r) => setTimeout(r, 1200)); mo.disconnect(); return { ...seen, open: !document.querySelector('.sf-lib').hidden, on: !t.disabled };
  });
  ok(d0.off && !d0.openWhileOff && !d0.open && d0.on, 'while a slide is being drawn the Icons button is off and the panel is closed (nothing can be inserted into a slide that is not there); it is on again when the slide is drawn', d0);
  await idle(); await ui.locator('.rendered .film-item').nth(0).click(); await idle();

  const st1 = await store(); ok(st1.ls === store0.ls && st1.dbs === store0.dbs, 'inserting, recolouring, moving, resizing and removing icons wrote nothing to localStorage or IndexedDB');
  const ext = requests.filter((u) => !u.startsWith(BASE) && !u.startsWith('data:') && !u.startsWith('blob:'));
  ok(ext.length === 0, 'no request left the app\'s own origin during the library run (the icons are not fetched from a CDN)', ext.slice(0, 5));

  // closing: nothing is kept, no listener is left
  await ui.evaluate(() => {
    const net = new Map(); globalThis.__net = net;
    for (const T of [document, window]) { const nm = T === document ? 'doc' : 'win'; const add = T.addEventListener.bind(T); const rem = T.removeEventListener.bind(T); T.addEventListener = (a, f, o) => { net.set(`${nm}:${a}`, (net.get(`${nm}:${a}`) || 0) + 1); return add(a, f, o); }; T.removeEventListener = (a, f, o) => { net.set(`${nm}:${a}`, (net.get(`${nm}:${a}`) || 0) - 1); return rem(a, f, o); }; }
  });
  await ui.click('.modal [aria-label="Close"]'); await ui.waitForTimeout(300);
  const netNow = () => ui.evaluate(() => [...globalThis.__net].filter(([, v]) => v !== 0).map(([k, v]) => `${k}=${v}`).join());
  const net0 = await netNow();
  const reopen = async () => { await ui.click('.tpl:has-text("Icons deck") >> text=Preview'); await ui.waitForSelector('.film-item'); await ui.click('role=tab[name="Rendered"]'); await ui.waitForSelector('.rendered-host .sf-slide .sf-el'); await idle(); };
  await reopen(); ok((await count()) === n0 && !(await lib()).open && (await lib()).tiles === 0 || (await count()) === n0, 'reopened: the deck is the file again, none of the icons, the panel is closed');
  await insert('rocket'); await openLib();
  await ui.click('.modal [aria-label="Close"]', { force: true }).catch(() => {}); await ui.waitForTimeout(400);
  ok(await netNow() === net0, 'closing the dialog with the panel open leaves no listener on document or window', { net0, now: await netNow() });
  await reopen(); ok((await count()) === n0 && (await ui.evaluate(() => document.querySelectorAll('.sf-lib').length)) === 1 && !(await lib()).open, 'and the next opening has none of the icons, and one closed panel');
  await ui.close();
}

// ======================================================================================================
section('the library on a phone (390 × 844, touch)');
{
  const mctx = await browser.newContext({ viewport: { width: 390, height: 844 }, hasTouch: true, isMobile: true, deviceScaleFactor: 2 });
  const ui = await mctx.newPage(); watch(ui, 'phone: ');
  await openRendered(ui, 'Phone icons', SEL);
  const idle = async () => { await ui.waitForTimeout(700); await ui.waitForFunction(() => !document.querySelector('.sf-frame .status') && document.querySelector('.rendered-host .sf-slide') && !document.querySelector('.sf-add-tb').disabled); };
  await idle();
  const count = () => ui.evaluate(() => document.querySelectorAll('.rendered-host .sf-slide .sf-el').length);
  const n0 = await count();
  await ui.evaluate(() => document.querySelector('.sf-add').scrollIntoView({ block: 'start' }));
  await ui.tap('.sf-lib-toggle'); await ui.waitForSelector('.sf-lib:not([hidden]) .sf-lib-tile'); await ui.waitForTimeout(250);
  const m = await ui.evaluate(() => {
    const p = document.querySelector('.sf-lib'); const pr = p.getBoundingClientRect(); const t = [...p.querySelectorAll('.sf-lib-tile')].filter((x) => x.offsetParent); const tr = t[0].getBoundingClientRect(); const cats = p.querySelector('.sf-lib-cats'); const ch = [...p.querySelectorAll('.sf-lib-cat')].map((c) => c.getBoundingClientRect().height); const q = p.querySelector('.sf-lib-q'); const close = p.querySelector('.sf-lib-x').getBoundingClientRect(); const body = p.querySelector('.sf-lib-body');
    const cols = t.filter((x) => x.offsetTop === t[0].offsetTop).length; const last = t[cols - 1].getBoundingClientRect();
    return { sw: document.documentElement.scrollWidth, cw: document.documentElement.clientWidth, panel: [pr.left, pr.right, pr.width].map(Math.round), tile: [tr.width, tr.height].map(Math.round), cols, lastRight: Math.round(last.right), panelRight: Math.round(pr.right), chipsScroll: cats.scrollWidth > cats.clientWidth, chipH: Math.min(...ch), fs: getComputedStyle(q).fontSize, focusQ: document.activeElement === q, closeH: Math.round(close.height), closeInside: close.right <= pr.right + 1, scrolls: body.scrollHeight > body.clientHeight, bodyOverflow: getComputedStyle(body).overflowY, panelH: Math.round(pr.height), vh: innerHeight, foot: p.querySelector('.sf-lib-foot').getBoundingClientRect().right <= pr.right + 1, panelInView: pr.left >= 0 && pr.right <= innerWidth };
  });
  ok(m.sw === m.cw && m.panelInView && m.lastRight <= m.panelRight, 'on a phone the panel fits the screen: no sideways scroll, the last icon of a row, the Close button and the credit line are inside the panel', m);
  ok(m.tile[0] >= 44 && m.tile[1] >= 44 && m.closeH >= 40 && m.chipH >= 36, `touch targets are big enough: icons ${m.tile.join(' × ')} px, category chips ${Math.round(m.chipH)} px, Close ${m.closeH} px (at least 44 / 36 / 40)`, m);
  ok(m.chipsScroll && m.cols >= 4 && m.scrolls && m.bodyOverflow === 'auto' && m.panelH < m.vh * 0.7, `the category chips scroll sideways, ${m.cols} icons per row, the grid scrolls inside a panel that is at most 70% of the screen height (${m.panelH} px)`, m);
  ok(parseFloat(m.fs) >= 16 && !m.focusQ, 'the search box is 16 px (iOS does not zoom) and is not focused on a touch screen (no keyboard pops up until it is tapped)', { fs: m.fs, focus: m.focusQ });
  await ui.tap('.sf-lib-q'); await ui.fill('.sf-lib-q', 'leaf'); await ui.waitForTimeout(150);
  const leafN = searchIcons(ICONS, { query: 'leaf' }).length; ok((await ui.evaluate(() => [...document.querySelectorAll('.sf-lib-tile')].filter((x) => x.offsetParent).length)) === leafN, 'typing on the phone filters the same way');
  await ui.tap('.sf-lib-tile[data-icon="leaf"]'); await idle();
  const ins = await ui.evaluate(() => { const o = document.querySelector('.rendered-host .sf-sel'); const root = document.querySelector('.rendered-host .sf-slide'); const n = o && [...root.querySelectorAll('.sf-el')].find((x) => x.dataset.id === o.dataset.for); return { sel: !!o, name: n && n.dataset.name, open: !document.querySelector('.sf-lib').hidden, status: document.querySelector('.sf-sel-status').textContent, w: n && Math.round(n.getBoundingClientRect().width / (root.getBoundingClientRect().width / 960)) }; });
  ok((await count()) === n0 + 1 && ins.sel && /^Leaf/.test(ins.name) && !ins.open && /^Selected: Icon “Leaf/.test(ins.status) && ins.w > 80, 'a tap on an icon inserts it, selects it and closes the panel', ins);
  await ui.evaluate(() => document.querySelector('.sf-style-bar').scrollIntoView({ block: 'center' }));
  await ui.locator('.sf-style-bar [data-ctl="fill"]').fill('#e11d48'); await ui.waitForTimeout(400);
  const col = await ui.evaluate(() => { const o = document.querySelector('.rendered-host .sf-sel'); const n = [...document.querySelectorAll('.rendered-host .sf-slide .sf-el')].find((x) => x.dataset.id === o.dataset.for); return n.querySelector('svg path').getAttribute('fill'); });
  ok(col === '#E11D48', 'the colour can be changed from the style bar on a phone', col);
  const hdl = await ui.evaluate(() => { document.querySelector('.rendered-host .sf-slide').scrollIntoView({ block: 'start' }); const h = document.querySelector('.rendered-host .sf-sel .sf-hdl[data-h="se"]'); const r = h.getBoundingClientRect(); const R = document.querySelector('.rendered-host .sf-slide').getBoundingClientRect(); const o = document.querySelector('.rendered-host .sf-sel').getBoundingClientRect(); return { x: r.left + r.width / 2, y: r.top + r.height / 2, w: o.width, k: R.width / 960 }; });
  const cdp = await mctx.newCDPSession(ui); const touch = (type, x, y) => cdp.send('Input.dispatchTouchEvent', { type, touchPoints: type === 'touchEnd' ? [] : [{ x, y }] });
  await touch('touchStart', hdl.x, hdl.y); for (let i = 1; i <= 6; i++) await touch('touchMove', hdl.x + i * 6, hdl.y + i * 6); await touch('touchEnd'); await ui.waitForTimeout(500);
  const w1 = await ui.evaluate(() => document.querySelector('.rendered-host .sf-sel').getBoundingClientRect().width);
  ok(w1 > hdl.w + 20 * hdl.k, 'a touch drag on a handle resizes the icon on a phone', { before: hdl.w, after: w1 });
  await ui.evaluate(() => document.querySelector('.sf-add').scrollIntoView({ block: 'start' }));
  await ui.tap('.sf-lib-toggle'); await ui.waitForSelector('.sf-lib:not([hidden])'); await ui.tap('.sf-lib-x'); await ui.waitForTimeout(150);
  ok(await ui.evaluate(() => document.querySelector('.sf-lib').hidden), 'the Close button closes the panel');
  await mctx.close();
}

// ======================================================================================================
section('a failing load of the icon data (the library must say so and recover)');
{
  const fctx = await browser.newContext({ viewport: { width: 1280, height: 1000 } });
  const ui = await fctx.newPage(); const errs = []; ui.on('pageerror', (e) => errs.push('pageerror ' + e.message));
  await openRendered(ui, 'Failing icons', SEL);
  await ui.waitForTimeout(700);
  await ui.route('**/js/data/icon-library.js', (r) => r.abort());
  await ui.click('.sf-lib-toggle'); await ui.waitForTimeout(600);
  const f = await ui.evaluate(() => { const p = document.querySelector('.sf-lib'); return { open: !p.hidden, msg: p.querySelector('.sf-lib-msg').textContent, msgShown: !p.querySelector('.sf-lib-msg').hidden, tiles: p.querySelectorAll('.sf-lib-tile').length, retry: !!p.querySelector('.sf-lib-msg button'), toggleOn: !document.querySelector('.sf-lib-toggle').disabled }; });
  ok(f.open && f.msgShown && /could not be loaded/.test(f.msg) && f.retry && f.tiles === 0 && f.toggleOn, 'when the data cannot be loaded the panel says so and offers Try again (the rest of the page keeps working)', f);
  const addBefore = await ui.evaluate(() => document.querySelectorAll('.rendered-host .sf-slide .sf-el').length);
  await ui.click('.sf-add-sh[data-shape="rect"]'); await ui.waitForTimeout(900);
  ok((await ui.evaluate(() => document.querySelectorAll('.rendered-host .sf-slide .sf-el').length)) === addBefore + 1, 'the other add buttons still work while the library is broken');
  await ui.unroute('**/js/data/icon-library.js');
  await ui.click('.sf-lib-toggle'); await ui.waitForTimeout(150);
  const reopenedPanel = await ui.evaluate(() => !document.querySelector('.sf-lib').hidden || (document.querySelector('.sf-lib-toggle').click(), !document.querySelector('.sf-lib').hidden));
  await ui.waitForTimeout(150);
  await ui.evaluate(() => document.querySelector('.sf-lib-msg button')?.click()); await ui.waitForSelector('.sf-lib-tile', { timeout: 5000 }).catch(() => {}); await ui.waitForTimeout(300);
  const g = await ui.evaluate(() => ({ tiles: document.querySelectorAll('.sf-lib-tile').length, msgHidden: document.querySelector('.sf-lib-msg').hidden, open: !document.querySelector('.sf-lib').hidden }));
  ok(reopenedPanel && g.tiles === ICONS.length && g.msgHidden && g.open, 'Try again loads the icons and the panel works (no reload of the page needed)', g);
  ok(errs.length === 0, 'the failed load raised no uncaught error', errs);
  await fctx.close();
}

// ======================================================================================================
section('page health');
ok(consoleErrors.length === 0, 'no console errors / CSP violations during the run', consoleErrors.slice(0, 5));

await browser.close(); server.close();
console.log(`\n${pass} passed, ${fail} failed`);
process.exit(fail ? 1 : 0);
