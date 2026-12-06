// Native N3, wrapped pictures: the eligibility audit of ONE deck. Run: node tests/audit-pictures.mjs path/to/deck.pptx   (or SF_DECK=path)
// For every ORIGINAL picture of every slide (a <p:pic> and a shape with a picture fill) it prints where the picture sits (its ancestry), the element the four arrange buttons really move for it (a wrapper group when the
// picture is the only child of one), and, for each of the four moves, the edit-state's moveReport: "moves", or the exact reason it changes nothing (top / bottom / no-peer) or is refused (hidden, deleted, unsupported, ...).
// It only reads: nothing is saved. The exit code is 0 (it is a report, not a check; tests/native-layers-wrapped.mjs is the check).
import { chromium } from 'playwright';
import http from 'node:http';
import { readFileSync, existsSync, statSync } from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const deck = process.argv[2] || process.env.SF_DECK;
if (!deck || !existsSync(deck)) { console.error('usage: node tests/audit-pictures.mjs deck.pptx'); process.exit(2); }
const MIME = { html: 'text/html; charset=utf-8', js: 'text/javascript; charset=utf-8', css: 'text/css; charset=utf-8', json: 'application/json', svg: 'image/svg+xml', png: 'image/png', ttf: 'font/ttf', woff2: 'font/woff2' };
const vercel = JSON.parse(readFileSync(path.join(ROOT, 'vercel.json'), 'utf8'));
const headers = Object.fromEntries((vercel.headers?.[0]?.headers || []).map((h) => [h.key, h.value]));
const server = http.createServer((req, res) => {
  const u = decodeURIComponent(req.url.split('?')[0]); const f = path.join(ROOT, u === '/' ? 'index.html' : u);
  if (!f.startsWith(ROOT) || !existsSync(f) || statSync(f).isDirectory()) { res.writeHead(404); res.end('nf'); return; }
  res.writeHead(200, { ...headers, 'Content-Type': MIME[f.split('.').pop()] || 'application/octet-stream' }); res.end(readFileSync(f));
});
await new Promise((r) => server.listen(0, r));
const browser = await chromium.launch(); const page = await browser.newPage();
await page.goto(`http://localhost:${server.address().port}/index.html`); await page.waitForSelector('.shell');
const rows = await page.evaluate(async (b64) => {
  const parser = await import('/js/pptx/parser.js'); const sceneM = await import('/js/model/scene.js'); const { resolveScene } = await import('/js/model/resolve.js'); const { createEditState } = await import('/js/model/edit-state.js');
  const P = await parser.parsePptx(Uint8Array.from(atob(b64), (c) => c.charCodeAt(0))); const out = [];
  for (let i = 0; i < P.slides.length; i++) {
    const sc = await sceneM.buildScene(P, i); await resolveScene(sc); const es = createEditState();
    const anc = (e) => { const a = []; for (let p = e.parentId; p != null;) { const x = sc.byId.get(p); if (!x) { a.push('?'); break; } a.push(`${x.kind}:${x.name || ''}`); p = x.parentId; } return a.join(' < '); };
    for (const e of sc.all.filter((x) => x.origin === 'slide' && (x.kind === 'image' || x.image))) {
      const unit = es.arrangeUnit(sc, e.id); const moves = {};
      for (const mv of ['front', 'forward', 'backward', 'back']) { const r = es.moveReport(sc, e.id, mv); moves[mv] = r.ok ? (r.changed ? 'moves' : r.noop) : `refused:${r.reason}`; }
      out.push({ slide: i + 1, name: e.name || e.id, id: e.id, tag: e.tag, idIssue: e.idIssue || '', ancestry: anc(e) || '(slide level)', unit: unit === e.id ? '(itself)' : sc.byId.get(unit).name, moves });
    }
  }
  return out;
}, readFileSync(deck).toString('base64'));
const tally = {};
for (const r of rows) {
  const m = r.moves; console.log(`slide ${r.slide}  ${r.name}  [${r.tag}${r.idIssue ? ', id ' + r.idIssue : ''}]  in: ${r.ancestry}  moves: ${r.unit}  front=${m.front} forward=${m.forward} backward=${m.backward} back=${m.back}`);
  for (const v of Object.values(m)) tally[v] = (tally[v] || 0) + 1;
}
console.log(`\n${rows.length} original pictures; results of the ${rows.length * 4} moves: ${JSON.stringify(tally)}`);
await browser.close(); server.close(); process.exit(0);
