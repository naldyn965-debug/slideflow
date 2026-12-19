// Native N3 tests: Layers & Ordering of ORIGINAL PPTX elements (and the right order between them and the elements made in the preview). Run: node tests/native-layers.mjs
// Same setup as tests/native-delete.mjs: headless Chromium (playwright) against the app served with the real vercel.json headers (CSP enforced).
// Fixtures: tests/fixtures/n3-layers.pptx (made by tests/make_fixture_n3.py: a flat stack with a hidden element, a picture, a text box and a hairline line; groups in groups, a one-child group, a group whose only child is hidden,
// a scaled group; alternate content at the slide's level and inside a group; a content part and a placeholder with no position; a SmartArt box; a one-element slide and a two-element slide),
// p321-selection.pptx (960 x 540 pt: 1 pt = 1 px at scale 1) and p31-template-decor.pptx (master and layout shapes).
// Parts: (1) static guards; (2) js/model/native-layers.js on hand-built scenes in Node (every word, every refusal, hidden / deleted / undrawn / unplaced siblings, groups, stackZ, a randomised run against an independent
// reference); (3) the real modules in the page (edit-state + real scenes of the fixture: flat, groups, nested groups, alternate content, mixed original / added elements, deleted elements, the renderer, hit-testing, the PPTX and the
// scene never touched); (4) the real UI on a desktop screen with the real mouse and keyboard; (5) a phone (touch); (6) page health.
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
const ok = (c, msg, extra) => { if (c) { pass++; console.log('  ok   ' + msg); } else { fail++; console.log('FAIL   ' + msg + (extra !== undefined ? '  -> ' + JSON.stringify(extra).slice(0, 900) : '')); } };
const section = (t) => console.log('\n# ' + t);
const N3 = path.join(ROOT, 'tests/fixtures/n3-layers.pptx');
const SEL = path.join(ROOT, 'tests/fixtures/p321-selection.pptx');
const DECOR = path.join(ROOT, 'tests/fixtures/p31-template-decor.pptx');
const b64 = (f) => readFileSync(f).toString('base64');
const read = (f) => readFileSync(path.join(ROOT, f), 'utf8');
const imp = (f) => import(pathToFileURL(path.join(ROOT, f)).href);
const same = (a, b) => JSON.stringify(a) === JSON.stringify(b);
const strip = (s) => s.replace(/\/\*[\s\S]*?\*\//g, '').replace(/^\s*\/\/.*$/gm, '').replace(/\s\/\/ .*$/gm, '');
const NOSTATIC = process.env.SF_NOSTATIC === '1'; // the static source guards are switched off in a mutation run (a mutation must then be killed by behaviour)
const guard = (c, msg, extra) => ok(NOSTATIC || c, msg, extra);

const NL = await imp('js/model/native-layers.js');
const { createEditState } = await imp('js/model/edit-state.js');

// ======================================================================================================
section('static guards: one implementation, nothing written, nothing duplicated');
{
  const nl = strip(read('js/model/native-layers.js')); const es = strip(read('js/model/edit-state.js')); const rd = strip(read('js/ui/rendered.js')); const rn = strip(read('js/render/render.js'));
  const sl = strip(read('js/render/selection.js')); const ly = strip(read('js/ui/layers.js')); const sc = strip(read('js/model/scene.js'));
  guard(!/^\s*import\b/m.test(nl) && !/\b(document|window|DOMParser|XMLSerializer|innerHTML|setAttribute|appendChild|removeChild|replaceChild|insertBefore|\.remove\(|createElement|localStorage|fetch\()/.test(nl), 'native-layers.js imports nothing and contains no DOM / XML / storage / network call of any kind: it only reads the scene it is given');
  const writes = nl.match(/\b(scene|e|p|c|x|first)\.[A-Za-z]+\s*=[^=]/g) || [];
  guard(writes.length === 0, 'native-layers.js assigns to no property of the scene or of any element', writes);
  guard((es.match(/stacks\.(set|delete|clear)\(/g) || []).length === 3 && /const keepStack = /.test(es) && (es.match(/stacks\.set\(/g) || []).length === 1, 'the edit-state writes a stack record in ONE place (keepStack: set or delete); the only other writes are clear() and the removal of a record that became the file\'s order');
  guard((es.match(/reorderElement\(scene, id, to\)/g) || []).length === 1 && (rd.match(/edits\.reorderElement\(/g) || []).length === 1 && (rd.match(/edits\.reorderAdded\(/g) || []).length === 1, 'the order of an element is changed in one place of the model (reorderElement) and the page calls it from one place; a drop on the list keeps its own call (reorderAdded)');
  const mut = es.split('reorderElement(scene, id, to) {')[1].split('\n    },')[0];
  guard(!/moves\.|resizes\.|texts\.|styles\.|deleted\./.test(mut) && /orderAdded\(part, now\)/.test(mut) && /keepStack\(/.test(mut), 'reorderElement touches no move, resize, text, style or deletion record: only the stack record and (when added elements pass each other) the order of the added records');
  guard(/ctx\.z = opts\.z instanceof Map && opts\.z\.size \? opts\.z : null;/.test(rn) && /ctx\.z && ctx\.z\.has\(e\.id\) \? ctx\.z\.get\(e\.id\) : e\.z/.test(rn) && !/\.style\.(zIndex|order)|z-index/.test(rn), 'the renderer takes the order as a Map of z values (opts.z), draws in that order, writes the same z into data-z, and writes no z-index');
  guard(/const z = Number\(node\.dataset\.z\);/.test(sl) && !/\be\.z\b/.test(sl), 'the hit test compares the z the elements are DRAWN with (data-z), never the scene\'s own z');
  guard(!/stack|layerZ|reorder|native-layers/.test(sc), 'the Scene Model (scene.js) knows nothing of stacking order: it is not changed by N3');
  guard(/edits\.layerZ\(scene\)/.test(rd) && (rd.match(/layerZ\(/g) || []).length === 1, 'the page asks the edit-state for the order when it draws a slide, in one place');
  guard(!/handle\.root\.(append|insertBefore|prepend)|\.style\.zIndex|\.style\.order/.test(rd), 'the page moves no node by hand and writes no z-index: a reorder draws the slide again from the edit-state');
  guard(/arrange: \{ show: !!sel && sel\.selectableCount > 0/.test(rd) && /edits\.layerInfo\(scene, cur\)/.test(rd), 'the panel is told what the buttons may do by the edit-state (layerInfo), and is shown when something can be selected');
  guard(!/^import .*(scene|render|selection|edit-state|textbox)/m.test(read('js/ui/layers.js')) && !/innerHTML|outerHTML|insertAdjacentHTML|localStorage|sessionStorage|indexedDB|fetch\(|XMLHttpRequest|\.style\.cssText|setAttribute\('style'/.test(ly), 'the panel still imports only the DOM helper and builds no HTML');
  guard(/Native N3/.test(read('docs/PHASE-N3-NATIVE-LAYERS.md')) && /Native N3/.test(read('TESTING.md')), 'the phase document and TESTING.md have their N3 sections');
}

// ======================================================================================================
section('native-layers.js on hand-built scenes (no browser)');
// A scene made from a nested spec: { id, kind: 'shape' | 'group' | 'alt', hidden, rendered, world, added, children }. z counts in document order from 8 (the master and layout shapes take the first ones).
function mkScene(spec) {
  const elements = []; const byId = new Map(); let z = 8;
  const walk = (list, parent) => {
    for (const n of list) {
      const e = { id: n.id, part: 'p.xml', origin: 'slide', parentId: parent ? parent.id : null, childIds: [], kind: n.kind || 'shape', hidden: !!n.hidden, rendered: n.rendered !== false, world: n.world === false ? null : { cx: 1 }, z: z++, ...(n.added ? { added: 'rect' } : {}), ...(n.deleted ? { deleted: true } : {}) };
      elements.push(e); byId.set(e.id, e); if (parent) parent.childIds.push(e.id);
      if (n.children) walk(n.children, e);
    }
  };
  walk(spec, null);
  const master = { id: 'm#1', part: 'm.xml', origin: 'master', parentId: null, childIds: [], kind: 'shape', hidden: false, rendered: true, world: { cx: 1 }, z: 0 };
  const layout = { id: 'l#1', part: 'l.xml', origin: 'layout', parentId: null, childIds: [], kind: 'shape', hidden: false, rendered: true, world: { cx: 1 }, z: 1 };
  byId.set(master.id, master); byId.set(layout.id, layout);
  return { part: 'p.xml', index: 0, width: 1, height: 1, elements, all: [master, layout, ...elements], byId };
}
const ctx0 = (o = {}) => ({ gone: o.gone || new Set(), addedIds: o.addedIds || new Set(), saved: o.saved || (() => null) });
const ids = (l) => l.map((e) => e.id);
const flatSpec = [{ id: 'a' }, { id: 'b' }, { id: 'c' }, { id: 'd' }, { id: 'e' }];
{
  const sc = mkScene(flatSpec);
  const snap = () => JSON.stringify([sc.elements.map((e) => [e.id, e.z, e.parentId, e.childIds, e.hidden, e.rendered, !!e.world, e.deleted || null]), sc.all.length]);
  const s0 = snap();
  ok(same(NL.siblingsOf(sc, null), ['a', 'b', 'c', 'd', 'e']), 'siblingsOf: the slide\'s own level lists its elements in document order');
  const P = (id, to, o) => NL.planMove(sc, id, to, ctx0(o));
  let r = P('c', 'forward'); ok(r.ok && r.changed && r.from === 2 && r.to === 3 && same(r.next, ['a', 'b', 'd', 'c', 'e']) && same(r.passed, ['d']) && r.parentId === null && r.count === 5, 'forward: one step up, lands right above the element it passed', r);
  r = P('c', 'backward'); ok(r.ok && same(r.next, ['a', 'c', 'b', 'd', 'e']) && same(r.passed, ['b']) && r.to === 1, 'backward: one step down', r);
  r = P('c', 'front'); ok(r.ok && same(r.next, ['a', 'b', 'd', 'e', 'c']) && r.to === 4 && same(r.passed, ['d', 'e']), 'front: to the very top; passed lists what it went over, nearest first', r);
  r = P('c', 'back'); ok(r.ok && same(r.next, ['c', 'a', 'b', 'd', 'e']) && r.to === 0 && same(r.passed, ['b', 'a']), 'back: to the very bottom', r);
  for (const [id, to] of [['e', 'forward'], ['e', 'front'], ['a', 'backward'], ['a', 'back']]) { r = P(id, to); ok(r.ok && !r.changed && same(r.next, ['a', 'b', 'c', 'd', 'e']) && r.passed.length === 0 && r.from === r.to, `${id} ${to}: nothing to pass, changed false, list as it was`, r); }
  ok(snap() === s0, 'planning changes nothing in the scene (ids, z, parents, children, flags)');

  // hidden / undrawn / unplaced / deleted siblings are never a step
  const odd = mkScene([{ id: 'a' }, { id: 'h', hidden: true }, { id: 'u', rendered: false }, { id: 'n', world: false }, { id: 'x', deleted: true }, { id: 'b' }, { id: 'g' }, { id: 'c' }]);
  const Q = (id, to, o) => NL.planMove(odd, id, to, ctx0(o));
  r = Q('a', 'forward'); ok(r.ok && same(r.passed, ['b']) && same(r.next, ['h', 'u', 'n', 'x', 'b', 'a', 'g', 'c']), 'forward from a: hidden, undrawn, unplaced and deleted siblings are not passed as a step; a lands right above b', r);
  r = Q('b', 'backward'); ok(r.ok && same(r.passed, ['a']) && same(r.next, ['b', 'a', 'h', 'u', 'n', 'x', 'g', 'c']), 'backward from b: lands right below a (the invisible ones stay where they were, above a)', r);
  r = Q('c', 'back'); ok(r.ok && same(r.next, ['c', 'a', 'h', 'u', 'n', 'x', 'b', 'g']) && same(r.passed, ['g', 'b', 'a']), 'back: goes past them all (to index 0), passed lists only the ones that take part', r);
  const only = mkScene([{ id: 'a' }, { id: 'b' }, { id: 'h', hidden: true }, { id: 'x', deleted: true }]);
  r = NL.planMove(only, 'b', 'front', ctx0()); ok(r.ok && !r.changed && same(r.next, ['a', 'b', 'h', 'x']), 'front when only hidden / deleted siblings are above: nothing to pass, changed false');
  r = NL.planMove(only, 'b', 'forward', ctx0()); ok(r.ok && !r.changed, 'forward in the same situation: changed false');
  r = Q('a', 'forward', { gone: new Set(['b']) }); ok(r.ok && same(r.passed, ['g']), 'an id in the edit-state\'s deleted set counts as deleted even when the scene is not flagged', r);
  // refusals
  const R = (id, to, o, scene = odd) => NL.planMove(scene, id, to, ctx0(o));
  ok(R('zzz', 'front').reason === 'unknown' && R(undefined, 'front').reason === 'unknown' && R(null, 'front').reason === 'unknown', 'refused: unknown id / undefined / null -> unknown');
  ok(R('m#1', 'front').reason === 'not-slide' && R('l#1', 'back').reason === 'not-slide', 'refused: a master or layout shape -> not-slide');
  ok(R('x', 'front').reason === 'deleted' && R('b', 'front', { gone: new Set(['b']) }).reason === 'deleted', 'refused: a deleted element (flagged, or in the edit-state\'s set) -> deleted');
  ok(R('h', 'front').reason === 'hidden' && R('u', 'front').reason === 'not-drawn' && R('n', 'front').reason === 'unplaced', 'refused: hidden -> hidden, the undrawn branch -> not-drawn, no position -> unplaced');
  ok(R('a', 'up').reason === 'bad-position' && R('a', undefined).reason === 'bad-position' && R('a', 3).reason === 'bad-position' && R('a', null).reason === 'bad-position' && R('a', 'FRONT').reason === 'bad-position' && R('a', {}).reason === 'bad-position', 'refused: anything but the four words -> bad-position');
  ok(NL.planMove(null, 'a', 'front', ctx0()).reason === 'no-slide' && NL.planMove({}, 'a', 'front', ctx0()).reason === 'no-slide' && NL.planMove({ byId: new Map(), elements: [] }, 'a', 'front', ctx0()).reason === 'no-slide', 'refused: no scene / an empty object / a scene with no part -> no-slide');
  ok(snap() === s0 && R('zzz', 'front').ok === false, 'refusals change nothing');

  // stale scene: the elements the scene knows as "added" must be exactly the edit-state's
  const st = mkScene([{ id: 'a' }, { id: 'b' }, { id: 'n1', added: true }]);
  ok(NL.planMove(st, 'a', 'front', ctx0({ addedIds: new Set(['n1']) })).ok && NL.planMove(st, 'a', 'front', ctx0()).reason === 'stale-scene' && NL.planMove(st, 'a', 'front', ctx0({ addedIds: new Set(['n1', 'n2']) })).reason === 'stale-scene' && NL.planMove(st, 'a', 'front', ctx0({ addedIds: new Set(['other']) })).reason === 'stale-scene', 'stale-scene: an element the scene calls added that the edit-state does not have, one the edit-state has that the scene does not, or a different one -> refused');

  // saved orders
  r = NL.planMove(sc, 'a', 'forward', ctx0({ saved: () => ['c', 'a', 'b', 'e', 'd'] })); ok(r.ok && same(r.current, ['c', 'a', 'b', 'e', 'd']) && same(r.next, ['c', 'b', 'a', 'e', 'd']), 'a saved order is the starting point of the next step', r);
  r = NL.planMove(sc, 'a', 'forward', ctx0({ saved: () => ['zz', 'c', 'zz', 'a', 'b'] })); ok(r.ok && same(r.current, ['c', 'a', 'b', 'd', 'e']), 'a saved order with unknown and repeated ids is applied to what exists (new ones on top, in the file\'s order)', r);
  ok(same(NL.resolveOrder(null, ['a', 'b']), ['a', 'b']) && same(NL.resolveOrder([], ['a', 'b']), ['a', 'b']) && same(NL.resolveOrder(['b'], ['a', 'b', 'c']), ['b', 'a', 'c']) && same(NL.resolveOrder(['q', 'b', 'b', 'a'], ['a', 'b']), ['b', 'a']) && same(NL.resolveOrder('nope', ['a']), ['a']) && same(NL.resolveOrder(['a'], []), []), 'resolveOrder: no record = base; unknown dropped; repeats collapsed; new on top; garbage = base');
}

// ---- groups, nested groups, alternate content
{
  const tree = [
    { id: 'bg' },
    { id: 'G', kind: 'group', children: [{ id: 'o1' }, { id: 'I', kind: 'group', children: [{ id: 'i1' }, { id: 'i2' }, { id: 'i3' }] }, { id: 'o2' }] },
    { id: 'top' },
    { id: 'S', kind: 'group', children: [{ id: 's1' }] },
    { id: 'H', kind: 'group', children: [{ id: 'h1', hidden: true }] },
    { id: 'A', kind: 'alt', children: [{ id: 'ac' }, { id: 'af', rendered: false }] },
    { id: 'GA', kind: 'group', children: [{ id: 'x1' }, { id: 'AA', kind: 'alt', children: [{ id: 'xc' }, { id: 'xf', rendered: false }] }, { id: 'x2' }] },
    { id: 'AG', kind: 'alt', children: [{ id: 'ag1', kind: 'group', children: [{ id: 'ag2' }, { id: 'ag3' }] }] },
  ];
  const sc = mkScene(tree); const P = (id, to, o) => NL.planMove(sc, id, to, ctx0(o));
  ok(same(NL.siblingsOf(sc, null), ['bg', 'G', 'top', 'S', 'H', 'A', 'GA', 'AG']) && same(NL.siblingsOf(sc, 'G'), ['o1', 'I', 'o2']) && same(NL.siblingsOf(sc, 'I'), ['i1', 'i2', 'i3']) && same(NL.siblingsOf(sc, 'A'), ['ac', 'af']), 'siblingsOf: each level on its own (the slide, a group, a group in a group, an alternate-content wrapper)');
  ok(NL.siblingsOf(sc, 'bg') === null && NL.siblingsOf(sc, 'nope') === null && NL.siblingsOf(sc, 'm#1') === null && NL.siblingsOf(null, null) === null, 'siblingsOf: an element that is not a container, an unknown id, a master shape, no scene -> null');
  let r = P('bg', 'forward'); ok(r.ok && same(r.next, ['G', 'bg', 'top', 'S', 'H', 'A', 'GA', 'AG']) && same(r.passed, ['G']), 'a group is ONE unit: forward from below passes the group, not its children', r);
  r = P('top', 'backward'); ok(r.ok && same(r.next, ['bg', 'top', 'G', 'S', 'H', 'A', 'GA', 'AG']) && same(r.passed, ['G']), 'backward from above passes the group as one unit', r);
  r = P('o1', 'forward'); ok(r.ok && r.parentId === 'G' && same(r.next, ['I', 'o1', 'o2']) && same(r.passed, ['I']), 'a child of a group changes places with its siblings only: forward passes the inner group as a unit', r);
  r = P('o2', 'front'); ok(r.ok && !r.changed && r.parentId === 'G', 'the topmost child of a group cannot go above the group\'s siblings: front changes nothing');
  r = P('o1', 'front'); ok(r.ok && same(r.next, ['I', 'o2', 'o1']) && r.parentId === 'G', 'front for a child of a group = the top of ITS group, never above elements outside it', r);
  r = P('i1', 'front'); ok(r.ok && r.parentId === 'I' && same(r.next, ['i2', 'i3', 'i1']), 'a child of a group in a group: its own level', r);
  r = P('i3', 'back'); ok(r.ok && r.parentId === 'I' && same(r.next, ['i3', 'i1', 'i2']), 'back in the inner group stays in the inner group', r);
  r = P('G', 'front'); ok(r.ok && same(r.next, ['bg', 'top', 'S', 'H', 'A', 'GA', 'AG', 'G']) && same(r.passed, ['top', 'S', 'A', 'GA', 'AG']), 'a whole group can be moved by the model (front): everything that takes part is passed, the group with no visible child (H) is not', r);
  r = P('S', 'forward'); ok(r.ok && same(r.passed, ['A']) && same(r.next, ['bg', 'G', 'top', 'H', 'A', 'S', 'GA', 'AG']), 'forward passes the next unit that takes part: the group whose only child is hidden (H) is skipped', r);
  r = P('s1', 'forward'); ok(r.ok && !r.changed && r.parentId === 'S', 'the only child of a group has nothing to pass');
  ok(P('H', 'front').reason === 'not-drawn' && P('h1', 'front').reason === 'hidden', 'a group with nothing drawn in it -> not-drawn; its hidden child -> hidden');
  // alternate content: the wrapper is a unit, what is inside it is not reordered
  r = P('A', 'back'); ok(r.ok && same(r.next, ['A', 'bg', 'G', 'top', 'S', 'H', 'GA', 'AG']) && same(r.passed, ['S', 'top', 'G', 'bg']), 'the wrapper at the slide\'s level can be moved as one unit', r);
  ok(P('ac', 'front').reason === 'unsupported' && P('af', 'front').reason === 'unsupported' && P('xc', 'back').reason === 'unsupported' && P('xf', 'forward').reason === 'unsupported', 'refused: anything inside mc:AlternateContent (either branch, at any depth) -> unsupported');
  r = P('x1', 'forward'); ok(r.ok && r.parentId === 'GA' && same(r.next, ['AA', 'x1', 'x2']) && same(r.passed, ['AA']), 'a group child passes a wrapper in its group as one unit', r);
  r = P('x2', 'backward'); ok(r.ok && same(r.next, ['x1', 'x2', 'AA']), 'and backward', r);
  ok(P('ag2', 'front').reason === 'unsupported' && P('ag1', 'back').reason === 'unsupported', 'refused: a group INSIDE alternate content and the children of that group -> unsupported (the whole subtree of a wrapper is out)');
  // participation
  const part = (id, o) => NL.participates(sc, id, new Set(o || []));
  ok(part('G') && part('I') && part('i1') && part('S') && !part('H') && !part('h1') && part('A') && part('GA') && !part('af') && !part('zzz') && !part('m#1'), 'participates: a group takes part when a leaf below it does; hidden, undrawn, unknown do not');
  ok(!part('S', ['s1']) && part('G', ['o1']) && !part('I', ['i1', 'i2', 'i3']) && part('G', ['i1', 'i2', 'i3']) && !part('G', ['o1', 'o2', 'i1', 'i2', 'i3']), 'participates: deleted ids (the edit-state\'s set) count as gone, through any depth');
  // arrangeInfo
  let a = NL.arrangeInfo(sc, 'top', ctx0()); ok(a.ok && a.canForward && a.canBackward && a.index === 2 && a.count === 7 && a.parentId === null, 'arrangeInfo: both directions, its place among the units that take part (bg, G, top, S, A, GA, AG: the group with only a hidden child is not counted)', a);
  a = NL.arrangeInfo(sc, 'bg', ctx0()); ok(a.ok && a.canForward && !a.canBackward && a.index === 0, 'arrangeInfo at the bottom: backward off', a);
  a = NL.arrangeInfo(sc, 'AG', ctx0()); ok(a.ok && !a.canForward && a.canBackward && a.index === 6, 'arrangeInfo at the top (the wrapper whose group is drawn): forward off', a);
  a = NL.arrangeInfo(sc, 'ac', ctx0()); ok(!a.ok && a.reason === 'unsupported', 'arrangeInfo refuses what reorder refuses (same reason)', a);
  // inconsistent trees
  const broken = (fn) => { const b = mkScene(tree); fn(b); return b; };
  ok(NL.planMove(broken((b) => b.byId.get('G').childIds.push('o1')), 'o1', 'forward', ctx0()).reason === 'unsafe-structure', 'unsafe-structure: a group lists the same child twice');
  ok(NL.planMove(broken((b) => b.byId.get('G').childIds.pop()), 'o1', 'forward', ctx0()).reason === 'unsafe-structure', 'unsafe-structure: a child list that lacks a child the elements say it has');
  ok(NL.planMove(broken((b) => { b.byId.get('G').childIds[1] = 'o1'; }), 'o1', 'forward', ctx0()).reason === 'unsafe-structure' && NL.siblingsOf(broken((b) => { b.byId.get('G').childIds[1] = 'o1'; }), 'G') === null, 'unsafe-structure: a child list of the right length that names one child twice (and leaves another out)');
  ok(NL.planMove(broken((b) => { b.byId.get('o1').parentId = 'GA'; }), 'o1', 'forward', ctx0()).reason === 'unsafe-structure', 'unsafe-structure: an element whose parent does not list it');
  ok(NL.planMove(broken((b) => { b.byId.get('o1').parentId = 'gone-parent'; }), 'o1', 'forward', ctx0()).reason === 'unsafe-structure', 'unsafe-structure: a parent that is not in the scene');
  ok(NL.planMove(broken((b) => { b.byId.get('G').parentId = 'I'; b.byId.get('I').parentId = 'G'; }), 'i1', 'forward', ctx0()).reason === 'unsafe-structure', 'unsafe-structure: a cycle of parents (terminates, refuses)');
  ok(NL.planMove(broken((b) => { b.elements.push({ ...b.elements[0] }); }), 'bg', 'forward', ctx0()).reason === 'unsafe-structure', 'unsafe-structure: two elements with one id at one level');
}

// ---- stackZ
{
  const tree = [{ id: 'a' }, { id: 'G', kind: 'group', children: [{ id: 'g1' }, { id: 'I', kind: 'group', children: [{ id: 'i1' }, { id: 'i2' }] }, { id: 'g2' }] }, { id: 'b' }, { id: 'n1', added: true }];
  const sc = mkScene(tree); const zs = (m) => [...m.entries()].sort((x, y) => x[1] - y[1]).map(([k]) => k);
  const m0 = NL.stackZ(sc, () => null);
  ok(m0.size === 9 && sc.elements.every((e) => m0.get(e.id) === e.z), 'stackZ with no record gives every slide element back its own z (and names no master or layout shape)', [...m0]);
  const saved = (pid) => ({ null: ['n1', 'G', 'b', 'a'], G: ['I', 'g2', 'g1'], I: ['i2', 'i1'] }[pid] || null);
  const m1 = NL.stackZ(sc, saved);
  ok(same(zs(m1), ['n1', 'G', 'I', 'i2', 'i1', 'g2', 'g1', 'b', 'a']), 'stackZ with records: depth-first, each level in its saved order, a group followed by what is inside it (blocks stay together)', zs(m1));
  ok(same([...m1.values()].sort((x, y) => x - y), sc.elements.map((e) => e.z).sort((x, y) => x - y)), 'the SET of z values is exactly the scene\'s own (no value is invented, none repeated or lost)');
  ok(m1.get('G') < m1.get('g1') && m1.get('I') > m1.get('G') && [...m1.keys()].every((k) => sc.byId.get(k).origin === 'slide'), 'a group has a lower z than everything inside it; only slide elements are in the map');
  const full = zs(NL.stackZ(sc, (pid) => (pid === null ? ['b'] : null)));
  ok(same(full, ['b', 'a', 'G', 'g1', 'I', 'i1', 'i2', 'g2', 'n1']), 'a record that is incomplete is completed: what it does not name goes on top, in the file\'s order', full);
  const b1 = mkScene(tree); b1.byId.get('G').childIds.pop();
  ok(NL.stackZ(b1, saved).size === 0 && NL.stackZ(null).size === 0 && NL.stackZ({}).size === 0, 'stackZ on an inconsistent tree, no scene or an empty object: an EMPTY map (the slide is then drawn as the scene has it)');
  const b3 = mkScene(tree); b3.all[4] = { ...b3.all[4], id: 'ghost' }; ok(NL.stackZ(b3, saved).size === 0, 'a scene whose element list names an element the slide\'s own list does not have (same count) never yields a map', NL.stackZ(b3, saved).size);
  const b2 = mkScene(tree); b2.elements.pop(); ok(NL.stackZ(b2, saved).size === 0, 'a scene whose element list and the slide\'s elements disagree never yields a partial map', NL.stackZ(b2, saved).size);
}

// ---- a randomised run against an independent reference (written from the rules in the header of native-layers.js, with plain nested arrays: no code shared with the module)
{
  let seed = 20260602; const rnd = () => { seed = (seed * 1664525 + 1013904223) >>> 0; return seed / 4294967296; }; const pick = (a) => a[Math.floor(rnd() * a.length)];
  let nid = 0;
  const gen = (depth, inAlt) => {
    const n = 1 + Math.floor(rnd() * 5); const out = [];
    for (let i = 0; i < n; i++) {
      const roll = rnd(); const id = `e${nid++}`;
      if (roll < 0.2 && depth < 3) out.push({ id, kind: 'group', children: gen(depth + 1, inAlt) });
      else if (roll < 0.28 && depth < 3 && !inAlt) out.push({ id, kind: 'alt', children: [{ id: `${id}c` }, { id: `${id}f`, rendered: false }] });
      else out.push({ id, hidden: rnd() < 0.12, rendered: rnd() < 0.92, world: rnd() < 0.93, deleted: rnd() < 0.08 });
    }
    return out;
  };
  // reference: leaves visible?, units, expected next list
  const leafVisible = (n, gone) => !n.kind || n.kind === 'shape' ? n.rendered !== false && n.world !== false && !n.hidden && !n.deleted && !gone.has(n.id) : false;
  const unitVisible = (n, gone) => (n.children ? n.children.some((c) => unitVisible(c, gone)) : leafVisible(n, gone));
  const find = (list, id, parent = null, inAlt = false) => { for (const n of list) { if (n.id === id) return { n, list, parent, inAlt }; if (n.children) { const r = find(n.children, id, n, inAlt || n.kind === 'alt'); if (r) return r; } } return null; };
  const refMove = (tree, id, to, gone, saved) => {
    const f = find(tree, id); if (!f) return { reason: 'unknown' };
    if (f.n.deleted || gone.has(id)) return { reason: 'deleted' };
    if (f.inAlt || (f.parent && f.parent.kind === 'alt')) return { reason: 'unsupported' };
    if (!f.n.children) { if (f.n.rendered === false) return { reason: 'not-drawn' }; if (f.n.world === false) return { reason: 'unplaced' }; if (f.n.hidden) return { reason: 'hidden' }; } else if (!unitVisible(f.n, gone)) return { reason: 'not-drawn' };
    if (!['front', 'back', 'forward', 'backward'].includes(to)) return { reason: 'bad-position' };
    const base = f.list.map((n) => n.id); const sv = saved(f.parent ? f.parent.id : null) || [];
    const cur = []; for (const k of sv) if (base.includes(k) && !cur.includes(k)) cur.push(k); for (const k of base) if (!cur.includes(k)) cur.push(k);
    const vis = (k) => unitVisible(find(tree, k).n, gone); const i = cur.indexOf(id);
    const above = cur.slice(i + 1).filter(vis); const below = cur.slice(0, i).filter(vis);
    const rest = cur.filter((k) => k !== id); let next = cur;
    if (to === 'forward' && above.length) { const t = above[0]; const j = rest.indexOf(t); next = [...rest.slice(0, j + 1), id, ...rest.slice(j + 1)]; }
    if (to === 'backward' && below.length) { const t = below[below.length - 1]; const j = rest.indexOf(t); next = [...rest.slice(0, j), id, ...rest.slice(j)]; }
    if (to === 'front' && above.length) next = [...rest, id];
    if (to === 'back' && below.length) next = [id, ...rest];
    return { next, changed: next.join() !== cur.join(), parent: f.parent ? f.parent.id : null };
  };
  const flatRef = (tree, saved) => { // depth-first with every level's saved order applied
    const lvl = (list, pid) => { const base = list.map((n) => n.id); const sv = saved(pid) || []; const cur = []; for (const k of sv) if (base.includes(k) && !cur.includes(k)) cur.push(k); for (const k of base) if (!cur.includes(k)) cur.push(k); return cur.flatMap((k) => { const n = list.find((x) => x.id === k); return [k, ...(n.children ? lvl(n.children, k) : [])]; }); };
    return lvl(tree, null);
  };
  let bad = null; let changed = 0; let refused = 0; let n = 0; const reasons = new Set();
  for (let t = 0; t < 400 && !bad; t++) {
    nid = 0; const tree = gen(0, false); const sc = mkScene(tree);
    const all = []; const walk = (l) => { for (const x of l) { all.push(x.id); if (x.children) walk(x.children); } }; walk(tree);
    const store = {}; const saved = (pid) => store[pid === null ? '#root' : pid] || null; const gone = new Set(all.filter((k) => rnd() < 0.05 && find(tree, k) && !find(tree, k).n.children));
    for (let step = 0; step < 14 && !bad; step++) {
      const id = rnd() < 0.03 ? 'nope' : pick(all); const to = rnd() < 0.03 ? 'sideways' : pick(['front', 'back', 'forward', 'backward']);
      const want = refMove(tree, id, to, gone, saved); const got = NL.planMove(sc, id, to, ctx0({ gone, saved })); n++;
      if (want.reason) { refused++; reasons.add(want.reason); if (got.ok || got.reason !== want.reason) bad = { t, step, id, to, want, got: got.ok ? 'ok' : got.reason }; continue; }
      if (!got.ok || !same(got.next, want.next) || got.changed !== want.changed || got.parentId !== want.parent) { bad = { t, step, id, to, want, got }; continue; }
      const perm = [...got.next].sort().join() === [...got.current].sort().join() && got.next.filter((k) => k !== id).join() === got.current.filter((k) => k !== id).join();
      if (!perm) { bad = { t, step, id, to, why: 'not a permutation / others reordered' }; continue; }
      if (got.changed) { changed++; store[want.parent === null ? '#root' : want.parent] = got.next; }
      const z = NL.stackZ(sc, saved); const fl = flatRef(tree, saved); const byZ = [...z.entries()].sort((x, y) => x[1] - y[1]).map(([k]) => k);
      if (!same(byZ, fl) || z.size !== all.length) bad = { t, step, why: 'stackZ differs from the reference flatten', byZ, fl };
    }
  }
  ok(!bad && changed > 500 && refused > 100 && ['unknown', 'deleted', 'unsupported', 'not-drawn', 'unplaced', 'hidden', 'bad-position'].every((r) => reasons.has(r)), `${n} random operations on random trees (groups to depth 3, alternate content, hidden / undrawn / unplaced / deleted elements, records carried from step to step) agree with an independent reference after every step (${changed} changed an order, ${refused} were refused, ${[...reasons].sort().join(', ')}); stackZ equals the reference depth-first order every time`, bad);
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
watch(page, 'modules: ');
await page.goto(BASE + '/index.html'); await page.waitForSelector('.shell');

section('the real modules in the page: every operation on the real scenes of the fixture; the file and the scene are never touched');
{
  const res = await page.evaluate(async ({ n3, decor }) => {
    const R = []; const ck = (c, m, x) => R.push([!!c, m, x === undefined ? undefined : JSON.stringify(x)]);
    const parser = await import('/js/pptx/parser.js'); const sceneM = await import('/js/model/scene.js'); const { resolveScene } = await import('/js/model/resolve.js');
    const { createEditState } = await import('/js/model/edit-state.js'); const rn = await import('/js/render/render.js'); const selM = await import('/js/render/selection.js');
    const load = async (b) => parser.parsePptx(Uint8Array.from(atob(b), (c) => c.charCodeAt(0)));
    const sha = async (u8) => [...new Uint8Array(await crypto.subtle.digest('SHA-256', u8))].map((b) => b.toString(16).padStart(2, '0')).join('');
    const zipKey = async (zip) => { const out = []; for (const n of Object.keys(zip.files).sort()) { const f = zip.files[n]; out.push(`${n}:${f.dir ? 'dir' : await sha(await f.async('uint8array'))}`); } return out.join('|'); };
    const ser = (d) => (d ? new XMLSerializer().serializeToString(d) : '');
    const same = (a, b) => JSON.stringify(a) === JSON.stringify(b);
    const N = await load(n3); const zip0 = await zipKey(N.zip);
    const PART = N.slides.map((s) => s.part); const sh = (id) => id.replace(/^ppt\/slides\/slide\d+\.xml/, '');
    const K = (i, n) => `${PART[i]}#${n}`; const W = (i, n) => `${PART[i]}@${n}`;
    const build = async (i, opts) => { const sc = await sceneM.buildScene(N, i, opts); await resolveScene(sc); return sc; };
    const SC = []; for (let i = 0; i < N.slides.length; i++) SC.push(await build(i));
    const sigOf = (sc) => JSON.stringify(sc.all.map((e) => [e.id, e.z, e.parentId, e.childIds, !!e.deleted, e.hidden, e.rendered, e.xfrm && [e.xfrm.x, e.xfrm.y, e.xfrm.w, e.xfrm.h], e.world && e.world.matrix]));
    const sig0 = SC.map(sigOf);
    const docsNow = () => [...SC.map((s) => s.doc), SC[0].layout && SC[0].layout.doc, SC[0].master && SC[0].master.doc].map(ser).join('\n--\n'); const docs0 = docsNow();
    const dump = (es) => JSON.stringify([es.list(), es.listResizes(), es.listTexts(), es.listStyles(), es.listAdded(), es.listDeleted(), es.listStacks(), es.version]);
    const ids = (r) => r.order.map(sh).join(' ');
    // z order of the slide's elements as the drawing would have it
    const zorder = (es, sc) => { const m = es.layerZ(sc); return [...m.entries()].sort((a, b) => a[1] - b[1]).map(([k]) => k); };
    const lvl = (es, i, parent) => { const r = es.stacksFor(PART[i]).find((x) => x.parentId === parent); return r ? r.order.map(sh).join(' ') : null; };
    // the invariants that hold after EVERY operation: levels are intact, blocks are contiguous, the z set is the scene's own
    const check = (es, sc) => {
      const m = es.layerZ(sc); if (!m.size) return es.stacksFor(sc.part).length ? 'records but no z map' : null;
      const slide = sc.all.filter((e) => e.origin === 'slide'); const ord = [...m.entries()].sort((a, b) => a[1] - b[1]).map(([k]) => k); const rank = new Map(ord.map((k, i) => [k, i]));
      if (ord.length !== slide.length) return 'size';
      if (!same([...m.values()].sort((a, b) => a - b), slide.map((e) => e.z).sort((a, b) => a - b))) return 'z set';
      for (const e of slide) {
        if (!e.childIds.length) continue; const all = []; const walk = (x) => { for (const c of x.childIds) { all.push(c); walk(sc.byId.get(c)); } }; walk(e);
        const rs = all.map((k) => rank.get(k)); if (Math.min(...rs) !== rank.get(e.id) + 1 || Math.max(...rs) - Math.min(...rs) + 1 !== all.length) return `block of ${sh(e.id)} is not contiguous`;
      }
      const added = ord.filter((k) => es.isAdded(k)); if (!same(added, es.layerOrder(sc.part))) return 'layerOrder differs from the relative order of the added elements';
      return null;
    };

    // =============== slide 1: a flat stack
    const s1 = SC[0]; const f = (n) => K(0, n); const base1 = [2, 3, 4, 5, 6, 7, 8, 9].map(f);
    {
      const es = createEditState();
      ck(es.layerZ(s1).size === 0 && es.stacksFor(PART[0]).length === 0 && !es.hasStack(PART[0]) && es.version === 0, 'a fresh edit-state keeps no order: layerZ is empty, no record', es.stacksFor(PART[0]));
      let r = es.reorderElement(s1, f(4), 'forward');
      ck(r.ok && r.changed && r.from === 2 && r.to === 4 && r.count === 8 && ids(r) === '#2 #3 #5 #6 #4 #7 #8 #9' && same(r.passed.map(sh), ['#6']) && r.parentId === null && es.version === 1, 'forward f-green: it passes f-pic (the hidden f-hidden is not a step) and lands right above it; the version moves by one', r);
      ck(lvl(es, 0, null) === '#2 #3 #5 #6 #4 #7 #8 #9' && es.hasStack(PART[0]) && same(es.stacksFor(PART[0])[0].orig, base1) && es.stacksFor(PART[0]).length === 1, 'one record: the slide\'s level, with the file\'s order (orig) and the complete new order', es.stacksFor(PART[0]));
      ck(same(zorder(es, s1).map(sh), ['#2', '#3', '#5', '#6', '#4', '#7', '#8', '#9']) && check(es, s1) === null, 'layerZ follows the record; the invariants hold', zorder(es, s1).map(sh));
      r = es.reorderElement(s1, f(4), 'forward'); ck(r.ok && ids(r) === '#2 #3 #5 #6 #7 #4 #8 #9' && es.version === 2, 'forward again passes the text box', r);
      r = es.reorderElement(s1, f(6), 'backward'); ck(r.ok && ids(r) === '#2 #6 #3 #5 #7 #4 #8 #9' && same(r.passed.map(sh), ['#3']), 'backward f-pic: the hidden f-hidden is not a step: it passes f-blue and lands right below it (the hidden one keeps its place)', r);
      const v = es.version; const d0 = dump(es);
      r = es.reorderElement(s1, f(9), 'front'); ck(r.ok && !r.changed && r.from === 7 && r.to === 7 && es.version === v && dump(es) === d0, 'front on the topmost: ok, changed false, nothing changes (not even the version)', r);
      r = es.reorderElement(s1, f(2), 'back'); ck(r.ok && !r.changed && es.version === v && dump(es) === d0, 'back on the lowest: changed false');
      r = es.reorderElement(s1, f(8), 'forward'); ck(r.ok && ids(r) === '#2 #6 #3 #5 #7 #4 #9 #8' && check(es, s1) === null, 'forward on the line passes the top rectangle', r);
      r = es.reorderElement(s1, f(9), 'back'); ck(r.ok && ids(r) === '#9 #2 #6 #3 #5 #7 #4 #8', 'back: to the very bottom, below the hidden one too', r);
    }
    { // refusals change nothing
      const es = createEditState(); es.reorderElement(s1, f(3), 'front'); const d0 = dump(es); const v0 = es.version;
      const bad = [es.reorderElement(s1, f(5), 'front'), es.reorderElement(s1, K(0, 999), 'front'), es.reorderElement(s1, undefined, 'front'), es.reorderElement(s1, null, 'front'), es.reorderElement(s1, f(3), 'up'), es.reorderElement(s1, f(3), 1), es.reorderElement(s1, f(3), undefined), es.reorderElement(null, f(3), 'front'), es.reorderElement({}, f(3), 'front'), es.reorderElement(s1, f(3), 'FRONT')];
      ck(bad.map((x) => x.ok === false && x.reason).join() === 'hidden,unknown,unknown,unknown,bad-position,bad-position,bad-position,no-slide,no-slide,bad-position' && dump(es) === d0 && es.version === v0, 'refused with a reason and NOTHING changed: hidden element, unknown id, no id, unknown word, a number, undefined, no scene, an empty object, wrong case', bad.map((x) => x.reason));
      const d = es.deleteNative(s1, f(4)); const d1 = dump(es);
      ck(es.reorderElement(s1, f(4), 'front').reason === 'deleted' && dump(es) === d1, 'refused: a deleted element -> deleted, nothing changed');
    }
    { // deleted siblings are not a step
      const es = createEditState(); es.deleteNative(s1, f(4));
      let r = es.reorderElement(s1, f(3), 'forward'); ck(r.ok && ids(r) === '#2 #4 #5 #6 #3 #7 #8 #9' && same(r.passed.map(sh), ['#6']), 'with f-green deleted (and f-hidden hidden) the next unit above f-blue is f-pic: forward passes only that', r);
      const info = es.layerInfo(s1, f(3)); ck(info.ok && info.canForward && info.canBackward && info.index === 2 && info.count === 6, 'layerInfo counts only the units that take part (deleted and hidden are not)', info);
      for (const n of [6, 7, 8, 9]) es.deleteNative(s1, f(n));
      const es2 = createEditState(); for (const n of [4, 6, 7, 8, 9]) es2.deleteNative(s1, f(n));
      r = es2.reorderElement(s1, f(3), 'front'); ck(r.ok && !r.changed && es2.layerInfo(s1, f(3)).canForward === false, 'when everything above is deleted or hidden, front changes nothing and the button would be off');
      ck(es2.layerInfo(s1, f(3)).canBackward && es2.layerInfo(s1, f(2)).canBackward === false, 'layerInfo: backward is on for f-blue and off for f-red (the lowest that takes part)');
      const g = es2.layerInfo(s1, f(4)); ck(!g.ok && g.reason === 'deleted', 'layerInfo refuses a deleted element with the same reason');
    }
    { // the other records of an element are not touched
      const es = createEditState(); es.commit(s1, f(4), 30, 12); es.commitResize(s1, f(4), { w: 240, h: 200, tx: 0, ty: 0 }); es.commitText(s1, f(7), { paras: [{ p: 0, runs: [{ r: 0, text: 'Changed' }] }] }); es.commitStyle(s1, f(2), { fill: { hex: 'FF00FF' } });
      const other = () => JSON.stringify([es.list(), es.listResizes(), es.listTexts(), es.listStyles(), es.listAdded(), es.listDeleted()]); const o0 = other();
      for (const [n, w] of [[4, 'front'], [7, 'back'], [2, 'forward'], [4, 'backward']]) es.reorderElement(s1, f(n), w);
      ck(other() === o0 && es.stacksFor(PART[0]).length === 1, 'moves, resizes, text edits, style edits and deletions are exactly what they were after four reorders; only the stack record changed', null);
      ck(es.size === 3 && es.has(f(4)) && es.has(f(7)) && es.has(f(2)) && !es.has(f(3)), 'size and has() still count elements with a move / resize / text / style / deletion record (an order is not one of them)', es.size);
    }
    { // back to the file's order: no record is kept
      const es = createEditState(); es.reorderElement(s1, f(2), 'front'); ck(es.hasStack(PART[0]), 'setup: an order is recorded');
      const r = es.reorderElement(s1, f(2), 'back'); ck(r.ok && r.changed && !es.hasStack(PART[0]) && es.stacksFor(PART[0]).length === 0 && es.layerZ(s1).size === 0, 'putting the element back where it was leaves NO record (the order equals the file\'s)', es.stacksFor(PART[0]));
      const e2 = createEditState(); e2.reorderElement(SC[4], K(4, 60), 'forward'); e2.reorderElement(SC[4], K(4, 60), 'backward'); ck(!e2.hasStack(PART[4]), 'two elements: forward then backward leaves no record', e2.stacksFor(PART[4]));
    }
    { // with elements made in the preview, "back where it was" still leaves no record
      const es = createEditState(); const A = es.addElement(s1, 'rect').id; const sc = await build(0, { added: es.addedFor(PART[0]) });
      es.reorderElement(sc, A, 'backward'); ck(es.hasStack(PART[0]), 'setup: the added element passed the top rectangle: a record');
      const r = es.reorderElement(sc, A, 'forward'); ck(r.ok && r.changed && !es.hasStack(PART[0]) && es.layerZ(sc).size === 0, 'and back above it: the order is the file\'s again (originals, then the added element): NO record', es.stacksFor(PART[0]));
      const e2 = createEditState(); const B = e2.addElement(s1, 'rect').id; const C = e2.addElement(s1, 'ellipse').id; const sc2 = await build(0, { added: e2.addedFor(PART[0]) });
      e2.reorderElement(sc2, B, 'front'); ck(!e2.hasStack(PART[0]) && same(e2.layerOrder(PART[0]), [C, B]), 'two added elements: the first brought to the front swaps them; they stay above the file\'s elements, so the added order is all there is (no record)', e2.stacksFor(PART[0]));
      const stale = e2.reorderElement(sc2, C, 'front'); ck(!stale.ok && stale.reason === 'stale-scene' && same(e2.layerOrder(PART[0]), [C, B]), 'the scene built before they swapped is refused (stale-scene): a step would be planned from the old order', stale);
      const sc3 = await build(0, { added: e2.addedFor(PART[0]) }); e2.reorderElement(sc3, C, 'front'); ck(!e2.hasStack(PART[0]) && same(e2.layerOrder(PART[0]), [B, C]), 'built again, the swap back works: no record, the original added order', e2.stacksFor(PART[0]));
    }
    { // a stale scene is refused until it is built again
      const es = createEditState(); const a = es.addElement(s1, 'rect'); const r = es.reorderElement(s1, f(2), 'forward');
      ck(!r.ok && r.reason === 'stale-scene' && es.stacksFor(PART[0]).length === 0, 'a scene built before an element was made in the preview is refused (stale-scene), nothing changes', r);
      const s1b = await build(0, { added: es.addedFor(PART[0]) }); const r2 = es.reorderElement(s1b, f(2), 'forward'); ck(r2.ok && r2.changed && r2.count === 9, 'built again with it, the same request works', r2);
    }

    // =============== mixed: the file's elements and the elements made in the preview share the slide's level
    {
      const es = createEditState(); const A = es.addElement(s1, 'rect').id; const B = es.addElement(s1, 'ellipse').id;
      const sA = await build(0, { added: es.addedFor(PART[0]) }); const base = [...base1, A, B];
      ck(same(es.layerOrder(PART[0]), [A, B]) && es.layerZ(sA).size === 0, 'setup: two elements made on top of the file\'s (the order is the old one, no record)');
      let r = es.reorderElement(sA, A, 'backward'); ck(r.ok && r.changed && ids(r) === '#2 #3 #4 #5 #6 #7 #8 ' + sh(A) + ' #9 ' + sh(B) && same(es.layerOrder(PART[0]), [A, B]), 'an element made in the preview goes BEHIND an element of the file: Send backward passes the top rectangle', r);
      ck(same(zorder(es, sA).map(sh), ['#2', '#3', '#4', '#5', '#6', '#7', '#8', sh(A), '#9', sh(B)]) && check(es, sA) === null, 'layerZ draws it between the file\'s elements', zorder(es, sA).map(sh));
      r = es.reorderElement(sA, B, 'back'); ck(r.ok && ids(r) === `${sh(B)} #2 #3 #4 #5 #6 #7 #8 ${sh(A)} #9` && same(es.layerOrder(PART[0]), [B, A]) && same(es.listAdded().map((x) => x.id), [B, A]), 'Send to back: the second one goes behind EVERY element of the file; the order of the added records follows (B is now below A)', r);
      ck(check(es, sA) === null, 'invariants hold');
      const sA2 = await build(0, { added: es.addedFor(PART[0]) });
      r = es.reorderElement(sA2, f(2), 'front'); ck(r.ok && ids(r) === `${sh(B)} #3 #4 #5 #6 #7 #8 ${sh(A)} #9 #2`, 'an element of the file goes in FRONT of the elements made in the preview', r);
      ck(same(es.layerOrder(PART[0]), [B, A]), 'moving an element of the file does not change the order of the added ones');
      r = es.reorderAdded(B, 'front'); ck(r.ok && r.changed && same(es.layerOrder(PART[0]), [A, B]) && lvl(es, 0, null) === `#3 #4 #5 #6 #7 #8 ${sh(A)} ${sh(B)} #9 #2`, 'the Layers panel\'s own call (reorderAdded, a place among the added ones): B goes right above A, wherever A is among the file\'s elements', lvl(es, 0, null));
      ck(check(es, sA2) === null, 'invariants hold after it');
      r = es.reorderAdded(A, 0); ck(r.ok && !r.changed, 'an index it already has: changed false');
      r = es.reorderAdded(A, 'back'); ck(r.ok && !r.changed, 'reorderAdded back on the lowest added element: changed false (it is below B already)', r);
    }
    { // new, duplicated and removed elements
      const es = createEditState(); const A = es.addElement(s1, 'rect').id; let sc = await build(0, { added: es.addedFor(PART[0]) });
      es.reorderElement(sc, A, 'back'); ck(lvl(es, 0, null) === `${sh(A)} #2 #3 #4 #5 #6 #7 #8 #9`, 'setup: the added element is at the very bottom');
      const C = es.addElement(sc, 'ellipse').id; sc = await build(0, { added: es.addedFor(PART[0]) });
      const zo = zorder(es, sc); ck(zo[zo.length - 1] === C && zo[0] === A && check(es, sc) === null, 'a NEW element goes on top of everything, the record is still respected below it', zo.map(sh));
      const dup = es.duplicateAdded(sc, A); ck(dup.ok, 'setup: duplicate the element at the bottom'); sc = await build(0, { added: es.addedFor(PART[0]) });
      const zd = zorder(es, sc); ck(zd[zd.length - 1] === dup.id && zd[0] === A && check(es, sc) === null, 'a DUPLICATE is made on top of everything (not next to its original)', zd.map(sh));
      es.removeAdded(C); sc = await build(0, { added: es.addedFor(PART[0]) }); ck(check(es, sc) === null && !es.layerZ(sc).has(C) && zorder(es, sc)[0] === A, 'removing an element leaves the others in their order');
    }
    { // an id that is used again after a removal does not inherit the old place
      const es = createEditState(); const X = es.addElement(s1, 'rect').id; let sc = await build(0, { added: es.addedFor(PART[0]) });
      es.reorderElement(sc, X, 'back'); es.removeAdded(X);
      ck(!es.hasStack(PART[0]), 'removing the only element that was out of place leaves no record', es.stacksFor(PART[0]));
      sc = await build(0); es.reorderElement(sc, f(2), 'front'); const before = lvl(es, 0, null);
      const Y = es.addElement(await build(0), 'rect'); ck(Y.id !== X && Number(Y.id.split('#')[1]) > Number(X.split('#')[1]), 'E1 (ids are never reused): the new element gets a NEW id, above the removed one\'s', [Y.id, X]);
      sc = await build(0, { added: es.addedFor(PART[0]) }); const zo = zorder(es, sc);
      ck(zo[zo.length - 1] === Y.id && check(es, sc) === null, 'the new element with the same id goes on TOP, not into the removed one\'s old place', { before, zo: zo.map(sh) });
      const e3 = createEditState(); const P = e3.addElement(s1, 'rect').id; const sP = await build(0, { added: e3.addedFor(PART[0]) }); e3.reorderElement(sP, P, 'back'); e3.reorderElement(sP, f(2), 'front');
      e3.removeAdded(P); ck(!JSON.stringify(e3.listStacks()).includes(sh(P)) && lvl(e3, 0, null) === '#3 #4 #5 #6 #7 #8 #9 #2', 'removeAdded takes the element out of the record (and the record stays for what is left)', e3.listStacks());
    }
    { // clear and version
      const es = createEditState(); es.reorderElement(s1, f(2), 'front'); const v = es.version; es.clear();
      ck(es.version === v + 1 && es.listStacks().length === 0 && es.layerZ(s1).size === 0 && !es.hasStack(PART[0]), 'clear() forgets the orders too (and counts as a change)');
      const e2 = createEditState(); e2.clear(); ck(e2.version === 0, 'clear() on an empty edit-state is not a change');
    }

    { // what the edit-state hands out are copies; two slides never share an order
      const es = createEditState(); es.reorderElement(s1, f(2), 'front'); const c = es.stacksFor(PART[0]); c[0].order.reverse(); c[0].orig.length = 0; c.push({ junk: 1 }); es.listStacks()[0].order.length = 0;
      ck(lvl(es, 0, null) === '#3 #4 #5 #6 #7 #8 #9 #2' && es.stacksFor(PART[0]).length === 1 && es.stacksFor(PART[0])[0].orig.length === 8 && es.layerZ(s1).size === 8, 'stacksFor / listStacks hand out copies: changing them changes nothing inside', es.stacksFor(PART[0]));
      const e2 = createEditState(); const a1 = e2.addElement(s1, 'rect').id; const a2 = e2.addElement(SC[1], 'rect').id; const sA = await build(0, { added: e2.addedFor(PART[0]) }); const sB = await build(1, { added: e2.addedFor(PART[1]) });
      const r = e2.reorderElement(sA, a1, 'back'); ck(r.ok && r.changed && r.order[0] === a1 && e2.stacksFor(PART[1]).length === 0 && same(e2.layerOrder(PART[1]), [a2]) && e2.layerZ(sB).size === 0, 'an order on slide 1 does not touch slide 2 (its added element, its record, its z map)', r);
      const r2 = e2.reorderElement(sB, a2, 'back'); ck(r2.ok && r2.changed && e2.stacksFor(PART[0]).length === 1 && e2.stacksFor(PART[1]).length === 1 && same(e2.layerOrder(PART[0]), [a1]) && check(e2, sA) === null && check(e2, sB) === null, 'each slide has its own record; both stay consistent', [e2.stacksFor(PART[0]).length, e2.stacksFor(PART[1]).length]);
      const a3 = e2.addElement(sA, 'ellipse').id; const sA2 = await build(0, { added: e2.addedFor(PART[0]) }); const r3 = e2.reorderElement(sA2, a3, 'back'); ck(r3.ok && same(e2.layerOrder(PART[0]), [a3, a1]) && same(e2.layerOrder(PART[1]), [a2]) && check(e2, sA2) === null, 'reordering one slide\'s added elements leaves the other slide\'s list alone', [e2.layerOrder(PART[0]), e2.layerOrder(PART[1])]);
    }

    // =============== slide 2: groups and nested groups
    const s2 = SC[1]; const g = (n) => K(1, n);
    const flat2 = (es) => zorder(es, s2).map(sh).join(' ');
    {
      const es = createEditState();
      let r = es.reorderElement(s2, g(12), 'forward');
      ck(r.ok && r.changed && r.parentId === g(11) && ids(r) === '#13 #12 #17' && same(r.passed.map(sh), ['#13']), 'a child of a group: forward passes the inner group as ONE unit and stays in its group', r);
      ck(!es.hasStack(PART[1], null) && es.hasStack(PART[1], g(11)) && same(es.stacksFor(PART[1])[0].orig.map(sh), ['#12', '#13', '#17']), 'the record belongs to the group\'s level, the slide\'s own level has none', es.stacksFor(PART[1]));
      ck(flat2(es) === '#10 #11 #13 #14 #15 #16 #12 #17 #18 #19 #20 #21 #22 #23 #24 #25 #26 #27 #28' && check(es, s2) === null, 'drawn: the inner group and ALL its children moved below o-1 together; nothing else moved', flat2(es));
      r = es.reorderElement(s2, g(14), 'front'); ck(r.ok && r.parentId === g(13) && ids(r) === '#15 #16 #14', 'a child of a group in a group: its own level', r);
      ck(es.stacksFor(PART[1]).length === 2 && flat2(es) === '#10 #11 #13 #15 #16 #14 #12 #17 #18 #19 #20 #21 #22 #23 #24 #25 #26 #27 #28' && check(es, s2) === null, 'two levels, two records; the drawing combines them', flat2(es));
      const d0 = JSON.stringify(es.listStacks()); const v = es.version;
      for (const [n, w] of [[14, 'forward'], [14, 'front'], [15, 'backward'], [15, 'back'], [17, 'front'], [17, 'forward']]) { r = es.reorderElement(s2, g(n), w); ck(r.ok && !r.changed, `${sh(g(n))} ${w}: the top / bottom of its OWN group: nothing changes, it never goes past the group's edge`, r); }
      ck(JSON.stringify(es.listStacks()) === d0 && es.version === v && !es.hasStack(PART[1], null), 'no record and no version change from those six, and the slide\'s level was never touched');
    }
    { // the slide's own level with groups on it
      const es = createEditState();
      let r = es.reorderElement(s2, g(10), 'forward'); ck(r.ok && ids(r) === '#11 #10 #18 #19 #21 #23 #26' && same(r.passed.map(sh), ['#11']) && r.parentId === null, 'g-bg forward passes the whole outer group as one unit', r);
      ck(flat2(es) === '#11 #12 #13 #14 #15 #16 #17 #10 #18 #19 #20 #21 #22 #23 #24 #25 #26 #27 #28' && check(es, s2) === null, 'drawn: the group travelled with every child, in the children\'s own order', flat2(es));
      const es2 = createEditState();
      r = es2.reorderElement(s2, g(18), 'backward'); ck(r.ok && ids(r) === '#10 #18 #11 #19 #21 #23 #26' && same(r.passed.map(sh), ['#11']), 'g-top backward passes the outer group as one unit (not its children one by one)', r);
      ck(flat2(es2) === '#10 #18 #11 #12 #13 #14 #15 #16 #17 #19 #20 #21 #22 #23 #24 #25 #26 #27 #28', 'drawn', flat2(es2));
      const es3 = createEditState();
      ck(es3.reorderElement(s2, g(21), 'front').reason === 'not-drawn' && es3.reorderElement(s2, g(22), 'front').reason === 'hidden' && es3.listStacks().length === 0, 'a group whose only child is hidden -> not-drawn; the hidden child -> hidden; nothing recorded');
      r = es3.reorderElement(s2, g(19), 'forward'); ck(r.ok && ids(r) === '#10 #11 #18 #21 #23 #19 #26' && same(r.passed.map(sh), ['#23']), 'grp-single forward skips the group that has nothing visible (grp-hid) and passes grp-two', r);
      r = es3.reorderElement(s2, g(20), 'forward'); ck(r.ok && !r.changed && r.parentId === g(19), 'the only child of a group has nothing to pass');
      r = es3.reorderElement(s2, g(11), 'front'); ck(r.ok && ids(r) === '#10 #18 #21 #23 #19 #26 #11' && same(r.passed.map(sh), ['#18', '#23', '#19', '#26']), 'a whole group to the front (the model supports it; the page only selects leaves)', r);
      ck(flat2(es3) === '#10 #18 #21 #22 #23 #24 #25 #19 #20 #26 #27 #28 #11 #12 #13 #14 #15 #16 #17' && check(es3, s2) === null, 'drawn: the group is last, as one block, its own order inside intact', flat2(es3));
      r = es3.reorderElement(s2, g(27), 'forward'); ck(r.ok && r.parentId === g(26) && ids(r) === '#28 #27', 'a scaled group (child space 150 x 100 on 300 x 200): its children order like any other', r);
      ck(es3.list().length === 0 && es3.listResizes().length === 0 && es3.listTexts().length === 0 && es3.listStyles().length === 0, 'no frame, text or style record was made by any of it');
    }
    { // every element of slide 2, every word, in sequence: the invariants hold after each one, refusals and no-ops change nothing
      const es = createEditState(); let seed = 7; const rnd = () => { seed = (seed * 1103515245 + 12345) & 0x7fffffff; return seed / 0x7fffffff; };
      const all = s2.elements.map((e) => e.id); let bad = null; let changed = 0; let refused = 0; let noops = 0;
      for (let i = 0; i < 400 && !bad; i++) {
        const id = all[Math.floor(rnd() * all.length)]; const w = ['front', 'back', 'forward', 'backward'][Math.floor(rnd() * 4)]; const d0 = dump(es); const r = es.reorderElement(s2, id, w);
        if (!r.ok) { refused++; if (dump(es) !== d0) bad = { i, id, w, why: 'a refusal changed the state' }; }
        else if (!r.changed) { noops++; if (dump(es) !== d0) bad = { i, id, w, why: 'a no-op changed the state' }; }
        else changed++;
        const c = check(es, s2); if (c && !bad) bad = { i, id, w, c };
        for (const k of es.stacksFor(PART[1])) { const base = k.parentId === null ? s2.elements.filter((e) => e.parentId === null).map((e) => e.id) : s2.byId.get(k.parentId).childIds; if ([...k.order].sort().join() !== [...base].sort().join() || !same(k.orig, base)) bad = bad || { i, why: 'a record is not a permutation of its level', k }; }
      }
      ck(!bad && changed > 100 && refused > 20 && noops > 20, `400 random operations on the groups slide: ${changed} changed, ${noops} did nothing, ${refused} refused; after every one the levels are permutations of their children, groups are contiguous blocks, the z set is the scene's, and refusals / no-ops change nothing`, bad);
    }

    { // deleted elements inside groups
      const es = createEditState(); es.deleteNative(s2, g(17));
      let r = es.reorderElement(s2, g(12), 'forward'); ck(r.ok && ids(r) === '#13 #12 #17' && same(r.passed.map(sh), ['#13']), 'in a group: the deleted o-2 is not a step; o-1 goes above the inner group and stays below the deleted one in the list', r);
      const e2 = createEditState(); e2.deleteNative(s2, g(17)); r = e2.reorderElement(s2, g(12), 'front'); ck(r.ok && ids(r) === '#13 #17 #12' && same(r.passed.map(sh), ['#13']), 'front goes to the very top of the group, past the deleted one too (passed lists only what could be seen)', r);
      ck(es.reorderElement(s2, g(12), 'forward').changed === false && es.layerInfo(s2, g(12)).canForward === false, 'nothing visible is above it any more: forward does nothing and the button would be off');
      ck(es.reorderElement(s2, g(17), 'back').reason === 'deleted', 'the deleted element itself is refused');
      for (const n of [14, 15, 16]) es.deleteNative(s2, g(n));
      const d0 = dump(es); const r2 = es.reorderElement(s2, g(13), 'front'); ck(!r2.ok && ['deleted', 'not-drawn'].includes(r2.reason) && dump(es) === d0, 'a group with everything deleted below it is refused (not drawn / deleted) and nothing changes', r2);
      ck(check(es, s2) === null, 'the invariants hold with deleted elements in the records');
    }

    // =============== slide 3: alternate content, a content part, a placeholder with no position, a SmartArt box
    const s3 = SC[2]; const h = (n) => K(2, n); const flat3 = (es) => zorder(es, s3).map(sh).join(' ');
    {
      const es = createEditState(); const root = '#30 @3 #32 #40 @6 #44 #45 #46';
      let r = es.reorderElement(s3, h(30), 'forward'); ck(r.ok && ids(r) === '@3 #30 #32 #40 @6 #44 #45 #46' && same(r.passed.map(sh), ['@3']), 'an element passes the alternate-content wrapper as ONE unit (the wrapper takes part: its Choice is drawn)', r);
      ck(flat3(es) === '@3 #31 #31~fallback #30 #32 #40 #41 @5/3 #42 #42~fallback #43 @6 #44 #45 #46' && check(es, s3) === null, 'drawn: the wrapper took both branches with it', flat3(es));
      const es2 = createEditState(); const d0 = dump(es2);
      const refusals = [[h(31), 'front'], [`${h(31)}~fallback`, 'back'], [h(42), 'forward'], [`${h(42)}~fallback`, 'backward']].map(([id, w]) => es2.reorderElement(s3, id, w));
      ck(refusals.every((x) => x.ok === false && x.reason === 'unsupported') && dump(es2) === d0, 'inside alternate content (either branch, also inside a group): refused as unsupported, nothing changes', refusals.map((x) => x.reason));
      ck(es2.reorderElement(s3, W(2, 6), 'front').reason === 'unplaced' && es2.reorderElement(s3, h(44), 'front').reason === 'unplaced' && dump(es2) === d0, 'a content part and a placeholder with no position: refused as unplaced');
      r = es2.reorderElement(s3, h(46), 'back'); ck(r.ok && ids(r) === '#46 #30 @3 #32 #40 @6 #44 #45' && same(r.passed.map(sh), ['#45', '#40', '#32', '@3', '#30']), 'back passes only what takes part: the unplaced content part and placeholder are not in passed', r);
      const es3 = createEditState(); r = es3.reorderElement(s3, W(2, 3), 'front'); ck(r.ok && ids(r) === '#30 #32 #40 @6 #44 #45 #46 @3' && check(es3, s3) === null, 'the wrapper itself can be moved to the front', r);
      const es4 = createEditState(); r = es4.reorderElement(s3, h(41), 'forward'); ck(r.ok && r.parentId === h(40) && ids(r) === '@5/3 #41 #43' && same(r.passed.map(sh), ['@5/3']), 'a group child passes the wrapper in its group as one unit', r);
      r = es4.reorderElement(s3, h(43), 'backward'); ck(r.ok && ids(r) === '@5/3 #43 #41' && check(es4, s3) === null, 'and backward', r);
      const es5 = createEditState(); r = es5.reorderElement(s3, h(45), 'back'); ck(r.ok && ids(r) === '#45 #30 @3 #32 #40 @6 #44 #46' && check(es5, s3) === null, 'a SmartArt box (drawn as a labelled box) can be arranged like any element', r);
    }
    { // 600 random operations on the odd slide
      const es = createEditState(); let seed = 11; const rnd = () => { seed = (seed * 1103515245 + 12345) & 0x7fffffff; return seed / 0x7fffffff; };
      const all = s3.elements.map((e) => e.id); let bad = null; let changed = 0;
      for (let i = 0; i < 300 && !bad; i++) {
        const id = all[Math.floor(rnd() * all.length)]; const w = ['front', 'back', 'forward', 'backward'][Math.floor(rnd() * 4)]; const d0 = dump(es); const r = es.reorderElement(s3, id, w);
        if (r.ok && r.changed) changed++; if ((!r.ok || !r.changed) && dump(es) !== d0) bad = { i, id, w, why: 'refusal / no-op changed state' };
        const c = check(es, s3); if (c && !bad) bad = { i, c };
        const rec = es.stacksFor(PART[2]).map((k) => k.parentId).filter((p) => p && s3.byId.get(p).kind === 'alt'); if (rec.length) bad = bad || { i, why: 'a record exists for the inside of alternate content' };
      }
      ck(!bad && changed > 40, `300 random operations on the alternate-content slide: ${changed} changed; the inside of alternate content never gets a record`, bad);
    }

    // =============== slides 4 and 5, and the template's own shapes
    {
      const es = createEditState(); const only = K(3, 50); const d0 = dump(es);
      const rs = ['front', 'back', 'forward', 'backward'].map((w) => es.reorderElement(SC[3], only, w)); ck(rs.every((x) => x.ok && !x.changed && x.count === 1) && dump(es) === d0, 'a slide with ONE element: all four words are ok, changed false, nothing recorded', rs);
      const i = es.layerInfo(SC[3], only); ck(i.ok && !i.canForward && !i.canBackward && i.count === 1 && i.index === 0, 'layerInfo for it: both directions off', i);
      const t1 = K(4, 60); const t2 = K(4, 61); let r = es.reorderElement(SC[4], t1, 'front'); ck(r.ok && r.changed && ids(r) === '#61 #60' && es.layerInfo(SC[4], t1).canBackward && !es.layerInfo(SC[4], t1).canForward, 'two elements that do not overlap are still ordered (the model does not look at geometry)', r);
      r = es.reorderElement(SC[4], t2, 'front'); ck(r.ok && r.changed && !es.hasStack(PART[4]), 'and back to the file\'s order leaves no record');
    }
    {
      const D = await load(decor); const sd = await sceneM.buildScene(D, 0); await resolveScene(sd); const es = createEditState();
      const tpl = sd.all.filter((e) => e.origin !== 'slide'); const rs = tpl.map((e) => es.reorderElement(sd, e.id, 'front'));
      ck(tpl.length >= 2 && rs.every((x) => !x.ok && x.reason === 'not-slide') && es.listStacks().length === 0 && es.layerInfo(sd, tpl[0].id).reason === 'not-slide', `the template's own shapes (${tpl.length}: master and layout) are refused as not-slide and keep their place`, rs.map((x) => x.reason));
      const own = sd.elements.map((e) => e.id); const z = es.layerZ(sd); ck(z.size === 0, 'no record: no z map, so the template stays under the slide');
      if (own.length > 1) { es.reorderElement(sd, own[0], 'front'); const m = es.layerZ(sd); ck([...m.keys()].every((k) => sd.byId.get(k).origin === 'slide') && Math.min(...m.values()) > Math.max(...tpl.map((e) => e.z)), 'with a record, the z map names only slide elements, and every one stays above the template\'s shapes'); }
    }

    // =============== the file and the scene are never touched
    {
      ck((await zipKey(N.zip)) === zip0, 'every part of the PPTX (all files of the package, SHA-256) is identical after all of it', null);
      ck(docsNow() === docs0, 'the XML documents of every slide, the layout and the master serialise exactly as before', null);
      const now = SC.map(sigOf); ck(now.every((x, i) => x === sig0[i]), 'the scene objects built before the operations are unchanged (ids, z, parents, children, flags, frames, world matrices)', now.map((x, i) => x === sig0[i]));
      const fresh = []; for (let i = 0; i < N.slides.length; i++) fresh.push(sigOf(await build(i))); ck(fresh.every((x, i) => x === sig0[i]), 'a scene built again from the file after all of it is identical to the first one (same ids, same z)', fresh.map((x, i) => x === sig0[i]));
    }

    // =============== the renderer, the hit test and the selection controller read the same order
    {
      const host = document.createElement('div'); host.style.cssText = 'position:fixed;left:0;top:0;width:960px;z-index:99999;background:#888'; document.body.append(host);
      const norm = (n) => n.outerHTML.replace(/ id="[^"]*"/g, '').replace(/url\(#[^)]*\)/g, 'url(#)').replace(/blob:[^"')]+/g, 'blob:').replace(/ data-z="\d+"/, '');
      const h0 = await rn.renderSlide(s1, host, { width: 960 });
      const html0 = new Map([...h0.nodes].map(([id, n]) => [id, norm(n)])); const dom0 = [...h0.root.querySelectorAll('.sf-el')].map((n) => n.dataset.id); const dz0 = [...h0.nodes].map(([id, n]) => `${id}=${n.dataset.z}`).join();
      ck(same(dom0, s1.all.filter((e) => h0.nodes.has(e.id)).map((e) => e.id)) && s1.all.every((e) => !h0.nodes.has(e.id) || h0.nodes.get(e.id).dataset.z === String(e.z)), 'without an order the drawing is as before: scene order in the DOM, data-z = the scene\'s z', dom0.map(sh));
      const empty = await rn.renderSlide(s1, host, { width: 960, z: new Map() }); ck([...empty.nodes].map(([id, n]) => `${id}=${n.dataset.z}`).join() === dz0 && same([...empty.root.querySelectorAll('.sf-el')].map((n) => n.dataset.id), dom0), 'an empty z map is the same as none'); empty.dispose();
      const stranger = await rn.renderSlide(s1, host, { width: 960, z: new Map([['not-an-id', 99]]) }); ck([...stranger.nodes].map(([id, n]) => `${id}=${n.dataset.z}`).join() === dz0, 'a z map that names no element of the slide changes nothing'); stranger.dispose();
      const show = async (es) => { const hh = await rn.renderSlide(s1, host, { width: 960, z: es.layerZ(s1) }); const ctl = selM.attachSelection(hh, s1, { edits: es, snap: false }); return { hh, ctl }; };
      const pickAt = [330, 220];       let cur = await show(createEditState()); ck(cur.ctl.pick(...pickAt) === f(8), 'default: at a point where the hairline line crosses three shapes, the line (above them in the file) is what a click finds', cur.ctl.pick(...pickAt)); cur.ctl.dispose(); cur.hh.dispose();
      const es = createEditState(); const steps = [[8, 'back', 4], [2, 'front', 2], [8, 'front', 8], [3, 'front', 3], [8, 'forward', 8]];
      for (const [n, w, want] of steps) {
        es.reorderElement(s1, f(n), w); cur = await show(es);
        const z = es.layerZ(s1); const expectOrder = [...z.entries()].sort((a, b) => a[1] - b[1]).map(([k]) => k); const dom = [...cur.hh.root.querySelectorAll('.sf-el')].map((x) => x.dataset.id); const slideDom = dom.filter((k) => z.has(k));
        ck(same(slideDom, expectOrder) && dom.slice(0, dom.length - slideDom.length).every((k) => !z.has(k)) && [...z.entries()].every(([k, v]) => cur.hh.nodes.get(k).dataset.z === String(v)), `after ${w} #${n}: the DOM order IS the layerZ order (template shapes first), and data-z carries it`, slideDom.map(sh));
        ck([...cur.hh.nodes].every(([id, nd]) => norm(nd) === html0.get(id)) && cur.hh.nodes.size === h0.nodes.size, `after ${w} #${n}: every node is exactly as without the order (markup, position, hidden flag), only its place and data-z differ`);
        const hit = cur.ctl.pick(...pickAt); ck(hit === f(want), `after ${w} #${n}: the click at the crossing finds #${want} (the element that is on top in the DRAWN order, also against the hairline reach of the line)`, hit && sh(hit));
        const paint = document.elementsFromPoint(250, 200).filter((q) => q.matches('.sf-el') && z.has(q.dataset.id)).map((q) => q.dataset.id); const wantPaint = expectOrder.filter((k) => k === f(2) || k === f(3)).reverse();
        ck(same(paint.filter((k) => k === f(2) || k === f(3)), wantPaint), `after ${w} #${n}: the browser itself paints red and blue in that order (elementsFromPoint, topmost first)`, paint.map(sh));
        cur.ctl.dispose(); cur.hh.dispose();
      }
      h0.dispose(); host.remove();
    }
    // the panel with nothing to list (Manual Layers: every element that can be selected has a row, so this is only the scene that could not be listed): shown when the page says there is something to arrange, hidden when not
    {
      const { layersPanel } = await import('/js/ui/layers.js'); const pn = layersPanel(); document.body.append(pn.el);
      pn.sync({ items: [], selected: null, arrange: { show: true, forward: false, backward: false } });
      ck(!pn.el.hidden && pn.el.querySelector('.sf-layers-count').textContent === 'none added' && pn.el.querySelectorAll('.sf-layer').length === 0, 'the panel with an empty list is still shown when the page says there is something to arrange, and says "none added"', pn.el.hidden);
      pn.sync({ items: [], selected: null, arrange: { show: false } }); ck(pn.el.hidden, 'and hidden when there is nothing to arrange', pn.el.hidden);
      pn.sync({ items: [{ id: 'a', name: 'a' }], selected: null, arrange: { show: false } }); ck(!pn.el.hidden && pn.el.querySelector('.sf-layers-count').textContent === '1 layer', 'a list with one row is shown and counted ("1 layer")', pn.el.hidden);
      pn.dispose(); pn.el.remove();
    }
    return R;
  }, { n3: b64(N3), decor: b64(DECOR) });
  for (const [c, m, x] of res) ok(c, m, x === undefined ? undefined : JSON.parse(x));
}

// ======================================================================================================
section('Layers in the real UI (desktop): the file\'s own elements, with the real mouse and keyboard');
async function openRendered(pg, name, file = N3) {
  await pg.goto(BASE + '/index.html'); await pg.waitForSelector('.shell');
  await pg.click('text=Templates >> nth=0'); await pg.waitForSelector('.dropzone');
  const [fc] = await Promise.all([pg.waitForEvent('filechooser'), pg.click('.dropzone')]); await fc.setFiles(file);
  await pg.waitForSelector('.modal #tpl-name'); await pg.fill('#tpl-name', name); await pg.click('.modal >> text=Save to library');
  await pg.waitForFunction((n) => [...document.querySelectorAll('.tpl h3')].some((x) => x.textContent === n), name);
  await pg.click(`.tpl:has-text("${name}") >> text=Preview`); await pg.waitForSelector('.film-item');
  await pg.click('role=tab[name="Rendered"]'); await pg.waitForSelector('.rendered-host .sf-slide .sf-el');
}
// the reference the UI is compared with: plain arrays; `skip` = ids that can be neither passed nor moved (hidden, deleted)
const refMove = (arr, id, w, skip) => {
  const i = arr.indexOf(id); const live = (k) => !skip.has(k); const rest = arr.filter((k) => k !== id); const above = arr.slice(i + 1).filter(live); const below = arr.slice(0, i).filter(live);
  if (w === 'forward' && above.length) { const j = rest.indexOf(above[0]); return [...rest.slice(0, j + 1), id, ...rest.slice(j + 1)]; }
  if (w === 'backward' && below.length) { const j = rest.indexOf(below[below.length - 1]); return [...rest.slice(0, j), id, ...rest.slice(j)]; }
  if (w === 'front' && above.length) return [...rest, id];
  if (w === 'back' && below.length) return [id, ...rest];
  return arr.slice();
};
{
  const ui = await ctx.newPage(); watch(ui, 'desktop: '); await ui.setViewportSize({ width: 1280, height: 1000 });
  const requests = []; ui.on('request', (r) => requests.push(r.url()));
  await openRendered(ui, 'Native layers');
  const idle = async () => { await ui.waitForTimeout(700); await ui.waitForFunction(() => !document.querySelector('.sf-frame .status') && document.querySelector('.rendered-host .sf-slide') && !document.querySelector('.sf-add-tb').disabled); };
  await idle();
  const slideBox = () => ui.evaluate(() => { const r = document.querySelector('.rendered-host .sf-slide').getBoundingClientRect(); return { x: r.left, y: r.top, s: r.width / 960 }; });
  const clickAt = async (x, y) => { await ui.evaluate(() => document.querySelector('.rendered-host .sf-slide').scrollIntoView({ block: 'center' })); await ui.waitForTimeout(80); const b = await slideBox(); await ui.mouse.click(b.x + x * b.s, b.y + y * b.s); await ui.waitForTimeout(300); }; // (the panel is under the slide: pressing its buttons can scroll the slide away, so it is scrolled back before every click)
  const domList = () => ui.evaluate(() => [...document.querySelectorAll('.rendered-host .sf-slide .sf-el')].map((n) => n.dataset.id).filter((id) => id.startsWith('ppt/slides/')).map((id) => id.replace(/^ppt\/slides\/slide\d+\.xml/, '')));
  const dom = async () => (await domList()).join(' ');
  const zs = () => ui.evaluate(() => [...document.querySelectorAll('.rendered-host .sf-slide .sf-el')].filter((n) => n.dataset.id.startsWith('ppt/slides/')).map((n) => Number(n.dataset.z)));
  const selId = () => ui.evaluate(() => { const i = document.querySelector('.rendered-host .sf-sel')?.dataset.for; return i ? i.replace(/^ppt\/slides\/slide\d+\.xml/, '') : null; });
  const status = () => ui.evaluate(() => document.querySelector('.sf-sel-status').textContent);
  const panel = () => ui.evaluate(() => { const p = document.querySelector('.sf-layers'); return { hidden: p.hidden || getComputedStyle(p).display === 'none', rows: [...p.querySelectorAll('.sf-layer')].map((r) => r.dataset.id.replace(/^ppt\/slides\/slide\d+\.xml/, '')), ops: Object.fromEntries([...p.querySelectorAll('.sf-layer-op')].map((b) => [b.dataset.op, !b.disabled])), count: p.querySelector('.sf-layers-count').textContent, titles: [...p.querySelectorAll('.sf-layer-op')].map((b) => b.title), marked: [...p.querySelectorAll('.sf-layer[data-selected="true"]')].map((r) => r.dataset.id.replace(/^ppt\/slides\/slide\d+\.xml/, '')) }; });
  const op = async (o) => { await ui.click(`.sf-layer-op[data-op="${o}"]`); await idle(); };
  const force = async (o) => { await ui.evaluate((k) => document.querySelector(`.sf-layer-op[data-op="${k}"]`).removeAttribute('disabled'), o); await ui.click(`.sf-layer-op[data-op="${o}"]`, { force: true }); await idle(); };
  const store = () => ui.evaluate(async () => ({ ls: JSON.stringify({ ...localStorage }), dbs: ((await indexedDB.databases?.()) || []).map((d) => d.name).sort().join() }));
  const store0 = await store();
  // points (in slide points) where exactly one element is drawn, so a click selects it whatever the order
  const RED = [110, 110]; const GREEN = [590, 130]; const TOP = [690, 330];
  let exp = ['#2', '#3', '#4', '#5', '#6', '#7', '#8', '#9']; const skip = new Set(['#5']); const z0 = await zs();
  const gone = new Set(); // deleted in the preview: not drawn at all (Native N2), so not in the DOM, but still in the order the edit-state keeps
  const step = async (who, w, msg) => { exp = refMove(exp, who, w, skip); await op(w); const d = await domList(); const want = exp.filter((k) => !gone.has(k)); ok(d.join() === want.join(), msg, { got: d.join(' '), want: want.join(' ') }); };

  ok((await dom()) === exp.join(' '), 'start: slide 1 is drawn in the file\'s order', await dom());
  let p = await panel(); ok(!p.hidden && p.rows.join(' ') === '#9 #8 #7 #6 #5 #4 #3 #2' && p.count === '8 layers' && p.marked.length === 0 && Object.values(p.ops).every((v) => !v), 'the Layers panel lists the file\'s elements, topmost first (Manual Layers: nothing was added); with nothing selected no row is marked and the four buttons are off', p);
  await clickAt(...GREEN); ok((await selId()) === '#4', 'a click on the slide selects the green rectangle', await selId());
  p = await panel(); ok(p.ops.front && p.ops.forward && p.ops.backward && p.ops.back && p.marked.join() === '#4' && p.rows.length === 8, 'a file element is selected: all four buttons are ON, and its own row is the marked one', p);
  ok(p.titles.every((t) => !/you added/.test(t)), 'the button titles no longer say "you added"', p.titles);
  await step('#4', 'forward', 'Bring forward: f-green passes f-pic (the hidden f-hidden is not a step)');
  ok((await selId()) === '#4' && /Brought “f-green” forward \(preview only: not saved\)\./.test(await status()), 'it stays selected and the status line says what was done', await status());
  ok(JSON.stringify([...(await zs())].sort((a, b) => a - b)) === JSON.stringify([...z0].sort((a, b) => a - b)), 'the data-z values are the same set as at the start (only their owners changed)');
  await step('#4', 'front', 'Bring to front'); ok(/Brought “f-green” to the front/.test(await status()), 'its status line', await status());
  p = await panel(); ok(!p.ops.front && !p.ops.forward && p.ops.back && p.ops.backward, 'on top: Bring to front and Bring forward are off, the other two on', p.ops);
  const dTop = await dom(); await force('front'); ok((await dom()) === dTop && /already in front of the others/.test(await status()), 'a forced click on a disabled button changes nothing and says it is already in front', await status());
  await step('#4', 'back', 'Send to back: below everything, also below the hidden element'); ok(/Sent “f-green” to the back/.test(await status()), 'its status line', await status());
  p = await panel(); ok(!p.ops.back && !p.ops.backward && p.ops.front && p.ops.forward, 'at the bottom the two backward buttons are off', p.ops);
  await step('#4', 'forward', 'Bring forward from the bottom passes one element'); await step('#4', 'backward', 'Send backward goes back to the bottom');

  // the hit test follows the drawn order: the hairline line against the shapes it crosses
  await clickAt(130, 220); ok((await selId()) === '#8', 'a click on the line (above f-red in the file) selects the line', await selId());
  await step('#8', 'front', 'the line to the front'); await clickAt(130, 220); ok((await selId()) === '#8', 'it is still what that click finds', await selId());
  await step('#8', 'back', 'the line to the back'); await clickAt(130, 220); ok((await selId()) === '#2', 'with the line at the back, the same click selects the rectangle that is on top of it (not the line through its hairline reach)', await selId());
  await clickAt(330, 220); const top330 = await selId(); ok(top330 !== '#8' && ['#2', '#3', '#4'].includes(top330), 'a click where the line crosses shapes selects a shape', top330);
  ok(await ui.evaluate(() => { const n = [...document.querySelectorAll('.rendered-host .sf-el')].find((x) => x.dataset.id.endsWith('#5')); return n.hidden || getComputedStyle(n).display === 'none'; }), 'the hidden element is still not shown (it was never selectable, and is not moved by any step)');

  // dragging a reordered element with the mouse keeps the order
  await clickAt(...TOP); ok((await selId()) === '#9', 'select the top rectangle'); const before = await dom();
  const boxOf = (id) => ui.evaluate((k) => { const n = [...document.querySelectorAll('.rendered-host .sf-el')].find((x) => x.dataset.id.endsWith(k)); const r = n.getBoundingClientRect(); return [Math.round(r.left), Math.round(r.top)]; }, id);
  const at0 = await boxOf('#9'); const sbx = await slideBox();
  await ui.mouse.move(sbx.x + TOP[0] * sbx.s, sbx.y + TOP[1] * sbx.s); await ui.mouse.down(); await ui.mouse.move(sbx.x + (TOP[0] - 60) * sbx.s, sbx.y + (TOP[1] - 40) * sbx.s, { steps: 6 }); await ui.mouse.up(); await ui.waitForTimeout(400);
  const at1 = await boxOf('#9'); ok(at1[0] < at0[0] && at1[1] < at0[1] && (await dom()) === before, 'dragging a reordered element moves it and does not change the order', { at0, at1, d: await dom() });

  // an element made in the preview shares the level with the file's elements
  await ui.click('.sf-add-sh[data-shape="rect"]'); await idle(); const addedId = await selId(); p = await panel();
  exp = [...exp, addedId];
  ok(p.rows.length === 9 && p.count === '9 layers' && p.rows[0] === addedId && p.marked.join() === addedId && (await dom()) === exp.join(' '), 'an element made in the preview is on top (as before) and has its row, at the top of the list with the file\'s elements under it', { p, d: await dom() });
  await step(addedId, 'back', 'Send to back puts it BEHIND the file\'s elements (before N3 it could only go behind other added ones)');
  ok((await selId()) === addedId, 'it stays selected'); p = await panel(); ok(!p.ops.back && !p.ops.backward && p.ops.forward && p.ops.front, 'at the very bottom: the two backward buttons off', p.ops);
  await step(addedId, 'forward', 'Bring forward passes ONE file element'); await step(addedId, 'front', 'Bring to front: above everything again');
  await clickAt(...RED); ok((await selId()) === '#2', 'select f-red'); await step('#2', 'front', 'a file element goes in FRONT of the element made in the preview');
  await ui.click(`.sf-layer[data-id="ppt/slides/slide1.xml${addedId}"] .sf-layer-pick`); await ui.waitForTimeout(250); p = await panel();
  ok((await selId()) === addedId && p.ops.forward && p.ops.front && p.ops.backward && p.ops.back, 'choosing the row selects the added element: its buttons follow its place among ALL the elements', p.ops);
  exp = refMove(exp, addedId, 'forward', skip); await ui.keyboard.press('Alt+ArrowUp'); await idle(); ok((await dom()) === exp.join(' '), 'Alt+Up on its row passes the file element above it', { got: await dom(), want: exp.join(' ') });
  await ui.click('.sf-add-rm'); await idle(); exp = exp.filter((k) => k !== addedId); p = await panel();
  ok((await dom()) === exp.join(' ') && p.rows.length === 8 && !p.rows.includes(addedId) && p.count === '8 layers', 'Remove takes the added element out of the list and the slide; the file\'s elements keep the order they were given', { d: await dom(), p });

  // a deleted element is skipped (the top rectangle was dragged 60 left and 40 up above: this point is only on it now)
  const TOP2 = [630, 170]; await clickAt(...TOP2); ok((await selId()) === '#9', 'select the top rectangle where it is now'); await ui.click('.sf-add-rm'); await idle(); skip.add('#9'); gone.add('#9');
  ok((await dom()) === exp.filter((k) => !gone.has(k)).join(' '), 'deleted in the preview (Native N2): not drawn, and nothing else moved', await dom());
  await clickAt(...GREEN); ok((await selId()) === '#4', 'select f-green'); await step('#4', 'front', 'with #9 deleted, Bring to front goes past the visible ones only');
  p = await panel(); ok(!p.ops.front && !p.ops.forward, 'and the forward buttons are off: nothing visible is above it (the deleted rectangle is still last in the list)', p.ops);
  await step('#4', 'back', 'Send to back');

  // groups: a child stays in its group
  await ui.click('.rendered .film-item >> nth=1'); await idle(); ok((await dom()) === '#10 #11 #12 #13 #14 #15 #16 #17 #18 #19 #20 #21 #22 #23 #24 #25 #26 #27 #28', 'slide 2 is drawn in the file\'s order', await dom());
  await clickAt(215, 165); ok((await selId()) === '#14', 'a click selects the child (i-1) of the group in the group', await selId());
  p = await panel(); ok(p.ops.front && p.ops.forward && !p.ops.backward && !p.ops.back, 'i-1 is the lowest of its group: only the forward buttons are on', p.ops);
  await op('front'); ok((await dom()) === '#10 #11 #12 #13 #15 #16 #14 #17 #18 #19 #20 #21 #22 #23 #24 #25 #26 #27 #28' && (await selId()) === '#14', 'Bring to front: i-1 is the top of the INNER group only; o-2 (outer group) is still above it, nothing outside moved', await dom());
  p = await panel(); ok(!p.ops.front && !p.ops.forward && p.ops.back && p.ops.backward, 'it is the top of its group now: the forward buttons are off although elements outside the group are above', p.ops);
  const dGrp = await dom(); await force('forward'); ok((await dom()) === dGrp && /already in front of the others in its group/.test(await status()), 'a forced click at the top of its group says so, naming the group (not the slide)', await status());
  await op('back'); ok((await dom()) === '#10 #11 #12 #13 #14 #15 #16 #17 #18 #19 #20 #21 #22 #23 #24 #25 #26 #27 #28', 'Send to back puts it back, below i-2 and i-3 and no further', await dom());
  await clickAt(115, 115); ok((await selId()) === '#12', 'select o-1 (a child of the outer group)'); await op('forward');
  ok((await dom()) === '#10 #11 #13 #14 #15 #16 #12 #17 #18 #19 #20 #21 #22 #23 #24 #25 #26 #27 #28', 'Bring forward passes the whole inner group (it is one unit) with every child', await dom());
  ok(/Brought “o-1” forward/.test(await status()), 'its status line');
  await clickAt(300, 435); const afterEmpty = await selId(); ok(afterEmpty === null || afterEmpty !== '#12', 'a click on empty slide area clears the selection');
  // the order of slide 1 is kept while another slide is shown
  await ui.click('.rendered .film-item >> nth=0'); await idle(); ok((await dom()) === exp.filter((k) => !gone.has(k)).join(' '), 'back on slide 1: its order is still the one it was given', await dom());
  await ui.click('.rendered .film-item >> nth=1'); await idle(); ok((await dom()).startsWith('#10 #11 #13'), 'and slide 2 kept its own', await dom());

  // alternate content: refused, with a message
  await ui.click('.rendered .film-item >> nth=2'); await idle(); await clickAt(160, 160); const altSel = await selId();
  p = await panel(); ok(altSel === '#31' && Object.values(p.ops).every((v) => !v), 'an element inside alternate content: selectable, and all four buttons are off', { altSel, ops: p.ops });
  const d3 = await dom(); await force('front'); ok((await dom()) === d3 && /alternate content/.test(await status()), 'a forced click is refused with a message and changes nothing', await status());
  // a one-element slide
  await ui.click('.rendered .film-item >> nth=3'); await idle(); await clickAt(450, 270); p = await panel();
  ok((await selId()) === '#50' && Object.values(p.ops).every((v) => !v), 'a slide with one element: it can be selected and all four buttons are off', p.ops);
  await force('forward'); ok(/already in front/.test(await status()), 'a forced click says so', await status());

  ok((await store()).ls === store0.ls && (await store()).dbs === store0.dbs, 'nothing was written to localStorage or IndexedDB');
  ok(requests.every((u) => u.startsWith(BASE) || u.startsWith('data:') || u.startsWith('blob:')), 'no request left the page', requests.filter((u) => !u.startsWith(BASE) && !u.startsWith('data:') && !u.startsWith('blob:')));
  await ui.close();
}

// ======================================================================================================
section('Layers on a phone (390 x 844, touch)');
{
  const mctx = await browser.newContext({ viewport: { width: 390, height: 844 }, hasTouch: true, isMobile: true, deviceScaleFactor: 2 });
  const ui = await mctx.newPage(); watch(ui, 'phone: ');
  await openRendered(ui, 'Phone native layers');
  const idle = async () => { await ui.waitForTimeout(700); await ui.waitForFunction(() => !document.querySelector('.sf-frame .status') && document.querySelector('.rendered-host .sf-slide') && !document.querySelector('.sf-add-tb').disabled); };
  await idle();
  const domList = () => ui.evaluate(() => [...document.querySelectorAll('.rendered-host .sf-slide .sf-el')].map((n) => n.dataset.id).filter((id) => id.startsWith('ppt/slides/')).map((id) => id.replace(/^ppt\/slides\/slide\d+\.xml/, '')));
  const selId = () => ui.evaluate(() => { const i = document.querySelector('.rendered-host .sf-sel')?.dataset.for; return i ? i.replace(/^ppt\/slides\/slide\d+\.xml/, '') : null; });
  const tapAt = async (x, y) => { await ui.evaluate(() => document.querySelector('.rendered-host .sf-slide').scrollIntoView({ block: 'center' })); await ui.waitForTimeout(100); const b = await ui.evaluate(() => { const r = document.querySelector('.rendered-host .sf-slide').getBoundingClientRect(); return { x: r.left, y: r.top, s: r.width / 960 }; }); await ui.touchscreen.tap(b.x + x * b.s, b.y + y * b.s); await ui.waitForTimeout(350); };
  const ops = () => ui.evaluate(() => Object.fromEntries([...document.querySelectorAll('.sf-layer-op')].map((b) => [b.dataset.op, !b.disabled])));
  const start = (await domList()).join(' '); ok(start === '#2 #3 #4 #5 #6 #7 #8 #9', 'phone: slide 1 is drawn in the file\'s order', start);
  await tapAt(590, 130); ok((await selId()) === '#4', 'a tap on the green rectangle selects it');
  const o1 = await ops(); ok(o1.front && o1.forward && o1.backward && o1.back, 'the four buttons are on for a file element', o1);
  const hit = await ui.evaluate(() => [...document.querySelectorAll('.sf-layer-op')].map((b) => { const r = b.getBoundingClientRect(); return Math.round(Math.min(r.width, r.height)); }));
  ok(hit.every((v) => v >= 36), 'each button is at least 36 px high (a finger target)', hit);
  await ui.tap('.sf-layer-op[data-op="front"]'); await idle();
  ok((await domList()).join(' ') === '#2 #3 #5 #6 #7 #8 #9 #4' && (await selId()) === '#4', 'a tap on Bring to front puts it on top and keeps it selected', (await domList()).join(' '));
  await ui.tap('.sf-layer-op[data-op="backward"]'); await idle(); ok((await domList()).join(' ') === '#2 #3 #5 #6 #7 #8 #4 #9', 'a tap on Send backward passes one element', (await domList()).join(' '));
  const overflow = await ui.evaluate(() => document.documentElement.scrollWidth <= window.innerWidth + 1); ok(overflow, 'the page does not scroll sideways on a phone');
  await mctx.close();
}

// ======================================================================================================
section('page health');
ok(consoleErrors.length === 0, 'no console errors / CSP violations during the run', consoleErrors);
await browser.close(); server.close();
console.log(`\n${pass} passed, ${fail} failed`);
process.exit(fail ? 1 : 0);
