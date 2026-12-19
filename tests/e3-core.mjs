// E3 core test: the PPTX writer, its validation and the safe-export protocol on REAL decks. This module has no imports of the project: tests/e3-writer.mjs loads it in the page of headless Chromium (a real DOM, the app's own
// vendor/jszip) and calls runCore({ mod, fixture, food }), where mod(path) imports a project module and fixture(name) returns the bytes of a deck of tests/fixtures (food(): the FOOD deck's bytes, or null).
// It returns { pass, fail: [lines], notes }.
export async function runCore({ mod, fixture, food, names = [], seeds = 3 }) {
  const R = { pass: 0, fail: [], notes: [] };
  const ok = (c, m, extra) => { if (c) R.pass++; else R.fail.push(m + (extra !== undefined ? '  -> ' + JSON.stringify(extra).slice(0, 500) : '')); };
  const same = (a, b) => JSON.stringify(a) === JSON.stringify(b);
  const prng = (seed) => { let s = seed >>> 0; return () => { s = (Math.imul(s, 1664525) + 1013904223) >>> 0; return s / 4294967296; }; };
  const E = 12700;
  const [W, V, SF, PK, X, OPS, ES, EF, CM, PA, SC, RS, ID] = await Promise.all(['js/export/writer.js', 'js/export/validate.js', 'js/export/safe.js', 'js/export/package.js', 'js/export/xml.js', 'js/export/ops.js', 'js/model/edit-state.js', 'js/model/effective.js', 'js/model/commands.js', 'js/pptx/parser.js', 'js/model/scene.js', 'js/model/resolve.js', 'js/model/identity.js'].map(mod));
  const JSZip = globalThis.JSZip;
  const bytesOf = new Map(); const fx = async (f) => { if (!bytesOf.has(f)) bytesOf.set(f, await fixture(f)); return bytesOf.get(f); };
  const session = async (f) => { const parsed = await PA.parsePptx(await fx(f)); const log = CM.createCommandLog(parsed, { edits: ES.createEditState(), effective: false }); return { f, parsed, log, edits: log.edits, x: (n, a) => log.execute(n, a), doc: () => EF.effectiveDocument(parsed, log.edits) }; };
  const write = (s, o = {}) => W.writePptx(s.parsed, s.edits, { keepRejected: true, ...o });
  const zipOf = (r) => { if (!(r.bytes || r.rejected)) throw new Error('no bytes: ' + JSON.stringify(r.findings.filter((f) => f.level === 'error').map((f) => f.code + ': ' + f.message))); return JSZip.loadAsync(r.bytes || r.rejected); };
  const xml = async (zip, part) => X.parseXml(await zip.file(part).async('string')).doc;
  const cnv = (doc, id) => [...doc.getElementsByTagNameNS('*', 'cNvPr')].filter((c) => c.getAttribute('id') === String(id));
  const node = (doc, id) => { const c = cnv(doc, id)[0]; return c ? c.parentNode.parentNode : null; };
  const kid = (n, name) => [...n.children].find((c) => c.localName === name) || null;
  const xf = (n) => { const holder = n.localName === 'graphicFrame' ? n : kid(n, 'spPr') || kid(n, 'grpSpPr'); const x = holder && kid(holder, 'xfrm'); if (!x) return null; const o = kid(x, 'off'); const e = kid(x, 'ext'); return { x: Number(o.getAttribute('x')), y: Number(o.getAttribute('y')), cx: Number(e.getAttribute('cx')), cy: Number(e.getAttribute('cy')), rot: Number(x.getAttribute('rot') || 0), flipH: x.getAttribute('flipH') === '1', flipV: x.getAttribute('flipV') === '1' }; };
  const runsText = (n) => [...n.getElementsByTagNameNS('*', 'p')].map((p) => [...p.children].filter((c) => c.localName === 'r' || c.localName === 'fld').map((r) => kid(r, 't').textContent).join(''));
  const eqEl = (d, id) => d.slides.flatMap((s) => s.elements).find((e) => e.id === id);
  const find = (d, si, pred) => d.slides[si].elements.find(pred);
  const sha = PK.sha256;
  const zsha = async (zip, name) => sha(await zip.file(name).async('uint8array'));
  const freeze = async (parsed) => { const o = {}; for (const n of Object.keys(parsed.zip.files)) if (!parsed.zip.files[n].dir) o[n] = await zsha(parsed.zip, n); return o; };
  const sceneDocs = async (parsed) => { const out = {}; for (let i = 0; i < parsed.slides.length; i++) { const sc = await SC.buildScene(parsed, i); out[parsed.slides[i].part] = X.canon(sc.doc.documentElement); } return out; };
  const errs = (r) => r.findings.filter((f) => f.level === 'error').map((f) => f.code);

  // ---------- 1. no edits: the same package, entry for entry ----------
  {
    for (const f of ['n4-duplicate.pptx', 'n3-images.pptx', 'p31-unsupported.pptx', 'p31-media.pptx', 'p2-arabic.pptx', 'n2-delete.pptx']) {
      const s = await session(f); const r = await write(s); const z = r.ok ? await zipOf(r) : null;
      ok(r.ok && r.identical && r.parts.changed.length === 0 && r.parts.unchanged === r.parts.total && r.size > 0 && /^[0-9a-f]{64}$/.test(r.sha256), `${f}: no edits -> ok, identical, no part changed`, errs(r));
      if (z) {
        const a = Object.keys(s.parsed.zip.files); const b = Object.keys(z.files); let allSame = true; for (const n of a) if (!s.parsed.zip.files[n].dir && (await zsha(s.parsed.zip, n)) !== (await zsha(z, n))) allSame = false;
        ok(same(a, b) && allSame, `${f}: the same entries in the same order, every one with exactly its bytes`);
        ok(same(r.validation.checks.map((c) => c.name), ['archive-opens', 'same-entries', 'content-types-unchanged', 'unchanged-bytes', 'changed-parts-expected', 'xml-wellformed', 'relationships', 'shape-ids', 'effective-equivalence']) && r.validation.checks.every((c) => c.ok), `${f}: the nine validation checks ran and passed`, r.validation.checks);
      }
    }
    const s = await session('n4-duplicate.pptx'); const a = await write(s); const b = await write(s); ok(a.ok && a.sha256 === b.sha256, 'writing twice gives the same bytes (deterministic)');
    const c = await W.writePptx(s.parsed, s.edits, { dryRun: true }); ok(c.ok && c.bytes === null && c.identical, 'dryRun: a plan, no bytes');
    const e = await W.writePptx(s.parsed); ok(e.ok && e.identical, 'the edit-state defaults to the deck\'s own (editStateOf)');
  }

  // ---------- 2. geometry: exactly the attributes the records change ----------
  {
    const s = await session('n4-duplicate.pptx'); const d0 = await s.doc(); const before = await freeze(s.parsed);
    const sh = find(d0, 0, (e) => e.id.endsWith('#2')); const other = find(d0, 0, (e) => e.id.endsWith('#3')); const o = xf(node(await xml(s.parsed.zip, 'ppt/slides/slide1.xml'), 2));
    const m = await s.x('element.move', { id: sh.id, dx: 14, dy: -9 }); ok(m.ok, 'move accepted');
    let r = await write(s); let z = await zipOf(r); let doc = await xml(z, 'ppt/slides/slide1.xml'); let n = xf(node(doc, 2));
    ok(r.ok && n.x === o.x + 14 * E && n.y === o.y - 9 * E && n.cx === o.cx && n.cy === o.cy && n.rot === o.rot, 'move: <a:off> moved by exactly the offset, <a:ext> and rotation untouched', { n, o });
    ok(same(r.parts.changed, ['ppt/slides/slide1.xml']) && r.parts.unchanged === r.parts.total - 1, 'move: exactly one part rewritten');
    const after = await freeze(s.parsed); ok(same(before, after), 'the original package is unchanged after writing (every entry of parsed.zip)');
    const oDoc = await xml(s.parsed.zip, 'ppt/slides/slide1.xml'); ok(X.canon(node(doc, 3)) === X.canon(node(oDoc, 3)), 'another shape of the slide is exactly what it was');
    ok(r.validation.ok && r.equivalence.ok, 'move: validated, effective scene equivalent');

    await s.x('element.resize', { id: sh.id, frame: { w: o.cx / E + 30, h: o.cy / E + 12, tx: 2, ty: 1 } }); await s.x('element.rotate', { id: sh.id, deg: 33.5 }); await s.x('element.flip', { id: sh.id, axis: 'h' });
    r = await write(s); z = await zipOf(r); doc = await xml(z, 'ppt/slides/slide1.xml'); n = xf(node(doc, 2));
    const eff = eqEl(await s.doc(), sh.id).frame; ok(r.ok && n.cx === Math.round(o.cx + 30 * E) && n.cy === Math.round(o.cy + 12 * E) && Math.abs(n.rot - Math.round(eff.rot * 60000)) <= 1 && n.flipH !== o.flipH && eff.rot !== 33.5, 'resize + rotate + flip: size, angle (60000ths, as mirrored by the flip) and mirroring written', { n, o, eff });
    await s.x('element.rotate', { id: sh.id, deg: 0 }); r = await write(s); z = await zipOf(r); n = xf(node(await xml(z, 'ppt/slides/slide1.xml'), 2));
    ok(r.ok && !(n.rot), 'rotating back to 0 removes the rot attribute');
    const px = (await xml(z, 'ppt/slides/slide1.xml')); void px;
  }
  {
    // a child of a group: its own <a:off> in the group's child space; the group itself is not touched
    const s = await session('n4-duplicate.pptx'); const d0 = await s.doc(); const kidEl = find(d0, 1, (e) => e.parentId && e.kind === 'shape' && !e.hidden); const gid = kidEl.parentId.split('#').pop();
    const o = xf(node(await xml(s.parsed.zip, 'ppt/slides/slide2.xml'), kidEl.id.split('#').pop())); await s.x('element.move', { id: kidEl.id, dx: 20, dy: 10 });
    const r = await write(s); const z = await zipOf(r); const doc = await xml(z, 'ppt/slides/slide2.xml'); const n = xf(node(doc, kidEl.id.split('#').pop()));
    ok(r.ok && (n.x !== o.x || n.y !== o.y) && n.cx === o.cx, 'a group child moves in its own coordinate space', { n, o });
    const oDoc = await xml(s.parsed.zip, 'ppt/slides/slide2.xml'); const gNew = node(doc, gid); const gOld = node(oDoc, gid);
    ok(same(xf(gNew), xf(gOld)), 'the group\'s own transform is unchanged'); ok(r.equivalence.ok, 'group child: effective scene equivalent (the drawn position is what the preview showed)', r.equivalence.differences.slice(0, 2));
  }
  {
    // a placeholder that inherits its place from the layout gets an own <a:xfrm> with the inherited size
    const s = await session('standard43.pptx'); const d0 = await s.doc(); const ph = find(d0, 0, (e) => e.placeholder && e.id.endsWith('#3'));
    const oDoc = await xml(s.parsed.zip, 'ppt/slides/slide1.xml'); ok(xf(node(oDoc, 3)) === null, 'fixture: the subtitle placeholder has no own transform');
    await s.x('element.move', { id: ph.id, dx: 10, dy: 20 }); const r = await write(s); const z = await zipOf(r); const n = xf(node(await xml(z, 'ppt/slides/slide1.xml'), 3));
    ok(r.ok && n && n.cx === ph.frame.w && n.cy === ph.frame.h && Math.abs(n.x - (ph.frame.x + 10 * E)) <= 1 && Math.abs(n.y - (ph.frame.y + 20 * E)) <= 1, 'an inherited placeholder gets a complete own transform: inherited size, moved position', { n, f: ph.frame });
    ok(r.equivalence.ok, 'inherited placeholder: effective scene equivalent');
  }
  {
    // a table / chart / other graphic frame moves through its <p:xfrm>; the frame's content and its parts are untouched
    const s = await session('p31-unsupported.pptx'); const d0 = await s.doc(); const tbl = find(d0, 0, (e) => e.kind === 'table'); const chart = find(d0, 0, (e) => e.kind === 'chart');
    const before = await freeze(s.parsed);
    for (const e of [tbl, chart]) { const r0 = await s.x('element.move', { id: e.id, dx: 7, dy: 3 }); ok(r0.ok, `${e.kind} can be moved`, r0.reason); }
    const r = await write(s); const z = await zipOf(r); const doc = await xml(z, 'ppt/slides/slide1.xml'); const oDoc = await xml(s.parsed.zip, 'ppt/slides/slide1.xml');
    const nx = xf(node(doc, tbl.id.split('#').pop())); const ox = xf(node(oDoc, tbl.id.split('#').pop()));
    ok(r.ok && nx.x === ox.x + 7 * E && nx.cx === ox.cx, 'a table frame is moved by its <p:xfrm>', { nx, ox });
    const strip = (n) => X.canon(n, { skip: (c) => c.localName === 'xfrm' }); ok(strip(node(doc, tbl.id.split('#').pop())) === strip(node(oDoc, tbl.id.split('#').pop())) && strip(node(doc, chart.id.split('#').pop())) === strip(node(oDoc, chart.id.split('#').pop())), 'the table and the chart are otherwise exactly as the file has them');
    let allSame = true; for (const n of Object.keys(before)) if (n !== 'ppt/slides/slide1.xml' && before[n] !== (await zsha(z, n))) allSame = false; ok(allSame, 'chart, diagram, embedding and every other part: the bytes of the original');
  }

  // ---------- 3. text ----------
  {
    const s = await session('p2-arabic.pptx'); const d0 = await s.doc(); const t = find(d0, 0, (e) => e.kind === 'shape' && e.plain && e.origin === 'file');
    const sc = await SC.buildScene(s.parsed, 0, EF.sceneInputs(s.edits, s.parsed.slides[0].part)); await RS.resolveScene(sc); const se = sc.byId.get(t.id);
    const ri = se.text.paras[0].runs.findIndex((r) => !r.br); const orig = se.text.paras[0].runs[ri].text;
    const nt = `${orig} <&> "q" ' é 日本 مرحبا`; const r1 = await s.x('text.edit', { id: t.id, draft: { paras: [{ p: 0, runs: [{ r: ri, text: nt }] }] } }); ok(r1.ok, 'text edit accepted', r1.reason);
    const r = await write(s); const z = await zipOf(r); const doc = await xml(z, 'ppt/slides/slide1.xml'); const n = node(doc, t.id.split('#').pop());
    ok(r.ok && runsText(n)[0].includes('<&> "q"') && runsText(n)[0].endsWith('مرحبا') && runsText(n)[0].startsWith(orig.slice(0, 3)), 'edited run text written (markup characters escaped by the serializer, Arabic kept)', runsText(n));
    const oDoc = await xml(s.parsed.zip, 'ppt/slides/slide1.xml'); const noT = (x) => X.canon(x, { skip: (c) => c.localName === 't' });
    ok(noT(n) === noT(node(oDoc, t.id.split('#').pop())), 'only the <a:t> changed: run properties, paragraph properties, body properties are the file\'s own');
    ok(r.equivalence.ok, 'text: effective scene equivalent', r.equivalence.differences.slice(0, 2));
    const txt = await z.file('ppt/slides/slide1.xml').async('string'); ok(/&lt;&amp;&gt;/.test(txt) && !/<&>/.test(txt), 'the part holds the text escaped (valid XML)');
  }
  {
    const s = await session('n4-duplicate.pptx'); const d0 = await s.doc(); const t = find(d0, 0, (e) => e.id.endsWith('#2'));
    const sc = await SC.buildScene(s.parsed, 0, EF.sceneInputs(s.edits, s.parsed.slides[0].part)); await RS.resolveScene(sc); const se = sc.byId.get(t.id);
    const runs = se.text.paras.map((p, pi) => ({ p: pi, runs: p.runs.map((r, ri) => ({ r: ri, br: r.br, text: r.text })).filter((x) => !x.br) })); const draft = { paras: runs.filter((p) => p.runs.length).map((p) => ({ p: p.p, runs: p.runs.map((x) => ({ r: x.r, text: x.text + '!' })) })) };
    ok((await s.x('text.edit', { id: t.id, draft })).ok, 'several paragraphs and runs edited at once (a hyperlink run among them)');
    const r = await write(s); const z = await zipOf(r); const n = node(await xml(z, 'ppt/slides/slide1.xml'), 2); const oN = node(await xml(s.parsed.zip, 'ppt/slides/slide1.xml'), 2);
    ok(r.ok && same(runsText(n), runsText(oN).map((x, i) => (draft.paras[i] ? x : x))) === false && runsText(n).join('').length > runsText(oN).join('').length, 'every edited run changed', runsText(n));
    const links = (x) => [...x.getElementsByTagNameNS('*', 'hlinkClick')].map((h) => X.canon(h)); ok(same(links(n), links(oN)) && links(n).length > 0, 'the hyperlink of the edited run is kept as it was');
    ok(r.equivalence.ok, 'multi-run text: equivalent', r.equivalence.differences.slice(0, 2));
  }
  {
    // typing into an empty paragraph makes one run with the paragraph's end properties
    const s = await session('standard43.pptx'); const d0 = await s.doc(); const t = find(d0, 0, (e) => e.id.endsWith('#3'));
    ok((await s.x('text.edit', { id: t.id, draft: { paras: [{ p: 0, runs: [], fill: 'Typed into nothing' }] } })).ok, 'text typed into an empty paragraph accepted');
    const r = await write(s); const z = await zipOf(r); const n = node(await xml(z, 'ppt/slides/slide1.xml'), 3);
    ok(r.ok && same(runsText(n), ['Typed into nothing']) && !n.getElementsByTagNameNS('*', 'rPr').length, 'an empty paragraph gets one run (no empty run properties are invented)');
    ok(r.equivalence.ok, 'filled paragraph: equivalent', r.equivalence.differences.slice(0, 2));
    await s.x('style.set', { id: t.id, patch: { text: { color: '#00AA55', size: 30 } } }); const r2 = await write(s); const n2 = node(await xml(await zipOf(r2), 'ppt/slides/slide1.xml'), 3);
    const rp = n2.getElementsByTagNameNS('*', 'rPr')[0]; const ep = n2.getElementsByTagNameNS('*', 'endParaRPr')[0];
    ok(r2.ok && rp && rp.getAttribute('sz') === '3000' && ep && ep.getAttribute('sz') === '3000', 'a style on filled text reaches the new run and the paragraph end properties', n2.outerHTML && n2.outerHTML.slice(0, 200));
    ok(r2.equivalence.ok, 'filled + styled: equivalent', r2.equivalence.differences.slice(0, 2));
  }
  {
    // text a document cannot hold is refused, and nothing is produced
    const s = await session('p2-arabic.pptx'); const d0 = await s.doc(); const t = find(d0, 0, (e) => e.kind === 'shape' && e.plain && e.origin === 'file');
    const sc = await SC.buildScene(s.parsed, 0, EF.sceneInputs(s.edits, s.parsed.slides[0].part)); await RS.resolveScene(sc); const ri = sc.byId.get(t.id).text.paras[0].runs.findIndex((r) => !r.br);
    ok((await s.x('text.edit', { id: t.id, draft: { paras: [{ p: 0, runs: [{ r: ri, text: 'bad \u0001 char' }] }] } })).ok, 'the edit-state itself accepts a control character');
    const r = await write(s); ok(!r.ok && r.bytes === null && errs(r).includes('illegal-char'), 'the writer refuses it (illegal-char): no bytes', errs(r));
    const s2 = await session('p2-arabic.pptx'); await s2.x('text.edit', { id: t.id, draft: { paras: [{ p: 0, runs: [{ r: ri, text: 'line\rbreak' }] }] } }); const rcr = await write(s2); ok(!rcr.ok && rcr.bytes === null && errs(rcr).includes('illegal-char'), 'a carriage return (which a parser turns into a line feed) is refused too', errs(rcr));
    // a package that does not pass validation is never handed out, even when the plan was fine (the archive reader fails once, as a damaged environment would)
    const s3 = await session('p2-arabic.pptx'); await s3.x('text.edit', { id: t.id, draft: { paras: [{ p: 0, runs: [{ r: ri, text: 'fine' }] }] } }); const realLoad = JSZip.loadAsync; let calls = 0; JSZip.loadAsync = (...a) => (calls++ === 0 ? Promise.reject(new Error('simulated read failure')) : realLoad.apply(JSZip, a));
    let rv; try { rv = await write(s3); } finally { JSZip.loadAsync = realLoad; } ok(!rv.ok && rv.bytes === null && rv.size === 0 && rv.sha256 === null && errs(rv).includes('validate:archive-opens') && !!rv.rejected, 'when validation fails the result has no bytes, no size, no digest (only the rejected candidate, on request)', errs(rv));
    const rg = await write(s3); ok(rg.ok && rg.bytes && rg.bytes.length === rg.size, 'and the same edit exports once the environment works');
  }

  // ---------- 4. style ----------
  {
    const s = await session('p326a-styles.pptx'); const d0 = await s.doc(); const sh = find(d0, 0, (e) => e.kind === 'shape' && e.plain && e.style && e.style.fill.type === 'solid' && e.style.line.type === 'solid');
    const oDoc = await xml(s.parsed.zip, 'ppt/slides/slide1.xml'); const id = sh.id.split('#').pop(); const oN = node(oDoc, id); const oLn = oN.getElementsByTagNameNS('*', 'ln')[0];
    ok((await s.x('style.set', { id: sh.id, patch: { fill: { hex: '#112233' }, line: { hex: '#445566' }, text: { color: '#AABBCC', size: 21.5, font: 'Cairo', b: true, i: true } } })).ok, 'fill + outline + text style accepted');
    const r = await write(s); const z = await zipOf(r); const n = node(await xml(z, 'ppt/slides/slide1.xml'), id); const sp = kid(n, 'spPr');
    const names = [...sp.children].map((c) => c.localName); const fillAt = names.findIndex((x) => x === 'solidFill'); const geomAt = names.findIndex((x) => x === 'prstGeom' || x === 'custGeom'); const lnAt = names.indexOf('ln');
    ok(r.ok && kid(sp, 'solidFill').firstElementChild.getAttribute('val') === '112233' && geomAt < fillAt && fillAt < lnAt, 'fill: one solid fill, in schema order (after the geometry, before the outline)', names);
    const ln = kid(sp, 'ln'); ok(kid(ln, 'solidFill').firstElementChild.getAttribute('val') === '445566' && ln.getAttribute('w') === oLn.getAttribute('w'), 'outline: the colour changed, the width stayed');
    const rPr = n.getElementsByTagNameNS('*', 'rPr')[0]; const order = [...rPr.children].map((c) => c.localName);
    ok(rPr.getAttribute('sz') === '2150' && rPr.getAttribute('b') === '1' && rPr.getAttribute('i') === '1' && kid(rPr, 'solidFill').firstElementChild.getAttribute('val') === 'AABBCC' && ['latin', 'ea', 'cs'].every((k) => kid(rPr, k).getAttribute('typeface') === 'Cairo') && order.indexOf('solidFill') < order.indexOf('latin') && order.indexOf('latin') < order.indexOf('ea') && order.indexOf('ea') < order.indexOf('cs'), 'text: size, bold, italic, colour, font on the run, children in schema order', order);
    ok(r.equivalence.ok, 'style: effective scene equivalent', r.equivalence.differences.slice(0, 2));
    // reverting (the record is gone): the shape is the file's own again
    await s.x('element.reset', { id: sh.id, what: 'style' }); const r2 = await write(s); ok(r2.ok && r2.identical, 'a style that was reverted leaves nothing to write');
  }
  {
    const s = await session('n4-duplicate.pptx'); const d0 = await s.doc(); const t = find(d0, 0, (e) => e.id.endsWith('#2'));
    ok((await s.x('style.set', { id: t.id, patch: { text: { color: '#FF0000' } } })).ok, 'a colour for text that has a link run among others');
    const r = await write(s); const n = node(await xml(await zipOf(r), 'ppt/slides/slide1.xml'), 2); const oN = node(await xml(s.parsed.zip, 'ppt/slides/slide1.xml'), 2);
    const hl = [...n.getElementsByTagNameNS('*', 'rPr')].filter((p) => kid(p, 'hlinkClick')); const oh = [...oN.getElementsByTagNameNS('*', 'rPr')].filter((p) => kid(p, 'hlinkClick'));
    ok(r.ok && hl.length > 0 && same(hl.map((p) => X.canon(p)), oh.map((p) => X.canon(p))), 'a hyperlink run keeps its own properties (the theme link colour is not overwritten)');
    ok(r.equivalence.ok, 'colour + links: equivalent', r.equivalence.differences.slice(0, 2));
  }

  // ---------- 5. deletion, references, approval ----------
  {
    const s = await session('n2-delete.pptx'); const d0 = await s.doc(); const oDoc = await xml(s.parsed.zip, 'ppt/slides/slide1.xml');
    const below = (id) => d0.slides[0].elements.filter((e) => e.parentId === id).flatMap((e) => [e.id, ...below(e.id)]);
    const grp = find(d0, 0, (e) => e.kind === 'group' && e.childIds.length > 1); const leaf = find(d0, 0, (e) => e.id.endsWith('#4'));
    ok((await s.x('element.delete', { id: leaf.id })).ok && (await s.x('element.delete', { id: grp.id })).ok, 'a shape and a whole group deleted');
    const r = await write(s);
    ok(r.ok || errs(r).includes('needs-approval'), 'deleting shapes that connectors name needs the approval of ADR-8, or goes through when nothing names them', errs(r));
    const r2 = await write(s, { approveReferences: true }); const doc2 = await xml(await zipOf(r2), 'ppt/slides/slide1.xml');
    ok(r2.ok && !node(doc2, 4) && !node(doc2, grp.id.split('#').pop()) && cnv(doc2, 4).length === 0 && [...below(grp.id)].every((i) => cnv(doc2, i.split('#').pop()).length === 0), 'the deleted shape and the group (with everything inside, nested groups too) are gone from the part');
    const goneIds = new Set([leaf.id, grp.id, ...below(grp.id)]); const kept = d0.slides[0].elements.filter((e) => !goneIds.has(e.id));
    ok(kept.every((e) => node(doc2, e.id.split('#').pop())), 'every other element is still there');
    ok(r2.validation.ok && r2.equivalence.ok, 'deletion: validated and equivalent', r2.equivalence && r2.equivalence.differences.slice(0, 2));
    const refs = r2.referenceReport; ok(Array.isArray(refs.connectors) && Array.isArray(refs.animations) && Array.isArray(refs.rels), 'the reference report is part of the result');
    ok(r2.parts.changed.length === 1 || r2.parts.changed.every((p) => /slide1/.test(p)), 'only the slide with the deletion is rewritten', r2.parts.changed);
    void oDoc;
  }
  {
    const s = await session('n2-delete.pptx'); const d0 = await s.doc();
    // a connector end naming a deleted shape: refused without approval, the connection dropped (the line kept) with it
    const sc = await SC.buildScene(s.parsed, 0); const oDoc = await xml(s.parsed.zip, 'ppt/slides/slide1.xml'); const stc = [...oDoc.getElementsByTagNameNS('*', 'stCxn')].concat([...oDoc.getElementsByTagNameNS('*', 'endCxn')]);
    ok(stc.length > 0, 'fixture: a connector names shapes'); const target = stc[0].getAttribute('id'); const tEl = d0.slides[0].elements.find((e) => e.id.endsWith('#' + target));
    ok((await s.x('element.delete', { id: tEl.id })).ok, 'the shape a connector is attached to is deleted');
    const r = await write(s); ok(!r.ok && r.bytes === null && errs(r).includes('needs-approval') && r.findings.find((f) => f.code === 'needs-approval').reference.connectors.length > 0, 'refused: needs approval, and the report names the connector', errs(r));
    const r2 = await write(s, { approveReferences: true }); const doc2 = await xml(await zipOf(r2), 'ppt/slides/slide1.xml');
    const left = [...doc2.getElementsByTagNameNS('*', 'stCxn')].concat([...doc2.getElementsByTagNameNS('*', 'endCxn')]).filter((c) => c.getAttribute('id') === target);
    ok(r2.ok && left.length === 0 && d0.slides[0].elements.filter((e) => e.tag === 'cxnSp').every((e) => node(doc2, e.id.split('#').pop())), 'approved: the connection is dropped, every connector (line) stays');
    ok(r2.slides[0].stats.connectionsDropped > 0, 'the result counts the connections it dropped');
  }
  {
    // an animation that names the deleted shape (unique id): needs approval; approved, the animation is left as the file has it and the warning says so
    const s = await session('n2-delete.pptx'); const d0 = await s.doc(); const e = find(d0, 0, (x) => x.id.endsWith('#40')); const oDoc = await xml(s.parsed.zip, 'ppt/slides/slide1.xml');
    ok([...oDoc.getElementsByTagNameNS('*', 'spTgt')].some((t) => t.getAttribute('spid') === '40'), 'fixture: an animation targets shape 40');
    await s.x('element.delete', { id: e.id }); const r = await write(s); ok(!r.ok && r.bytes === null && errs(r).includes('needs-approval') && r.findings.find((f) => f.code === 'needs-approval').reference.animations.length > 0, 'an animation target: needs approval', errs(r));
    const r2 = await write(s, { approveReferences: true }); const doc2 = await xml(await zipOf(r2), 'ppt/slides/slide1.xml');
    ok(r2.ok && r2.findings.some((f) => f.code === 'dangling-animation' && f.level === 'warn'), 'approved: exported with a warning that names the animation', r2.findings.map((f) => f.code));
    ok([...doc2.getElementsByTagNameNS('*', 'spTgt')].some((t) => t.getAttribute('spid') === '40') && X.canon(doc2.getElementsByTagNameNS('*', 'timing')[0]) === X.canon(oDoc.getElementsByTagNameNS('*', 'timing')[0]), 'the timing tree is exactly the file\'s (nothing is guessed about animations)');
  }
  {
    // elements that nothing refers to, or whose references are relationships only, need no approval; the relationship stays in the package
    const s = await session('n3-images.pptx'); const d0 = await s.doc(); const pic = find(d0, 0, (e) => e.kind === 'image' && !e.parentId); await s.x('element.delete', { id: pic.id });
    const r = await write(s); ok(r.ok && r.findings.some((f) => f.code === 'orphaned-relationships'), 'deleting a picture: no approval, the unused relationship is reported (info)', errs(r));
    const z = await zipOf(r); ok(Object.keys(z.files).every((n) => !!s.parsed.zip.files[n]) && Object.keys(s.parsed.zip.files).every((n) => !!z.files[n]), 'the picture\'s media part and its relationship are kept in the package');
    ok(r.equivalence.ok, 'picture deleted: equivalent');
  }

  // ---------- 6. elements made in the preview, copies of original elements ----------
  {
    const s = await session('n3-layers.pptx'); const before = await freeze(s.parsed);
    const ids = []; for (const kind of ['textbox', 'rect', 'roundRect', 'ellipse', 'line', 'arrow']) { const r = await s.x('element.add', { slide: 0, kind }); ids.push(r.result.id); }
    const ic = await s.x('icon.add', { slide: 0, icon: { id: 'star', label: 'Star', vb: [576, 512], d: 'M259.3 17.8L194 150.2 47.9 171.5c-26.2 3.8-36.7 36.1-17.7 54.6l105.7 103-25 145.5c-4.5 26.3 23.2 46 46.4 33.7L288 439.6l130.7 68.7c23.2 12.2 50.9-7.4 46.4-33.7l-25-145.5 105.7-103c19-18.5 8.5-50.8-17.7-54.6L382 150.2 316.7 17.8c-11.7-23.6-45.6-23.9-57.4 0z' } }); ok(ic.ok, 'icon added', ic.reason);
    await s.x('text.set', { id: ids[0], paras: ['Hello', 'مرحبا بالعالم', ''] });
    const r = await write(s); const z = await zipOf(r); const doc = await xml(z, 'ppt/slides/slide1.xml'); const oDoc = await xml(s.parsed.zip, 'ppt/slides/slide1.xml');
    ok(r.ok && r.slides[0].stats.added === 7, 'a text box, five shapes and an icon written', r.slides[0] && r.slides[0].stats);
    const tb = node(doc, ids[0].split('#').pop()); ok(same(runsText(tb), ['Hello', 'مرحبا بالعالم', '']) && kid(tb.parentNode.querySelector ? tb : tb, 'nvSpPr') !== null, 'the text box holds its paragraphs, Arabic included');
    const prsts = ids.map((i) => node(doc, i.split('#').pop())).map((n) => (kid(kid(n, 'spPr'), 'prstGeom') || { getAttribute: () => 'custom' }).getAttribute('prst')); ok(same(prsts, ['rect', 'rect', 'roundRect', 'ellipse', 'line', 'straightConnector1']), 'each shape has its preset geometry', prsts);
    const tree = [...doc.getElementsByTagNameNS('*', 'spTree')][0]; const last = [...tree.children].slice(-7).map((c) => kid(kid(c, c.localName === 'cxnSp' ? 'nvCxnSpPr' : 'nvSpPr'), 'cNvPr').getAttribute('id')); ok(last.slice(0, 6).every((x, i) => x === ids[i].split('#').pop()), 'the new elements are appended above the file\'s own, in the order they were made', last);
    const allIds = [...doc.getElementsByTagNameNS('*', 'cNvPr')].map((c) => c.getAttribute('id')); ok(new Set(allIds).size === allIds.length && ids.every((i) => !oDoc.getElementsByTagNameNS('*', 'cNvPr').length || ![...oDoc.getElementsByTagNameNS('*', 'cNvPr')].some((c) => 'ppt/slides/slide1.xml#' + c.getAttribute('id') === i)), 'every id is unique and no new element takes an id of the file');
    ok(r.equivalence.ok && r.validation.ok, 'added elements: validated, equivalent (the exported elements read back as the preview showed them)', r.equivalence.differences.slice(0, 2));
    let others = true; for (const n of Object.keys(before)) if (n !== 'ppt/slides/slide1.xml' && before[n] !== (await zsha(z, n))) others = false; ok(others, 'every other part is the original\'s');
    // the new elements take the edits made to them
    await s.x('element.move', { id: ids[1], dx: 30, dy: 12 }); await s.x('element.resize', { id: ids[1], frame: { w: 200, h: 90, tx: 0, ty: 0 } }); await s.x('element.rotate', { id: ids[1], deg: 20 }); await s.x('style.set', { id: ids[1], patch: { fill: { hex: '#0A0B0C' }, line: { hex: '#0D0E0F' } } });
    const r2 = await write(s); const n2 = node(await xml(await zipOf(r2), 'ppt/slides/slide1.xml'), ids[1].split('#').pop()); const g = xf(n2);
    ok(r2.ok && g.cx === 200 * E && g.cy === 90 * E && Math.abs(g.rot - 20 * 60000) <= 60 && kid(kid(n2, 'spPr'), 'solidFill').firstElementChild.getAttribute('val') === '0A0B0C', 'moved, resized, turned and recoloured new shape: written', g);
    ok(r2.equivalence.ok, 'edited new shape: equivalent', r2.equivalence.differences.slice(0, 2));
  }
  {
    // a copy of an original element keeps its pictures: new relationship ids, the same media part, nothing duplicated
    const s = await session('n3-images.pptx'); const d0 = await s.doc(); const pic = find(d0, 0, (e) => e.kind === 'image' && !e.parentId); const grp = find(d0, 1, (e) => e.kind === 'group');
    const a = await s.x('element.duplicate', { id: pic.id }); const b = await s.x('element.duplicate', { id: grp.id }); ok(a.ok && b.ok, 'a picture and a group of pictures duplicated', a.reason || b.reason);
    const c = await s.x('element.duplicate', { id: a.result.id }); ok(c.ok, 'a copy of a copy');
    const r = await write(s); const z = await zipOf(r);
    const relsPath = 'ppt/slides/_rels/slide1.xml.rels'; const rels = await xml(z, relsPath); const oRels = await xml(s.parsed.zip, relsPath);
    const list = (d) => [...d.getElementsByTagNameNS('*', 'Relationship')].map((x) => ({ id: x.getAttribute('Id'), type: x.getAttribute('Type'), target: x.getAttribute('Target') }));
    const nl = list(rels); const ol = list(oRels); ok(r.ok && nl.length > ol.length && ol.every((o) => nl.some((n) => same(n, o))), 'the slide\'s relationships: the file\'s own all kept, new ones appended', { ol: ol.length, nl: nl.length });
    ok(new Set(nl.map((x) => x.id)).size === nl.length, 'relationship ids are unique');
    const added = nl.filter((n) => !ol.some((o) => o.id === n.id)); ok(added.length > 0 && added.every((n) => ol.some((o) => o.type === n.type && o.target === n.target)), 'every new relationship has the Type and Target of the one it was copied from (same media part)', added);
    const doc = await xml(z, 'ppt/slides/slide1.xml'); const used = new Set([...doc.getElementsByTagName('*')].flatMap((n) => [...n.attributes].filter((x) => x.namespaceURI === 'http://schemas.openxmlformats.org/officeDocument/2006/relationships').map((x) => x.value)));
    ok(added.every((n) => used.has(n.id)), 'every new relationship is used by a copy');
    ok(same(Object.keys(z.files), Object.keys(s.parsed.zip.files)), 'no media part was added or duplicated');
    ok(r.equivalence.ok && r.validation.ok, 'copies: validated, equivalent', r.equivalence.differences.slice(0, 2));
    ok(r.slides[0].stats.relsAdded === added.length && r.parts.changed.includes(relsPath), 'the relationships part is rewritten, and only for a slide that got copies');
  }

  // ---------- 7. layers ----------
  {
    const s = await session('n3-layers.pptx'); const d0 = await s.doc(); const els = d0.slides[0].elements.filter((e) => e.origin === 'file' && !e.parentId);
    const back = els[els.length - 1]; const front = els[0]; await s.x('layer.arrange', { id: back.id, to: 'back' }); await s.x('layer.arrange', { id: front.id, to: 'front' });
    const r = await write(s); const doc = await xml(await zipOf(r), 'ppt/slides/slide1.xml'); const tree = [...doc.getElementsByTagNameNS('*', 'spTree')][0];
    const order = [...tree.children].filter((c) => !['nvGrpSpPr', 'grpSpPr', 'extLst'].includes(c.localName)).map((c) => Number(kid(c.children[0], 'cNvPr').getAttribute('id')));
    const want = (await (async () => { const d = await s.doc(); return d.slides[0].elements.filter((e) => !e.parentId).map((e) => Number(e.id.split('#').pop())); })());
    ok(r.ok && same(order, want) && order[0] === Number(back.id.split('#').pop()) && order[order.length - 1] === Number(front.id.split('#').pop()), 'bring to front / send to back: the children of the shape tree are in the effective stacking order', { order, want });
    ok(r.equivalence.ok, 'layers: stacking order equivalent', r.equivalence.differences.slice(0, 2));
    const oDoc = await xml(s.parsed.zip, 'ppt/slides/slide1.xml'); const canonOf = (d, id) => X.canon(node(d, id)); ok(els.every((e) => canonOf(doc, e.id.split('#').pop()) === canonOf(oDoc, e.id.split('#').pop())), 'no element changed by being reordered');
  }
  {
    // inside a group; and an element made in the preview sent below the file's own
    const s = await session('n3-layers.pptx'); const d0 = await s.doc(); const g = find(d0, 1, (e) => e.kind === 'group' && e.childIds.length > 2); const kids = d0.slides[1].elements.filter((e) => e.parentId === g.id);
    await s.x('layer.arrange', { id: kids[kids.length - 1].id, to: 'back' }); const add = await s.x('element.add', { slide: 1, kind: 'rect' }); await s.x('layer.arrange', { id: add.result.id, to: 'back' });
    const r = await write(s); ok(r.ok && r.equivalence.ok, 'a group\'s inner order and a new element sent to the back: equivalent', r.equivalence && r.equivalence.differences.slice(0, 2));
    const doc = await xml(await zipOf(r), 'ppt/slides/slide2.xml'); const gn = node(doc, g.id.split('#').pop()); const firstKid = [...gn.children].filter((c) => !['nvGrpSpPr', 'grpSpPr'].includes(c.localName))[0]; ok(Number(kid(firstKid.children[0], 'cNvPr').getAttribute('id')) === Number(kids[kids.length - 1].id.split('#').pop()), 'the child sent to the back is the first child of its group');
  }

  // ---------- 8. what the editor does not understand stays ----------
  {
    const s = await session('p31-unsupported.pptx'); const d0 = await s.doc(); const unsupported = d0.slides[0].elements.filter((e) => e.support === 'opaque' || e.kind === 'unknown' || e.kind === 'alt');
    ok(unsupported.length >= 5, 'fixture: unsupported elements (chart, diagram, OLE, content part, alternate content, unknown tag)', unsupported.length);
    const mv = find(d0, 0, (e) => e.kind === 'shape' && e.support === 'native' && e.box && !e.parentId && !e.id.includes('~')); await s.x('element.move', { id: mv.id, dx: 5, dy: 5 }); await s.x('element.add', { slide: 0, kind: 'rect' });
    const r = await write(s); const z = await zipOf(r); const doc = await xml(z, 'ppt/slides/slide1.xml'); const oDoc = await xml(s.parsed.zip, 'ppt/slides/slide1.xml');
    ok(r.ok && r.validation.ok, 'unsupported content present, other edits made: exported and valid', errs(r));
    const keep = unsupported.filter((e) => !e.parentId && e.tag !== 'AlternateContent' && e.kind !== 'unknown' && !e.id.includes('~') && !e.id.includes('@'));
    const tags = (d) => [...[...d.getElementsByTagNameNS('*', 'spTree')][0].children].filter((c) => !['sp', 'pic', 'cxnSp', 'grpSp', 'graphicFrame', 'AlternateContent', 'nvGrpSpPr', 'grpSpPr', 'extLst'].includes(c.localName)).map((c) => X.canon(c)); ok(tags(doc).length > 0 && same(tags(doc), tags(oDoc)), 'elements with a tag the editor does not know: canonically identical, in the same order', tags(doc).length);
    ok(keep.length >= 3 && keep.every((e) => X.canon(node(doc, e.id.split('#').pop())) === X.canon(node(oDoc, e.id.split('#').pop()))), 'each unsupported element is canonically identical to the file\'s', keep.length);
    const alts = [...doc.getElementsByTagNameNS('*', 'AlternateContent')].map((a) => X.canon(a)); const oAlts = [...oDoc.getElementsByTagNameNS('*', 'AlternateContent')].map((a) => X.canon(a)); ok(alts.length > 0 && same(alts, oAlts), 'alternate content: both branches exactly as the file has them');
    const outside = (d) => X.canon(d.documentElement, { skip: (c) => c.localName === 'spTree' }); ok(outside(doc) === outside(oDoc), 'everything outside the shape tree (background, colour map, transition, timing, extensions) is the file\'s own');
    const ct = await z.file('[Content_Types].xml').async('string'); ok(ct === await s.parsed.zip.file('[Content_Types].xml').async('string'), '[Content_Types].xml is byte-identical');
    for (const p of Object.keys(s.parsed.zip.files).filter((n) => /^ppt\/(charts|diagrams|embeddings|media|slideLayouts|slideMasters|theme)\//.test(n) && !s.parsed.zip.files[n].dir)) if ((await zsha(s.parsed.zip, p)) !== (await zsha(z, p))) { ok(false, `part ${p} changed`); break; }
    ok(true, 'charts, diagrams, embeddings, media, layouts, masters and themes: the original\'s bytes');
  }
  {
    // the editor-unsupported element that was MOVED keeps everything but its transform
    const s = await session('p31-unsupported.pptx'); const d0 = await s.doc(); const ole = find(d0, 0, (e) => e.kind === 'ole' || e.kind === 'diagram');
    const mv = await s.x('element.move', { id: ole.id, dx: 4, dy: 4 }); if (mv.ok) { const r = await write(s); const doc = await xml(await zipOf(r), 'ppt/slides/slide1.xml'); const oDoc = await xml(s.parsed.zip, 'ppt/slides/slide1.xml'); const strip = (n) => X.canon(n, { skip: (c) => c.localName === 'xfrm' }); const k = ole.id.split('#').pop();
      ok(r.ok && strip(node(doc, k)) === strip(node(oDoc, k)), `a moved ${ole.kind} keeps all of its XML apart from the transform`); } else ok(true, `${ole.kind} not movable here (${mv.reason}): nothing to check`);
  }

  // ---------- 9. safe failure: nothing is produced, nothing is changed ----------
  {
    const s = await session('n4-duplicate.pptx'); const d0 = await s.doc(); const sh = find(d0, 0, (e) => e.id.endsWith('#2')); await s.x('element.move', { id: sh.id, dx: 5, dy: 5 });
    const snap = s.edits.contentSnapshot(); const v0 = s.edits.version; const files0 = await freeze(s.parsed); const docs0 = await sceneDocs(s.parsed);
    // a stale move record (made for another file position)
    const tampered = JSON.parse(JSON.stringify(snap.moves)); tampered[0][1].origin.x += 1000; const s2 = await session('n4-duplicate.pptx'); s2.edits.applyContent({ moves: tampered }, null, 'tamper');
    const r = await write(s2); ok(!r.ok && r.bytes === null && errs(r).includes('stale-record'), 'a move made for another position is refused (stale-record), no bytes', errs(r));
    // a record for an element that is not on the slide
    const s3 = await session('n4-duplicate.pptx'); const bad = JSON.parse(JSON.stringify(snap.moves)); bad[0][0] = 'ppt/slides/slide1.xml#9999'; bad[0][1].id = bad[0][0]; s3.edits.applyContent({ moves: bad }, null, 'tamper');
    const r3 = await write(s3); ok(!r3.ok && r3.bytes === null && errs(r3).includes('unknown-element'), 'a record for an element that is not there is refused', errs(r3));
    // a record of a part that is not a slide
    const bad4 = JSON.parse(JSON.stringify(snap.moves)); bad4[0][1].part = 'ppt/slides/slide99.xml'; const s4 = await session('n4-duplicate.pptx'); s4.edits.applyContent({ moves: bad4 }, null, 'tamper'); const r4 = await write(s4);
    ok(!r4.ok && r4.bytes === null && errs(r4).includes('unknown-part'), 'edits for a part that is not a slide of the deck are refused', errs(r4));
    // a text edit made for other text
    const s5 = await session('p2-arabic.pptx'); const dd = await s5.doc(); const t = find(dd, 0, (e) => e.kind === 'shape' && e.plain && e.origin === 'file'); const sc = await SC.buildScene(s5.parsed, 0, EF.sceneInputs(s5.edits, s5.parsed.slides[0].part)); await RS.resolveScene(sc); const ri = sc.byId.get(t.id).text.paras[0].runs.findIndex((x) => !x.br);
    await s5.x('text.edit', { id: t.id, draft: { paras: [{ p: 0, runs: [{ r: ri, text: 'changed' }] }] } }); const tx = s5.edits.contentSnapshot().texts; tx[0][1].paras[0].runs[0].was = 'not what the file has'; s5.edits.applyContent({ texts: tx }, null, 'tamper');
    const r5 = await write(s5); ok(!r5.ok && r5.bytes === null && errs(r5).includes('stale-record'), 'a text edit made for other text than the file has is refused', errs(r5));
    ok(s.edits.version === v0 && same(s.edits.contentSnapshot(), snap) && same(await freeze(s.parsed), files0) && same(await sceneDocs(s.parsed), docs0), 'the original deck and the edit-state are exactly as they were after the writer ran on them');
    // nothing partial: a refusal anywhere gives no bytes even when other slides were fine
    const s6 = await session('n3-layers.pptx'); const d6 = await s6.doc(); await s6.x('element.move', { id: d6.slides[0].elements[0].id, dx: 3, dy: 3 }); const m6 = s6.edits.contentSnapshot().moves; const bad6 = JSON.parse(JSON.stringify(m6)); const extra = JSON.parse(JSON.stringify(m6[0])); extra[1].part = 'ppt/slides/slide4.xml'; extra[0] = 'ppt/slides/slide4.xml#9999'; extra[1].id = extra[0]; bad6.push(extra); s6.edits.applyContent({ moves: bad6 }, null, 'tamper');
    const r6 = await write(s6); ok(!r6.ok && r6.bytes === null && r6.rejected === undefined && r6.parts.changed.length === 0, 'one bad record on one slide: no result at all, not a package with the good slides', errs(r6));
    const r7 = await W.writePptx({}, s.edits); ok(!r7.ok && errs(r7).includes('no-deck'), 'not a deck: refused');
  }

  // ---------- 10. the validator finds damage ----------
  {
    const s = await session('n4-duplicate.pptx'); const d0 = await s.doc(); await s.x('element.move', { id: find(d0, 0, (e) => e.id.endsWith('#2')).id, dx: 5, dy: 5 });
    const good = await write(s); ok(good.ok, 'a valid export to damage');
    const replaced = new Map(good.parts.changed.map((p) => [p, true])); const base = await JSZip.loadAsync(good.bytes);
    const v = async (zip) => V.validateExport({ parsed: s.parsed, edits: s.edits, bytes: await zip.generateAsync({ type: 'uint8array' }), replaced, slides: good.slides });
    const clone = async () => { const z = new JSZip(); for (const n of Object.keys(base.files)) { const f = base.files[n]; if (f.dir) z.file(n, null, { dir: true, createFolders: false }); else z.file(n, await f.async('uint8array'), { createFolders: false }); } return z; };
    const put = (zz, n, d) => zz.file(n, d, { createFolders: false }); const failed = (res) => res.checks.filter((c) => !c.ok).map((c) => c.name);
    let z = await clone(); let res = await v(z); ok(res.ok, 'the validator accepts the untouched export');
    z = await clone(); z.remove('ppt/media/image1.png'); const media = Object.keys(base.files).find((n) => /^ppt\/media\//.test(n)); z.remove(media); res = await v(z); ok(failed(res).includes('same-entries') && !failed(res).includes('xml-wellformed'), 'a lost entry is found', failed(res));
    z = await clone(); const bytes = await base.file(media).async('uint8array'); bytes[bytes.length >> 1] ^= 0xff; put(z, media, bytes); res = await v(z); ok(same(failed(res), ['unchanged-bytes', 'changed-parts-expected']) || failed(res).includes('unchanged-bytes'), 'one flipped byte in an untouched part is found', failed(res));
    z = await clone(); put(z, 'ppt/slides/slide1.xml', (await base.file('ppt/slides/slide1.xml').async('string')).replace('</p:spTree>', '</p:spTree><broken')); res = await v(z); ok(failed(res).includes('xml-wellformed') && !failed(res).includes('same-entries'), 'XML that does not parse is found', failed(res));
    z = await clone(); put(z, '[Content_Types].xml', (await base.file('[Content_Types].xml').async('string')) + ' '); res = await v(z); ok(failed(res).includes('unchanged-bytes'), 'a changed [Content_Types].xml is found', failed(res));
    z = await clone(); const x1 = await base.file('ppt/slides/slide1.xml').async('string'); put(z, 'ppt/slides/slide1.xml', x1.replace(/r:embed="[^"]+"/, 'r:embed="rId99"')); res = await v(z); ok(failed(res).includes('relationships') && !failed(res).includes('same-entries'), 'a reference to a relationship that is not there is found', failed(res));
    z = await clone(); put(z, 'ppt/slides/slide1.xml', x1.replace(/<p:cNvPr id="3"/, '<p:cNvPr id="2"')); res = await v(z); ok(failed(res).includes('shape-ids') && !failed(res).includes('same-entries'), 'an id used twice is found', failed(res));
    z = await clone(); put(z, 'ppt/slides/slide1.xml', x1.replace(/<a:off x="(\d+)"/, (m, a) => `<a:off x="${Number(a) + 5000}"`)); res = await v(z); ok(failed(res).includes('effective-equivalence'), 'a position that is not what the edits say is found by the effective comparison', failed(res));
    z = await clone(); put(z, 'ppt/slides/slide1.xml', x1.replace(/<a:t>([^<]+)<\/a:t>/, '<a:t>X$1</a:t>')); res = await v(z); ok(failed(res).includes('effective-equivalence'), 'a text that is not what the edits say is found', failed(res));
    z = await clone(); const relsN = 'ppt/slides/_rels/slide1.xml.rels'; put(z, relsN, (await base.file(relsN).async('string')).replace(/<Relationship /, '<Relationship Id="rId1" ')); res = await v(z); ok(failed(res).includes('xml-wellformed') || failed(res).includes('relationships') || failed(res).includes('unchanged-bytes'), 'a damaged relationships part is found', failed(res));
    res = await V.validateExport({ parsed: s.parsed, edits: s.edits, bytes: new Uint8Array([1, 2, 3, 4]), replaced, slides: [] }); ok(!res.ok && failed(res).includes('archive-opens'), 'bytes that are not a ZIP are found');
    z = await clone(); put(z, 'ppt/slides/slide3.xml', '<x/>'); res = await v(z); ok(failed(res).includes('unchanged-bytes') && failed(res).includes('changed-parts-expected'), 'a part that changed without being planned is found', failed(res));
    // compareEffective on its own
    const A = await EF.effectiveDocument(s.parsed, s.edits); const clone2 = () => JSON.parse(JSON.stringify(A)); const same0 = V.compareEffective(A, clone2()); ok(same0.ok && same0.matched > 10, 'compareEffective: a state equals itself');
    let B = clone2(); B.slides[0].elements[0].box.cx += 500; ok(!V.compareEffective(A, B).ok && V.compareEffective(A, B).differences[0].field === 'box', 'compareEffective: a moved element is a difference'); B = clone2(); B.slides[0].elements[0].box.cx += 10; ok(V.compareEffective(A, B).ok, 'compareEffective: a shift of 10 EMU is rounding, not a difference');
    B = clone2(); B.slides[0].elements.reverse(); ok(V.compareEffective(A, B).differences.some((d) => d.field === 'stacking-order'), 'compareEffective: another stacking order is a difference');
    B = clone2(); B.slides[0].elements.pop(); ok(V.compareEffective(A, B).differences.some((d) => d.field === 'element-missing'), 'compareEffective: a lost element is a difference');
    B = clone2(); B.slides[0].elements[1].hidden = !B.slides[0].elements[1].hidden; ok(!V.compareEffective(A, B).ok, 'compareEffective: a hidden flag is a difference');
    B = clone2(); const ei = B.slides[0].elements.findIndex((e) => e.text && e.text.paras); B.slides[0].elements[ei].text.paras[0].runs[0].text += 'x'; ok(V.compareEffective(A, B).differences.some((d) => d.field === 'text'), 'compareEffective: other text is a difference');
    B = clone2(); B.slides.pop(); ok(V.compareEffective(A, B).differences[0].field === 'slide-count', 'compareEffective: a lost slide is a difference');

    // [Content_Types].xml among the parts the writer meant to rewrite is refused by its own check
    z = await clone(); put(z, '[Content_Types].xml', (await base.file('[Content_Types].xml').async('string')) + ' '); const withCt = new Map([...replaced, ['[Content_Types].xml', true]]); res = await V.validateExport({ parsed: s.parsed, edits: s.edits, bytes: await z.generateAsync({ type: 'uint8array' }), replaced: withCt, slides: good.slides }); ok(failed(res).includes('content-types-unchanged'), 'a plan that rewrites [Content_Types].xml is refused (E3 adds no part)', failed(res));
    // compareEffective: an invented element; formatting differences on edited text are not hidden by the font explanation
    { const A2 = await EF.effectiveDocument(s.parsed, s.edits); const cl2 = () => JSON.parse(JSON.stringify(A2)); let B2 = cl2(); const extra = JSON.parse(JSON.stringify(B2.slides[0].elements[0])); extra.id = 'ppt/slides/slide1.xml#9999'; B2.slides[0].elements.push(extra); ok(V.compareEffective(A2, B2).differences.some((d) => d.field === 'element-appeared'), 'compareEffective: an element that was not there is a difference');
      const ti = A2.slides[0].elements.findIndex((e) => e.text && e.text.paras[0] && e.text.paras[0].runs.some((r) => !r.br && r.font)); const A3 = cl2(); A3.slides[0].elements[ti].edited = { ...(A3.slides[0].elements[ti].edited || {}), text: true };
      const B3 = JSON.parse(JSON.stringify(A3)); B3.slides[0].elements[ti].text.paras[0].runs.filter((r) => !r.br).forEach((r) => { r.font = 'Other'; }); const f3 = V.compareEffective(A3, B3); ok(f3.ok && f3.explained.some((x) => x.kind === 'script-font'), 'compareEffective: on edited text a different font is explained (and listed)', f3.differences);
      const B4 = JSON.parse(JSON.stringify(A3)); B4.slides[0].elements[ti].text.paras[0].runs.filter((r) => !r.br).forEach((r) => { r.sz = (r.sz || 10) + 4; }); ok(V.compareEffective(A3, B4).differences.some((d) => d.field === 'text'), 'compareEffective: on edited text a different SIZE is still a difference');
      const B5 = JSON.parse(JSON.stringify(A3)); B5.slides[0].elements[ti].text.paras[0].runs.filter((r) => !r.br).forEach((r) => { r.hex = '123456'; }); ok(V.compareEffective(A3, B5).differences.some((d) => d.field === 'text'), 'compareEffective: on edited text a different colour is still a difference'); }
  }

  // ---------- 11. round trips, undo / redo / replay ----------
  {
    const s = await session('n3-images.pptx'); const d0 = await s.doc(); const pic = find(d0, 0, (e) => e.kind === 'image' && !e.parentId); const sh = find(d0, 0, (e) => e.kind === 'shape' && e.box);
    const none = await write(s); await s.x('element.move', { id: sh.id, dx: 9, dy: 9 }); await s.x('element.duplicate', { id: pic.id }); await s.x('element.add', { slide: 0, kind: 'ellipse' });
    const e1 = await write(s); ok(e1.ok && !e1.identical, 'edited export');
    await s.log.undo(); await s.log.undo(); await s.log.undo(); const back = await write(s); ok(back.ok && back.sha256 === none.sha256, 'after undoing every step, the export is byte-identical to the export of the untouched deck');
    await s.log.redo(); await s.log.redo(); await s.log.redo(); const again = await write(s); ok(again.ok && again.sha256 === e1.sha256, 'after redoing them, byte-identical to the first export (patch replay is exact)');
    const rep = await CM.replayJournal(await PA.parsePptx(await fx('n3-images.pptx')), JSON.parse(JSON.stringify(s.log.journal()))); ok(rep.ok, 'the journal replays on a fresh copy of the deck', rep.reason);
    if (rep.ok) { const fresh = await PA.parsePptx(await fx('n3-images.pptx')); const rep2 = await CM.replayJournal(fresh, JSON.parse(JSON.stringify(s.log.journal()))); const rw = await W.writePptx(fresh, rep2.edits); ok(rw.ok && rw.sha256 === e1.sha256, 'a replayed journal exports the same bytes as the live session'); }
    // the exported file is a deck like any other: open it, edit it, write it again
    const p2 = await PA.parsePptx(e1.bytes); const l2 = CM.createCommandLog(p2, { edits: ES.createEditState(), effective: false }); const d2 = await EF.effectiveDocument(p2, l2.edits);
    ok(d2.slides[0].elements.length === d0.slides[0].elements.length + 2 && d2.slides[0].elements.every((e) => e.origin === 'file'), 'the exported file re-imports with the new elements as ordinary elements');
    const same2 = await W.writePptx(p2, l2.edits); ok(same2.ok && same2.identical, 'the re-imported file exports unchanged as it is');
    const sh2 = d2.slides[0].elements.find((e) => e.id === sh.id); ok(!!sh2 && sh2.id === sh.id, 'an element of the file keeps its id through export and import (ADR-2)');
    const newIds = e1.slides[0].touchedIds.filter((i) => !d0.slides[0].elements.some((e) => e.id === i) && d2.slides[0].elements.some((e) => e.id === i)); ok(newIds.length >= 2, 'the ids of the new elements are the ids the preview gave them', newIds);
    await l2.execute('element.move', { id: sh2.id, dx: 4, dy: 4 }); const e2 = await W.writePptx(p2, l2.edits); ok(e2.ok && e2.equivalence.ok, 'a second generation edit exports and validates');
    const m1 = EF.effectiveManifest(await EF.effectiveDocument(s.parsed, s.edits)); const mt = ID.matchIdentity(m1, EF.manifestEntries(d2)); ok(mt.missing.length === 0 && mt.ambiguous.length === 0 && mt.matched.length === m1.count, 'the identity manifest of the edits matches the exported file element for element (ADR-2)', { missing: mt.missing.length, appeared: mt.appeared.length });
  }

  // ---------- 12. the safe store with real exports ----------
  {
    const orig = await fx('n3-images.pptx'); const s = await session('n3-images.pptx'); const store = SF.createVersionStore({ adapter: SF.createMemoryAdapter() }); const d0 = await s.doc(); const sh = find(d0, 0, (e) => e.kind === 'shape' && e.box);
    const none = await SF.exportSafely({ parsed: s.parsed, edits: s.edits, store, opts: {} }); ok(!none.ok && none.stage === 'precondition' && !store.original(), 'without the original there is nothing to go back to: no promotion', none.findings.map((f) => f.code));
    await s.x('element.move', { id: sh.id, dx: 6, dy: 6 }); const a = await SF.exportSafely({ parsed: s.parsed, edits: s.edits, store, originalBytes: orig, opts: {} });
    ok(a.ok && a.stage === 'done' && a.version === 'v1' && store.recoverable().id === 'v1' && store.original().sha256 === await sha(orig), 'export promoted: original kept, v1 is the last recoverable version');
    const back = await store.read('v1'); ok((await sha(back)) === a.write.sha256, 'the stored version is the exported file'); ok((await sha(await store.read('original'))) === (await sha(orig)), 'the stored original is the uploaded file, byte for byte');
    const re = await PA.parsePptx(await store.read('original')); ok(re.slideCount === s.parsed.slideCount, 'the original can be opened again from the store');
    // a failing export leaves the store as it was
    const d1 = await s.doc(); const del = find(d1, 1, (e) => e.kind === 'group') || find(d1, 0, (e) => e.kind === 'group'); const before = JSON.stringify(store.list());
    const bad = JSON.parse(JSON.stringify(s.edits.contentSnapshot().moves)); bad[0][1].origin.x += 77; s.edits.applyContent({ moves: bad }, null, 'tamper');
    const f = await SF.exportSafely({ parsed: s.parsed, edits: s.edits, store, opts: {} }); ok(!f.ok && f.stage === 'write' && JSON.stringify(store.list()) === before && store.recoverable().id === 'v1', 'a refused export: stage write, the store and the last recoverable version untouched', f.findings.map((x) => x.code));
    void del;
    const w = await SF.exportSafely({ parsed: s.parsed, edits: ES.createEditState(), store, opts: { promote: false } }); ok(w.ok && w.version === null && store.list().length === 2, 'promote: false writes and validates without touching the store');
    const other = await fx('p2-arabic.pptx'); const x = await SF.exportSafely({ parsed: s.parsed, edits: ES.createEditState(), store, originalBytes: other, opts: {} }); ok(!x.ok && x.findings.some((q) => q.code === 'original-exists') && store.original().sha256 === await sha(orig), 'a different file is never accepted as the original');
  }

  // ---------- 14. more precise checks ----------
  {
    // the part keeps its own XML declaration and line break; the namespace declarations of the root stay
    const s = await session('n4-duplicate.pptx'); const d0 = await s.doc(); await s.x('element.move', { id: find(d0, 0, (e) => e.id.endsWith('#2')).id, dx: 3, dy: 3 }); const r = await write(s); const z = await zipOf(r);
    const o = await s.parsed.zip.file('ppt/slides/slide1.xml').async('string'); const n = await z.file('ppt/slides/slide1.xml').async('string'); const decl = /^(\ufeff?<\?xml[^?]*\?>\r?\n?)/.exec(o)[1];
    ok(n.startsWith(decl), 'the written slide starts with the original XML declaration and line break', { was: decl, now: n.slice(0, 70) });
    const rootNs = (t) => [...t.slice(0, t.indexOf('>', t.indexOf('<p:sld'))).matchAll(/xmlns:(\w+)="([^"]+)"/g)].map((m) => m[1] + m[2]).sort(); ok(same(rootNs(o), rootNs(n)) && rootNs(n).length >= 3, 'the namespace declarations of the root are all kept');
    // canon itself
    const P = (t) => X.parseXml(t).doc.documentElement; const c = (t, o2) => X.canon(P(t), o2);
    ok(c('<a:x xmlns:a="u" b="1" c="2"/>') === c("<a:x c='2' b='1' xmlns:a=\"u\"></a:x>"), 'canon: quoting, empty-tag style and attribute order do not matter');
    ok(c('<a:x xmlns:a="u" b="1"/>') !== c('<a:x xmlns:a="u" b="2"/>') && c('<a:x xmlns:a="u"><a:y/></a:x>') !== c('<a:x xmlns:a="u"><a:z/></a:x>') && c('<a:x xmlns:a="u">t</a:x>') !== c('<a:x xmlns:a="u">u</a:x>') && c('<a:x xmlns:a="u"/>') !== c('<a:x xmlns:a="v"/>') && c('<a:x xmlns:a="u" b="1"/>') !== c('<a:x xmlns:a="u"/>'), 'canon: an attribute value, an element, a text, a namespace and an attribute each make a difference');
    ok(c('<a:x xmlns:a="u"><a:y/> <a:y/></a:x>') === c('<a:x xmlns:a="u"><a:y/><a:y/></a:x>') && c('<a:x xmlns:a="u"><a:y/> <a:y/></a:x>', { skipBlank: false }) !== c('<a:x xmlns:a="u"><a:y/><a:y/></a:x>', { skipBlank: false }), 'canon: white space between elements is layout (unless asked for)');
    ok(c('<a:x xmlns:a="u"><a:y/><a:z/></a:x>', { skip: (k) => k.localName === 'y' }) === c('<a:x xmlns:a="u"><a:z/></a:x>') && c('<a:t xmlns:a="u">a&amp;b &lt; "q"</a:t>') !== c('<a:t xmlns:a="u">a&amp;b</a:t>') && c('<a:t xmlns:a="u">a&amp;b</a:t>') === c('<a:t xmlns:a="u">a&#38;b</a:t>'), 'canon: skip leaves a child out; entities are compared as the characters they are');
    ok(c('<a:x xmlns:a="u"><!--k--></a:x>') !== c('<a:x xmlns:a="u"/>') && c('<a:x xmlns:a="u"><![CDATA[a<b]]></a:x>') === c('<a:x xmlns:a="u">a&lt;b</a:x>'), 'canon: comments count, CDATA is its characters');
    const rt = X.serializeXml(X.parseXml('\ufeff<?xml version="1.0" encoding="UTF-8"?>\n<a:x xmlns:a="u">é</a:x>').doc, '<?xml version="1.0" encoding="UTF-8"?>', true, '\n'); ok(rt.startsWith('\ufeff<?xml version="1.0" encoding="UTF-8"?>\n<a:x') && X.parseXml(rt).bom === true && X.parseXml(rt).sep === '\n', 'parse / serialize keep the BOM, the declaration and the line break');
    ok(throws(() => X.parseXml('<a><b></a>')) && throws(() => X.parseXml('')), 'text that is not XML is refused');
  }
  function throws(f) { try { f(); return false; } catch { return true; } }
  {
    // the package changed between reading the scene and writing: the writer notices instead of writing into the wrong place
    const s = await session('n4-duplicate.pptx'); const d0 = await s.doc(); await s.x('element.move', { id: find(d0, 0, (e) => e.id.endsWith('#2')).id, dx: 3, dy: 3 });
    const part = 'ppt/slides/slide1.xml'; const o = await s.parsed.zip.file(part).async('string'); s.parsed.zip.file(part, o.replace('<p:cNvPr id="3"', '<p:cNvPr id="333"'));
    const r = await write(s); ok(!r.ok && r.bytes === null && errs(r).includes('map-mismatch'), 'a slide whose bytes are not the ones the scene was read from is refused (map-mismatch)', errs(r));
    s.parsed.zip.file(part, o);
  }
  {
    // an edit inside alternate content: written to the branch that is drawn, the other branch untouched, and the writer says so
    const s = await session('p31-unsupported.pptx'); const d0 = await s.doc(); const inAlt = find(d0, 0, (e) => e.parentId && !e.id.includes('~') && e.kind === 'shape' && e.box && d0.slides[0].elements.some((a) => a.id === e.parentId && a.kind === 'alt'));
    if (inAlt) { const mv = await s.x('element.move', { id: inAlt.id, dx: 6, dy: 6 }); const r = await write(s);
      ok(mv.ok && r.ok && r.findings.some((f) => f.code === 'alternate-content' && f.level === 'warn' && f.id === inAlt.id), 'a move inside alternate content: exported, with a warning that names the element', r.findings.map((f) => f.code));
      const doc = await xml(await zipOf(r), 'ppt/slides/slide1.xml'); const oDoc = await xml(s.parsed.zip, 'ppt/slides/slide1.xml'); const fb = (d) => [...d.getElementsByTagNameNS('*', 'Fallback')].map((x) => X.canon(x));
      ok(fb(doc).length > 0 && same(fb(doc), fb(oDoc)), 'the Fallback branches are exactly the file\'s'); ok(r.equivalence.ok, 'alternate content edit: equivalent', r.equivalence.differences.slice(0, 2)); }
    else ok(false, 'fixture: an element inside alternate content');
  }
  {
    // one segment of a run that holds several scripts: only that segment's text changes, the other stays in the same <a:t>
    const s = await session('standard43.pptx'); const d0 = await s.doc(); const t = find(d0, 0, (e) => e.id.endsWith('#2'));
    const sc = await SC.buildScene(s.parsed, 0, EF.sceneInputs(s.edits, s.parsed.slides[0].part)); await RS.resolveScene(sc); const runs = sc.byId.get(t.id).text.paras[0].runs; const ci = runs[0].src.ci; const seg = runs.map((r, i) => [r, i]).filter(([r]) => r.src && r.src.ci === ci);
    ok(seg.length >= 2, 'fixture: a run with two script segments', seg.map(([r]) => r.text));
    const [second, si] = seg[1]; const whole = seg.map(([r]) => r.text).join('');
    ok((await s.x('text.edit', { id: t.id, draft: { paras: [{ p: 0, runs: [{ r: si, text: 'Édité' }] }] } })).ok, 'one segment edited');
    const r = await write(s); const n = node(await xml(await zipOf(r), 'ppt/slides/slide1.xml'), 2); const got = runsText(n)[0];
    ok(r.ok && got === whole.slice(0, whole.length - second.text.length) + 'Édité', 'the other segment keeps its text, the edited one has the new text (the node holds the segments joined)', { got, whole });
    ok(r.equivalence.ok, 'segment edit: equivalent', r.equivalence.differences.slice(0, 2));
  }
  {
    // the validator's comparison is strict where it must be: a different font on text that was NOT edited is a difference
    const s = await session('p326a-styles.pptx'); const A = await EF.effectiveDocument(s.parsed, s.edits); const cl = () => JSON.parse(JSON.stringify(A)); const B = cl(); const ei = B.slides[0].elements.findIndex((e) => e.text && e.text.paras[0] && e.text.paras[0].runs.some((r) => !r.br && r.font)); const el = B.slides[0].elements[ei];
    el.text.paras[0].runs.filter((r) => !r.br).forEach((r) => { r.font = 'Different Font'; }); ok(V.compareEffective(A, B).differences.some((d) => d.field === 'text'), 'a changed font on text nobody edited is a difference');
    const C = cl(); C.slides[0].elements[ei].text.paras[0].runs.filter((r) => !r.br).forEach((r) => { r.sz = (r.sz || 10) + 3; }); ok(V.compareEffective(A, C).differences.some((d) => d.field === 'text'), 'a changed size is a difference');
    const D = cl(); const di = D.slides[0].elements.findIndex((e) => e.style && e.style.fill && e.style.fill.type === 'solid'); D.slides[0].elements[di].style.fill.hex = '010203'; ok(V.compareEffective(A, D).differences.some((d) => d.field === 'style'), 'a changed fill is a difference');
    const E2 = cl(); E2.slides[0].elements[1].name = 'other name'; ok(V.compareEffective(A, E2).differences.some((d) => d.field === 'name'), 'a changed name is a difference');
    const F = cl(); F.slides[0].elements[1].support = F.slides[0].elements[1].support === 'native' ? 'approximated' : 'native'; ok(V.compareEffective(A, F).differences.some((d) => d.field === 'support'), 'a changed support level is a difference');
  }
  {
    // the layers test, and its counters
    const s = await session('n3-layers.pptx'); const d0 = await s.doc(); const els = d0.slides[0].elements.filter((e) => e.origin === 'file' && !e.parentId); await s.x('layer.arrange', { id: els[0].id, to: 'front' }); const r = await write(s);
    ok(r.ok && r.slides[0].stats.reordered === 1 && r.slides[0].stats.moved === 0, 'one reordered level is counted, nothing else');
    const s2 = await session('n3-layers.pptx'); const d2 = await s2.doc(); const e2 = d2.slides[0].elements.filter((e) => e.origin === 'file' && !e.parentId); await s2.x('layer.arrange', { id: e2[e2.length - 1].id, to: 'front' }); const r2 = await write(s2); ok(r2.ok && r2.identical, 'an element that is already in front: no change to write');
  }
  {
    // exportSafely only promotes what was verified: with the re-import switched off the equivalence is unknown, so nothing is promoted
    const orig = await fx('n3-images.pptx'); const s = await session('n3-images.pptx'); const store = SF.createVersionStore({ adapter: SF.createMemoryAdapter() }); const d0 = await s.doc(); await s.x('element.move', { id: find(d0, 0, (e) => e.kind === 'shape' && e.box).id, dx: 6, dy: 6 });
    const r = await SF.exportSafely({ parsed: s.parsed, edits: s.edits, store, originalBytes: orig, opts: { verify: false } }); ok(!r.ok && r.stage === 'promote' && r.findings.some((f) => f.code === 'not-promotable') && store.recoverable() === null && store.original() !== null, 'without the effective-scene comparison nothing is promoted (ADR-3 needs both checks)', r.findings.map((f) => f.code));
    const r2 = await SF.exportSafely({ parsed: s.parsed, edits: s.edits, store, opts: {} }); ok(r2.ok && r2.version === 'v1', 'with it, the same edits are promoted');
    const w = await W.writePptx(s.parsed, s.edits, { verify: false }); ok(w.ok && w.equivalence === null && !w.validation.checks.some((c) => c.name === 'effective-equivalence'), 'verify: false skips the comparison and says nothing about it');
  }

  {
    // a move writes the offset and nothing else: the other attributes of the transform stay the way the file wrote them
    const zip = await JSZip.loadAsync(await fx('n4-duplicate.pptx')); const part = 'ppt/slides/slide1.xml'; const o = await zip.file(part).async('string');
    const m = /<p:cNvPr id="2"[\s\S]*?<a:xfrm([^>]*)>\s*<a:off([^>]*)\/>\s*<a:ext cx="(\d+)"/.exec(o); ok(!!m, 'fixture: shape 2 has an own transform');
    const patched = o.replace(m[0], m[0].replace(`<a:xfrm${m[1]}>`, '<a:xfrm rot="-900000" flipH="0" flipV="0">').replace(`<a:ext cx="${m[3]}"`, `<a:ext cx="0${m[3]}"`)); zip.file(part, patched);
    const parsed = await PA.parsePptx(await zip.generateAsync({ type: 'uint8array' })); const log = CM.createCommandLog(parsed, { edits: ES.createEditState(), effective: false }); const d0 = await EF.effectiveDocument(parsed, log.edits);
    await log.execute('element.move', { id: find(d0, 0, (e) => e.id.endsWith('#2')).id, dx: 5, dy: 5 }); const r = await W.writePptx(parsed, log.edits, { keepRejected: true }); const out = await (await zipOf(r)).file(part).async('string');
    const x = /<a:xfrm([^>]*)>\s*<a:off[^>]*\/>\s*<a:ext cx="(\d+)"/.exec(out.slice(out.indexOf('<p:cNvPr id="2"')));
    ok(r.ok && x && x[1].includes('rot="-900000"') && x[1].includes('flipH="0"') && x[1].includes('flipV="0"') && x[2] === `0${m[3]}`, 'a move leaves rot, the flips and the size exactly as the file spelled them', x && [x[1], x[2]]);
  }

  // ---------- 15. the DOM operations, directly ----------
  {
    const A = 'http://schemas.openxmlformats.org/drawingml/2006/main'; const Pn = 'http://schemas.openxmlformats.org/presentationml/2006/main';
    const mkdoc = (inner) => X.parseXml(`<p:sld xmlns:a="${A}" xmlns:p="${Pn}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>${inner}</p:spTree></p:cSld></p:sld>`).doc;
    const first = (d, n) => d.getElementsByTagNameNS('*', n)[0]; const spOf = (d) => first(d, 'sp');
    // setXfrm: no spPr at all -> created in the right place; no xfrm -> a complete one first in spPr
    { const d = mkdoc('<p:sp><p:nvSpPr><p:cNvPr id="2" name="x"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:txBody><a:bodyPr/><a:p/></p:txBody></p:sp>'); const sp = spOf(d); OPS.setXfrm(sp, { x: 10, y: -20, w: 300, h: 0, rot: 45, flipH: true, flipV: false });
      const kids = [...sp.children].map((c) => c.localName); const x2 = xf(sp); ok(same(kids, ['nvSpPr', 'spPr', 'txBody']) && x2.x === 10 && x2.y === -20 && x2.cx === 300 && x2.cy === 0 && x2.rot === 2700000 && x2.flipH && !x2.flipV, 'setXfrm: creates spPr after the non-visual properties and a complete xfrm', { kids, x2 }); }
    { const d = mkdoc('<p:sp><p:nvSpPr><p:cNvPr id="2" name="x"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:prstGeom prst="rect"/></p:spPr></p:sp>'); const sp = spOf(d); OPS.setXfrm(sp, { x: 1, y: 2, w: 3, h: 4 }); ok([...kid(sp, 'spPr').children].map((c) => c.localName)[0] === 'xfrm', 'setXfrm: the new xfrm comes first in spPr, before the geometry'); throws2(() => OPS.setXfrm(sp, { x: 1, y: 2 }, { off: true, ext: true, rot: false }), 'setXfrm: a missing size is refused'); }
    { const d = mkdoc('<p:sp><p:nvSpPr><p:cNvPr id="2" name="x"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm rot="900000" flipV="1"><a:off x="5" y="6"/><a:ext cx="7" cy="8"/></a:xfrm></p:spPr></p:sp>'); const sp = spOf(d); OPS.setXfrm(sp, { x: 50, y: 60, w: 70, h: 80 }, { off: true, ext: false, rot: false }); const x3 = xf(sp); ok(x3.x === 50 && x3.y === 60 && x3.cx === 7 && x3.cy === 8 && x3.rot === 900000 && x3.flipV, 'setXfrm: a move writes only the offset (size, angle and mirroring are left alone)', x3);
      OPS.setXfrm(sp, { x: 50, y: 60, w: 70, h: 80, rot: 0, flipH: false, flipV: false }, { off: false, ext: false, rot: true }); const x4 = xf(sp); ok(x4.rot === 0 && !x4.flipV && x4.x === 50 && !kid(sp, 'spPr').firstElementChild.hasAttribute('rot'), 'setXfrm: turning back removes rot and the flips'); throws2(() => OPS.setXfrm(kid(d.documentElement, 'cSld'), {}, {}) && 0, 'x'); }
    { const d = mkdoc('<p:grpSp><p:nvGrpSpPr/><p:grpSpPr/></p:grpSp>'); throws2(() => OPS.setXfrm(first(d, 'grpSp'), { x: 1, y: 1, w: 1, h: 1 }), 'setXfrm: a group is never written here'); }
    // applyTextEdits: stale text, illegal characters, empty paragraph with and without end properties
    { const d = mkdoc('<p:sp><p:nvSpPr><p:cNvPr id="2" name="x"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:p><a:r><a:rPr lang="en"/><a:t>Hello</a:t></a:r><a:endParaRPr sz="1400"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:endParaRPr></a:p><a:p><a:endParaRPr sz="1400" b="1"><a:latin typeface="Arial"/></a:endParaRPr></a:p></p:txBody></p:sp>'); const sp = spOf(d);
      const file = { paras: [{ runs: [{ text: 'Hello', src: { ci: 0, s: 0 } }] }, { runs: [] }] }; const eff = { paras: [{ runs: [{ text: 'Hello', src: { ci: 0, s: 0 } }] }, { runs: [{ text: 'New', fill: true, src: { def: true } }] }] };
      const res = OPS.applyTextEdits(sp, file, eff); const ps = [...sp.getElementsByTagNameNS('*', 'p')]; const nr = kid(ps[1], 'r'); ok(res.runs === 1 && res.filled.get(1) === nr && kid(nr, 't').textContent === 'New' && kid(nr, 'rPr').getAttribute('b') === '1' && kid(kid(nr, 'rPr'), 'latin').getAttribute('typeface') === 'Arial' && ps[1].lastElementChild.localName === 'endParaRPr' && [...ps[1].children].indexOf(nr) < [...ps[1].children].indexOf(ps[1].lastElementChild), 'applyTextEdits: text typed into an empty paragraph is a run before the end properties, with a copy of them as its properties');
      const eff2 = { paras: [{ runs: [{ text: 'Hello!', src: { ci: 0, s: 0 } }] }, file.paras[1]] }; const f2 = { paras: [{ runs: [{ text: 'Other', src: { ci: 0, s: 0 } }] }, file.paras[1]] }; throws2(() => OPS.applyTextEdits(sp, f2, eff2), 'applyTextEdits: the node does not hold the text the edit was made for: refused');
      const eff3 = { paras: [{ runs: [{ text: 'Hel\u0002lo', src: { ci: 0, s: 0 } }] }, file.paras[1]] }; throws2(() => OPS.applyTextEdits(sp, file, eff3), 'applyTextEdits: a character XML cannot hold is refused');
      throws2(() => OPS.applyTextEdits(sp, file, { paras: [eff.paras[0]] }), 'applyTextEdits: a text that does not line up with its edit is refused'); throws2(() => OPS.applyTextEdits(first(mkdoc('<p:sp><p:nvSpPr/></p:sp>'), 'sp'), file, eff), 'applyTextEdits: a shape without a text body is refused'); }
    // applyTextStyle: link run keeps its colour, empty paragraphs get endParaRPr, children in schema order, replaces a gradient
    { const d = mkdoc('<p:sp><p:nvSpPr><p:cNvPr id="2" name="x"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:p><a:r><a:rPr><a:gradFill/><a:hlinkClick r:id="rId1"/></a:rPr><a:t>a</a:t></a:r><a:r><a:rPr sz="1000"><a:gradFill/><a:ea typeface="X"/><a:hlinkClick r:id="rId2"/></a:rPr><a:t>b</a:t></a:r><a:r><a:t>c</a:t></a:r></a:p><a:p/></p:txBody></p:sp>'); const sp = spOf(d);
      const file = { paras: [{ runs: [0, 1, 2].map((i) => ({ text: 'abc'[i], src: { ci: i, s: 0 } })) }, { runs: [] }] }; const n = OPS.applyTextStyle(sp, file, { color: '#102030', size: 12, font: 'Cairo', b: false, i: true });
      const rs = [...sp.getElementsByTagNameNS('*', 'r')]; const rp = rs.map((r) => kid(r, 'rPr')); ok(n === 4 && rp.every((x) => x.getAttribute('sz') === '1200' && x.getAttribute('b') === '0' && x.getAttribute('i') === '1'), 'applyTextStyle: every run and the empty paragraph', n);
      ok(!!kid(rp[0], 'gradFill') && !kid(rp[0], 'solidFill') && !!kid(rp[1], 'gradFill') && !kid(rp[1], 'solidFill'), 'applyTextStyle: a hyperlink run keeps its own colour (even a gradient)'); ok(!kid(rp[2], 'hlinkClick') && !kid(rp[2], 'gradFill') && kid(rp[2], 'solidFill').firstElementChild.getAttribute('val') === '102030', 'applyTextStyle: a plain run gets the colour (created rPr)'); ok(same([...rp[1].children].map((c) => c.localName), ['gradFill', 'latin', 'ea', 'cs', 'hlinkClick']) && kid(rp[1], 'ea').getAttribute('typeface') === 'Cairo', 'applyTextStyle: font children land in schema order, before the hyperlink, and an existing one is reused', [...rp[1].children].map((c) => c.localName));
      const ps = [...sp.getElementsByTagNameNS('*', 'p')]; ok(kid(ps[1], 'endParaRPr').getAttribute('sz') === '1200' && kid(kid(ps[1], 'endParaRPr'), 'solidFill'), 'applyTextStyle: an empty paragraph gets <a:endParaRPr> with the style'); throws2(() => OPS.applyTextStyle(sp, { paras: [{ runs: [{ text: 'x', src: { ci: 9, s: 0 } }] }] }, { size: 10 }), 'applyTextStyle: a run that is not in the file is refused'); }
    // fills and outlines
    { const d = mkdoc('<p:sp><p:nvSpPr><p:cNvPr id="2" name="x"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/></a:xfrm><a:prstGeom prst="rect"/><a:gradFill/><a:ln w="9525" cap="rnd"><a:gradFill/><a:prstDash val="dash"/><a:round/></a:ln><a:effectLst/></p:spPr></p:sp>'); const sp = spOf(d);
      OPS.applyFill(sp, '#0a0b0c'); OPS.applyLine(sp, '#ffeedd'); const sPr = kid(sp, 'spPr'); const ln = kid(sPr, 'ln'); ok(same([...sPr.children].map((c) => c.localName), ['xfrm', 'prstGeom', 'solidFill', 'ln', 'effectLst']) && kid(sPr, 'solidFill').firstElementChild.getAttribute('val') === '0A0B0C', 'applyFill replaces a gradient fill in place', [...sPr.children].map((c) => c.localName));
      ok(same([...ln.children].map((c) => c.localName), ['solidFill', 'prstDash', 'round']) && ln.getAttribute('w') === '9525' && ln.getAttribute('cap') === 'rnd' && kid(ln, 'solidFill').firstElementChild.getAttribute('val') === 'FFEEDD', 'applyLine replaces the outline fill only: width, cap, dash and join stay, the fill comes first', [...ln.children].map((c) => c.localName)); }
    { const d = mkdoc('<p:sp><p:nvSpPr><p:cNvPr id="2" name="x"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:prstGeom prst="rect"/><a:effectLst/></p:spPr></p:sp>'); const sp = spOf(d); OPS.applyLine(sp, '#112233'); OPS.applyFill(sp, '#445566'); ok(same([...kid(sp, 'spPr').children].map((c) => c.localName), ['prstGeom', 'solidFill', 'ln', 'effectLst']), 'applyFill / applyLine create their elements in schema order (fill, then outline, before the effects)'); throws2(() => OPS.applyFill(sp, 'red'), 'applyFill: a colour that is not six hex digits is refused'); }
    // structure
    { const d = mkdoc('<p:sp><p:nvSpPr><p:cNvPr id="1" name="a"/></p:nvSpPr></p:sp> <p:sp><p:nvSpPr><p:cNvPr id="2" name="b"/></p:nvSpPr></p:sp><p:sp><p:nvSpPr><p:cNvPr id="3" name="c"/></p:nvSpPr></p:sp><p:extLst/>'); const tree = first(d, 'spTree'); const [a, b, c2] = [...tree.children].filter((k) => k.localName === 'sp');
      ok(OPS.reorderChildren(tree, [c2, a, b]) === true && same([...tree.children].map((k) => k.localName === 'sp' ? kid(kid(k, 'nvSpPr'), 'cNvPr').getAttribute('id') : k.localName), ['nvGrpSpPr', 'grpSpPr', '3', '1', '2', 'extLst']), 'reorderChildren: the shapes in the new order, the properties and extLst where they were');
      ok(OPS.reorderChildren(tree, [c2, a, b]) === false, 'reorderChildren: the order it already has is no change'); throws2(() => OPS.reorderChildren(tree, [a, a]), 'reorderChildren: a node twice is refused'); ok(OPS.reorderChildren(tree, [b, a]) === true && same(OPS.shapeChildren(tree).map((k) => kid(kid(k, 'nvSpPr'), 'cNvPr').getAttribute('id')), ['3', '2', '1']), 'reorderChildren: a subset is permuted among the places it had (the writer asks for the whole level)'); OPS.reorderChildren(tree, [c2, a, b]); throws2(() => OPS.reorderChildren(tree, [a, b, c2, first(mkdoc('<p:sp/>'), 'sp')]), 'reorderChildren: a node that is not in the container is refused');
      const n1 = d.createElementNS(Pn, 'p:sp'); OPS.insertShapes(tree, [n1]); ok(tree.lastElementChild.localName === 'extLst' && n1.nextElementSibling === tree.lastElementChild, 'insertShapes: before a trailing extLst'); OPS.removeNode(n1); ok(!n1.parentNode && !tree.contains(n1), 'removeNode: detaches'); OPS.removeNode(null);
      ok(same(OPS.shapeChildren(tree).map((k) => kid(kid(k, 'nvSpPr'), 'cNvPr').getAttribute('id')), ['3', '1', '2']), 'shapeChildren: the shapes of a level, without its properties and extLst'); }
    { const d = mkdoc('<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="9" name="c"/><p:cNvCxnSpPr><a:stCxn id="4" idx="1"/><a:endCxn id="5" idx="2"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr/></p:cxnSp>'); const cx = first(d, 'cxnSp'); ok(OPS.dropConnections(cx, new Set(['4'])) === 1 && !first(d, 'stCxn') && !!first(d, 'endCxn') && OPS.dropConnections(cx, new Set(['4'])) === 0 && OPS.dropConnections(cx, new Set(['5', '4'])) === 1 && !first(d, 'endCxn'), 'dropConnections: drops the connection that names a deleted shape, one at a time, and no other'); ok(OPS.dropConnections(first(mkdoc('<p:sp/>'), 'sp'), new Set(['4'])) === 0, 'dropConnections: nothing to drop on a shape'); }
  }
  function throws2(f, m) { let t = false; try { f(); } catch (e) { t = e instanceof OPS.ExportError || e instanceof Error; } ok(t, m); }

  // ---------- 13. seeded random edits on every deck of the fixtures (and the FOOD deck when it is given) ----------
  {
    const decks = [...names.map((n) => ({ n, get: () => fx(n) }))]; if (food) decks.push({ n: 'FOOD', get: async () => food() });
    const stat = { decks: 0, runs: 0, ok: 0, cmds: 0, applied: {} }; const bad = [];
    for (const dk of decks) {
      let bytes; try { bytes = await dk.get(); } catch { continue; } let probe; try { probe = await PA.parsePptx(bytes); } catch { continue; } void probe;
      stat.decks++;
      for (let seed = 1; seed <= (dk.n === 'FOOD' ? 2 : seeds); seed++) {
        const parsed = await PA.parsePptx(bytes); const rnd = prng(seed * 7919 + dk.n.length); const log = CM.createCommandLog(parsed, { edits: ES.createEditState(), effective: false }); const pick = (a) => a[Math.floor(rnd() * a.length)];
        for (let step = 0; step < 14; step++) {
          const d = await EF.effectiveDocument(parsed, log.edits); const sl = pick(d.slides); const els = sl.elements.filter((e) => e.box && !e.hidden); const kind = pick(['move', 'move', 'resize', 'rotate', 'flip', 'text', 'text', 'style', 'add', 'dup', 'del', 'arr']); const e = els.length ? pick(els) : null; let name; let args;
          if (kind === 'add') { name = 'element.add'; args = { slide: sl.index, kind: pick(['textbox', 'rect', 'roundRect', 'ellipse', 'line', 'arrow']) }; }
          else if (!e) continue;
          else if (kind === 'move') { name = 'element.move'; args = { id: e.id, dx: Math.round(rnd() * 60 - 30), dy: Math.round(rnd() * 60 - 30) }; }
          else if (kind === 'resize') { name = 'element.resize'; args = { id: e.id, frame: { w: Math.max(8, e.box.w / E * (0.7 + rnd() * 0.8)), h: Math.max(8, e.box.h / E * (0.7 + rnd() * 0.8)), tx: rnd() * 10 - 5, ty: rnd() * 10 - 5 } }; }
          else if (kind === 'rotate') { name = 'element.rotate'; args = { id: e.id, deg: Math.round(rnd() * 3590) / 10 }; }
          else if (kind === 'flip') { name = 'element.flip'; args = { id: e.id, axis: pick(['h', 'v']) }; }
          else if (kind === 'style') { name = 'style.set'; args = { id: e.id, patch: pick([{ fill: { hex: '#A1B2C3' } }, { text: { color: '#00AA55' } }, { text: { size: 11 + Math.floor(rnd() * 20), b: rnd() < 0.5, i: rnd() < 0.5 } }, { text: { font: 'Cairo' } }, { line: { hex: '#CC0000' } }]) }; }
          else if (kind === 'dup') { name = 'element.duplicate'; args = { id: e.id }; }
          else if (kind === 'del') { name = 'element.delete'; args = { id: e.id }; }
          else if (kind === 'arr') { name = 'layer.arrange'; args = { id: e.id, to: pick(['front', 'back', 'forward', 'backward']) }; }
          else {
            if (e.origin === 'added' && e.kind === 'shape') { name = 'text.set'; args = { id: e.id, paras: ['Hello', 'مرحبا بالعالم ' + step, ''] }; }
            else {
              const sc = await SC.buildScene(parsed, sl.index, EF.sceneInputs(log.edits, sl.part)); await RS.resolveScene(sc); const se = sc.byId.get(e.id); if (!se || !se.text || se.tag !== 'sp' || se.kind !== 'shape' || e.origin !== 'file') continue;
              const paras = []; se.text.paras.forEach((p, pi) => { const ri = p.runs.findIndex((r) => !r.br); if (ri >= 0 && paras.length < 2 && rnd() < 0.7) paras.push({ p: pi, runs: [{ r: ri, text: p.runs[ri].text + ' ✓' + (rnd() < 0.5 ? ' عربي' : ' x<&>"') }] }); else if (ri < 0 && p.defRun && !paras.length) paras.push({ p: pi, runs: [], fill: 'new ' + step }); });
              if (!paras.length) continue; name = 'text.edit'; args = { id: e.id, draft: { paras } };
            }
          }
          const r = await log.execute(name, args); stat.cmds++; if (r.ok && r.changed) stat.applied[name] = (stat.applied[name] || 0) + 1;
        }
        stat.runs++; const r = await W.writePptx(parsed, log.edits, { approveReferences: true, keepRejected: true });
        if (r.ok) { stat.ok++; if (!r.identical) { const z = await zipOf(r); const names2 = Object.keys(z.files); if (!same(names2, Object.keys(parsed.zip.files))) bad.push(`${dk.n} seed ${seed}: entries differ`); } }
        else bad.push(`${dk.n} seed ${seed}: ${r.findings.filter((x) => x.level === 'error').slice(0, 2).map((x) => `${x.code}: ${String(x.message).slice(0, 160)} ${x.id || ''}`).join(' | ')}`);
      }
    }
    ok(stat.decks >= 40 && stat.runs >= stat.decks * Math.min(seeds, 2) * 0.9 && stat.ok === stat.runs, `seeded random edits: ${stat.ok} of ${stat.runs} exports valid and equivalent on ${stat.decks} decks (${stat.cmds} commands)`, bad.slice(0, 4));
    for (const k of ['element.move', 'element.resize', 'element.rotate', 'element.flip', 'text.edit', 'style.set', 'element.add', 'element.duplicate', 'element.delete', 'layer.arrange']) ok((stat.applied[k] || 0) > 0, `the random run applied ${k} at least once (${stat.applied[k] || 0})`);
    R.notes.push(`random battery: ${stat.ok}/${stat.runs} exports on ${stat.decks} decks, ${stat.cmds} commands; applied ${JSON.stringify(stat.applied)}`);
  }
  return R;
}
