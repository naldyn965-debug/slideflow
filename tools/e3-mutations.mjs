// E3 mutation run: breaks the E3 code in specific ways, one at a time, on a temporary copy of the project, and checks that tests/e3-writer.mjs notices. A mutant that is NOT caught means a test is missing (or the
// mutated line is defensive and cannot be reached from valid input: those carry a reason and are listed as `equivalent` / `defensive` in docs/PHASE-E3-WRITER-VALIDATION.md). The source files are never changed.
// Usage: node tools/e3-mutations.mjs [--only <number>] [--from <n> --to <m>] [--check]      (needs Playwright + Chromium: part E of the test is part of what kills mutants; the random edits run with ONE seed per deck here, ~40 s per mutant)
import { readFileSync, writeFileSync, readdirSync, cpSync, mkdtempSync, rmSync, symlinkSync, existsSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { spawnSync } from 'node:child_process';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
// [file, from (occurs exactly once), to, what, reason when the mutant cannot be killed (optional)]
const MUTANTS = [
  // xml.js
  ['js/export/xml.js', "const head = decl || '<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>';", "const head = '<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>';", 'a part loses its own XML declaration'],
  ['js/export/xml.js', "return `${bom ? '\\ufeff' : ''}${head}${sep}${body}`;", "return `${head}${sep}${body}`;", 'a part loses its byte order mark'],
  ['js/export/xml.js', "return `<${x.namespaceURI || ''}|${x.localName}${attrs.map(([k, v]) => ` ${k}=\"${esc(v)}\"`).join('')}>${inner}</>`;", "return `<${x.namespaceURI || ''}|${x.localName}>${inner}</>`;", 'canon ignores every attribute'],
  ['js/export/xml.js', "if (x.nodeType === 3 || x.nodeType === 4) return x.nodeValue;", "if (x.nodeType === 3 || x.nodeType === 4) return '';", 'canon ignores text'],
  ['js/export/xml.js', "return `<${x.namespaceURI || ''}|${x.localName}", "return `<${x.localName}", 'canon ignores namespaces'],
  ['js/export/xml.js', "if (skipBlank && isBlank(c)) continue;", "", 'canon counts white space between elements'],
  ['js/export/xml.js', "if (c.nodeType === 1 && opts.skip && opts.skip(c)) continue;", "", 'canon ignores the skip function'],
  ['js/export/xml.js', "|[\\ud800-\\udbff](?![\\udc00-\\udfff])|(?<![\\ud800-\\udbff])[\\udc00-\\udfff]/", "/", 'lone surrogates are accepted as XML text'],
  // ops.js
  ['js/export/ops.js', "o.setAttribute('x', String(emuPos(vals.x)));", "o.setAttribute('x', String(emuPos(vals.x) + 1));", 'a moved element is off by one EMU'],
  ['js/export/ops.js', "x.setAttribute('cx', String(emuSize(vals.w)));", "x.setAttribute('cx', String(emuSize(vals.h)));", 'the width is written from the height'],
  ['js/export/ops.js', "const n = Math.round((((deg % 360) + 360) % 360) * 60000); return n % 21600000; };", "const n = Math.round(deg * 60000); return n % 21600000; };", 'negative angles are not wrapped'],
  ['js/export/ops.js', "for (const [a, v] of [['flipH', vals.flipH], ['flipV', vals.flipV]]) { if (v) xf.setAttribute(a, '1'); else xf.removeAttribute(a); }", "for (const [a, v] of [['flipH', vals.flipH]]) { if (v) xf.setAttribute(a, '1'); else xf.removeAttribute(a); }", 'a vertical flip is not written'],
  ['js/export/ops.js', "if (r) xf.setAttribute('rot', String(r)); else xf.removeAttribute('rot');", "if (r) xf.setAttribute('rot', String(r));", 'an angle turned back to 0 keeps the old rot'],
  ['js/export/ops.js', "if (!xf) { xf = make(doc, NS_A, 'xfrm'); sp.insertBefore(xf, sp.firstChild); parts = { off: true, ext: true, rot: true }; } }", "if (!xf) { xf = make(doc, NS_A, 'xfrm'); sp.insertBefore(xf, sp.firstChild); } }", 'a new transform is not complete (a move of a placeholder writes no size)'],
  ['js/export/ops.js', "const sp = spPrOf(node); xf = kid(sp, 'xfrm');", "const sp = spPrOf(node); xf = kid(sp, 'xfrm'); if (!xf) { xf = make(doc, NS_A, 'xfrm'); sp.appendChild(xf); parts = { off: true, ext: true, rot: true }; }", 'a new transform goes to the end of spPr instead of the start'],
  ['js/export/ops.js', "if (tag === 'grpSp') throw new ExportError('not-writable', 'a group has no transform to write here');", "", 'a group transform can be written'],
  ['js/export/ops.js', "if (k > at) { parent.insertBefore(child, c); return child; }", "if (k < at) { parent.insertBefore(child, c); return child; }", 'children are inserted in the wrong schema place'],
  ['js/export/ops.js', "if (!rn || !t || t.textContent !== a.file) throw new ExportError('stale-text'", "if (!rn || !t) throw new ExportError('stale-text'", 'a text edit is written over text it was not made for', 'defensive: the writer checks the same thing against the resolved text before it calls this (see the direct test of applyTextEdits)'],
  ['js/export/ops.js', "if (hasIllegalXmlChar(a.eff)) throw new ExportError('illegal-char'", "if (false) throw new ExportError('illegal-char'", 'a control character reaches the XML'],
  ['js/export/ops.js', "for (const r of ep.runs) if (!r.br && !r.fill && r.src) { const a = acc.get(r.src.ci); if (a) a.eff += r.text; }", "for (const r of ep.runs) if (!r.br && !r.fill && r.src) { const a = acc.get(r.src.ci); if (a && !a.eff) a.eff += r.text; }", 'only the first segment of an edited run is written'],
  ['js/export/ops.js', "if (end) pn.insertBefore(r, end); else pn.appendChild(r);", "pn.appendChild(r);", 'text typed into an empty paragraph goes after its end properties'],
  ['js/export/ops.js', "if (st.color != null && !link) {", "if (st.color != null) {", 'a hyperlink run loses its own colour'],
  ['js/export/ops.js', "else { setRunProps(endParaOf(pn), st, false); n++;", "else { n++;", 'an empty paragraph gets no style'],
  ['js/export/ops.js', "for (const f of ['latin', 'ea', 'cs']) {", "for (const f of ['latin']) {", 'a font reaches the Latin face only (Arabic text keeps its own)'],
  ['js/export/ops.js', "const sp = spPrOf(node); for (const f of FILLS) for (const c of kids(sp, f)) sp.removeChild(c);", "const sp = spPrOf(node);", 'a new fill does not replace the old one'],
  ['js/export/ops.js', "for (const f of ['noFill', 'solidFill', 'gradFill', 'pattFill']) for (const c of kids(ln, f)) ln.removeChild(c);", "", 'a new outline colour does not replace the old one'],
  ['js/export/ops.js', "if (ext) tree.insertBefore(n, ext); else tree.appendChild(n);", "tree.appendChild(n);", 'new shapes go after the tree\'s extLst'],
  ['js/export/ops.js', "list.push(set.has(c) ? ordered[k++] : c);", "list.push(set.has(c) ? ordered[ordered.length - 1 - k++] : c);", 'a level is put in the reverse order'],
  ['js/export/ops.js', "if (c && xmlIds.has(c.getAttribute('id'))) { cnv.removeChild(c); n++; }", "if (c) { cnv.removeChild(c); n++; }", 'every connection of a connector is dropped, not only those naming a deleted shape'],
  // package.js
  ['js/export/package.js', "const meta = { date: f.date, comment: f.comment || undefined, createFolders: false };", "const meta = { comment: f.comment || undefined, createFolders: false };", 'entry dates are not carried over'],
  ['js/export/package.js', "const meta = { date: f.date, comment: f.comment || undefined, createFolders: false };", "const meta = { date: f.date, comment: f.comment || undefined };", 'folder entries are created for the parts'],
  ['js/export/package.js', "for (const n of replaced.keys()) if (!zip.files[n] || zip.files[n].dir) throw", "for (const n of []) if (!zip.files[n] || zip.files[n].dir) throw", 'a new entry can be added to the package'],
  ['js/export/package.js', "for (const name of names) {\n    const f = zip.files[name];", "for (const name of names.slice().reverse()) {\n    const f = zip.files[name];", 'entries are written in another order'],
  // writer.js
  ['js/export/writer.js', "if (dangling && !approve) err('needs-approval'", "if (false) err('needs-approval'", 'dangling references are exported without approval (ADR-8)'],
  ['js/export/writer.js', "const dangling = reference.connectors.filter((c) => !c.shared).length + reference.animations.filter((a) => !a.shared).length;", "const dangling = reference.connectors.filter((c) => !c.shared).length;", 'animations that name a deleted shape need no approval'],
  ['js/export/writer.js', "if ((mv && (mv.origin.x !== e.xfrm.x || mv.origin.y !== e.xfrm.y))", "if ((mv && false)", 'a move made for another position is written'],
  ['js/export/writer.js', "if (!n || n.localName !== e.tag || canon(n) !== canon(e.el)) {", "if (!n || n.localName !== e.tag) {", 'the scene-to-part mapping is not proved'],
  ['js/export/writer.js', "run.br || run.text !== r.was) err('stale-record'", "run.br || false) err('stale-record'", 'a text edit made for other text is written', 'defensive: ops.applyTextEdits refuses the same case (see the direct test)'],
  ['js/export/writer.js', "OPS.setXfrm(node, vals, own ? { off: !!fr, ext: !!rz, rot: !!ro } : { off: true, ext: true, rot: true });", "OPS.setXfrm(node, vals, { off: true, ext: true, rot: true });", 'a move also rewrites size and angle'],
  ['js/export/writer.js', "for (const r of delRecs) { const n = nodeOf.get(r.id); if (n) { OPS.removeNode(n); removed.add(r.id); } }", "for (const r of delRecs) { const n = nodeOf.get(r.id); if (n) { removed.add(r.id); } }", 'deleted elements stay in the part'],
  ['js/export/writer.js', "const k = OPS.dropConnections(n, goneXml);", "const k = 0;", 'a connector keeps a connection to a deleted shape'],
  ['js/export/writer.js', "OPS.insertShapes(tree, gen);", "", 'elements made in the preview are not written'],
  ['js/export/writer.js', "if (OPS.reorderChildren(container, nodes)) stats.reordered++;", "", 'stacking orders are not written'],
  ['js/export/writer.js', "const nn = node.cloneNode(true); nn.setAttribute('Id', cr.rid); rootR.appendChild(nn);", "const nn = node.cloneNode(true); rootR.appendChild(nn);", 'a copy\'s relationship keeps the id of its source (two relationships with one id)'],
  ['js/export/writer.js', "const nn = node.cloneNode(true); nn.setAttribute('Id', cr.rid); rootR.appendChild(nn); byId.set(cr.rid, nn); stats.relsAdded++;", "stats.relsAdded++;", 'the relationships of copies are not added'],
  ['js/export/writer.js', "if (reference.rels.length) add('info', 'orphaned-relationships'", "if (false) add('info', 'orphaned-relationships'", 'unused relationships are not reported'],
  ['js/export/writer.js', "if (inAlt(e)) add('warn', 'alternate-content'", "if (false) add('warn', 'alternate-content'", 'an edit inside alternate content gives no warning'],
  ['js/export/writer.js', "for (const p of parts.keys()) if (!slideIndex.has(p)) findings.push(", "for (const p of []) if (!slideIndex.has(p)) findings.push(", 'edits for a part that is not a slide are accepted'],
  ['js/export/writer.js', "if (findings.some((f) => f.level === 'error')) { result.parts.changed = []; result.slides = []; return result; }", "if (false) { return result; }", 'a refusal on one slide still produces a package of the others'],
  ['js/export/writer.js', "if (!result.validation.ok) { if (opts.keepRejected) result.rejected = bytes; return result; }", "if (false) { return result; }", 'a package that failed validation is handed out'],
  ['js/export/writer.js', "const outsideA = canon(doc.documentElement, { skip: (c) => c === tree });", "const outsideA = canon(scene.doc.documentElement, { skip: (c) => c === origTree });", 'the part outside the shape tree is not compared', 'defensive: no valid edit changes anything outside the shape tree, so the proof cannot be made to fail from input'],
  ['js/export/writer.js', "if (canon(n, { skip }) !== canon(e.el, { skip })) bad.push(", "if (false) bad.push(", 'the "nothing else changed" proof of each element is switched off', 'defensive: it fires only if an op changes more than its record says; no input does that'],
  ['js/export/writer.js', "if (countShapes(tree) !== survivors.length + slideEls.filter(isAdded).length) bad.push(", "if (false) bad.push(", 'the element count proof is switched off', 'defensive: see the proof above'],
  ['js/export/writer.js', "if (canon(again.doc.documentElement) !== canon(doc.documentElement)) {", "if (false) {", 'the serialised part is not parsed back and compared', 'defensive: the serializer of the browser does not lose content'],
  ['js/export/writer.js', "if (edits.version !== version0 || Object.keys(parsed.zip.files).join('\\n') !== names0) return fail(", "if (false) return fail(", 'a change of the original during writing is not noticed', 'defensive: nothing in the writer changes them'],
  // validate.js
  ['js/export/validate.js', "const EMU_TOL = 1.5; const BOX_TOL = 30;", "const EMU_TOL = 1.5; const BOX_TOL = 3000;", 'the comparison accepts a shift of 3000 EMU'],
  ['js/export/validate.js', "if (JSON.stringify(seqA) !== JSON.stringify(seqB)) d(s.index, null, 'stacking-order', seqA, seqB);", "", 'a different stacking order is not a difference'],
  ['js/export/validate.js', "if (a.edited && a.edited.text && JSON.stringify(normText(a.text, true)) === JSON.stringify(normText(b.text, true)))", "if (JSON.stringify(normText(a.text, true)) === JSON.stringify(normText(b.text, true)))", 'a font difference is explained away on text nobody edited'],
  ['js/export/validate.js', "chars.push(loose ? noFont : full);", "chars.push(loose ? '' : full);", 'the explained comparison ignores everything about the characters'],
  ['js/export/validate.js', "for (const id of m.missing) d(null, id, 'element-missing', 'present', 'absent');", "", 'a lost element is not a difference'],
  ['js/export/validate.js', "for (const id of m.appeared) d(null, id, 'element-appeared', 'absent', 'present');", "", 'an invented element is not a difference'],
  ['js/export/validate.js', "if (x.length === y.length && (await sha256(x)) === (await sha256(y))) continue;", "if (x.length === y.length) continue;", 'an untouched part is compared by length only'],
  ['js/export/validate.js', "check('content-types-unchanged', !replaced.has('[Content_Types].xml'),", "check('content-types-unchanged', true,", 'a rewritten [Content_Types].xml is accepted'],
  ['js/export/validate.js', "if (have) for (const rid of ridsUsed(p.doc)) if (!have.has(rid)) {", "if (false) for (const rid of ridsUsed(p.doc)) if (!have.has(rid)) {", 'a reference to a missing relationship is accepted'],
  ['js/export/validate.js', "const before = idsOf(origDoc); for (const k of idsOf(p.doc)) if (!before.has(k)) {", "const before = idsOf(origDoc); for (const k of []) if (!before.has(k)) {", 'a shape id used twice is accepted'],
  ['js/export/validate.js', "check('xml-wellformed', xmlOk,", "check('xml-wellformed', true,", 'XML that does not parse is accepted'],
  ['js/export/validate.js', "if (!a.idIssue && !b.idIssue && a.support !== b.support) {", "if (false) {", 'a changed support level is not a difference'],
  ['js/export/validate.js', "check('changed-parts-expected', JSON.stringify(differ.slice().sort())", "check('changed-parts-expected', true || JSON.stringify(differ.slice().sort())", 'a part that changed without being planned is accepted'],
  // safe.js
  ['js/export/safe.js', "if ((await sha256(await adapter.get(key))) !== sha) throw new Error('the stored bytes are not the bytes written');", "", 'stored bytes are not compared with what was written'],
  ['js/export/safe.js', "if (c.equivalent !== true || c.intact !== true) return", "if (c.equivalent !== true && c.intact !== true) return", 'a version is promoted with only one of the two checks'],
  ['js/export/safe.js', "if (actor === 'ai') return { ok: false, reason: 'ai-cannot-delete'", "if (false) return { ok: false, reason: 'ai-cannot-delete'", 'an AI operation can delete a version'],
  ['js/export/safe.js', "if (id === ix.current) return { ok: false, reason: 'protected'", "if (false) return { ok: false, reason: 'protected'", 'the last recoverable version can be deleted'],
  ['js/export/safe.js', "if (id === 'original' || (ix.original && ix.original.id === id)) return", "if (false) return", 'the original can be deleted'],
  ['js/export/safe.js', "} catch (e) { await adapter.delete(key).catch(() => {}); return { ok: false, reason: 'store-failed'", "} catch (e) { return { ok: false, reason: 'store-failed'", 'a failed promotion leaves its bytes in the store'],
  ['js/export/safe.js', "const protectedIds = new Set([cur.current, ...cur.versions.slice(-2).map((v) => v.id)]);", "const protectedIds = new Set();", 'pruning may remove the last recoverable version', 'equivalent: pruning only drops versions older than the newest `keep` (keep >= 2 is enforced), so the last recoverable version and the one before it are outside the slice anyway; the protection set is defence in depth'],
  ['js/export/safe.js', "return ix.original.sha256 === sha ? { ok: true, id: ix.original.id, existed: true } : { ok: false, reason: 'original-exists'", "return { ok: true, id: ix.original.id, existed: true }; void { ok: false, reason: 'original-exists'", 'another file is accepted as the original'],
  ['js/export/safe.js', "const run = queue.then(fn, fn); queue = run.catch(() => {}); return run;", "const run = fn(); return run;", 'store calls are not serialised'],
  ['js/export/safe.js', "const equivalent = names['effective-equivalence'] === true && !!w.equivalence && w.equivalence.ok === true;", "const equivalent = true;", 'promotion does not need the effective-scene comparison'],
  ['js/export/safe.js', "if (promote && !store.original()) {", "if (false) {", 'a version is promoted without an original to go back to'],
  ['js/export/safe.js', "async put(key, bytes) { if (data.has(key)) throw new Error(`exists: ${key}`);", "async put(key, bytes) {", 'the memory adapter overwrites a key'],
  // invisible damage by an op: only the writer's own proofs (nothing but the records changed) can see it, the effective-state comparison cannot
  ['js/export/ops.js', "const sp = spPrOf(node); for (const f of FILLS) for (const c of kids(sp, f)) sp.removeChild(c);", "const sp = spPrOf(node); sp.setAttribute('stray', '1'); for (const f of FILLS) for (const c of kids(sp, f)) sp.removeChild(c);", 'a fill edit leaves a stray attribute on the shape properties (proof of the element)'],
  ['js/export/ops.js', "const frame = tag === 'graphicFrame' || tag === 'contentPart';", "const frame = tag === 'graphicFrame' || tag === 'contentPart'; node.setAttribute('stray', '1');", 'a move leaves a stray attribute on the element (proof of the element)'],
  ['js/export/ops.js', "const ext = kids(tree, 'extLst')[0] || null;", "const ext = kids(tree, 'extLst')[0] || null; tree.ownerDocument.documentElement.setAttribute('stray', '1');", 'adding shapes changes the root of the slide (proof of the part outside the tree)'],
  ['js/export/ops.js', "t.textContent = a.eff; runs++;", "t.textContent = a.eff; runs++; rn.setAttribute('stray', '1');", 'a text edit leaves a stray attribute on the run (proof of the element)'],
  ['js/export/ops.js', "export function removeNode(node) { if (node && node.parentNode) node.parentNode.removeChild(node); }", "export function removeNode(node) { if (node && node.parentNode) { const nx = node.nextElementSibling; node.parentNode.removeChild(node); if (nx && nx.localName === 'cxnSp') nx.parentNode.removeChild(nx); } }", 'deleting a shape also deletes the connector after it (proof of the element count)'],
];

const arg = (k) => (process.argv.includes(k) ? Number(process.argv[process.argv.indexOf(k) + 1]) : null);
const only = arg('--only'); const lo = arg('--from') || 1; const hi = arg('--to') || MUTANTS.length;
const check = process.argv.includes('--check'); // only look whether each mutation applies exactly once
const tmp = mkdtempSync(path.join(tmpdir(), 'e3-mut-')); const results = [];
const copy = () => { const d = mkdtempSync(path.join(tmp, 'm-')); for (const f of readdirSync(ROOT)) if (!['node_modules', '.git', '.github'].includes(f)) cpSync(path.join(ROOT, f), path.join(d, f), { recursive: true }); if (existsSync(path.join(ROOT, 'node_modules'))) symlinkSync(path.join(ROOT, 'node_modules'), path.join(d, 'node_modules')); return d; };
const env = { ...process.env, SF_NOSTATIC: '1', E3_SEEDS: '1' };
if (check) { let bad = 0; MUTANTS.forEach(([file, from], i) => { const n = readFileSync(path.join(ROOT, file), 'utf8').split(from).length - 1; if (n !== 1) { bad++; console.log(`  ${String(i + 1).padStart(2)}  applies ${n} times: ${MUTANTS[i][3]}`); } }); console.log(`${MUTANTS.length} mutants, ${bad} that do not apply exactly once`); process.exit(bad ? 1 : 0); }
const base = process.argv.includes('--skip-base') ? null : spawnSync('node', ['tests/e3-writer.mjs'], { cwd: ROOT, env, encoding: 'utf8' });
if (process.argv.includes('--skip-base')) console.log('(baseline run skipped)'); else if (base.status !== 0) { console.log('the unmutated tree does not pass; nothing to mutate:\n' + base.stdout.split('\n').slice(-6).join('\n')); process.exit(2); }
if (base) console.log(`unmutated tree: ${base.stdout.trim().split('\n').pop()}`);
MUTANTS.forEach(([file, from, to, what, equivalent], i) => {
  if (only !== null && only !== i + 1) return;
  if (i + 1 < lo || i + 1 > hi) return;
  const d = copy(); const f = path.join(d, file); const t = readFileSync(f, 'utf8'); const n = t.split(from).length - 1;
  if (n !== 1) { results.push({ i: i + 1, what, status: `NOT APPLICABLE (the text occurs ${n} times)` }); console.log(`  ${String(i + 1).padStart(2)}  n/a   ${what}`); rmSync(d, { recursive: true, force: true }); return; }
  writeFileSync(f, t.replace(from, () => to));
  const r = spawnSync('node', ['tests/e3-writer.mjs'], { cwd: d, env, encoding: 'utf8', timeout: 240000 });
  const caught = r.status !== 0; const first = (r.stdout.split('\n').find((l) => l.startsWith('FAIL')) || (r.stderr || '').split('\n')[0] || '').slice(0, 110);
  const status = caught ? 'killed' : equivalent ? 'equivalent' : 'SURVIVED'; results.push({ i: i + 1, what, status }); console.log(`  ${String(i + 1).padStart(2)}  ${caught ? 'killed  ' : equivalent ? 'equivalent' : 'SURVIVED'} ${what}${caught ? '   <- ' + first : equivalent ? `   (${equivalent})` : ''}`);
  rmSync(d, { recursive: true, force: true });
});
rmSync(tmp, { recursive: true, force: true });
const killed = results.filter((r) => r.status === 'killed').length; const surv = results.filter((r) => r.status === 'SURVIVED'); const na = results.filter((r) => r.status.startsWith('NOT')); const eqv = results.filter((r) => r.status === 'equivalent').length;
console.log(`\n${results.length} mutants: ${killed} killed, ${surv.length} survived, ${eqv} equivalent (documented), ${na.length} not applicable`);
process.exit(surv.length || na.length ? 1 : 0);
