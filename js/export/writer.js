// E3 export: the PPTX writer (ADR-1 / ADR-3 in code).
//
//   const r = await writePptx(parsed, edits?, opts?)
//     -> { ok, bytes, size, sha256, identical, parts: { changed, unchanged, total }, slides: [...], findings: [...], referenceReport, validation, equivalence }
//
// WHAT IT DOES. It takes the deck as it was opened (`parsed`: the untouched file) and the committed edits (`edits`: the edit-state, whose records ARE the authoritative state of E1 / E2: moves, resizes, rotations, text, style,
// elements made in the preview, deletions, stacking orders) and produces a NEW .pptx in which the edits are written into the OOXML, and nothing else is different:
//   - Only the slide parts that an edit touches are rewritten (and the relationships part of a slide that got a copy of an element with pictures). Every other entry of the package, [Content_Types].xml, the masters, layouts,
//     themes, media, charts, tables' parts, embeddings, notes, unknown parts and their relationships, is carried over with exactly the bytes it had.
//   - Inside a rewritten slide the writer works on a fresh copy of the part's DOM and changes only what a record says: an element's <a:off> / <a:ext> / rot / flips, the <a:t> of an edited run, the run properties of a style edit,
//     a solid fill or outline colour, a deleted element's node, the order of a level, the elements made in the preview (appended). Every other element, attribute and text of the slide, including everything the editor does not
//     understand (unsupported elements, alternate content, timing, extension lists), is the file's own. Before anything is serialised the writer PROVES that (canonical comparison with the untouched DOM of the scene).
//   - The original (`parsed`, its zip, its parsed documents, the edit-state) is only read. It is never changed.
//   - Anything that cannot be written exactly is refused with a finding (code, message, element id) and NOTHING is produced: there is no partial result.
// The result is then validated as a package (js/export/validate.js): archive integrity, every original entry present, unchanged entries byte-identical, XML well formed, relationships resolve, ids unique, and the effective
// scene of the exported file equals the effective scene of the edits (re-import), element by element (ADR-3). `ok` is true only when all of that holds.
//
// WHAT IT DOES NOT DO. No UI, no storage (see js/export/safe.js), no new parts or media (a copy of a picture reuses the media part), nothing for E4.
import { buildScene } from '../model/scene.js';
import { resolveScene } from '../model/resolve.js';
import { sceneInputs } from '../model/effective.js';
import { editStateOf } from '../model/edit-state.js';
import { siblingsOf, resolveOrder } from '../model/native-layers.js';
import { referenceReport } from '../model/native-delete.js';
import { addedElement } from '../model/textbox.js';
import { desc, kid } from '../pptx/parser.js';
import { parseXml, serializeXml, canon } from './xml.js';
import * as OPS from './ops.js';
import { assemble, relsPartOf, resolveTarget, sha256 } from './package.js';
import { validateExport } from './validate.js';

export const WRITER_VERSION = 1;
const SLOTS = ['moves', 'resizes', 'texts', 'styles', 'added', 'deleted', 'stacks', 'rotations'];
const SHAPE_TAGS = new Set(['sp', 'pic', 'cxnSp', 'grpSp', 'graphicFrame', 'contentPart', 'AlternateContent']);
const FILL_TAGS = new Set(['noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill']);
const NS_A = OPS.NS_A;

const nav = (root, path) => { let n = root; for (const k of path) { n = n && n.children[k]; if (!n) return null; } return n; };
const countShapes = (n) => { let c = 0; for (const k of n.children) { if (OPS.SHAPE_SKIP.has(k.localName)) continue; c++; if (k.localName === 'grpSp') c += countShapes(k); else if (k.localName === 'AlternateContent') for (const b of k.children) c += countShapes(b); } return c; };

/** The parts an edit touches: Map(part -> number of records), or findings for records with no part. */
export function touchedParts(content) {
  const parts = new Map(); const bad = [];
  for (const slot of SLOTS) for (const [key, rec] of content[slot]) { if (!rec || typeof rec.part !== 'string' || !rec.part) { bad.push({ slot, key }); continue; } parts.set(rec.part, (parts.get(rec.part) || 0) + 1); }
  return { parts, bad };
}

/** One slide: returns { part, text, relsPart, relsText, touched, stats, findings, reference }. `findings` holds errors: when there is one, nothing of this slide may be written. */
async function writeSlide(parsed, edits, index, approve) {
  const ps = parsed.slides[index]; const part = ps.part; const zip = parsed.zip; const findings = [];
  const add = (level, code, message, extra = {}) => findings.push({ level, code, message, part, ...extra });
  const err = (code, message, extra) => add('error', code, message, extra);
  const scene = await buildScene(parsed, index, sceneInputs(edits, part)); await resolveScene(scene);
  const beforeOriginal = canon(scene.doc.documentElement);
  const raw = await zip.file(part).async('string');
  const { doc, decl, bom, sep } = parseXml(raw);
  const tree = desc(doc, 'spTree')[0]; const origTree = desc(scene.doc, 'spTree')[0];
  if (!tree || !origTree) { err('no-sptree', 'the slide has no shape tree'); return { part, findings }; }

  const addedRecs = edits.addedFor(part);
  let gen; try { gen = addedRecs.map((rec) => addedElement(doc, rec)); } catch (e) { err('bad-added', `an element made in the preview cannot be written: ${e.message}`); return { part, findings }; }
  const slideEls = scene.all.filter((e) => e.origin === 'slide');
  const isAdded = (e) => { for (let n = e; n; n = n.parentId ? scene.byId.get(n.parentId) : null) if (n.added) return true; return false; };

  // ---- 1. every element of the scene -> its node in this copy (proved against the scene's own XML) ----
  const nodeOf = new Map();
  for (const e of slideEls) {
    const added = isAdded(e); let n = null;
    if (added) { const [k, ...rest] = e.path; n = gen[k] ? nav(gen[k], rest) : null; } else n = nav(tree, e.path);
    if (!n || n.localName !== e.tag || canon(n) !== canon(e.el)) { err('map-mismatch', 'an element of the scene is not where the scene says it is in the part', { id: e.id }); continue; }
    nodeOf.set(e.id, n);
  }
  if (findings.length) return { part, findings };

  // ---- 2. the records of this slide ----
  const snap = edits.contentSnapshot(); const mine = (slot) => snap[slot].filter(([, r]) => r.part === part);
  const editIds = new Set(); for (const slot of ['moves', 'resizes', 'rotations', 'texts', 'styles']) for (const [k] of mine(slot)) editIds.add(k);
  const delRecs = edits.deletedFor(part); const gone = new Set(delRecs.map((r) => r.id));
  for (const id of [...editIds, ...gone]) { const e = scene.byId.get(id); if (!e || e.origin !== 'slide') err('unknown-element', 'a record names an element that is not on this slide', { id }); }
  for (const [k, r] of mine('stacks')) if (r.parentId != null && !scene.byId.get(r.parentId)) err('unknown-element', 'a stacking order names a group that is not on this slide', { id: r.parentId, key: k });
  if (findings.length) return { part, findings };

  // ---- 3. what a deletion leaves dangling (ADR-8): needs approval ----
  const reference = referenceReport(scene, gone);
  const dangling = reference.connectors.filter((c) => !c.shared).length + reference.animations.filter((a) => !a.shared).length;
  if (dangling && !approve) err('needs-approval', `deleting elements leaves ${reference.connectors.length} connector end(s) and ${reference.animations.length} animation target(s) pointing at them; approve the references to export`, { reference });
  if (reference.rels.length) add('info', 'orphaned-relationships', `${reference.rels.length} relationship(s) are no longer used by any element of the slide; they are kept in the package (nothing is deleted)`, { rels: reference.rels.map((r) => r.rid) });
  if (findings.some((f) => f.level === 'error')) return { part, findings, reference };

  // ---- 4. content edits, on the nodes found in step 1 (before anything moves in the tree) ----
  const touched = new Map(); const T = (id) => { let t = touched.get(id); if (!t) { t = {}; touched.set(id, t); } return t; };
  const had = new Map(); for (const id of editIds) { const n = nodeOf.get(id); if (n) { const sp = kid(n, 'spPr'); had.set(id, { spPr: !!sp, ln: !!(sp && kid(sp, 'ln')) }); } }
  const stats = { moved: 0, resized: 0, rotated: 0, texts: 0, styled: 0, deleted: 0, added: addedRecs.length, reordered: 0, relsAdded: 0, connectionsDropped: 0 };
  const inAlt = (e) => { for (let n = e; n; n = n.parentId ? scene.byId.get(n.parentId) : null) if (n.kind === 'alt') return true; return false; };
  try {
    for (const id of editIds) {
      const e = scene.byId.get(id); const node = nodeOf.get(id);
      if (e.deleted) { err('record-for-deleted', 'an edit is kept for a deleted element', { id }); continue; }
      const mv = edits.get(id); const rz = edits.getResize(id); const ro = edits.getRotation(id); const fr = edits.frame(id);
      if (mv || rz || ro) {
        if (!e.xfrm || !e.world) { err('not-writable', 'the element has no position in the file; it cannot be moved, resized or turned', { id }); continue; }
        if ((mv && (mv.origin.x !== e.xfrm.x || mv.origin.y !== e.xfrm.y)) || (rz && (rz.origin.w !== e.xfrm.w || rz.origin.h !== e.xfrm.h || rz.origin.x !== e.xfrm.x || rz.origin.y !== e.xfrm.y))) { err('stale-record', 'the move or resize was made for another position of the element than the file has', { id }); continue; }
        const own = e.posSource === 'own';
        const vals = { x: fr ? fr.x : e.xfrm.x, y: fr ? fr.y : e.xfrm.y, w: fr && fr.w != null ? fr.w : e.xfrm.w, h: fr && fr.h != null ? fr.h : e.xfrm.h, rot: e.xfrm.rot || 0, flipH: !!e.xfrm.flipH, flipV: !!e.xfrm.flipV };
        OPS.setXfrm(node, vals, own ? { off: !!fr, ext: !!rz, rot: !!ro } : { off: true, ext: true, rot: true });
        Object.assign(T(id), { xfrm: true }); if (mv) stats.moved++; if (rz) stats.resized++; if (ro) stats.rotated++;
      }
      const tx = edits.getText(id); const st = edits.getStyle(id); let filled = new Map();
      if (tx) {
        if (!e.text) { err('not-writable', 'the element has no text to edit', { id }); continue; }
        for (const pr of tx.paras) for (const r of pr.runs) { const run = e.text.paras[pr.p] && e.text.paras[pr.p].runs[r.r]; if (!run || run.br || run.text !== r.was) err('stale-record', 'the text edit was made for other text than the file has', { id }); }
        if (findings.some((f) => f.level === 'error')) continue;
        const res = OPS.applyTextEdits(node, e.text, edits.effectiveText(e)); filled = res.filled; Object.assign(T(id), { text: true, filled: filled.size > 0 }); stats.texts++;
      }
      if (st) {
        if (st.text) { if (!e.text) { err('not-writable', 'the element has no text to style', { id }); continue; } OPS.applyTextStyle(node, e.text, st.text, filled); Object.assign(T(id), { textStyle: true }); }
        if (st.fill) { OPS.applyFill(node, st.fill.hex); Object.assign(T(id), { fill: true }); }
        if (st.line) { OPS.applyLine(node, st.line.hex); Object.assign(T(id), { line: true }); }
        stats.styled++;
      }
      if (inAlt(e)) add('warn', 'alternate-content', 'the element is inside mc:AlternateContent: the edit is written to the branch that is drawn here; the other branch of the file is unchanged', { id });
    }
  } catch (e) { if (e instanceof OPS.ExportError) err(e.code, e.message, { id: e.id }); else throw e; }
  if (findings.some((f) => f.level === 'error')) return { part, findings, reference };

  // ---- 5. deletions (and the connections of kept connectors that named a deleted shape: PowerPoint drops them too) ----
  const removed = new Set();
  for (const r of delRecs) { const n = nodeOf.get(r.id); if (n) { OPS.removeNode(n); removed.add(r.id); } }
  stats.deleted = delRecs.filter((r) => r.role !== 'descendant').length;
  if (dangling) {
    const goneXml = new Set(slideEls.filter((e) => gone.has(e.id) && e.xmlId != null && !reference.connectors.some((c) => c.xmlId === e.xmlId && c.shared)).map((e) => String(e.xmlId)));
    for (const c of reference.connectors) { if (c.shared) continue; const n = nodeOf.get(c.connector); if (n) { const k = OPS.dropConnections(n, goneXml); if (k) { stats.connectionsDropped += k; Object.assign(T(c.connector), { conn: true }); } } }
    if (reference.animations.length) add('warn', 'dangling-animation', `${reference.animations.length} animation target(s) name a deleted element; they are left as the file has them (PowerPoint may repair or ignore them: not tested)`, { animations: reference.animations });
  }

  // ---- 6. the elements made in the preview, then the stacking orders ----
  OPS.insertShapes(tree, gen);
  try {
    for (const rec of edits.stacksFor(part)) {
      const container = rec.parentId == null ? tree : nodeOf.get(rec.parentId);
      const base = siblingsOf(scene, rec.parentId);
      if (!container || !base) { err('bad-stack', 'a stacking order does not fit the tree of the slide', { id: rec.parentId }); continue; }
      const nodes = resolveOrder(rec.order, base).map((id) => nodeOf.get(id)).filter((n) => n && n.parentNode === container);
      if (nodes.length !== OPS.shapeChildren(container).length) { err('bad-stack', 'a stacking order does not cover the elements of its level', { id: rec.parentId }); continue; }
      if (OPS.reorderChildren(container, nodes)) stats.reordered++;
    }
  } catch (e) { if (e instanceof OPS.ExportError) err(e.code, e.message); else throw e; }
  if (findings.some((f) => f.level === 'error')) return { part, findings, reference };

  // ---- 7. PROOF: nothing but what the records say changed ----
  const bad = [];
  const outsideA = canon(doc.documentElement, { skip: (c) => c === tree }); const outsideB = canon(scene.doc.documentElement, { skip: (c) => c === origTree });
  if (outsideA !== outsideB) bad.push('the part outside its shape tree changed');
  const level = (t) => [...t.children].filter((c) => OPS.SHAPE_SKIP.has(c.localName)).map((c) => canon(c)).join('|');
  if (level(tree) !== level(origTree)) bad.push('the properties of the shape tree changed');
  const survivors = slideEls.filter((e) => !isAdded(e) && !removed.has(e.id) && tree.contains(nodeOf.get(e.id)));
  if (countShapes(tree) !== survivors.length + slideEls.filter(isAdded).length) bad.push('the number of elements does not add up (an element was lost or invented)');
  const shapeSkip = (c) => SHAPE_TAGS.has(c.localName);
  for (const e of survivors) {
    const n = nodeOf.get(e.id); const t = touched.get(e.id) || {}; const h = had.get(e.id) || { spPr: true, ln: true };
    const container = e.kind === 'group' || e.kind === 'alt';
    const skip = (c) => {
      if (container && shapeSkip(c)) return true;
      const pn = c.parentNode ? c.parentNode.localName : '';
      if (t.xfrm && c.localName === 'xfrm' && (pn === 'spPr' || pn === 'graphicFrame' || pn === 'contentPart')) return true;
      if (t.filled && c.localName === 'txBody') return true;
      if (t.text && c.localName === 't') return true;
      if (t.textStyle && (c.localName === 'rPr' || c.localName === 'endParaRPr')) return true;
      if (!h.spPr && c.localName === 'spPr') return true;
      if (t.fill && pn === 'spPr' && FILL_TAGS.has(c.localName)) return true;
      if (t.line && c.localName === 'ln' && pn === 'spPr' && !h.ln) return true;
      if (t.line && pn === 'ln' && ['noFill', 'solidFill', 'gradFill', 'pattFill'].includes(c.localName)) return true;
      if (t.conn && (c.localName === 'stCxn' || c.localName === 'endCxn')) return true;
      return false;
    };
    if (canon(n, { skip }) !== canon(e.el, { skip })) bad.push(`element ${e.id} changed beyond its edits`);
  }
  if (bad.length) { for (const b of bad) err('preservation', b); return { part, findings, reference }; }

  // ---- 8. the part, and the relationships of the copies of original elements ----
  const text = serializeXml(doc, decl, bom, sep);
  let again; try { again = parseXml(text); } catch { err('serialization', 'the written part does not parse again'); return { part, findings, reference }; }
  if (canon(again.doc.documentElement) !== canon(doc.documentElement)) { err('serialization', 'the written part is not what was built'); return { part, findings, reference }; }
  if (canon(scene.doc.documentElement) !== beforeOriginal) { err('original-modified', 'the original document of the slide changed while it was written'); return { part, findings, reference }; }

  let relsPart = null; let relsText = null;
  const cloneRels = addedRecs.flatMap((r) => r.rels || []);
  if (cloneRels.length) {
    relsPart = relsPartOf(part); const rf = zip.file(relsPart);
    if (!rf) { err('no-rels', 'the slide has no relationships part to add the relationships of its copies to'); return { part, findings, reference }; }
    const R = parseXml(await rf.async('string')); const rootR = R.doc.documentElement;
    const byId = new Map([...rootR.children].filter((n) => n.localName === 'Relationship').map((n) => [n.getAttribute('Id'), n]));
    const copies = new Map(cloneRels.map((x) => [x.rid, x]));
    for (const cr of cloneRels) {
      if (byId.has(cr.rid)) { err('rid-collision', `relationship id ${cr.rid} is already in the file`, { rid: cr.rid }); continue; }
      let src = cr; let node = null;
      for (let g = 0; src && g < 64 && !node; g++) { node = byId.get(src.from); if (!node) src = copies.get(src.from); }
      if (!node) { err('no-source-relationship', `the relationship ${cr.from} a copy was made from is not in the file`, { rid: cr.rid }); continue; }
      const ext = node.getAttribute('TargetMode') === 'External';
      if (!!cr.external !== ext || (!ext && resolveTarget(part, node.getAttribute('Target') || '') !== cr.target)) { err('relationship-mismatch', `the relationship ${cr.rid} of a copy does not point where its source does`, { rid: cr.rid }); continue; }
      const nn = node.cloneNode(true); nn.setAttribute('Id', cr.rid); rootR.appendChild(nn); byId.set(cr.rid, nn); stats.relsAdded++;
    }
    if (findings.some((f) => f.level === 'error')) return { part, findings, reference };
    relsText = serializeXml(R.doc, R.decl, R.bom, R.sep);
  }
  const touchedIds = [...new Set([...touched.keys(), ...removed, ...slideEls.filter(isAdded).map((e) => e.id)])];
  return { part, text, relsPart, relsText, touchedIds, stats, findings, reference, level: 'ok' };
}

/**
 * Write the deck with its edits as a new .pptx.
 *   parsed   the object parsePptx returned (the original; never changed)
 *   edits    the edit-state to write (default: the deck's own, editStateOf(parsed))
 *   opts     { approveReferences: false  (ADR-8: deleting elements that connectors or animations name needs approval),
 *              verify: true  (re-import the result and compare effective scenes: ADR-3), dryRun: false (plan only: which parts would change, nothing assembled),
 *              keepRejected: false  (hand back the bytes of a result that failed validation, for diagnosis; they are never `bytes`) }
 */
export async function writePptx(parsed, edits = editStateOf(parsed), opts = {}) {
  const findings = []; const result = { ok: false, bytes: null, size: 0, sha256: null, identical: false, parts: { changed: [], unchanged: 0, total: 0 }, slides: [], findings, referenceReport: { connectors: [], animations: [], rels: [] }, validation: null, equivalence: null, writer: WRITER_VERSION };
  const fail = (code, message, extra) => { findings.push({ level: 'error', code, message, ...extra }); return result; };
  if (!parsed || !parsed.zip || !Array.isArray(parsed.slides)) return fail('no-deck', 'nothing to write: not a parsed deck');
  const version0 = edits.version; const names0 = Object.keys(parsed.zip.files).join('\n');
  const content = edits.contentSnapshot(); const { parts, bad } = touchedParts(content);
  for (const b of bad) findings.push({ level: 'error', code: 'record-without-part', message: `a record of ${b.slot} has no slide part`, id: b.key });
  const slideIndex = new Map(parsed.slides.map((s, i) => [s.part, i]));
  for (const p of parts.keys()) if (!slideIndex.has(p)) findings.push({ level: 'error', code: 'unknown-part', message: `edits are kept for ${p}, which is not a slide of this deck`, part: p });
  if (findings.length) return result;

  const replaced = new Map(); const approve = !!opts.approveReferences;
  for (const part of [...parts.keys()].sort((a, b) => slideIndex.get(a) - slideIndex.get(b))) {
    let r; try { r = await writeSlide(parsed, edits, slideIndex.get(part), approve); } catch (e) { findings.push({ level: 'error', code: 'writer-crash', message: `${part}: ${e && e.message}`, part }); return result; }
    findings.push(...r.findings);
    for (const k of ['connectors', 'animations', 'rels']) if (r.reference) result.referenceReport[k].push(...r.reference[k]);
    if (r.findings.some((f) => f.level === 'error')) continue;
    replaced.set(r.part, r.text); if (r.relsPart) replaced.set(r.relsPart, r.relsText);
    result.slides.push({ part: r.part, index: slideIndex.get(r.part), touchedIds: r.touchedIds, stats: r.stats, relsPart: r.relsPart });
  }
  result.parts.changed = [...replaced.keys()]; result.parts.total = Object.keys(parsed.zip.files).filter((n) => !parsed.zip.files[n].dir).length; result.parts.unchanged = result.parts.total - replaced.size;
  if (findings.some((f) => f.level === 'error')) { result.parts.changed = []; result.slides = []; return result; }
  result.identical = replaced.size === 0;
  if (opts.dryRun) { result.ok = true; return result; }

  let bytes;
  try { bytes = await assemble(parsed.zip, replaced, opts); } catch (e) { return fail('assemble', `the package could not be assembled: ${e && e.message}`); }
  result.validation = await validateExport({ parsed, edits, bytes, replaced, slides: result.slides, verify: opts.verify !== false });
  result.equivalence = result.validation.equivalence || null;
  for (const f of result.validation.findings) findings.push(f);
  if (edits.version !== version0 || Object.keys(parsed.zip.files).join('\n') !== names0) return fail('original-modified', 'the original deck or its edit-state changed while it was written');
  if (!result.validation.ok) { if (opts.keepRejected) result.rejected = bytes; return result; }
  result.ok = true; result.bytes = bytes; result.size = bytes.length; result.sha256 = await sha256(bytes);
  return result;
}
