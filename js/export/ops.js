// E3 export: the DOM operations of the writer. Each one changes ONE thing of ONE node, as narrowly as the schema allows, and leaves every other attribute, child and text of the node exactly as the file has it.
// They work on the writer's own copy of a part (a fresh parse of the bytes in the package), never on the document the scene model reads. Nothing here reads the edit-state or the scene: callers pass plain values.
//   setXfrm(node, vals)                 off / ext / rotation / flips of a shape, picture, connector or graphic frame (creates the <a:xfrm> when the element inherits its place)
//   applyTextEdits(node, fileText, effText)        writes the changed run texts (and the text typed into an empty paragraph) of a text shape
//   applyTextStyle(node, fileText, st, extraRuns)  colour / size / font / bold / italic on every run (and the paragraph-end properties of an empty paragraph)
//   applyFill(node, hex), applyLine(node, hex)     a solid fill / the colour of an existing solid outline
//   removeNode(node), reorderChildren(container, ordered), insertShapes(tree, nodes), dropConnections(node, xmlIds)
// Failures throw an ExportError with a `code`, so the writer can turn them into findings and stop (nothing partial is ever written).
import { kid, kids } from '../pptx/parser.js';
import { hasIllegalXmlChar } from './xml.js';

export const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
export const NS_P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
export const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

export class ExportError extends Error { constructor(code, message, extra = {}) { super(message); this.name = 'ExportError'; this.code = code; Object.assign(this, extra); } }

// ---------- numbers ----------
/** A position in EMU (may be negative: an element can start off the slide). */
export const emuPos = (v) => { if (!Number.isFinite(v)) throw new ExportError('bad-number', `not a number: ${v}`); return Math.round(v); };
/** A size in EMU (never negative). */
export const emuSize = (v) => { if (!Number.isFinite(v) || v < -0.5) throw new ExportError('bad-number', `not a size: ${v}`); return Math.max(0, Math.round(v)); };
/** An angle in degrees -> the `rot` attribute (60000ths of a degree, 0 .. 21599999). */
export const rotAttr = (deg) => { if (!Number.isFinite(deg)) throw new ExportError('bad-number', `not an angle: ${deg}`); const n = Math.round((((deg % 360) + 360) % 360) * 60000); return n % 21600000; };
export const sizeAttr = (pt) => { if (!Number.isFinite(pt) || pt < 1 || pt > 4000) throw new ExportError('bad-number', `not a font size: ${pt}`); return Math.round(pt * 100); };
export const hexOf = (v) => { const m = typeof v === 'string' ? /^#?([0-9a-f]{6})$/i.exec(v) : null; if (!m) throw new ExportError('bad-colour', `not a colour: ${v}`); return m[1].toUpperCase(); };

// ---------- node helpers ----------
/** A new element in the namespace `ns` with the prefix the document already uses for it (or `a` / `p` / `r`). */
export function make(doc, ns, local, attrs = {}) {
  const pfx = doc.documentElement.lookupPrefix(ns) ?? ({ [NS_A]: 'a', [NS_P]: 'p', [NS_R]: 'r' }[ns] || null);
  const e = doc.createElementNS(ns, pfx ? `${pfx}:${local}` : local);
  for (const [k, v] of Object.entries(attrs)) e.setAttribute(k, String(v));
  return e;
}
const has = (n, name) => !!kid(n, name);
/** Insert `child` into `parent` in schema order: before the first existing child whose name comes later in `order` (or at the end). Returns the child. */
function insertOrdered(parent, child, order) {
  const at = order.indexOf(child.localName); if (at < 0) throw new ExportError('bad-order', `no place for <${child.localName}>`);
  for (const c of [...parent.children]) { const k = order.indexOf(c.localName); if (k > at) { parent.insertBefore(child, c); return child; } }
  parent.appendChild(child); return child;
}
const FILLS = ['noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill'];
const SPPR_ORDER = ['xfrm', 'custGeom', 'prstGeom', ...FILLS, 'ln', 'effectLst', 'effectDag', 'scene3d', 'sp3d', 'extLst'];
const LN_ORDER = ['noFill', 'solidFill', 'gradFill', 'pattFill', 'prstDash', 'custDash', 'round', 'bevel', 'miter', 'headEnd', 'tailEnd', 'extLst'];
const RPR_ORDER = ['ln', ...FILLS, 'effectLst', 'effectDag', 'highlight', 'uLnTx', 'uLn', 'uFillTx', 'uFill', 'latin', 'ea', 'cs', 'sym', 'hlinkClick', 'hlinkMouseOver', 'rtl', 'extLst'];
const NV = ['nvSpPr', 'nvPicPr', 'nvCxnSpPr', 'nvGrpSpPr', 'nvGraphicFramePr'];

/** The <p:spPr> of a shape, picture or connector, created (right after its non-visual properties) when it has none. */
function spPrOf(node, create = true) {
  let p = kid(node, 'spPr'); if (p || !create) return p;
  p = make(node.ownerDocument, NS_P, 'spPr');
  const nv = [...node.children].find((c) => NV.includes(c.localName));
  if (nv && nv.nextSibling) node.insertBefore(p, nv.nextSibling); else node.appendChild(p);
  return p;
}

// ---------- transform ----------
/**
 * Write the own transform of an element. vals = { x, y, w, h, rot, flipH, flipV } (EMU, degrees) with `off` / `ext` / `rot` saying which groups to write (an attribute the person did not change is left as the file has it).
 * An element that has no <a:xfrm> (a placeholder that inherits its place) gets a complete one: then x, y, w, h are all required. A group is never written here.
 */
export function setXfrm(node, vals, parts = { off: true, ext: true, rot: false }) {
  const doc = node.ownerDocument; const tag = node.localName;
  if (tag === 'grpSp') throw new ExportError('not-writable', 'a group has no transform to write here');
  const frame = tag === 'graphicFrame' || tag === 'contentPart';
  let xf;
  if (frame) { xf = kid(node, 'xfrm'); if (!xf) throw new ExportError('no-xfrm', `<${tag}> has no <xfrm>`); }
  else { const sp = spPrOf(node); xf = kid(sp, 'xfrm'); if (!xf) { xf = make(doc, NS_A, 'xfrm'); sp.insertBefore(xf, sp.firstChild); parts = { off: true, ext: true, rot: true }; } }
  const need = (k) => { if (!Number.isFinite(vals[k])) throw new ExportError('bad-number', `${k} is required to write a transform`); };
  if (parts.off) {
    need('x'); need('y'); let o = kid(xf, 'off');
    if (!o) { o = make(doc, NS_A, 'off'); xf.insertBefore(o, xf.firstChild); }
    o.setAttribute('x', String(emuPos(vals.x))); o.setAttribute('y', String(emuPos(vals.y)));
  }
  if (parts.ext) {
    need('w'); need('h'); let x = kid(xf, 'ext');
    if (!x) { x = make(doc, NS_A, 'ext'); const o = kid(xf, 'off'); xf.insertBefore(x, o ? o.nextSibling : xf.firstChild); }
    x.setAttribute('cx', String(emuSize(vals.w))); x.setAttribute('cy', String(emuSize(vals.h)));
  }
  if (parts.rot) {
    const r = rotAttr(vals.rot || 0); if (r) xf.setAttribute('rot', String(r)); else xf.removeAttribute('rot');
    for (const [a, v] of [['flipH', vals.flipH], ['flipV', vals.flipV]]) { if (v) xf.setAttribute(a, '1'); else xf.removeAttribute(a); }
  }
  return xf;
}

// ---------- text ----------
const textOf = (run) => { const t = kid(run, 't'); return t ? t.textContent : null; };
/**
 * Write the run texts that differ between the file's resolved text (`fileText`) and the effective one (`effText`). A resolved run is one script segment of an <a:r> / <a:fld> (src.ci = the child index of that node
 * in its <a:p>); the new text of the node is its segments joined. Only the <a:t> of a node whose text changed is written; the run properties are untouched. Text typed into an empty paragraph (a run with `fill`) becomes one
 * new <a:r> whose properties are a copy of the paragraph's <a:endParaRPr>. Returns { runs, filled: Map(paragraph index -> new <a:r>) }. Throws when the file's node no longer holds the text the record was made for.
 */
export function applyTextEdits(node, fileText, effText) {
  const body = kid(node, 'txBody'); if (!body) throw new ExportError('no-text', `<${node.localName}> has no text body`);
  const pNodes = kids(body, 'p'); const filled = new Map(); let runs = 0;
  if (!fileText || !effText || effText.paras.length !== fileText.paras.length) throw new ExportError('bad-text', 'the text and its edit do not line up');
  effText.paras.forEach((ep, pi) => {
    const fp = fileText.paras[pi]; if (ep === fp) return;
    const pn = pNodes[pi]; if (!pn) throw new ExportError('no-paragraph', `paragraph ${pi} is not in the file`);
    const kidsNow = [...pn.children]; const acc = new Map();
    for (const r of fp.runs) if (!r.br && r.src) { const a = acc.get(r.src.ci) || { file: '', eff: '' }; a.file += r.text; acc.set(r.src.ci, a); }
    for (const r of ep.runs) if (!r.br && !r.fill && r.src) { const a = acc.get(r.src.ci); if (a) a.eff += r.text; }
    for (const [ci, a] of acc) {
      if (a.file === a.eff) continue;
      const rn = kidsNow[ci]; const t = rn && kid(rn, 't');
      if (!rn || !t || t.textContent !== a.file) throw new ExportError('stale-text', `the text of paragraph ${pi} is not what the edit was made for`);
      if (hasIllegalXmlChar(a.eff)) throw new ExportError('illegal-char', `paragraph ${pi}: the new text holds a character that XML cannot hold`);
      t.textContent = a.eff; runs++;
    }
    const fillRun = ep.runs.find((r) => r.fill);
    if (fillRun) {
      if (fp.runs.length !== 0) throw new ExportError('stale-text', `paragraph ${pi} is no longer empty`);
      if (hasIllegalXmlChar(fillRun.text)) throw new ExportError('illegal-char', `paragraph ${pi}: the new text holds a character that XML cannot hold`);
      const doc = node.ownerDocument; const end = kids(pn, 'endParaRPr')[0] || null; const r = make(doc, NS_A, 'r');
      const t = make(doc, NS_A, 't'); t.textContent = fillRun.text;
      if (end) { const rPr = make(doc, NS_A, 'rPr'); for (const a of [...end.attributes]) rPr.setAttributeNS(a.namespaceURI, a.name, a.value); for (const c of [...end.childNodes]) rPr.appendChild(c.cloneNode(true)); r.append(rPr, t); } else r.append(t); // (the run properties are optional: none to copy, none written)
      if (end) pn.insertBefore(r, end); else pn.appendChild(r);
      filled.set(pi, r); runs++;
    }
  });
  return { runs, filled };
}

function rPrOf(run, create = true) {
  let r = kid(run, 'rPr'); if (r || !create) return r;
  r = make(run.ownerDocument, NS_A, 'rPr'); run.insertBefore(r, run.firstChild); return r;
}
function endParaOf(p) {
  let e = kids(p, 'endParaRPr')[0]; if (e) return e;
  e = make(p.ownerDocument, NS_A, 'endParaRPr'); p.appendChild(e); return e;
}
function setRunProps(rPr, st, link) {
  if (st.size != null) rPr.setAttribute('sz', String(sizeAttr(st.size)));
  if (st.b != null) rPr.setAttribute('b', st.b ? '1' : '0');
  if (st.i != null) rPr.setAttribute('i', st.i ? '1' : '0');
  if (st.color != null && !link) {
    for (const f of FILLS) for (const c of kids(rPr, f)) rPr.removeChild(c);
    const doc = rPr.ownerDocument; const sf = make(doc, NS_A, 'solidFill'); sf.appendChild(make(doc, NS_A, 'srgbClr', { val: hexOf(st.color) })); insertOrdered(rPr, sf, RPR_ORDER);
  }
  if (st.font != null) {
    const doc = rPr.ownerDocument;
    for (const f of ['latin', 'ea', 'cs']) { let n = kid(rPr, f); if (!n) n = insertOrdered(rPr, make(doc, NS_A, f), RPR_ORDER); n.setAttribute('typeface', st.font); for (const a of ['panose', 'pitchFamily', 'charset']) n.removeAttribute(a); }
  }
}
/**
 * The text properties of a style edit on every run of the file's text (the nodes its resolved runs come from: `fileText`), and on the <a:endParaRPr> of a paragraph that has no run. `extra` = Map(paragraph index -> a run made by
 * applyTextEdits for text typed into an empty paragraph): it gets the properties too. The colour of a hyperlink run is left alone (the theme's hyperlink colour); everything else of the run properties stays.
 */
export function applyTextStyle(node, fileText, st, extra = new Map()) {
  const body = kid(node, 'txBody'); if (!body) throw new ExportError('no-text', `<${node.localName}> has no text body`);
  const pNodes = kids(body, 'p'); let n = 0;
  fileText.paras.forEach((p, pi) => {
    const pn = pNodes[pi]; if (!pn) throw new ExportError('no-paragraph', `paragraph ${pi} is not in the file`);
    const cis = new Set(p.runs.filter((r) => !r.br && r.src).map((r) => r.src.ci));
    const kidsNow = [...pn.children];
    if (cis.size) { for (const ci of cis) { const rn = kidsNow[ci]; if (!rn) throw new ExportError('no-run', `run ${ci} of paragraph ${pi} is not in the file`); const rPr = rPrOf(rn); setRunProps(rPr, st, !!kid(rPr, 'hlinkClick')); n++; } }
    else { setRunProps(endParaOf(pn), st, false); n++; if (extra.has(pi)) { const rPr = rPrOf(extra.get(pi)); setRunProps(rPr, st, false); } }
  });
  return n;
}

// ---------- fill and outline ----------
/** A solid fill on a shape (replaces whatever fill the shape has in its own properties: solid, gradient, picture, pattern, none). */
export function applyFill(node, hex) {
  const sp = spPrOf(node); for (const f of FILLS) for (const c of kids(sp, f)) sp.removeChild(c);
  const doc = node.ownerDocument; const sf = make(doc, NS_A, 'solidFill'); sf.appendChild(make(doc, NS_A, 'srgbClr', { val: hexOf(hex) })); insertOrdered(sp, sf, SPPR_ORDER);
}
/** The colour of the outline: the outline's own fill becomes a solid colour; width, dash, caps, joins and arrow heads stay. An outline the shape only gets from its theme style gets a minimal <a:ln> that carries the colour. */
export function applyLine(node, hex) {
  const sp = spPrOf(node); let ln = kid(sp, 'ln'); const doc = node.ownerDocument;
  if (!ln) ln = insertOrdered(sp, make(doc, NS_A, 'ln'), SPPR_ORDER);
  for (const f of ['noFill', 'solidFill', 'gradFill', 'pattFill']) for (const c of kids(ln, f)) ln.removeChild(c);
  const sf = make(doc, NS_A, 'solidFill'); sf.appendChild(make(doc, NS_A, 'srgbClr', { val: hexOf(hex) })); insertOrdered(ln, sf, LN_ORDER);
}

// ---------- structure ----------
export function removeNode(node) { if (node && node.parentNode) node.parentNode.removeChild(node); }

/** Insert shape nodes at the end of a shape tree's shapes: before a trailing <p:extLst> when the tree has one. */
export function insertShapes(tree, nodes) {
  const ext = kids(tree, 'extLst')[0] || null;
  for (const n of nodes) { if (ext) tree.insertBefore(n, ext); else tree.appendChild(n); }
}

/** Put the nodes of `ordered` (all children of `container`) into that order, in the places the same nodes had; every other child (properties, white space, extLst) stays where it is. */
export function reorderChildren(container, ordered) {
  const set = new Set(ordered); if (set.size !== ordered.length) throw new ExportError('bad-order', 'the same node twice in an order');
  for (const n of ordered) if (n.parentNode !== container) throw new ExportError('bad-order', 'a node of the order is not in the container');
  const list = []; let k = 0;
  for (const c of [...container.childNodes]) list.push(set.has(c) ? ordered[k++] : c);
  if (k !== ordered.length) throw new ExportError('bad-order', 'the order does not cover the nodes');
  if (list.every((n, i) => n === container.childNodes[i])) return false;
  while (container.firstChild) container.removeChild(container.firstChild);
  for (const n of list) container.appendChild(n);
  return true;
}

/** The shape-like children of a level (everything but the level's own properties and extLst), as the scene model walks them. */
export const SHAPE_SKIP = new Set(['nvGrpSpPr', 'grpSpPr', 'extLst']);
export const shapeChildren = (container) => [...container.children].filter((c) => !SHAPE_SKIP.has(c.localName));

/** A connector's start / end connection naming a shape that is gone: PowerPoint keeps the line and drops the connection. Returns how many it dropped. */
export function dropConnections(node, xmlIds) {
  const cnv = kid(kid(node, 'nvCxnSpPr'), 'cNvCxnSpPr'); let n = 0; if (!cnv) return 0;
  for (const tag of ['stCxn', 'endCxn']) { const c = kid(cnv, tag); if (c && xmlIds.has(c.getAttribute('id'))) { cnv.removeChild(c); n++; } }
  return n;
}
