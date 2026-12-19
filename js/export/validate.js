// E3 export: validation of an exported package (ADR-3: "the package is intact", "the effective scene is equivalent", "unsupported OOXML is preserved", "any unexplained difference blocks").
//
//   validateExport({ parsed, edits, bytes, replaced, slides, verify }) -> { ok, checks: [{ name, ok, detail }], findings, equivalence }
//   compareEffective(A, B)                                              -> { ok, differences: [{ slide, id, field, a, b }], matched, ... }     the effective-scene comparison on its own
//
// The checks, each one a named line of the report:
//   archive-opens            the bytes are a ZIP that opens
//   same-entries             the same entries, in the same order, folders included: nothing lost, nothing added (E3 creates no part)
//   content-types-unchanged  [Content_Types].xml is not among the changed parts
//   changed-parts-expected   the parts that differ from the original are exactly the ones the writer reported
//   unchanged-bytes          every other entry has exactly the bytes of the original (SHA-256)
//   xml-wellformed           every changed part parses as XML
//   relationships            in every changed part's relationships: unique ids, every internal target is an entry; every r:id / r:embed / r:link of a changed slide has its relationship (no NEW dangling reference)
//   shape-ids                no id is used twice on a changed slide that was not used twice in the file
//   effective-equivalence    re-import the exported file and compare its effective scene with the effective scene of the edits (see compareEffective)
import { parseXml } from './xml.js';
import { entryNames, sha256, relsPartOf, resolveTarget } from './package.js';
import { parsePptx, desc } from '../pptx/parser.js';
import { effectiveDocument, effectiveManifest, manifestEntries } from '../model/effective.js';
import { matchIdentity } from '../model/identity.js';
import { editStateOf } from '../model/edit-state.js';

const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const EMU_TOL = 1.5; const BOX_TOL = 30; const DEG_TOL = 0.002;

const numNear = (a, b, tol) => (a == null || b == null ? a === b : Math.abs(a - b) <= tol);
const objNear = (a, b, tol, degKeys = ['rot']) => {
  if (a == null || b == null) return a === b;
  const keys = new Set([...Object.keys(a), ...Object.keys(b)]);
  for (const k of keys) {
    const x = a[k]; const y = b[k];
    if (typeof x === 'number' || typeof y === 'number') { const dk = degKeys.includes(k); if (!numNear(x, y, dk ? DEG_TOL : tol) && !(dk && Math.abs((((x - y) % 360) + 540) % 360 - 180) <= DEG_TOL)) return false; } else if (JSON.stringify(x) !== JSON.stringify(y)) return false;
  }
  return true;
};

/** The text of an element as a comparison key: per paragraph its direction / alignment / level / bullet, its text, and the run properties character by character (so how a run was split into script segments does not matter). */
function normText(t, loose = false) {
  if (!t || !Array.isArray(t.paras)) return null;
  return {
    body: t.body || null,
    paras: t.paras.map((p) => {
      const chars = []; let text = '';
      for (const r of p.runs) { if (r.br) { text += '\n'; chars.push('BR'); continue; } const mk = (noFont) => JSON.stringify([r.sz, r.hex ? String(r.hex).toUpperCase() : null, noFont ? null : r.font ? String(r.font).toLowerCase() : null, !!r.b, !!r.i, !!r.link]); const full = mk(false); const noFont = mk(true); for (const ch of r.text) { text += ch; chars.push(loose ? noFont : full); } }
      const rle = []; for (const k of chars) { const l = rle[rle.length - 1]; if (l && l[0] === k) l[1]++; else rle.push([k, 1]); }
      return { algn: p.algn, rtl: !!p.rtl, lvl: p.lvl, bullet: p.bullet ? [p.bullet.type, p.bullet.char || p.bullet.label || null] : null, text, format: rle };
    }),
  };
}

/** The effective scene of the edits (A) against the effective scene read back from the exported file (B): see the header of validate.js. Differences are exact (a number is compared within the rounding of EMU). */
export function compareEffective(A, B) {
  const diffs = []; const explained = []; const d = (slide, id, field, a, b) => diffs.push({ slide, id, field, a, b });
  if (A.slides.length !== B.slides.length) { d(null, null, 'slide-count', A.slides.length, B.slides.length); return { ok: false, differences: diffs, explained, matched: 0 }; }
  A.slides.forEach((s, i) => { const t = B.slides[i]; if (s.part !== t.part) d(i, null, 'slide-part', s.part, t.part); if (s.width !== t.width || s.height !== t.height) d(i, null, 'slide-size', [s.width, s.height], [t.width, t.height]); });
  // An id the file itself makes unstable (a repeated id: `part#12~2`, or no id: `part@path`) depends on the order of the elements, which an edit may change: those are matched by what the element IS (fingerprint), never by id.
  const unstable = (id) => /~\d+$|@/.test(id) || /~(choice|fallback)/.test(id);
  const baseOf = (id) => id.replace(/~\d+$/, '');
  const keyed = (list) => { const shared = new Set(list.filter((x) => /~\d+$/.test(x.id)).map((x) => baseOf(x.id))); return list.map((x, i) => (unstable(x.id) || shared.has(x.id) ? { ...x, id: `\u0000unstable:${i}:${x.id}` } : x)); };
  const mA = effectiveManifest(A); const entA = keyed(mA.entries); const entB = keyed(manifestEntries(B));
  const back = (id) => { const k = /^\u0000unstable:\d+:(.*)$/.exec(id); return k ? k[1] : id; };
  const m = matchIdentity({ ...mA, entries: entA }, entB);
  m.missing = m.missing.map(back); m.appeared = m.appeared.map(back); m.ambiguous = m.ambiguous.map((a) => ({ ...a, from: a.from.map(back), to: a.to.map(back) })); m.matched = m.matched.map((x) => ({ ...x, from: back(x.from), to: back(x.to) }));
  for (const id of m.missing) d(null, id, 'element-missing', 'present', 'absent');
  for (const id of m.appeared) d(null, id, 'element-appeared', 'absent', 'present');
  for (const a of m.ambiguous) d(null, a.from.join(','), 'ambiguous-identity', a.from, a.to);
  const idMap = new Map(m.matched.map((x) => [x.from, x.to]));
  const byB = new Map(); for (const s of B.slides) for (const e of s.elements) byB.set(e.id, e);
  for (const s of A.slides) {
    for (const a of s.elements) {
      const bid = idMap.get(a.id); const b = bid && byB.get(bid); if (!b) continue;
      const f = (field, ok) => { if (!ok) d(s.index, a.id, field, a[field], b[field]); };
      for (const k of ['kind', 'tag', 'name', 'hidden', 'geom']) f(k, JSON.stringify(a[k]) === JSON.stringify(b[k]));
      if (!a.idIssue && !b.idIssue && a.support !== b.support) {
        // The notes about the colour of text ("text colour transform ... is not applied") belong to the colour the file gives a run. A colour edit replaces that colour (the note goes), and the preview never records the note for text
        // typed into an empty paragraph (a reader does, on the real run). On an element whose text or style was edited, a difference made of nothing but such notes is explained.
        const ta = new Set((a.reasons || []).map((r) => r.text)); const tb = new Set((b.reasons || []).map((r) => r.text));
        const sym = [...ta].filter((x) => !tb.has(x)).concat([...tb].filter((x) => !ta.has(x)));
        if (a.edited && (a.edited.text || a.edited.style) && sym.length && sym.every((x) => /^text colour transform /.test(x))) explained.push({ slide: s.index, id: a.id, kind: 'colour-note', note: 'a note about a text colour transform comes or goes with the edited colour or text' });
        else d(s.index, a.id, 'support', a.support, b.support);
      }
// (the note "repeated id" belongs to whichever twin comes second: it moves with the order, not with the content)
      f('placeholder', JSON.stringify(a.placeholder) === JSON.stringify(b.placeholder));
      f('frame', objNear(a.frame, b.frame, EMU_TOL)); f('box', objNear(a.box, b.box, BOX_TOL));
      f('style', JSON.stringify(a.style) === JSON.stringify(b.style));
      if (JSON.stringify(normText(a.text)) !== JSON.stringify(normText(b.text))) {
        // The preview draws edited text in the run's own font; a reader (PowerPoint, this importer) splits the text into script segments and gives each script its own font (complex-script for Arabic / Hebrew
        // letters, Latin for the rest). Only a difference of FONT, on an element whose text was edited, is accepted, and it is reported as explained, never hidden.
        if (a.edited && a.edited.text && JSON.stringify(normText(a.text, true)) === JSON.stringify(normText(b.text, true))) explained.push({ slide: s.index, id: a.id, kind: 'script-font', note: 'edited text is split into script segments when the file is read back, and each script takes its own font' });
        else d(s.index, a.id, 'text', a.plain, b.plain);
      }
      const mapId = (x) => (x == null ? null : idMap.get(x) || `?${x}`);
      if ((a.parentId == null ? null : mapId(a.parentId)) !== (b.parentId == null ? null : b.parentId)) d(s.index, a.id, 'parent', a.parentId, b.parentId);
      if (JSON.stringify(a.childIds.map(mapId).sort()) !== JSON.stringify([...b.childIds].sort())) d(s.index, a.id, 'children', a.childIds, b.childIds);
    }
    const t = B.slides[s.index];
    const seqA = s.elements.map((e) => idMap.get(e.id) || `?${e.id}`); const seqB = t.elements.map((e) => e.id);
    if (JSON.stringify(seqA) !== JSON.stringify(seqB)) d(s.index, null, 'stacking-order', seqA, seqB);
    for (const k of ['live', 'unsupported', 'unplaced']) if (s.counts[k] !== t.counts[k]) d(s.index, null, `count-${k}`, s.counts[k], t.counts[k]);
  }
  return { ok: diffs.length === 0, differences: diffs, explained, matched: m.matched.length, drift: m.matched.filter((x) => x.drift).length, by: { id: m.matched.filter((x) => x.by === 'id').length, other: m.matched.filter((x) => x.by !== 'id').length } };
}

const idsOf = (doc) => { const seen = new Map(); for (const c of desc(doc, 'cNvPr')) { const k = c.getAttribute('id'); seen.set(k, (seen.get(k) || 0) + 1); } return new Set([...seen].filter(([, n]) => n > 1).map(([k]) => k)); };
const ridsUsed = (doc) => { const out = new Set(); for (const n of [doc.documentElement, ...doc.getElementsByTagName('*')]) for (const a of n.attributes) if (a.namespaceURI === NS_R && a.value) out.add(a.value); return out; };
const relList = (doc) => desc(doc, 'Relationship').map((r) => ({ id: r.getAttribute('Id'), target: r.getAttribute('Target') || '', external: r.getAttribute('TargetMode') === 'External' }));

export async function validateExport({ parsed, edits = editStateOf(parsed), bytes, replaced, slides = [], verify = true }) {
  const checks = []; const findings = [];
  const check = (name, ok, detail = '') => { checks.push({ name, ok: !!ok, detail }); if (!ok) findings.push({ level: 'error', code: `validate:${name}`, message: detail || name }); return !!ok; };
  const info = (code, message) => findings.push({ level: 'info', code, message });
  const JSZip = globalThis.JSZip; let out;
  try { out = await JSZip.loadAsync(bytes); } catch (e) { check('archive-opens', false, `the exported bytes are not a ZIP: ${e && e.message}`); return { ok: false, checks, findings, equivalence: null }; }
  check('archive-opens', true);
  const a = entryNames(parsed.zip); const b = entryNames(out);
  const missing = a.filter((n) => !b.includes(n)); const extra = b.filter((n) => !a.includes(n));
  check('same-entries', !missing.length && !extra.length && JSON.stringify(a) === JSON.stringify(b), `missing: ${missing.slice(0, 5).join(', ') || 'none'}; extra: ${extra.slice(0, 5).join(', ') || 'none'}${!missing.length && !extra.length ? '; the order differs' : ''}`);
  check('content-types-unchanged', !replaced.has('[Content_Types].xml'), '[Content_Types].xml was rewritten (E3 adds no part, so it must not change)');
  // which entries differ from the original, by SHA-256
  const differ = [];
  for (const n of a) { if (parsed.zip.files[n].dir || !out.files[n]) continue; const [x, y] = await Promise.all([parsed.zip.file(n).async('uint8array'), out.file(n).async('uint8array')]); if (x.length === y.length && (await sha256(x)) === (await sha256(y))) continue; differ.push(n); }
  const planned = [...replaced.keys()].sort(); const unexpected = differ.filter((n) => !replaced.has(n)); const notChanged = planned.filter((n) => !differ.includes(n));
  check('unchanged-bytes', unexpected.length === 0, `entries that differ from the original but were not rewritten: ${unexpected.slice(0, 5).join(', ')}`);
  check('changed-parts-expected', JSON.stringify(differ.slice().sort()) === JSON.stringify(planned.filter((n) => differ.includes(n)).sort()) && notChanged.length === 0, `rewritten but identical to the original: ${notChanged.slice(0, 5).join(', ') || 'none'}; differing but unplanned: ${unexpected.slice(0, 5).join(', ') || 'none'}`);

  // XML, relationships and ids of the changed parts
  let xmlOk = true; let relOk = true; let idsOk = true; const notes = { xml: [], rel: [], ids: [] };
  for (const [name] of replaced) {
    let p; try { p = parseXml(await out.file(name).async('string')); } catch { xmlOk = false; notes.xml.push(name); continue; }
    if (name.endsWith('.rels')) {
      const list = relList(p.doc); const idsSeen = new Set();
      for (const r of list) { if (idsSeen.has(r.id)) { relOk = false; notes.rel.push(`${name}: id ${r.id} twice`); } idsSeen.add(r.id); }
      const owner = name.replace(/_rels\//, '').replace(/\.rels$/, '');
      for (const r of list) if (!r.external && !out.files[resolveTarget(owner, r.target)]) { let was = false; try { was = parsed.zip.file(name) ? relList((await parseXmlOf(parsed.zip, name)).doc).some((x) => x.id === r.id) : false; } catch { was = false; } if (!was) { relOk = false; notes.rel.push(`${name}: ${r.id} -> ${r.target} is not in the package`); } else info('preexisting-dangling-relationship', `${name}: ${r.id} -> ${r.target} is not in the package (already so in the original)`); }
    } else if (parsed.slides.some((s) => s.part === name)) {
      const relIds = async (zip, rp) => { if (!zip.file(rp)) return new Set(); try { return new Set(relList((await parseXmlOf(zip, rp)).doc).map((r) => r.id)); } catch { return null; } };
      const have = await relIds(out, relsPartOf(name)); const origHave = (await relIds(parsed.zip, relsPartOf(name))) || new Set();
      if (have === null) { relOk = false; notes.rel.push(`${relsPartOf(name)} does not parse`); }
      const origDoc = (await parseXmlOf(parsed.zip, name)).doc;
      const origMissing = new Set([...ridsUsed(origDoc)].filter((x) => !origHave.has(x)));
      if (have) for (const rid of ridsUsed(p.doc)) if (!have.has(rid)) { if (origMissing.has(rid)) info('preexisting-dangling-reference', `${name}: ${rid} has no relationship (already so in the original)`); else { relOk = false; notes.rel.push(`${name}: ${rid} has no relationship`); } }
      const before = idsOf(origDoc); for (const k of idsOf(p.doc)) if (!before.has(k)) { idsOk = false; notes.ids.push(`${name}: shape id ${k} is used twice`); }
    }
  }
  check('xml-wellformed', xmlOk, `not well-formed: ${notes.xml.join(', ')}`);
  check('relationships', relOk, notes.rel.slice(0, 6).join('; '));
  check('shape-ids', idsOk, notes.ids.slice(0, 6).join('; '));

  let equivalence = null;
  if (verify) {
    try {
      const A = await effectiveDocument(parsed, edits); const parsed2 = await parsePptx(bytes); const B = await effectiveDocument(parsed2, editStateOf(parsed2));
      equivalence = compareEffective(A, B);
      for (const x of equivalence.explained) info('explained-difference', `${x.id}: ${x.note}`);
      check('effective-equivalence', equivalence.ok, equivalence.ok ? '' : `${equivalence.differences.length} difference(s), first: ${JSON.stringify(equivalence.differences[0] || null).slice(0, 300)}`);
    } catch (e) { check('effective-equivalence', false, `the exported file could not be read back: ${e && e.message}`); }
  }
  return { ok: checks.every((c) => c.ok), checks, findings, equivalence };
}
async function parseXmlOf(zip, name) { return parseXml(await zip.file(name).async('string')); }
