// Resolution of a deck's look (E0): colour maps, theme colours and fonts, fills and backgrounds, placeholders, run and paragraph style.
// Read-only functions over parsed OOXML. Moved out of design.js unchanged (the master / layout loaders stay there: they also build the
// decoration list the analysis uses); design.js re-exports every name here, so existing imports keep working.
import { kid, kids, desc, readXml, placeholderOf, normType } from './parser.js';
import { NS_R, EMPTY_THEME, r1, lumTransform } from './util.js';

const ALIGN = { l: 'left', ctr: 'center', r: 'right', just: 'justify', dist: 'justify' };

/** `<p:clrMapOvr><a:overrideClrMapping .../>` on a slide or layout. null = inherit (`masterClrMapping`). This is how PowerPoint stores dark background styles. */
export function clrMapOf(doc) {
  const o = doc && desc(doc, 'overrideClrMapping')[0];
  if (!o) return null;
  const m = {}; for (const a of o.attributes) m[a.name] = a.value;
  return m;
}
export const hidesMasterShapes = (doc) => /^(0|false)$/.test(doc?.documentElement.getAttribute('showMasterSp') || '');

/** First colour child of `holder` (solidFill, gradient stop, bgRef...). Applies lumMod/lumOff only. */
export function colorOf(holder, cx) {
  const c = holder && [...holder.children].find((e) => ['srgbClr', 'schemeClr', 'sysClr', 'prstClr'].includes(e.localName));
  if (!c) return null;
  let hex = null; let slot = null;
  if (c.localName === 'srgbClr') hex = c.getAttribute('val');
  else if (c.localName === 'sysClr') hex = c.getAttribute('lastClr') || (c.getAttribute('val') === 'window' ? 'FFFFFF' : '000000');
  else if (c.localName === 'prstClr') hex = { black: '000000', white: 'FFFFFF' }[c.getAttribute('val')] || null;
  else { const v = c.getAttribute('val'); if (v === 'phClr') return null; slot = cx.clrMap[v] || v; hex = cx.theme.colors[slot]; }
  if (!/^[0-9a-f]{6}$/i.test(hex || '')) return null;
  hex = hex.toUpperCase();
  let mod = 1; let off = 0; let alpha = 1; const approx = [];
  for (const m of c.children) {
    if (m.localName === 'alpha') alpha = Math.min(1, Math.max(0, Number(m.getAttribute('val')) / 100000));
    else if (m.localName === 'lumMod') mod = Number(m.getAttribute('val')) / 100000;
    else if (m.localName === 'lumOff') off = Number(m.getAttribute('val')) / 100000;
    else if (['tint', 'shade', 'satMod', 'hueMod'].includes(m.localName)) approx.push(m.localName);
  }
  if (mod !== 1 || off) hex = lumTransform(hex, mod, off);
  return { hex, slot, alpha: alpha < 1 ? alpha : undefined, approx: approx.length ? approx : undefined };
}

export async function readTheme(zip, rels) {
  const rel = [...rels.values()].find((r) => r.kind === 'theme');
  const doc = rel && (await readXml(zip, rel.target));
  if (!doc) return { ...EMPTY_THEME };
  const t = { name: doc.documentElement.getAttribute('name'), part: rel.target, colors: {}, fonts: {}, missing: false };
  const cs = desc(doc, 'clrScheme')[0];
  for (const el of cs ? cs.children : []) {
    const c = el.firstElementChild;
    const v = c && (c.localName === 'sysClr' ? c.getAttribute('lastClr') : c.getAttribute('val'));
    if (/^[0-9a-f]{6}$/i.test(v || '')) t.colors[el.localName] = v.toUpperCase();
  }
  const fs = desc(doc, 'fontScheme')[0];
  for (const [k, tag] of [['major', 'majorFont'], ['minor', 'minorFont']]) {
    const f = kid(fs, tag);
    t.fonts[k] = { latin: kid(f, 'latin')?.getAttribute('typeface') || null, ea: kid(f, 'ea')?.getAttribute('typeface') || null, cs: kid(f, 'cs')?.getAttribute('typeface') || null,
      arab: kids(f, 'font').find((x) => x.getAttribute('script') === 'Arab')?.getAttribute('typeface') || null };
  }
  return t;
}

export function fillOf(holder, cx, rels, env) {
  for (const el of holder ? holder.children : []) {
    if (el.localName === 'solidFill') { const c = colorOf(el, cx); return { type: 'solid', hex: c?.hex || null, slot: c?.slot || null, alpha: c?.alpha, approx: c?.approx }; }
    if (el.localName === 'gradFill') { const stops = desc(el, 'gs').map((g) => colorOf(g, cx)?.hex).filter(Boolean); return { type: 'gradient', stops: stops.slice(0, 4), hex: null }; }
    if (el.localName === 'blipFill') { const b = desc(el, 'blip')[0]; const r = b && rels?.get(b.getAttributeNS(NS_R, 'embed')); return { type: 'image', target: r?.target || null }; }
    if (el.localName === 'noFill') return { type: 'none' };
  }
  return null;
}
export function readBg(doc, cx, rels, env) {
  const bg = kid(desc(doc, 'cSld')[0], 'bg');
  if (!bg) return null;
  const pr = kid(bg, 'bgPr');
  if (pr) return fillOf(pr, cx, rels, env);
  const ref = kid(bg, 'bgRef');
  if (!ref) return null;
  const c = colorOf(ref, cx);
  return { type: 'themeRef', idx: Number(ref.getAttribute('idx')) || 0, hex: c?.hex || null, slot: c?.slot || null };
}

export function phShape(ph, doc) {
  if (!doc || !ph) return null;
  for (const sp of desc(doc, 'sp')) {
    const p = placeholderOf(sp);
    if (p && (ph.idx && p.idx ? ph.idx === p.idx : normType(ph.type) === normType(p.type))) return sp;
  }
  return null;
}

// ---------- text style resolution ----------
export function fontName(face, theme) {
  const m = /^\+(mj|mn)-(lt|ea|cs)$/.exec(face || '');
  if (!m) return face || null;
  return theme.fonts[m[1] === 'mj' ? 'major' : 'minor']?.[{ lt: 'latin', ea: 'ea', cs: 'cs' }[m[2]]] || null;
}
export function runStyle(rPr, lvl, chain, env, rtl, scale, fontCol, shapeLayers) {
  const layers = [rPr, ...chain.map((c) => kid(kids(c, `lvl${lvl}pPr`)[0], 'defRPr'))];
  const pick = (f) => { for (let i = 0; i < layers.length; i++) { const v = layers[i] && f(layers[i]); if (v != null) return [v, i]; } return [null, -1]; };
  const flag = (a) => (l) => (l.hasAttribute(a) ? /^(1|true)$/.test(l.getAttribute(a)) : null);
  const [szRaw, szI] = pick((l) => l.getAttribute('sz'));
  const [b] = pick(flag('b'));
  const [i] = pick(flag('i'));
  const [face] = pick((l) => kid(l, rtl ? 'cs' : 'latin')?.getAttribute('typeface') || null);
  // Colour precedence: run, shape list style, then the shape's <p:style><a:fontRef> colour (white text on dark autoshapes), then layout/master/defaults.
  let col = null;
  for (let k = 0; k < layers.length && !col; k++) {
    if (k === 1 + shapeLayers && fontCol) col = fontCol;
    else { const f = layers[k] && kid(layers[k], 'solidFill'); col = f ? colorOf(f, env.cx) : null; }
  }
  if (!col && fontCol && layers.length <= 1 + shapeLayers) col = fontCol;
  const theme = env.cx.theme;
  const font = fontName(face, theme) || (rtl ? theme.fonts.minor?.cs || theme.fonts.minor?.arab : null) || theme.fonts.minor?.latin || null;
  const auto = col || colorOf({ children: [{ localName: 'schemeClr', getAttribute: () => 'tx1', children: [] }] }, env.cx);
  return { sz: szRaw ? r1((Number(szRaw) / 100) * scale) : 18, src: szI === 0 ? 'explicit' : szI > 0 ? 'inherited' : 'default', b: !!b, i: !!i, font, hex: auto?.hex || null, alpha: auto?.alpha, slot: col ? col.slot : 'tx1', approx: auto?.approx };
}
export function alignOf(pPr, lvl, chain) {
  const a = pPr?.getAttribute('algn') || chain.map((c) => kids(c, `lvl${lvl}pPr`)[0]?.getAttribute('algn')).find(Boolean) || 'l';
  return ALIGN[a] || 'left';
}
