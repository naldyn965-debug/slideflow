// Icons of the Element Library (Phase 3.2.7-C): the pure part. An icon is an SVG path (Font Awesome Free, js/data/icon-library.js) that is turned into the custom geometry (<a:custGeom>) of an ordinary
// shape, so a new icon is drawn, selected, moved, resized and recoloured by the same code as every other shape. This module only does arithmetic on strings and numbers: it reads no page, no storage and
// no network, builds no element (js/model/textbox.js does that from the result) and imports nothing.
//   - parsePathData(d): SVG path data -> absolute commands M, L, C, Q, Z (every other command, relative or absolute, is converted; arcs become cubic curves);
//   - parsePathGroups(d): `d` may hold several parts separated by '|' (an icon whose contours overlap is cut into parts at build time, see tools/make_icon_library.py, so that it looks the same whether a renderer fills
//     a path non-zero or even-odd); every part becomes its own <a:path>;
//   - iconPathSpec(icon): the parts' commands scaled to whole numbers (DrawingML path coordinates are integers), with the path's own size;
//   - validateIcon(icon): what the edit-state accepts as an icon; iconFrame(): where and how large a new icon is; searchIcons(): search and category filter of the library.

/** DrawingML path coordinates are integers, so a path is written in units of 1/ICON_SCALE of the icon's own view box unit (the shape's frame scales it to its real size). */
export const ICON_SCALE = 100;
const ARGS = { M: 2, L: 2, H: 1, V: 1, C: 6, S: 4, Q: 4, T: 2, A: 7, Z: 0 };
const NUM = /[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?/y;
const WS = /[\s,]*/y;

/** Cubic segments (as [x1, y1, x2, y2, x, y]) of an SVG elliptical arc from (x1, y1) to (x2, y2): SVG 1.1 implementation notes F.6.5, split into pieces of at most an eighth of a turn (the cubic's error is then below 0.001% of the radius). */
export function arcToCubics(x1, y1, rx, ry, phiDeg, large, sweep, x2, y2) {
  if (x1 === x2 && y1 === y2) return [];
  rx = Math.abs(rx); ry = Math.abs(ry);
  if (!rx || !ry) return [[x1, y1, x2, y2, x2, y2]]; // a zero radius is a straight line
  const phi = (phiDeg * Math.PI) / 180; const cs = Math.cos(phi); const sn = Math.sin(phi);
  const dx = (x1 - x2) / 2; const dy = (y1 - y2) / 2;
  const xp = cs * dx + sn * dy; const yp = -sn * dx + cs * dy;
  const lam = (xp * xp) / (rx * rx) + (yp * yp) / (ry * ry);
  if (lam > 1) { const s = Math.sqrt(lam); rx *= s; ry *= s; }
  const num = rx * rx * ry * ry - rx * rx * yp * yp - ry * ry * xp * xp; const den = rx * rx * yp * yp + ry * ry * xp * xp;
  const co = (large === sweep ? -1 : 1) * Math.sqrt(Math.max(0, den ? num / den : 0));
  const cxp = (co * rx * yp) / ry; const cyp = (-co * ry * xp) / rx;
  const cx = cs * cxp - sn * cyp + (x1 + x2) / 2; const cy = sn * cxp + cs * cyp + (y1 + y2) / 2;
  const ang = (ux, uy, vx, vy) => { const a = Math.atan2(ux * vy - uy * vx, ux * vx + uy * vy); return a; };
  const t1 = ang(1, 0, (xp - cxp) / rx, (yp - cyp) / ry);
  let dt = ang((xp - cxp) / rx, (yp - cyp) / ry, (-xp - cxp) / rx, (-yp - cyp) / ry);
  if (!sweep && dt > 0) dt -= 2 * Math.PI; else if (sweep && dt < 0) dt += 2 * Math.PI;
  const n = Math.max(1, Math.ceil(Math.abs(dt) / (Math.PI / 4) - 1e-9)); const d = dt / n; const k = (4 / 3) * Math.tan(d / 4);
  const map = (px, py) => [cx + rx * cs * px - ry * sn * py, cy + rx * sn * px + ry * cs * py];
  const out = [];
  for (let i = 0; i < n; i++) {
    const a = t1 + i * d; const b = a + d;
    const p1 = map(Math.cos(a) - k * Math.sin(a), Math.sin(a) + k * Math.cos(a));
    const p2 = map(Math.cos(b) + k * Math.sin(b), Math.sin(b) - k * Math.cos(b));
    const p3 = i === n - 1 ? [x2, y2] : map(Math.cos(b), Math.sin(b)); // the last piece ends exactly where the arc does
    out.push([p1[0], p1[1], p2[0], p2[1], p3[0], p3[1]]);
  }
  return out;
}

/**
 * SVG path data -> a list of absolute commands: ['M', x, y], ['L', x, y], ['C', x1, y1, x2, y2, x, y], ['Q', x1, y1, x, y], ['Z']. Relative commands, H / V, smooth curves (S, T) and arcs (A) are converted;
 * a command that follows a close without a move starts a new subpath at the close's start point, as SVG says. Throws a SyntaxError for anything that is not path data (an unknown letter, a missing number,
 * a path that does not start with a move, arc flags that are not 0 or 1).
 */
export function parsePathData(d) {
  if (typeof d !== 'string') throw new SyntaxError('path data is not a string');
  const out = []; let i = 0; const n = d.length;
  let x = 0; let y = 0; let sx = 0; let sy = 0; let prev = ''; let cx2 = 0; let cy2 = 0; let started = false; let closed = false;
  const skip = () => { WS.lastIndex = i; WS.test(d); i = WS.lastIndex; };
  const num = () => { skip(); NUM.lastIndex = i; const m = NUM.exec(d); if (!m || m.index !== i) throw new SyntaxError(`expected a number at ${i}`); i = NUM.lastIndex; const v = Number(m[0]); if (!Number.isFinite(v)) throw new SyntaxError(`number out of range at ${i}`); return v; };
  const flag = () => { skip(); const c = d[i]; if (c !== '0' && c !== '1') throw new SyntaxError(`expected an arc flag at ${i}`); i++; return c === '1'; };
  const moveIfClosed = () => { if (closed) { out.push(['M', sx, sy]); closed = false; } };
  let cmd = '';
  skip();
  while (i < n) {
    skip(); if (i >= n) break;
    const c = d[i];
    if (/[A-Za-z]/.test(c)) { if (!(c.toUpperCase() in ARGS)) throw new SyntaxError(`unknown path command ${c}`); cmd = c; i++; }
    else if (!cmd || cmd === 'Z' || cmd === 'z') throw new SyntaxError(`unexpected ${c} at ${i}`);
    else if (cmd === 'M') cmd = 'L'; else if (cmd === 'm') cmd = 'l'; // numbers after a move are line-to pairs
    const U = cmd.toUpperCase(); const rel = cmd !== U;
    if (!started && U !== 'M') throw new SyntaxError('path data must start with a move');
    const ox = rel ? x : 0; const oy = rel ? y : 0;
    if (U === 'Z') { out.push(['Z']); x = sx; y = sy; closed = true; prev = 'Z'; continue; }
    if (U === 'M') { const nx = num() + ox; const ny = num() + oy; out.push(['M', nx, ny]); x = sx = nx; y = sy = ny; started = true; closed = false; prev = 'M'; continue; }
    moveIfClosed();
    if (U === 'L') { const nx = num() + ox; const ny = num() + oy; out.push(['L', nx, ny]); x = nx; y = ny; }
    else if (U === 'H') { const nx = num() + ox; out.push(['L', nx, y]); x = nx; }
    else if (U === 'V') { const ny = num() + oy; out.push(['L', x, ny]); y = ny; }
    else if (U === 'C') { const a = [num() + ox, num() + oy, num() + ox, num() + oy, num() + ox, num() + oy]; out.push(['C', ...a]); cx2 = a[2]; cy2 = a[3]; x = a[4]; y = a[5]; }
    else if (U === 'S') {
      const [r1x, r1y] = prev === 'C' ? [2 * x - cx2, 2 * y - cy2] : [x, y];
      const a = [num() + ox, num() + oy, num() + ox, num() + oy]; out.push(['C', r1x, r1y, ...a]); cx2 = a[0]; cy2 = a[1]; x = a[2]; y = a[3]; prev = 'C'; continue;
    } else if (U === 'Q') { const a = [num() + ox, num() + oy, num() + ox, num() + oy]; out.push(['Q', ...a]); cx2 = a[0]; cy2 = a[1]; x = a[2]; y = a[3]; }
    else if (U === 'T') {
      const [qx, qy] = prev === 'Q' ? [2 * x - cx2, 2 * y - cy2] : [x, y];
      const nx = num() + ox; const ny = num() + oy; out.push(['Q', qx, qy, nx, ny]); cx2 = qx; cy2 = qy; x = nx; y = ny; prev = 'Q'; continue;
    } else if (U === 'A') {
      const rx = num(); const ry = num(); const rot = num(); const la = flag(); const sw = flag(); const nx = num() + ox; const ny = num() + oy;
      for (const s of arcToCubics(x, y, rx, ry, rot, la, sw, nx, ny)) out.push(['C', ...s]);
      x = nx; y = ny; prev = 'A'; continue; // (an arc is never the "previous curve" of S or T: after it their first control point is the current point)
    }
    prev = U === 'C' ? 'C' : U === 'Q' ? 'Q' : U;
  }
  if (!out.length || out[0][0] !== 'M') throw new SyntaxError('path data has no move');
  if (out.length < 2) throw new SyntaxError('path data draws nothing');
  return out;
}

/** `d` with its parts (separated by '|') parsed: a list of command lists, see parsePathData. Throws a SyntaxError if a part is not path data or there is no part. */
export function parsePathGroups(d) {
  if (typeof d !== 'string') throw new SyntaxError('path data is not a string');
  const parts = d.split('|'); if (parts.length > 64) throw new SyntaxError('too many parts');
  return parts.map(parsePathData);
}

const cache = new Map();
/** The icon's path as DrawingML wants it: { w, h } the path's own size and `paths`, one command list per part with every coordinate a whole number (the view box unit x ICON_SCALE). Cached by path and view box; the lists are shared, treat them as read-only. */
export function iconPathSpec(icon) {
  const key = `${icon.vb[0]}x${icon.vb[1]}:${icon.d}`;
  let s = cache.get(key);
  if (!s) {
    const r = (v) => Math.round(v * ICON_SCALE);
    s = { w: icon.vb[0] * ICON_SCALE, h: icon.vb[1] * ICON_SCALE, paths: parsePathGroups(icon.d).map((cmds) => cmds.map(([c, ...a]) => [c, ...a.map(r)])) };
    if (cache.size > 600) cache.clear();
    cache.set(key, s);
  }
  return s;
}

const ID = /^[a-z0-9][a-z0-9-]{0,63}$/;
const PATH_CHARS = /^[MmLlHhVvCcSsQqTtAaZz0-9eE.,+|\s-]+$/;
/** What an icon must look like to be kept: { id, label, vb: [w, h], d }. Returns a clean copy or null (a bad id, label, view box, characters in the path, or a path that does not parse). */
export function validateIcon(icon) {
  if (!icon || typeof icon !== 'object') return null;
  const { id, label, vb, d } = icon;
  if (typeof id !== 'string' || !ID.test(id) || typeof label !== 'string' || !label.trim() || label.length > 80) return null;
  if (!Array.isArray(vb) || vb.length !== 2 || !vb.every((v) => Number.isInteger(v) && v >= 1 && v <= 4096)) return null;
  if (typeof d !== 'string' || !d || d.length > 20000 || !PATH_CHARS.test(d)) return null;
  try { iconPathSpec({ vb, d }); } catch { return null; }
  return { id, label: label.trim(), vb: [vb[0], vb[1]], d };
}

/** The frame of a new icon in EMU: its longer side is 20% of the slide's shorter side, its proportions are the view box's, centred; each further element on the slide is offset a little down and right (as shapeFrame does). */
export function iconFrame(vb, slideW, slideH, n) {
  const side = Math.round(Math.min(slideW, slideH) * 0.2); const k = side / Math.max(vb[0], vb[1]);
  const w = Math.max(1, Math.round(vb[0] * k)); const h = Math.max(1, Math.round(vb[1] * k)); const step = Math.round(Math.min(slideW, slideH) * 0.04) * (n % 6);
  return { x: Math.min(Math.round((slideW - w) / 2) + step, slideW - w), y: Math.min(Math.round((slideH - h) / 2) + step, slideH - h), w, h };
}

const words = (s) => s.toLowerCase().split(/[^\p{L}\p{N}]+/u).filter(Boolean);
/**
 * Search and category filter of the library. `query`: words separated by spaces, every word must match (a name, a label word or a search term that starts with it; a word of 3 or more letters
 * also matches inside a term). Results are ranked: the label starts with the word, a word of the label starts with it, a search term starts with it (more often listed = better), a match inside a term; ties go to the shorter
 * label, then the library's order. `category`: a category id, or 'all' / '' for every icon. Returns a new array of the icons themselves (not copies).
 */
export function searchIcons(icons, { query = '', category = 'all' } = {}) {
  const pool = category && category !== 'all' ? icons.filter((ic) => ic.cats.includes(category)) : icons;
  const text = String(query || ''); const toks = words(text);
  if (!text.trim()) return pool.slice();
  if (!toks.length) return []; // something was typed, but nothing that can be searched (only punctuation): nothing matches
  const scored = [];
  pool.forEach((ic, idx) => {
    const label = ic.label.toLowerCase(); const lw = words(ic.label); const tw = words(`${ic.id} ${ic.terms || ''}`); const hay = `${label} ${ic.terms || ''}`.toLowerCase();
    let total = 0;
    for (const t of toks) {
      let s = 0;
      if (label.startsWith(t)) s = 4; else if (lw.some((w) => w.startsWith(t))) s = 3; else if (tw.some((w) => w.startsWith(t))) s = 2 + 0.1 * Math.min(5, tw.filter((w) => w.startsWith(t)).length); /* (a word the library lists several times is a stronger match) */ else if (t.length >= 3 && hay.includes(t)) s = 1;
      if (!s) { total = 0; break; }
      total += s;
    }
    if (total) scored.push([total, idx, ic]);
  });
  scored.sort((a, b) => b[0] - a[0] || a[2].label.length - b[2].label.length || a[1] - b[1]);
  return scored.map((s) => s[2]);
}
