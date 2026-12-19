// Shared pure helpers and constants of the template analysis (E0): numbers, colour maths, the size-adaptive floors and the few constants
// the resolver and the analysis both use. No DOM, no I/O, no imports. Moved out of design.js unchanged; design.js re-exports the public names.
export const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
export const DEFAULT_CLRMAP = { bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2' };
export const RTL = /[\u0590-\u08FF\uFB1D-\uFDFF\uFE70-\uFEFF]/;
export const EMPTY_THEME = { name: null, part: null, colors: {}, fonts: {}, missing: true };
export const CLASSES = ['title', 'section', 'text', 'image', 'comparison', 'chart-table', 'closing', 'other'];

// ---------- small utils ----------
export const median = (a) => { if (!a.length) return null; const s = [...a].sort((x, y) => x - y); const m = s.length >> 1; return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2; };
export const pctile = (a, p) => { if (!a.length) return null; const s = [...a].sort((x, y) => x - y); return s[Math.min(s.length - 1, Math.floor(p * (s.length - 1) + 0.5))]; };
export const r1 = (n) => (n == null ? null : Math.round(n * 10) / 10);
export const r2 = (n) => (n == null ? null : Math.round(n * 100) / 100);

// ---------- size-adaptive floors (v4) ----------
// Every point floor below is written for a 13.333 x 7.5 in (16:9, 12192000 x 6858000 EMU) slide. A slide of another size holds proportionally larger
// or smaller text, so each floor is multiplied by one factor s (approved formula, Phase 2.5 Step 3):
//   wr = slide width / 12192000     hr = slide height / 6858000
//   s  = clamp(min(max(wr, hr), 1.2 * sqrt(wr * hr)), 0.25, 4)
// max(wr, hr) follows the larger dimension; the second term (geometric mean of the two ratios) keeps an extreme aspect ratio (banner, portrait) from
// scaling by its long side alone. Contrast ratios (4.5:1 / 3:1) and margins (% of the slide) are already size-independent and are NOT scaled.
const REF_W = 12192000; const REF_H = 6858000;
export function sizeScale(W, H) {
  if (!(W > 0) || !(H > 0)) return 1; // the parser rejects such sizes; never divide by zero here
  const wr = W / REF_W; const hr = H / REF_H;
  return Math.min(4, Math.max(0.25, Math.min(Math.max(wr, hr), 1.2 * Math.sqrt(wr * hr))));
}
/** The floors in points for one slide size, rounded to 0.1 pt (the precision run sizes are kept at). At 16:9 / 4:3 widths they equal the v3 constants. */
export function sizeFloors(W, H) {
  const s = sizeScale(W, H); const f = (pt) => r1(pt * s);
  return { scale: s, body: f(16), title: f(28), footer: f(12), small: f(12), lowBody: f(14), large: f(18), largeBold: f(14) };
}
export const topKey = (map) => [...map.entries()].sort((a, b) => b[1] - a[1])[0]?.[0] ?? null;
export const bump = (map, k, v = 1) => map.set(k, (map.get(k) || 0) + v);
export const tick = () => new Promise((r) => setTimeout(r));

// ---------- colour ----------
export const toRgb = (h) => [0, 2, 4].map((i) => parseInt(h.slice(i, i + 2), 16));
export const toHex = (rgb) => rgb.map((v) => Math.round(Math.min(255, Math.max(0, v))).toString(16).padStart(2, '0')).join('').toUpperCase();
export function lumTransform(hex, mod, off) {
  const [r, g, b] = toRgb(hex).map((v) => v / 255);
  const max = Math.max(r, g, b); const min = Math.min(r, g, b); const d = max - min;
  let l = (max + min) / 2; let s = 0; let h = 0;
  if (d) {
    s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
    h = (max === r ? (g - b) / d + (g < b ? 6 : 0) : max === g ? (b - r) / d + 2 : (r - g) / d + 4) / 6;
  }
  l = Math.min(1, Math.max(0, l * mod + off));
  if (!s) return toHex([l * 255, l * 255, l * 255]);
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s; const p = 2 * l - q;
  const f = (t) => { t = (t + 1) % 1; return t < 1 / 6 ? p + (q - p) * 6 * t : t < 1 / 2 ? q : t < 2 / 3 ? p + (q - p) * (2 / 3 - t) * 6 : p; };
  return toHex([f(h + 1 / 3) * 255, f(h) * 255, f(h - 1 / 3) * 255]);
}
export const relLum = (hex) => { const [r, g, b] = toRgb(hex).map((v) => { v /= 255; return v <= 0.03928 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4; }); return 0.2126 * r + 0.7152 * g + 0.0722 * b; };
export const contrast = (a, b) => { const x = relLum(a); const y = relLum(b); return (Math.max(x, y) + 0.05) / (Math.min(x, y) + 0.05); };
export const isNeutral = (hex) => { const c = toRgb(hex); return Math.max(...c) - Math.min(...c) < 30; };
/** `top` colour at `alpha` painted over `under` (both hex). */
export const over = (top, alpha, under) => (alpha == null || alpha >= 1 ? top : toHex(toRgb(top).map((v, k) => v * alpha + toRgb(under)[k] * (1 - alpha))));
