// Alignment, distribution and snapping maths (Phase 3.2.7-F). Pure functions on boxes in SLIDE POINTS: no DOM, no scene, no edit-state, no imports. The selection controller (js/render/selection.js) measures the
// frames it draws, asks this module where they should go, and moves them through its own move preview / edit-state commit (the drag system of 3.2.3), so nothing here moves anything or knows about the PPTX.
//
// A box is { l, t, r, b, cx, cy, w, h } (left, top, right, bottom, centre, size). boxFrom() / aabb() make one; aabb() takes a frame's centre, size and rotation and returns the box that encloses it.
//
// ALIGN (alignShift): where an element's box goes relative to the SLIDE: left / hcenter / right edge, top / vcenter / bottom edge. The result is the shift { dx, dy } to add to the element's position.
// DISTRIBUTE (distributeShifts): three or more boxes along one axis get EQUAL GAPS between neighbours. They are put in order by their left (top) edge; the first one stays, the span ends where the box with the
//   furthest right (bottom) edge ended; the sizes stay as they are. Refused when the boxes together are wider than that span (equal gaps would need them to overlap).
// SNAP (snapMove / guidesFor): while a box is dragged, each of its three lines per axis (left / centre / right, top / middle / bottom) is compared with the lines of the slide (edges and centre) and of the other
//   boxes; when the nearest pair is within `threshold` the box is shifted onto it. The threshold is a distance, the caller works it out from screen pixels, so it is small on screen at any zoom. The result
//   depends only on the box and the targets given (no memory), so an element is never held back: once it is further than the threshold from every line it is exactly where the pointer put it.
export const ALIGN_MODES = Object.freeze(['left', 'hcenter', 'right', 'top', 'vcenter', 'bottom']);
export const DISTRIBUTE_AXES = Object.freeze(['horizontal', 'vertical']);
export const SNAP_EPS = 0.01; // points: two lines closer than this are the same line (float noise of a drawn frame, 3-decimal rounding of the preview offset)

const fin = (v) => typeof v === 'number' && Number.isFinite(v);

/** A box from its top-left corner and size. */
export function boxFrom(l, t, w, h) {
  return { l, t, r: l + w, b: t + h, cx: l + w / 2, cy: t + h / 2, w, h };
}

/** The box enclosing a frame of size w x h centred on (cx, cy) and turned by `rotDeg` degrees (0 for the elements made in the preview, which are never rotated). */
export function aabb(cx, cy, w, h, rotDeg = 0) {
  const t = (rotDeg * Math.PI) / 180; const c = Math.abs(Math.cos(t)); const s = Math.abs(Math.sin(t));
  const bw = w * c + h * s; const bh = w * s + h * c;
  return boxFrom(cx - bw / 2, cy - bh / 2, bw, bh);
}

const okBox = (b) => !!b && ['l', 't', 'r', 'b', 'cx', 'cy'].every((k) => fin(b[k]));

/** The shift { dx, dy } that puts `box` on the slide's left / horizontal centre / right / top / vertical centre / bottom, or null for an unknown mode, a bad box or a slide with no size. */
export function alignShift(box, mode, slideW, slideH) {
  if (!okBox(box) || !(slideW > 0) || !(slideH > 0) || !ALIGN_MODES.includes(mode)) return null;
  switch (mode) {
    case 'left': return { dx: -box.l, dy: 0 };
    case 'hcenter': return { dx: slideW / 2 - box.cx, dy: 0 };
    case 'right': return { dx: slideW - box.r, dy: 0 };
    case 'top': return { dx: 0, dy: -box.t };
    case 'vcenter': return { dx: 0, dy: slideH / 2 - box.cy };
    default: return { dx: 0, dy: slideH - box.b }; // 'bottom'
  }
}

/**
 * Equal gaps between three or more boxes along one axis. `items` = [{ id, box }]. Returns { ok: true, gap, changed, shifts: [{ id, d }] } (one shift per item, in the order given, along the axis; `changed` is false when
 * every shift is below SNAP_EPS: already evenly spaced) or { ok: false, reason }: 'bad-axis', 'bad-items', 'few' (fewer than three), 'no-room' (the boxes together are wider than the span they cover).
 */
export function distributeShifts(items, axis) {
  if (!DISTRIBUTE_AXES.includes(axis)) return { ok: false, reason: 'bad-axis' };
  if (!Array.isArray(items) || !items.every((x) => x && okBox(x.box))) return { ok: false, reason: 'bad-items' };
  if (items.length < 3) return { ok: false, reason: 'few' };
  const hz = axis === 'horizontal';
  const lo = (b) => (hz ? b.l : b.t); const hi = (b) => (hz ? b.r : b.b); const mid = (b) => (hz ? b.cx : b.cy); const size = (b) => hi(b) - lo(b);
  const order = items.map((x, k) => ({ x, k })).sort((p, q) => lo(p.x.box) - lo(q.x.box) || mid(p.x.box) - mid(q.x.box) || p.k - q.k);
  const start = lo(order[0].x.box); const end = Math.max(...items.map((x) => hi(x.box)));
  const sum = items.reduce((s, x) => s + size(x.box), 0); const n = items.length;
  const gap = (end - start - sum) / (n - 1);
  if (gap < -SNAP_EPS) return { ok: false, reason: 'no-room' };
  const g = gap < 0 ? 0 : gap; let pos = start; const d = new Array(n);
  for (const { x, k } of order) { d[k] = pos - lo(x.box); pos += size(x.box) + g; }
  return { ok: true, gap: g, changed: d.some((v) => Math.abs(v) > SNAP_EPS), shifts: items.map((x, k) => ({ id: x.id, d: d[k] })) };
}

const xs = (b) => [b.l, b.cx, b.r]; const ys = (b) => [b.t, b.cy, b.b];
/** The smallest signed distance from a feature to a line when it is within `thr`, or null. The first of equal distances wins (features left / centre / right, lines slide first). */
function nearest(features, lines, thr) {
  let best = null;
  for (const f of features) for (const v of lines) { const d = v - f; if (Math.abs(d) <= thr && (best === null || Math.abs(d) < Math.abs(best))) best = d; }
  return best;
}
const slideX = (s) => [0, s.w / 2, s.w]; const slideY = (s) => [0, s.h / 2, s.h];

/**
 * The shift that snaps `box` onto the nearest line of the slide (edges and centre) or of `targets` = [{ id, box }] on each axis, when one is within `threshold` points. Returns { dx, dy } (0 on an axis with no line
 * in reach). A bad box, a bad slide or a threshold that is not positive snaps nothing.
 */
export function snapMove(box, targets, slide, threshold) {
  if (!okBox(box) || !slide || !(slide.w > 0) || !(slide.h > 0) || !(threshold > 0)) return { dx: 0, dy: 0 };
  const list = (Array.isArray(targets) ? targets : []).filter((t) => t && okBox(t.box));
  const dx = nearest(xs(box), [...slideX(slide), ...list.flatMap((t) => xs(t.box))], threshold);
  const dy = nearest(ys(box), [...slideY(slide), ...list.flatMap((t) => ys(t.box))], threshold);
  return { dx: dx === null ? 0 : dx, dy: dy === null ? 0 : dy };
}

/**
 * The guide lines to draw for `box` where it is NOW: every line of the slide or of a target that one of the box's own lines lies on (within SNAP_EPS). Returns [{ axis: 'x' | 'y', at, from, to }]:
 * a vertical guide ('x') is the line x = at from y = from to y = to; lines of the slide run its whole size, lines of another box run from the box to that box (and the box between them), and guides on the
 * same line are one guide. Sorted by axis, then position.
 */
export function guidesFor(box, targets, slide) {
  if (!okBox(box) || !slide || !(slide.w > 0) || !(slide.h > 0)) return [];
  const out = [];
  const add = (axis, at, from, to) => {
    const g = out.find((q) => q.axis === axis && Math.abs(q.at - at) <= SNAP_EPS);
    if (g) { g.from = Math.min(g.from, from); g.to = Math.max(g.to, to); } else out.push({ axis, at, from, to });
  };
  const hit = (features, v) => features.some((f) => Math.abs(f - v) <= SNAP_EPS);
  for (const v of slideX(slide)) if (hit(xs(box), v)) add('x', v, 0, slide.h);
  for (const v of slideY(slide)) if (hit(ys(box), v)) add('y', v, 0, slide.w);
  for (const t of Array.isArray(targets) ? targets : []) {
    if (!t || !okBox(t.box)) continue;
    for (const v of xs(t.box)) if (hit(xs(box), v)) add('x', v, Math.min(box.t, t.box.t), Math.max(box.b, t.box.b));
    for (const v of ys(t.box)) if (hit(ys(box), v)) add('y', v, Math.min(box.l, t.box.l), Math.max(box.r, t.box.r));
  }
  return out.sort((p, q) => (p.axis === q.axis ? p.at - q.at : p.axis < q.axis ? -1 : 1));
}
