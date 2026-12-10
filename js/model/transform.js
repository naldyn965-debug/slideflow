// Rotation and flip maths (Native N6-A). Pure functions: no DOM, no edit-state, no scene writes. An element's OWN transform lives in its <a:xfrm> (rot, flipH, flipV: acting about the element's centre, inside its
// parent's child space); what the person sees is the DRAWN transform: the parent's matrix times that. The renderer draws a frame turned by decompose(W).rot with the picture mirrored when decompose(W).flipX is set (a
// vertical flip is a horizontal flip plus a 180 degree turn), so "the drawn rotation" below always means decompose(...).rot, the angle the selection outline and the rotation handle follow.
//
// The person works in slide space (turn this by 30 degrees, mirror it left to right); the file stores the own values. These functions convert one into the other for any parent (the slide, a rotated / flipped / scaled
// group, any depth): `L` is the linear part [a, b, c, d] of the parent child space -> slide matrix (edit-state's parentLinear: it does not depend on the element's own rotation or flips).
//   - drawn(L, own, w, h)                 the drawn { rot, flipX, shear } of an element whose own values are `own`;
//   - ownForRotation(L, own, w, h, deg)   the own rot that draws the element turned to `deg`, its own flips as they are;
//   - ownForFlip(L, own, w, h, axis)      the own values that draw the element mirrored left-right ('h') or top-bottom ('v') about its centre, in SLOT space (not in the element's own axes).
// Both solve the one equation drawn(...).rot = target numerically (a parent with a uniform scale gives an exact slope of +1 / -1; a non-uniform scale under a rotation is only approximately turned by the same
// angle, which is why a solution is verified and null is returned when none exists).
import { localMatrix, decompose, mul } from './scene.js';

export const SNAP_DEG = 15; // Shift while rotating snaps the drawn angle to this step
const RAD = Math.PI / 180;
const num = (v) => typeof v === 'number' && Number.isFinite(v);

/** Degrees in [0, 360). */
export const norm360 = (d) => { const x = ((d % 360) + 360) % 360; return Math.abs(x - 360) < 1e-9 ? 0 : x; };
/** Degrees in (-180, 180]. */
export const norm180 = (d) => { const x = norm360(d); return x > 180 ? x - 360 : x; };
/** The precision rotations are kept at: 0.001 degree (60 units of the file's 1/60000 degree). */
export const roundDeg = (d) => { const x = Math.round(norm360(d) * 1000) / 1000; return x >= 360 ? 0 : x; };
/** `d` snapped to the nearest multiple of `step` degrees, in [0, 360). */
export const snapDeg = (d, step = SNAP_DEG) => norm360(Math.round(d / step) * step);
/** Whether two own transforms are the same (rotation within `tol` degree, default 0.0005; same flips). */
export const sameOwn = (a, b, tol = 5e-4) => !!a && !!b && Math.abs(norm180((a.rot || 0) - (b.rot || 0))) < tol && !!a.flipH === !!b.flipH && !!a.flipV === !!b.flipV;

const lin = (L) => [L[0], L[1], L[2], L[3], 0, 0];
const ownBox = (own, w, h) => ({ x: 0, y: 0, w, h, rot: own.rot || 0, flipH: !!own.flipH, flipV: !!own.flipV });

/** The drawn transform { rot, flipX, shear } of an element with own values `own` ({ rot, flipH, flipV }) and size w x h (EMU) in a parent whose linear part is `L`. */
export function drawn(L, own, w, h) {
  const d = decompose(mul(lin(L), localMatrix(ownBox(own, w, h))), w, h);
  return { rot: d.rot, flipX: d.flipX, shear: d.shear };
}

/** The own rotation (degrees, [0, 360), 0.001 precision) that draws an element with own flips `own` turned to `deg`, or null when there is none (a parent that cannot be inverted, a skew that cannot be matched). */
export function solveRot(L, own, w, h, deg) {
  if (!Array.isArray(L) || L.length < 4 || !L.every(num) || !num(w) || !num(h) || !num(deg)) return null;
  const f = (r) => drawn(L, { ...own, rot: r }, w, h).rot;
  const err = (r) => norm180(f(r) - deg);
  const r0 = f(0); const r90 = f(90);
  if (!num(r0) || !num(r90)) return null;
  const sgn = norm180(r90 - r0) >= 0 ? 1 : -1; // a parent that reverses the orientation (an odd number of flips) turns the drawn element the other way
  let r = norm360(sgn * (deg - r0));
  for (let k = 0; k < 40 && Math.abs(err(r)) > 1e-9; k++) { // exact in one step for a uniform parent; a few steps for a skewed one
    const dr = 1e-3; const slope = norm180(f(r + dr) - f(r)) / dr;
    if (!(Math.abs(slope) > 1e-6)) return null;
    r = norm360(r - err(r) / slope);
  }
  const out = roundDeg(r);
  return Math.abs(err(out)) < 2e-3 ? out : null;
}

/** The own values that draw the element turned to the drawn rotation `deg` (flips unchanged), or null. */
export function ownForRotation(L, own, w, h, deg) {
  const rot = solveRot(L, own, w, h, deg);
  return rot == null ? null : { rot, flipH: !!own.flipH, flipV: !!own.flipV };
}

/**
 * The own values that draw the element mirrored about its centre: 'h' = left to right, 'v' = top to bottom, both in SLOT space (the mirror line is vertical / horizontal on the slide, whatever the element's own
 * rotation or its parents' are). Like PowerPoint's Flip Horizontal / Vertical: the own flipH (or flipV) is toggled and the own rotation is turned to the angle that makes the drawn result the mirror image.
 * Returns { rot, flipH, flipV } or null.
 */
export function ownForFlip(L, own, w, h, axis) {
  if (axis !== 'h' && axis !== 'v') return null;
  if (!Array.isArray(L) || L.length < 4 || !L.every(num) || !num(w) || !num(h)) return null;
  const now = mul(lin(L), localMatrix(ownBox(own, w, h))); // the drawn matrix (centre aside: a mirror about the element's own centre does not move it)
  const S = axis === 'h' ? [-1, 0, 0, 1, 0, 0] : [1, 0, 0, -1, 0, 0];
  const want = decompose(mul(S, [now[0], now[1], now[2], now[3], 0, 0]), w, h);
  const flips = { flipH: axis === 'h' ? !own.flipH : !!own.flipH, flipV: axis === 'v' ? !own.flipV : !!own.flipV };
  const rot = solveRot(L, { rot: 0, ...flips }, w, h, want.rot);
  if (rot == null) return null;
  const got = drawn(L, { rot, ...flips }, w, h);
  return got.flipX === want.flipX ? { rot, ...flips } : null; // (toggling one flip always reverses the orientation; anything else means the parent could not be matched)
}

/** The angle (degrees clockwise from "up", [0, 360)) of the point (px, py) as seen from (cx, cy) on the slide (y grows downwards). */
export const angleAt = (cx, cy, px, py) => norm360(Math.atan2(px - cx, -(py - cy)) / RAD);
