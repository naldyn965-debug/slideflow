// The built-in commands (E2). Each one is a user intent that maps onto the operations the edit-state already has (js/model/edit-state.js: N1-N6 behaviour is reused, not re-implemented), so what a command does is exactly what the UI's
// gesture does. Commands run against ctx.edits, a throw-away COPY of the deck's edit-state (see js/model/commands.js): they can call any edit-state method freely, nothing reaches the deck's own state until the whole command has
// succeeded and its patch is applied, so a command that fails half way changes nothing.
//
// ctx (made by the execution layer): { parsed, edits, depth, slideCount, slideIndexOf(id), slideIndexOfPart(part), scene(i), sceneOf(id), effective(), run(name, args) }
//   scene(i) / sceneOf(id)  a scene of the slide built from the untouched file with the CURRENT records of ctx.edits (built again after every change: await it where the records changed in between)
//   effective()             the E1 Effective Document State of ctx.edits: geometry the commands that arrange several elements (align, distribute) measure
//   run(name, args)         another command on the same copy (batch); { ok, result } or { ok: false, reason }
//
// Command | intent
//   element.move / element.nudge / element.resize / element.rotate / element.flip / element.reset      the geometry of one element (move = to a total offset from the file, nudge = by a relative step)
//   text.edit / text.set            the text of an element of the file (the changed runs) / of a text box made in the preview (all paragraphs)
//   style.set                       the colours and text style of one element
//   element.add / icon.add / element.duplicate / element.delete
//   layer.arrange / layer.place     the stacking order (front, back, forward, backward / right above or below a sibling)
//   selection.align / selection.distribute    several elements relative to the slide / with equal gaps, measured in the effective state
//   batch.run                       an ordered list of the commands above as ONE step: all of it or none of it
import { createRegistry } from './command-registry.js';
import { styleLabel } from './edit-state.js';
import { ADDED_KINDS } from './textbox.js';
import { alignShift, distributeShifts, boxFrom, ALIGN_MODES, DISTRIBUTE_AXES, SNAP_EPS } from './align.js';
import { getEffective } from './effective.js';

const E = 12700;
const r3 = (n) => Math.round(n * 1000) / 1000; // the preview offsets are kept to 3 decimals (as the UI does)
const fail = (reason, detail) => ({ ok: false, reason, ...(detail ? { detail } : {}) });
const done = (r, result) => (r && r.ok ? { ok: true, ...(result ? { result } : {}) } : fail(r && r.reason ? r.reason : 'refused', r && r.detail));
const WORDS = { front: 'Bring to front', back: 'Send to back', forward: 'Bring forward', backward: 'Send backward' };
const ALIGN_WORDS = { left: 'Align left', hcenter: 'Align center', right: 'Align right', top: 'Align top', vcenter: 'Align middle', bottom: 'Align bottom' };
const ID = { type: 'string', max: 400 };
const NOT_MOVABLE = new Set(['group', 'alt', 'unknown']);

/** The scene that holds element `id`, or null (the id names no slide of this deck, or no element on it). */
async function sceneHolding(ctx, id) { const sc = await ctx.sceneOf(id); return sc && sc.byId && sc.byId.has(id) ? sc : null; }
const unknown = (id) => fail('unknown-element', id);

/** A command that edits one element through `act(edits, scene, args)`, which returns an edit-state result. */
const onElement = (act, result) => async (ctx, a) => { const sc = await sceneHolding(ctx, a.id); if (!sc) return unknown(a.id); const r = act(ctx.edits, sc, a); return done(r, result ? result(r, a, ctx) : { changed: !!r.changed }); };

async function slideScene(ctx, slide) { if (!(slide >= 0 && slide < ctx.slideCount)) return null; return ctx.scene(slide); }

/** The effective elements for an arrange command: { doc, els: [element] } or { fail }. Each must be placed and movable. */
async function arrangeTargets(ctx, ids) {
  if (new Set(ids).size !== ids.length) return { fail: fail('duplicate-ids') };
  const doc = await ctx.effective(); const els = [];
  for (const id of ids) {
    const el = getEffective(doc, id); if (!el) return { fail: unknown(id) };
    if (NOT_MOVABLE.has(el.kind)) return { fail: fail('not-movable', id) };
    if (!el.bounds || !el.box) return { fail: fail('unplaced', id) };
    els.push(el);
  }
  return { doc, els };
}
const slotBox = (el) => boxFrom(el.bounds.x / E, el.bounds.y / E, el.bounds.w / E, el.bounds.h / E);
const moveBy = (ctx, scenes, el, dx, dy) => { const m = ctx.edits.get(el.id); return ctx.edits.commit(scenes.get(el.slideIndex), el.id, r3((m ? m.slideDelta.dx : 0) + dx), r3((m ? m.slideDelta.dy : 0) + dy)); };
async function scenesFor(ctx, els) { const m = new Map(); for (const el of els) if (!m.has(el.slideIndex)) m.set(el.slideIndex, await ctx.scene(el.slideIndex)); return m; }

const COMMANDS = [
  {
    name: 'element.move', version: 1, summary: 'Move an element to a total offset (points, in slide space) from where the file has it. 0, 0 puts it back.',
    args: { id: ID, dx: { type: 'number' }, dy: { type: 'number' } }, label: 'Move', intent: (a) => `Move ${a.id} to an offset of ${a.dx}, ${a.dy} pt from the file`,
    run: onElement((ed, sc, a) => ed.commit(sc, a.id, a.dx, a.dy)),
  },
  {
    name: 'element.nudge', version: 1, summary: 'Move an element by a step (points, in slide space) from where it is now.',
    args: { id: ID, dx: { type: 'number' }, dy: { type: 'number' } }, label: 'Nudge', intent: (a) => `Nudge ${a.id} by ${a.dx}, ${a.dy} pt`,
    run: onElement((ed, sc, a) => { const m = ed.get(a.id); return ed.commit(sc, a.id, r3((m ? m.slideDelta.dx : 0) + a.dx), r3((m ? m.slideDelta.dy : 0) + a.dy)); }),
  },
  {
    name: 'element.resize', version: 1, summary: 'Resize an element to a frame { w, h, tx, ty } in points (size in its own axes, shift of its centre from the file frame). null puts it back to the file size.',
    args: { id: ID, frame: { type: 'object', nullable: true, fields: { w: { type: 'number' }, h: { type: 'number' }, tx: { type: 'number' }, ty: { type: 'number' } } } }, label: 'Resize',
    run: onElement((ed, sc, a) => ed.commitResize(sc, a.id, a.frame)),
  },
  {
    name: 'element.rotate', version: 1, summary: 'Turn an element to an angle in degrees, clockwise, as drawn (0 to 360). null puts it back to the file angle.',
    args: { id: ID, deg: { type: 'number', nullable: true } }, label: 'Rotate',
    run: onElement((ed, sc, a) => ed.commitRotation(sc, a.id, a.deg)),
  },
  {
    name: 'element.flip', version: 1, summary: 'Mirror an element about its centre in slide space: h = left to right, v = top to bottom.',
    args: { id: ID, axis: { type: 'enum', values: ['h', 'v'] } }, label: (a) => (a.axis === 'v' ? 'Flip vertical' : 'Flip horizontal'),
    run: onElement((ed, sc, a) => ed.commitFlip(sc, a.id, a.axis)),
  },
  {
    name: 'element.reset', version: 1, summary: 'Forget the edits of one element: all of them, or only its move, resize, rotation, text or style.',
    args: { id: ID, what: { type: 'enum', values: ['all', 'move', 'resize', 'rotation', 'text', 'style'], optional: true } }, label: 'Reset element',
    run: onElement((ed, sc, a) => {
      const what = a.what || 'all'; const v = ed.version;
      if (what === 'all') ed.discard(a.id); else if (what === 'move') return ed.commit(sc, a.id, 0, 0); else if (what === 'resize') return ed.commitResize(sc, a.id, null);
      else if (what === 'rotation') ed.discardRotation(a.id); else if (what === 'text') ed.discardText(a.id); else ed.discardStyle(a.id);
      return { ok: true, changed: ed.version !== v };
    }),
  },
  {
    name: 'text.edit', version: 1, summary: 'Set the text of an element of the file: the total change since the file, as { paras: [ { p, runs: [ { r, text } ], fill? } ] } (see edit-state commitText).',
    args: { id: ID, draft: { type: 'object', fields: { paras: { type: 'array', of: { type: 'object' } } } } }, label: 'Edit text',
    run: onElement((ed, sc, a) => ed.commitText(sc, a.id, a.draft)),
  },
  {
    name: 'text.set', version: 1, summary: 'Replace the text of a text box made in the preview: one string per paragraph.',
    args: { id: ID, paras: { type: 'array', of: { type: 'string', allowEmpty: true }, minItems: 1, maxItems: 500 } }, label: 'Edit text',
    run: async (ctx, a) => { const r = ctx.edits.setAddedText(a.id, a.paras); return done(r, { changed: !!r.changed, empty: !!r.empty }); },
  },
  {
    name: 'style.set', version: 1, summary: 'Change the style of one element: { text?: { color?, size?, font?, b?, i? }, fill?: { hex }, line?: { hex } }; null reverts (see edit-state commitStyle).',
    args: { id: ID, patch: { type: 'object' } }, label: (a) => styleLabel(a.patch),
    run: onElement((ed, sc, a) => ed.commitStyle(sc, a.id, a.patch)),
  },
  {
    name: 'element.add', version: 1, summary: 'Make a new element on a slide: a text box or a shape (rect, roundRect, ellipse, line, arrow).',
    args: { slide: { type: 'int', min: 0 }, kind: { type: 'enum', values: [...ADDED_KINDS] } }, label: (a) => (a.kind === 'textbox' ? 'Add text box' : 'Add shape'),
    run: async (ctx, a) => { const sc = await slideScene(ctx, a.slide); if (!sc) return fail('no-slide'); const r = ctx.edits.addElement(sc, a.kind); return done(r, { id: r.id }); },
  },
  {
    name: 'icon.add', version: 1, summary: 'Make an icon of the Element Library on a slide: { id, label, vb: [w, h], d } (an SVG path).',
    args: { slide: { type: 'int', min: 0 }, icon: { type: 'object' } }, label: 'Add icon',
    run: async (ctx, a) => { const sc = await slideScene(ctx, a.slide); if (!sc) return fail('no-slide'); const r = ctx.edits.addIcon(sc, a.icon); return done(r, { id: r.id }); },
  },
  {
    name: 'element.duplicate', version: 1, summary: 'Copy an element (one of the file, a copy, or one made in the preview) with its edits; the copy lands on top, slightly offset.',
    args: { id: ID }, label: 'Duplicate',
    run: onElement((ed, sc, a) => ed.duplicateElement(sc, a.id), (r) => ({ id: r.id, ...(r.selectId ? { selectId: r.selectId } : {}) })),
  },
  {
    name: 'element.delete', version: 1, summary: 'Delete an element (of the file, with everything inside it, or one made in the preview).',
    args: { id: ID }, label: 'Delete',
    run: async (ctx, a) => {
      const ed = ctx.edits; const sc = await sceneHolding(ctx, a.id);
      if (ed.isAdded(a.id)) return ed.removeAdded(a.id) ? { ok: true, result: { ids: [a.id] } } : fail('refused');
      if (!sc) return unknown(a.id);
      const r = ed.deleteNative(sc, a.id); return done(r, { ids: r.ids || [] });
    },
  },
  {
    name: 'layer.arrange', version: 1, summary: 'Change the stacking order of an element among its siblings: front, back, forward or backward.',
    args: { id: ID, to: { type: 'enum', values: ['front', 'back', 'forward', 'backward'] } }, label: (a) => WORDS[a.to] || 'Change layer order',
    run: onElement((ed, sc, a) => ed.reorderElement(sc, a.id, a.to), (r) => ({ changed: !!r.changed })),
  },
  {
    name: 'layer.place', version: 1, summary: 'Put an element right above or right below one of its siblings.',
    args: { id: ID, target: ID, side: { type: 'enum', values: ['above', 'below'] } }, label: 'Move layer',
    run: onElement((ed, sc, a) => ed.placeElement(sc, a.id, a.target, a.side), (r) => ({ changed: !!r.changed })),
  },
  {
    name: 'selection.align', version: 1, summary: `Align elements to the slide: ${ALIGN_MODES.join(', ')}. Each is measured in the effective state (its drawn bounds with every edit) and moved by the shift that puts it on the line.`,
    args: { ids: { type: 'array', of: ID, minItems: 1, maxItems: 200 }, mode: { type: 'enum', values: [...ALIGN_MODES] } }, label: (a) => ALIGN_WORDS[a.mode] || 'Align',
    intent: (a) => `${ALIGN_WORDS[a.mode] || 'Align'}: ${a.ids.length} element${a.ids.length === 1 ? '' : 's'} to the slide`,
    run: async (ctx, a) => {
      const t = await arrangeTargets(ctx, a.ids); if (t.fail) return t.fail;
      const scenes = await scenesFor(ctx, t.els); let moved = 0;
      for (const el of t.els) {
        const s = t.doc.slides[el.slideIndex]; const sh = alignShift(slotBox(el), a.mode, s.width / E, s.height / E); if (!sh) return fail('unplaced', el.id);
        if (Math.abs(sh.dx) < SNAP_EPS && Math.abs(sh.dy) < SNAP_EPS) continue;
        const r = moveBy(ctx, scenes, el, sh.dx, sh.dy); if (!r.ok) return fail(r.reason, el.id); if (r.changed) moved++;
      }
      return { ok: true, result: { moved } };
    },
  },
  {
    name: 'selection.distribute', version: 1, summary: 'Give three or more elements of one slide equal gaps along an axis (horizontal or vertical), measured in the effective state.',
    args: { ids: { type: 'array', of: ID, minItems: 3, maxItems: 200 }, axis: { type: 'enum', values: [...DISTRIBUTE_AXES] } }, label: (a) => (a.axis === 'vertical' ? 'Distribute vertically' : 'Distribute horizontally'),
    intent: (a) => `Distribute ${a.ids.length} elements ${a.axis === 'vertical' ? 'vertically' : 'horizontally'}`,
    run: async (ctx, a) => {
      const t = await arrangeTargets(ctx, a.ids); if (t.fail) return t.fail;
      if (new Set(t.els.map((e) => e.slideIndex)).size !== 1) return fail('mixed-slides');
      const plan = distributeShifts(t.els.map((el) => ({ id: el.id, box: slotBox(el) })), a.axis); if (!plan.ok) return fail(plan.reason);
      const scenes = await scenesFor(ctx, t.els); let moved = 0; const hz = a.axis === 'horizontal';
      for (const x of plan.shifts) {
        if (Math.abs(x.d) < SNAP_EPS) continue;
        const el = t.els.find((e) => e.id === x.id); const r = moveBy(ctx, scenes, el, hz ? x.d : 0, hz ? 0 : x.d); if (!r.ok) return fail(r.reason, el.id); if (r.changed) moved++;
      }
      return { ok: true, result: { moved } };
    },
  },
  {
    name: 'batch.run', version: 1, summary: 'An ordered list of commands as ONE step: each runs on the result of the one before; if any is refused, none of them is applied. Batches do not nest.',
    args: { ops: { type: 'array', of: { type: 'object', fields: { name: { type: 'string', max: 100 }, args: { type: 'object' } } }, minItems: 1, maxItems: 100 } },
    label: (a) => `Batch of ${a.ops.length}`, intent: (a) => `Batch: ${a.ops.map((o) => o.name).join(', ')}`,
    run: async (ctx, a) => {
      if (ctx.depth >= 1) return fail('nested-batch');
      const results = [];
      for (let i = 0; i < a.ops.length; i++) {
        const o = a.ops[i]; if (o.name === 'batch.run') return fail('nested-batch', `op ${i}`);
        const r = await ctx.run(o.name, o.args);
        if (!r.ok) return fail('op-failed', `op ${i} (${o.name}): ${r.reason}${r.detail ? ' - ' + r.detail : ''}`);
        results.push(r.result === undefined ? null : r.result);
      }
      return { ok: true, result: { results } };
    },
  },
];

/** Register the built-in commands on `registry`. */
export function registerBuiltins(registry) { for (const c of COMMANDS) registry.register(c); return registry; }
/** A new registry with the built-in commands (not sealed: a caller may add its own, then seal()). */
export function createDefaultRegistry() { return registerBuiltins(createRegistry()); }
export const BUILTIN_NAMES = Object.freeze(COMMANDS.map((c) => c.name));
