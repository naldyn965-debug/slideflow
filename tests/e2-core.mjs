// E2 core test: commands, patches, journal, undo / redo and replay on REAL decks. This module has no imports of the project: tests/e2-commands.mjs loads it in the page of headless Chromium (a real DOM; the app's own
// vendor/jszip is on the page) and calls runCore({ mod, fixture }), where mod(path) imports a project module and fixture(name) returns the bytes of a deck of tests/fixtures. It returns { pass, fail: [lines], notes }.
export async function runCore({ mod, fixture }) {
  const R = { pass: 0, fail: [], notes: [] };
  const ok = (c, m, extra) => { if (c) R.pass++; else R.fail.push(m + (extra !== undefined ? '  -> ' + JSON.stringify(extra).slice(0, 500) : '')); };
  const same = (a, b) => JSON.stringify(a) === JSON.stringify(b);
  const throws = (f) => { try { f(); return false; } catch { return true; } };
  const prng = (seed) => { let s = seed >>> 0; return () => { s = (Math.imul(s, 1664525) + 1013904223) >>> 0; return s / 4294967296; }; };
  const sha = async (u8) => [...new Uint8Array(await crypto.subtle.digest('SHA-256', u8))].map((b) => b.toString(16).padStart(2, '0')).join('');
  const E = 12700;
  const [ES, EF, CM, CS, CR, P, ID] = await Promise.all(['js/model/edit-state.js', 'js/model/effective.js', 'js/model/commands.js', 'js/model/command-set.js', 'js/model/command-registry.js', 'js/model/patch.js', 'js/model/identity.js'].map(mod));
  const { parsePptx } = await mod('js/pptx/parser.js');
  const load = async (f) => parsePptx(await fixture(f));
  const N4 = await load('n4-duplicate.pptx'); const N3 = await load('n3-layers.pptx'); const ST = await load('p326a-styles.pptx'); const UNS = await load('p31-unsupported.pptx'); const IMG = await load('n3-images.pptx');
  const mk = (parsed, o = {}) => CM.createCommandLog(parsed, { edits: ES.createEditState(), ...o });
  const eff = (log, parsed) => EF.effectiveDocument(parsed, log.edits);
  const snap = (log) => log.edits.contentSnapshot();
  const MOVABLE = (e) => e.box && !e.hidden && !['group', 'alt', 'unknown', 'chart', 'table', 'frame', 'diagram', 'ole', 'content'].includes(e.kind);
  const firstOf = (doc, si, pred) => doc.slides[si].elements.find(pred);
  const sig = async (log, parsed) => EF.effectiveSignature(await eff(log, parsed));
  const exec = async (log, name, args) => log.execute(name, args);

  // ---------- 1. a command, its patch, its entry ----------
  {
    const log = mk(N4); const d0 = await eff(log, N4); const sh = firstOf(d0, 0, (e) => e.kind === 'shape' && MOVABLE(e));
    const c0 = snap(log); ok(P.SLOTS.every((k, i) => Object.keys(c0)[i] === k), 'contentSnapshot has the eight slots of patch.js in the same order');
    const r1 = await exec(log, 'element.move', { id: sh.id, dx: 12, dy: 7 }); const c1 = snap(log);
    ok(r1.ok && r1.changed && r1.seq === 1 && r1.label === 'Move' && log.length === 1 && log.cursor === 1, 'execute: ok, changed, step 1, journal has it', r1.reason);
    const op = r1.patch.slots.moves.ops[0];
    ok(Object.keys(r1.patch.slots).length === 1 && r1.patch.slots.moves.ops.length === 1 && op.key === sh.id && op.before === null && op.after.slideDelta.dx === 12 && op.after.slideDelta.dy === 7, 'the patch holds exactly the one record that was made, with its exact values');
    ok(P.checkPatch(r1.patch).ok && r1.patch.schema === 1 && r1.patch.kind === 'sf-patch' && /^[0-9a-f]{16}$/.test(r1.patch.digest), 'the patch is well formed, schema 1, with a checksum');
    const ap = P.applyPatch(c0, r1.patch); ok(ap.ok && P.sameContent(ap.content, c1), 'applying the patch to the content before gives exactly the content after');
    const r2 = await exec(log, 'element.move', { id: sh.id, dx: 3, dy: 4 }); const op2 = r2.patch.slots.moves.ops[0];
    ok(same(op2.before, op.after) && op2.after.slideDelta.dx === 3, 'the second patch begins with exactly the record the first one ended with (before / after chain)');
    const e1 = log.entry(1); ok(e1.command.name === 'element.move' && e1.command.version === 1 && same(e1.command.args, { id: sh.id, dx: 12, dy: 7 }) && e1.digest.before === P.contentDigest(c0) && e1.digest.after === P.contentDigest(c1) && Object.isFrozen(e1) && Object.isFrozen(e1.patch), 'the entry keeps the command (name, version, arguments), the checksums before and after, and is frozen');
    ok(e1.effective && e1.effective.before === EF.effectiveSignature(d0) && e1.effective.after !== e1.effective.before && e1.effective.impact.modifiedExisting === 1 && e1.effective.impact.slides === 1, 'the entry keeps the E1 effective signatures and the counts of the change', e1.effective);
    const dEff = EF.diffEffective(d0, await eff(log, N4)); ok(dEff.modified.length === 1 && dEff.modified[0].id === sh.id, 'the effective state shows the element modified (and only it)');
    const nUndo = log.edits.history.undoCount; const v = log.edits.version;
    const r3 = await exec(log, 'element.move', { id: sh.id, dx: 3, dy: 4 }); ok(r3.ok && r3.changed === false && log.length === 2 && log.edits.history.undoCount === nUndo && log.edits.version === v, 'the same command again changes nothing: no step, no history entry, the content version does not move');
    const r4 = await exec(log, 'element.move', { id: sh.id, dx: 0, dy: 0 }); ok(r4.ok && r4.patch.slots.moves.ops[0].after === null && snap(log).moves.length === 0, 'moving back to 0, 0 is a deletion of the record in the patch');
    ok(log.edits.history.undoLabels().join() === 'Move,Move,Move', 'each command is ONE step of the N5 history, named like the command', log.edits.history.undoLabels());
  }

  // ---------- 2. intent and result are kept apart ----------
  {
    const log = mk(N4); const d0 = await eff(log, N4); const sh = firstOf(d0, 0, (e) => e.kind === 'shape' && MOVABLE(e));
    const a = await exec(log, 'element.nudge', { dy: 0, dx: 5, id: sh.id }); const b = await exec(log, 'element.nudge', { id: sh.id, dx: 5, dy: 0 });
    ok(a.ok && b.ok && same(Object.keys(log.entry(1).command.args), ['id', 'dx', 'dy']) && same(log.entry(1).command.args, log.entry(2).command.args), 'arguments are normalised: the same intent given in another key order is recorded identically');
    ok(log.entry(1).patch.slots.moves.ops[0].after.slideDelta.dx === 5 && log.entry(2).patch.slots.moves.ops[0].after.slideDelta.dx === 10, 'a nudge records the RELATIVE intent (5) but its patch holds the exact absolute result (5, then 10)');
    ok(/Nudge/.test(log.entry(2).intent) && log.entry(2).label === 'Nudge', 'the entry keeps a sentence for the intent');
    const mv = await exec(log, 'selection.align', { ids: [sh.id], mode: 'left' }); const en = log.entry(3);
    ok(mv.ok && same(en.command.args, { ids: [sh.id], mode: 'left' }) && en.patch.slots.moves && en.label === 'Align left', 'an align keeps its intent (ids, mode) and its patch holds the moves it made');
  }

  // ---------- 3. every built-in command, on real decks ----------
  {
    const used = new Set(); const log = mk(N4); const stepsOf = (l) => l.edits.history.undoCount;
    const run = async (l, name, args, label, why) => { const n0 = stepsOf(l); const r = await exec(l, name, args); used.add(name); ok(r.ok && r.changed, `${name}: ${why || 'ok'}`, r.reason ? { reason: r.reason, detail: r.detail } : r.changed); if (label) ok(l.edits.history.undoLabel === label && stepsOf(l) === n0 + 1, `${name}: ONE history step named "${label}"`, l.edits.history.undoLabels().slice(-2)); return r; };
    let d = await eff(log, N4); const els = d.slides[0].elements; const sh = els.filter((e) => e.kind === 'shape' && MOVABLE(e)); const tx = els.find((e) => e.kind === 'shape' && e.plain && e.plain.trim());
    await run(log, 'element.move', { id: sh[0].id, dx: 10, dy: 10 }, 'Move');
    await run(log, 'element.nudge', { id: sh[0].id, dx: 2.5, dy: -1 }, 'Nudge');
    await run(log, 'element.resize', { id: sh[1].id, frame: { w: sh[1].box.w / E + 20, h: sh[1].box.h / E + 10, tx: 0, ty: 0 } }, 'Resize');
    await run(log, 'element.rotate', { id: sh[1].id, deg: 77 }, 'Rotate');
    await run(log, 'element.flip', { id: sh[1].id, axis: 'h' }, 'Flip horizontal'); await run(log, 'element.flip', { id: sh[1].id, axis: 'v' }, 'Flip vertical');
    await run(log, 'element.reset', { id: sh[1].id, what: 'rotation' }, 'Reset element', 'reset only the rotation');
    await run(log, 'style.set', { id: sh[2].id, patch: { fill: { hex: 'CC3300' } } }, 'Change fill colour');
    const para = tx.text.paras.findIndex((p) => p.runs.some((r) => !r.br)); const run0 = tx.text.paras[para].runs.findIndex((r) => !r.br);
    await run(log, 'text.edit', { id: tx.id, draft: { paras: [{ p: para, runs: [{ r: run0, text: 'Changed by a command' }] }] } }, 'Edit text');
    ok((await eff(log, N4)).slides[0].elements.find((e) => e.id === tx.id).plain.includes('Changed by a command'), 'text.edit: the effective state shows the new text');
    const addR = await run(log, 'element.add', { slide: 0, kind: 'rect' }, 'Add shape'); const addT = await run(log, 'element.add', { slide: 0, kind: 'textbox' }, 'Add text box');
    ok(/^ppt\/slides\/slide1\.xml#\d+$/.test(addR.result.id) && addR.result.id !== addT.result.id, 'element.add returns the id of the new element in its result', [addR.result, addT.result]);
    await run(log, 'text.set', { id: addT.result.id, paras: ['Hello', 'World'] }, 'Edit text');
    await run(log, 'icon.add', { slide: 0, icon: { id: 't-sq', label: 'Square', vb: [24, 24], d: 'M2 2H22V22H2Z' } }, 'Add icon');
    const dup = await run(log, 'element.duplicate', { id: addR.result.id }, 'Duplicate'); const img = els.find((e) => e.kind === 'image' && e.box && !e.parentId);
    const dupN = await run(log, 'element.duplicate', { id: img.id }, 'Duplicate', 'a picture of the file with its relationship'); ok(dupN.patch.slots.added.ops[0].after.rels.length >= 1, 'duplicating a picture records its new relationship in the patch');
    await run(log, 'layer.arrange', { id: dup.result.id, to: 'back' }, 'Send to back'); await run(log, 'layer.place', { id: dup.result.id, target: addR.result.id, side: 'above' }, 'Move layer');
    d = await eff(log, N4); const three = [sh[0].id, sh[2].id, sh[3].id]; // (three that fit side by side on the slide; the others are too wide to be distributed)
    await run(log, 'selection.distribute', { ids: three, axis: 'horizontal' }, 'Distribute horizontally');
    await run(log, 'selection.align', { ids: [sh[0].id, sh[2].id], mode: 'hcenter' }, 'Align center');
    await run(log, 'element.delete', { id: addT.result.id }, 'Delete', 'an element made in the preview'); await run(log, 'element.delete', { id: sh[3].id }, 'Delete', 'an element of the file');
    const b = await run(log, 'batch.run', { ops: [{ name: 'element.nudge', args: { id: sh[0].id, dx: 1, dy: 1 } }, { name: 'element.add', args: { slide: 0, kind: 'ellipse' } }] }, 'Batch of 2'); ok(b.result.results.length === 2 && b.result.results[1].id, 'batch.run returns the result of each op');
    await run(log, 'element.reset', { id: sh[0].id }, 'Reset element', 'reset everything of one element');
    const missing = CS.BUILTIN_NAMES.filter((n) => !used.has(n)); ok(missing.length === 0, 'every built-in command was run on a real deck', missing);
    ok(same(CS.BUILTIN_NAMES.slice().sort(), CS.createDefaultRegistry().names()) && CS.BUILTIN_NAMES.length === 18, 'the registry lists the 18 built-in commands');
    { const c0 = snap(mk(N4)); const J0 = log.journal(); const full = snap(log); const nn = log.length; let u = 0; while (log.canUndo) { const r = await log.undo(); if (!r.ok) break; u++; }
      ok(u === nn && P.sameContent(snap(log), c0) && log.edits.idLedger().shapes !== undefined, `undoing all ${nn} steps of the 18-command sequence (every kind of record and order) gives the untouched content`);
      let rr = 0; while (log.canRedo) { const r = await log.redo(); if (!r.ok) break; rr++; } ok(rr === nn && P.sameContent(snap(log), full) && same(log.journal().entries, J0.entries), 'and redoing them all gives exactly the content the sequence ended with'); }
    // the whole sequence is consistent: every checksum chains
    const J = log.journal(); ok(CM.readJournal(J).ok, 'the journal of this long sequence reads back as valid', CM.readJournal(J).detail);
  }

  // ---------- 4. refusals change nothing ----------
  {
    const log = mk(N4); const d0 = await eff(log, N4); const sh = firstOf(d0, 0, (e) => e.kind === 'shape' && MOVABLE(e)); const grp = d0.slides[1].elements.find((e) => e.kind === 'group');
    await exec(log, 'element.delete', { id: firstOf(d0, 0, (e) => e.kind === 'shape' && MOVABLE(e) && e.id !== sh.id).id });
    const gone = (await log.edits.listDeleted())[0].id;
    const state = () => JSON.stringify([snap(log), log.edits.idLedger(), log.length, log.cursor, log.edits.version, log.edits.history.undoCount, log.edits.history.redoCount]);
    const before = state();
    const cases = [
      ['unknown command', 'no.such', {}, 'unknown-command'], ['unknown element', 'element.move', { id: 'ppt/slides/slide1.xml#99999', dx: 1, dy: 1 }, 'unknown-element'], ['an id that names no slide', 'element.move', { id: 'zzz', dx: 1, dy: 1 }, 'unknown-element'],
      ['a deleted element', 'element.move', { id: gone, dx: 1, dy: 1 }, 'deleted'], ['a group', 'element.move', { id: grp.id, dx: 1, dy: 1 }, 'not-movable'],
      ['an extra argument', 'element.move', { id: sh.id, dx: 1, dy: 1, zz: 1 }, 'bad-args'], ['a string for a number', 'element.move', { id: sh.id, dx: '1', dy: 1 }, 'bad-args'], ['NaN', 'element.move', { id: sh.id, dx: NaN, dy: 1 }, 'bad-args'],
      ['Infinity', 'element.nudge', { id: sh.id, dx: Infinity, dy: 1 }, 'bad-args'], ['a missing argument', 'element.move', { id: sh.id, dx: 1 }, 'bad-args'], ['null arguments', 'element.move', null, 'bad-args'],
      ['a bad enum', 'layer.arrange', { id: sh.id, to: 'sideways' }, 'bad-args'], ['distribute with two', 'selection.distribute', { ids: [sh.id, sh.id], axis: 'horizontal' }, 'bad-args'],
      ['align an unknown element', 'selection.align', { ids: [sh.id, 'ppt/slides/slide1.xml#99999'], mode: 'left' }, 'unknown-element'], ['align the same id twice', 'selection.align', { ids: [sh.id, sh.id], mode: 'left' }, 'duplicate-ids'],
      ['align a group', 'selection.align', { ids: [sh.id, grp.id], mode: 'left' }, 'not-movable'], ['an add on a slide that is not there', 'element.add', { slide: 99, kind: 'rect' }, 'no-slide'],
      ['a bad icon', 'icon.add', { slide: 0, icon: { id: 'x' } }, 'bad-icon'], ['a rotation of a group', 'element.rotate', { id: grp.id, deg: 10 }, 'not-rotatable'], ['a bad text draft', 'text.edit', { id: sh.id, draft: { paras: [{ p: 99, runs: [] }] } }, null],
      ['a nested batch', 'batch.run', { ops: [{ name: 'batch.run', args: { ops: [{ name: 'element.nudge', args: { id: sh.id, dx: 1, dy: 1 } }] } }] }, 'nested-batch'],
    ];
    for (const [name, cmd, args, reason] of cases) { const r = await exec(log, cmd, args); ok(!r.ok && (reason === null || r.reason === reason) && state() === before, `refused (${name}): ${r.reason}; the content, the ledger, the journal, the version and the history are untouched`, { got: r.reason, want: reason }); }
    const b = await exec(log, 'batch.run', { ops: [{ name: 'element.nudge', args: { id: sh.id, dx: 5, dy: 5 } }, { name: 'element.move', args: { id: grp.id, dx: 1, dy: 1 } }] });
    ok(!b.ok && b.reason === 'op-failed' && /op 1 \(element\.move\): not-movable/.test(b.detail) && state() === before, 'a batch whose second op is refused applies NONE of it (the first op is not left behind)', b.detail);
    const a = await exec(log, 'batch.run', { ops: [{ name: 'element.nudge', args: { id: sh.id, dx: 5, dy: 5 } }, { name: 'element.nudge', args: { id: sh.id, dx: 5, dy: 5 } }] });
    ok(a.ok && log.length === 2 && log.edits.history.undoLabel === 'Batch of 2' && log.entry(2).patch.slots.moves.ops.length === 1 && log.entry(2).patch.slots.moves.ops[0].after.slideDelta.dx === 10, 'a batch that succeeds is ONE journal step, ONE history step, and its patch is the net result (10, not 5 and 5)');
    const thrower = CS.createDefaultRegistry().register({ name: 'test.throw', version: 1, summary: 'throws', args: {}, label: 'x', run: async (ctx) => { ctx.edits.commit(await ctx.sceneOf(sh.id), sh.id, 99, 99); throw new Error('boom'); } });
    const lg = mk(N4, { registry: thrower }); const s0 = JSON.stringify(snap(lg)); const t = await lg.execute('test.throw', {});
    ok(!t.ok && t.reason === 'command-failed' && /boom/.test(t.detail) && JSON.stringify(snap(lg)) === s0 && lg.length === 0, 'a command that changes things and then throws changes nothing of the deck (it ran on a copy)');
  }

  // ---------- 5. undo, redo, branches ----------
  {
    const log = mk(N4); const d0 = await eff(log, N4); const sh = d0.slides[0].elements.filter((e) => e.kind === 'shape' && MOVABLE(e)); const s0 = await sig(log, N4); const c0 = snap(log);
    ok(!log.canUndo && !log.canRedo && (await log.undo()).reason === 'empty' && (await log.redo()).reason === 'empty', 'an empty log: nothing to undo or redo');
    const seq = [['element.move', { id: sh[0].id, dx: 8, dy: 8 }], ['element.add', { slide: 0, kind: 'rect' }], ['element.nudge', { id: sh[1].id, dx: 4, dy: 0 }], ['element.rotate', { id: sh[2].id, deg: 45 }], ['element.duplicate', { id: sh[0].id }], ['element.delete', { id: sh[3].id }], ['layer.arrange', { id: sh[4].id, to: 'front' }], ['selection.align', { ids: [sh[0].id, sh[1].id], mode: 'top' }]];
    const cs = [c0]; const ss = [s0];
    for (const [n, a] of seq) { const r = await exec(log, n, a); ok(r.ok && r.changed, `sequence: ${n}`, r.reason); cs.push(snap(log)); ss.push(await sig(log, N4)); }
    ok(log.cursor === 8 && log.canUndo && !log.canRedo, 'eight steps applied');
    for (let i = 8; i >= 1; i--) { const u = await log.undo(); ok(u.ok && u.seq === i && P.sameContent(snap(log), cs[i - 1]) && u.effectiveMatches === true && (await sig(log, N4)) === ss[i - 1], `undo step ${i}: the content is exactly the one before it (every record and every order), and the effective signature is too`, u.reason); }
    ok(P.sameContent(snap(log), c0) && (await sig(log, N4)) === s0 && log.cursor === 0, 'undoing everything gives the untouched state');
    for (let i = 1; i <= 8; i++) { const r = await log.redo(); ok(r.ok && r.seq === i && P.sameContent(snap(log), cs[i]) && r.effectiveMatches === true, `redo step ${i}: exactly the content the step ended with`, r.reason); }
    ok(!log.canRedo && (await log.redo()).reason === 'empty', 'nothing left to redo');
    for (let i = 0; i < 3; i++) await log.undo(); const seqBefore = log.entries().map((e) => e.seq);
    const nw = await exec(log, 'element.nudge', { id: sh[1].id, dx: 1, dy: 1 });
    ok(nw.ok && log.length === 6 && log.cursor === 6 && !log.canRedo && nw.seq === 9 && same(log.entries().map((e) => e.seq).slice(0, 5), seqBefore.slice(0, 5)), 'a new command after undos ends the redo branch; its seq (9) is a number never used before');
    // something else changed the content: undo refuses, changes nothing
    const sc = await log.edits.history.undoCount; const edited = log.edits.commit(await (async () => { const part = N4.slides[0].part; const { buildScene } = await mod('js/model/scene.js'); const { resolveScene } = await mod('js/model/resolve.js'); const s = await buildScene(N4, 0, EF.sceneInputs(log.edits, part)); await resolveScene(s); return s; })(), sh[2].id, 77, 77); const st = JSON.stringify(snap(log)); const u = await log.undo();
    ok(edited.ok && !u.ok && u.reason === 'conflict' && JSON.stringify(snap(log)) === st && log.cursor === 6, 'undo after something else changed the content is refused (conflict) and changes nothing', u.reason);
  }

  // ---------- 6. ids are not given back; a redo restores the exact record ----------
  {
    const log = mk(N4); const a = await exec(log, 'element.add', { slide: 0, kind: 'rect' }); const rec = snap(log).added[0][1]; const L1 = log.edits.idLedger();
    await log.undo(); ok(snap(log).added.length === 0 && same(log.edits.idLedger(), L1), 'undo of an add removes the element but the id stays in the ledger');
    await log.redo(); ok(snap(log).added.length === 1 && P.canon(snap(log).added[0][1]) === P.canon(rec) && snap(log).added[0][1].id === a.result.id, 'redo brings the SAME element back: same id, same record');
    await log.undo(); const b = await exec(log, 'element.add', { slide: 0, kind: 'rect' });
    ok(b.ok && Number(b.result.id.split('#')[1]) > Number(a.result.id.split('#')[1]) && log.edits.wasIssued(a.result.id) && log.edits.wasIssued(b.result.id), 'an add after an undo gets a NEW, higher id (E1 ledger), and both ids stay issued');
    const jl = log.journal().ledger.shapes['ppt/slides/slide1.xml']; ok(jl.includes(Number(b.result.id.split('#')[1])) && jl.includes(Number(a.result.id.split('#')[1])), 'the journal keeps the ledger as a whole, so the id of the step that was undone and dropped stays issued after a replay', jl);
    const rj = await CM.replayJournal(N4, JSON.parse(JSON.stringify(log.journal()))); ok(rj.ok && rj.edits.wasIssued(a.result.id) && rj.edits.wasIssued(b.result.id) && same(rj.edits.idLedger(), log.edits.idLedger()), 'and a replay of it has both ids issued (the abandoned one included)', rj.reason);
    const lg = CS.createDefaultRegistry().register({ name: 'test.issue', version: 1, summary: 'adds and removes', args: {}, label: 'Issue', run: async (ctx) => { const sc = await ctx.scene(0); const r = ctx.edits.addElement(sc, 'rect'); ctx.edits.removeAdded(r.id); return { ok: true, result: { id: r.id } }; } });
    const l2 = mk(N4, { registry: lg }); const r2 = await l2.execute('test.issue', {});
    ok(r2.ok && r2.changed && Object.keys(r2.patch.slots).length === 0 && r2.patch.ledger && l2.length === 1 && snap(l2).added.length === 0, 'a command whose net content change is nothing but which issued an id is still a step (its patch holds the ledger only)');
    const rp = await CM.replayJournal(N4, JSON.parse(JSON.stringify(l2.journal())), { registry: CR.createRegistry() }); ok(rp.ok && same(rp.edits.idLedger(), l2.edits.idLedger()), 'and its replay issues the same id', rp.reason);
  }

  // ---------- 7. deterministic replay of a long mixed sequence ----------
  const longRun = async (parsed, seed, steps, opts = {}) => {
    const log = mk(parsed, opts); const rnd = prng(seed); const used = new Set(); let accepted = 0; let refused = 0;
    const pickN = (a, n) => { const c = a.slice(); const o = []; while (c.length && o.length < n) o.push(c.splice(Math.floor(rnd() * c.length), 1)[0]); return o; };
    for (let k = 0; k < steps; k++) {
      const doc = await eff(log, parsed); const si = Math.floor(rnd() * doc.slides.length); const els = doc.slides[si].elements; const mv = els.filter(MOVABLE); const any = els; const m = mv.length ? mv[Math.floor(rnd() * mv.length)] : null;
      const w = Math.floor(rnd() * 19); let name; let args;
      if (w === 0 && m) { name = 'element.move'; args = { id: m.id, dx: Math.round(rnd() * 60), dy: Math.round(rnd() * 40) }; } else if (w === 1 && m) { name = 'element.nudge'; args = { id: m.id, dx: Math.round(rnd() * 20 - 10), dy: Math.round(rnd() * 20 - 10) }; }
      else if (w === 2 && m && m.box.w > 0) { name = 'element.resize'; args = { id: m.id, frame: { w: m.box.w / E + Math.round(rnd() * 30), h: m.box.h / E + Math.round(rnd() * 20), tx: 0, ty: 0 } }; } else if (w === 3 && m) { name = 'element.rotate'; args = { id: m.id, deg: Math.round(rnd() * 359) }; }
      else if (w === 4 && m) { name = 'element.flip'; args = { id: m.id, axis: rnd() < 0.5 ? 'h' : 'v' }; } else if (w === 5) { name = 'element.add'; args = { slide: si, kind: ['rect', 'ellipse', 'textbox', 'roundRect', 'arrow'][Math.floor(rnd() * 5)] }; }
      else if (w === 6 && any.length) { name = 'element.duplicate'; args = { id: any[Math.floor(rnd() * any.length)].id }; } else if (w === 7 && any.length && rnd() < 0.5) { name = 'element.delete'; args = { id: any[Math.floor(rnd() * any.length)].id }; }
      else if (w === 8 && any.length) { name = 'layer.arrange'; args = { id: any[Math.floor(rnd() * any.length)].id, to: ['front', 'back', 'forward', 'backward'][Math.floor(rnd() * 4)] }; }
      else if (w === 9 && mv.length) { name = 'selection.align'; args = { ids: pickN(mv, 1 + Math.floor(rnd() * 3)).map((e) => e.id), mode: ['left', 'hcenter', 'right', 'top', 'vcenter', 'bottom'][Math.floor(rnd() * 6)] }; }
      else if (w === 10 && mv.length >= 3) { name = 'selection.distribute'; args = { ids: pickN(mv, 3).map((e) => e.id), axis: rnd() < 0.5 ? 'horizontal' : 'vertical' }; }
      else if (w === 11 && m && m.kind === 'shape') { name = 'style.set'; args = { id: m.id, patch: { fill: { hex: Math.floor(rnd() * 0xffffff).toString(16).padStart(6, '0') } } }; }
      else if (w === 12) { const t = els.find((e) => e.kind === 'shape' && e.text && e.plain && !e.parentId); if (t) { const p = t.text.paras.findIndex((q) => q.runs.some((r) => !r.br)); const r0 = t.text.paras[p].runs.findIndex((r) => !r.br); name = 'text.edit'; args = { id: t.id, draft: { paras: [{ p, runs: [{ r: r0, text: `T${k}` }] }] } }; } }
      else if (w === 13) { const r = await log.undo(); if (r.ok) accepted++; used.add('undo'); continue; } else if (w === 14) { const r = await log.redo(); if (r.ok) accepted++; used.add('redo'); continue; }
      else if (w === 15 && m) { name = 'element.reset'; args = { id: m.id, what: ['all', 'move', 'resize', 'rotation', 'style'][Math.floor(rnd() * 5)] }; }
      else if (w === 16 && m) { name = 'batch.run'; args = { ops: [{ name: 'element.nudge', args: { id: m.id, dx: 3, dy: 3 } }, { name: 'element.rotate', args: { id: m.id, deg: 10 } }] }; }
      else if (w === 17 && any.length >= 2) { const [a, b] = pickN(any, 2); name = 'layer.place'; args = { id: a.id, target: b.id, side: rnd() < 0.5 ? 'above' : 'below' }; }
      if (!name) continue;
      const before = log.length; const cur0 = log.cursor; const r = await exec(log, name, args);
      if (r.ok && r.changed) { accepted++; used.add(name); const e = log.entries()[log.cursor - 1]; if (e.digest.after !== P.contentDigest(snap(log)) || log.cursor !== cur0 + 1 || e.seq !== r.seq) throw new Error(`step ${k}: ${name} left the content differing from its entry`); } else if (!r.ok) refused++; else void before;
    }
    return { log, accepted, refused, used };
  };
  {
    const raw = N4; const parts = async (z) => { const h = []; for (const n of Object.keys(z.files).sort()) { const f = z.files[n]; h.push(n + ':' + (f.dir ? '' : await sha(await f.async('uint8array')))); } return await sha(new TextEncoder().encode(h.join('\n'))); };
    const docs = async (parsed) => { const { buildScene } = await mod('js/model/scene.js'); const out = []; for (let i = 0; i < parsed.slides.length; i++) { const sc = await buildScene(parsed, i, {}); out.push(new XMLSerializer().serializeToString(sc.doc)); } return sha(new TextEncoder().encode(out.join('\n'))); };
    const p0 = await parts(raw.zip); const x0 = await docs(raw); const s0 = EF.effectiveSignature(await EF.effectiveDocument(raw, ES.createEditState()));
    const run = await longRun(N4, 20260601, 70); const { log } = run;
    ok(run.accepted >= 45 && run.used.size >= 12, `a seeded sequence of 70 attempts: ${run.accepted} accepted, ${run.refused} refused, ${run.used.size} different commands / steps used`, [...run.used]);
    const J = JSON.parse(JSON.stringify(log.journal())); const rd = CM.readJournal(J); ok(rd.ok, 'the journal of the long sequence is valid after a JSON round trip', rd.detail);
    let calls = 0; const spy = CS.createDefaultRegistry().register({ name: 'test.spy', version: 1, summary: 'spy', args: {}, label: 'x', run: async () => { calls++; return { ok: true }; } });
    const finalC = snap(log); const finalS = await sig(log, N4); const finalL = log.edits.idLedger();
    const rp = await CM.replayJournal(N4, J, { registry: CR.createRegistry() }); // a registry with NO commands: a replay needs none
    ok(rp.ok && P.sameContent(snap(rp.log), finalC) && P.canon(rp.edits.idLedger()) === P.canon(finalL) && (await sig(rp.log, N4)) === finalS, 'replay of the journal on a fresh edit-state, with a registry that has no commands, gives the same content, the same id ledger and the same effective state', rp.reason || rp.detail);
    ok(rp.ok && same(rp.log.journal(), J) && rp.log.cursor === J.cursor && rp.log.length === J.entries.length, 'the replayed log exports the very same journal (byte for byte)');
    const rp2 = await CM.replayJournal(N4, J, { registry: spy }); ok(rp2.ok && calls === 0 && P.sameContent(snap(rp2.log), finalC), 'replay never runs a command (the spy command was not called)');
    // the log stands where the journal stood: undo goes back through the same states
    if (rp.ok) { const back = await rp.log.undo(); const fwd = await rp.log.redo(); ok(back.ok && fwd.ok && P.sameContent(snap(rp.log), finalC), 'a replayed log can undo and redo'); }
    // mid-journal replay: undo a good many steps first, then export: replay stops at the cursor, the rest stays to redo
    for (let i = 0; i < 12; i++) await log.undo(); const mid = snap(log); const midJ = JSON.parse(JSON.stringify(log.journal())); const rm = await CM.replayJournal(N4, midJ);
    ok(rm.ok && P.sameContent(snap(rm.log), mid) && rm.log.canRedo && rm.log.length === log.length && P.canon(rm.edits.idLedger()) === P.canon(log.edits.idLedger()), 'a journal exported after undos replays to the state at its cursor, with the undone steps left to redo and the ids of all of them still issued');
    for (let i = 0; i < 12; i++) { const a = await log.redo(); const b = rm.ok ? await rm.log.redo() : null; if (!a.ok || !b || !b.ok) break; }
    ok(rm.ok && P.sameContent(snap(rm.log), snap(log)) && P.sameContent(snap(log), finalC), 'redoing the replayed log step by step reaches the same final state as the original');
    // the same journal replayed twice, and into a deck that already had a journal loaded, are the same
    const rp3 = await CM.replayJournal(N4, J); ok(rp3.ok && P.contentDigest(snap(rp3.log)) === P.contentDigest(finalC), 'replay is repeatable: a second replay gives the same state');
    // load into the deck's own log: one history step
    const own = mk(N4); const h0 = own.edits.history.undoCount; const ld = await own.load(J); ok(ld.ok && own.edits.history.undoCount === h0 + 1 && own.edits.history.undoLabel === 'Load journal' && P.sameContent(snap(own), finalC), 'load() on a log with no steps replays the journal into the deck in ONE history step', ld.reason);
    ok(!(await own.load(J)).ok && (await own.load(J)).reason === 'not-empty', 'load() into a log that has steps is refused');
    // immutability: the file, the parsed documents and every package part are exactly as they were
    ok((await parts(raw.zip)) === p0 && (await docs(raw)) === x0 && EF.effectiveSignature(await EF.effectiveDocument(raw, ES.createEditState())) === s0, 'the original is immutable: after the sequence, its undo / redo and three replays the bytes of every package part, the parsed slide documents and the untouched effective state are exactly as they were');
  }

  // ---------- 8. a journal that was changed is found ----------
  {
    const log = mk(N4); const d0 = await eff(log, N4); const sh = d0.slides[0].elements.filter((e) => e.kind === 'shape' && MOVABLE(e));
    for (let i = 0; i < 4; i++) await exec(log, 'element.nudge', { id: sh[i].id, dx: 5 + i, dy: 0 });
    const J = () => JSON.parse(JSON.stringify(log.journal())); const bad = async (j, want) => { const r = CM.readJournal(j); if (r.ok) { const rp = await CM.replayJournal(N4, j); return rp.ok ? 'accepted' : rp.reason; } return r.reason; };
    ok(CM.readJournal(J()).ok, 'an untouched journal is valid');
    { const j = J(); j.entries[1].patch.slots.moves.ops[0].after.slideDelta.dx = 999; ok((await bad(j)) === 'bad-digest', 'a changed value inside a patch is found (checksum)'); }
    { const j = J(); const o = j.entries[1].patch.slots.moves.ops[0].after; o.slideDelta.dx = 999; j.entries[1].patch.digest = P.sealPatch({ slots: j.entries[1].patch.slots, ledger: j.entries[1].patch.ledger }).digest; const r = await bad(j); ok(r === 'diverged' || r === 'conflict', 'a patch changed AND re-sealed is still found: the recorded content checksum no longer matches', r); }
    { const j = J(); [j.entries[1], j.entries[2]] = [j.entries[2], j.entries[1]]; ok((await bad(j)) === 'broken-chain', 'two steps swapped: found (the checksums do not chain)'); }
    { const j = J(); j.entries.splice(1, 1); j.cursor = j.entries.length; ok((await bad(j)) === 'broken-chain', 'a step dropped from the middle: found'); }
    { const j = J(); j.entries[0].patch.slots.moves.ops[0].after.id = 'other'; ok(['bad-record', 'bad-digest'].includes(await bad(j)), 'a record whose id is not its key is refused'); }
    { const j = J(); j.entries[2].patch.slots.moves.ops[0].after.slideDelta.dx = Infinity; const r = CM.readJournal(JSON.parse(JSON.stringify(j))); ok(!r.ok, 'a patch with a record that JSON turned into null is refused', r.reason); }
    { const j = J(); j.entries[0].patch.extra = 1; ok(CM.readJournal(j).ok === false, 'an unknown field in a patch is refused'); }
    { const j = J(); j.schema = 2; const r = CM.readJournal(j); ok(!r.ok && r.reason === 'future-schema', 'a journal of a newer schema is refused, not half read'); }
    { const j = J(); j.entries[0].patch.schema = 2; const r = CM.readJournal(j); ok(!r.ok && r.reason === 'future-schema', 'a patch of a newer schema is refused'); }
    { const j = J(); j.kind = 'x'; ok(CM.readJournal(j).reason === 'not-a-journal', 'something that is not a journal is refused'); }
    { const j = J(); j.cursor = 99; ok(CM.readJournal(j).reason === 'malformed', 'a cursor past the end is refused'); }
    { const j = J(); j.entries[3].digest.after = '0000000000000000'; ok(['diverged'].includes(await bad(j)), 'a changed checksum is found when the steps are replayed'); }
    { const j = J(); j.entries[3].effective.after = '0000000000000000'; ok((await bad(j)) === 'diverged', 'a changed effective signature is found when the steps are replayed'); }
    { const other = mk(N4); const sc = await exec(other, 'element.nudge', { id: sh[4].id, dx: 1, dy: 1 }); const lg = mk(N4); const r = await CM.replayJournal(N4, J(), { edits: other.edits }); ok(sc.ok && !r.ok && r.reason === 'base-mismatch', 'a journal does not replay on a deck that is not in the state it began with (base-mismatch)', r.reason); void lg; }
    { const lean = mk(N4, { effective: false }); await exec(lean, 'element.nudge', { id: sh[0].id, dx: 5, dy: 0 }); const jl = JSON.parse(JSON.stringify(lean.journal())); const moved = mk(N4, { effective: false }); await exec(moved, 'element.nudge', { id: sh[4].id, dx: 1, dy: 1 });
      const r = await CM.replayJournal(N4, jl, { edits: moved.edits, effective: false }); ok(jl.base.signature === null && !r.ok && r.reason === 'base-mismatch', 'a journal without effective data is refused on a deck that is not in its starting state, by the content checksum alone (base-mismatch)', r.reason); }
    { const other = mk(N3); const r = await CM.replayJournal(N3, J()); ok(!r.ok, 'a journal of one deck does not replay onto another deck', r.reason); }
    const before = JSON.stringify(snap(log)); const own = mk(N4); const sc = JSON.stringify(snap(own)); const jx = J(); jx.entries[3].effective.after = '0000000000000000'; const l = await own.load(jx); ok(!l.ok && JSON.stringify(snap(own)) === sc && own.length === 0 && before.length > 0, 'a journal that fails half way loads NOTHING (all or nothing)');
  }

  // ---------- 9. what the editor does not understand stays ----------
  {
    const log = mk(UNS); const d0 = await eff(log, UNS); const special = d0.slides[0].elements.filter((e) => ['chart', 'table', 'diagram', 'ole', 'alt', 'unknown', 'content', 'frame'].includes(e.kind));
    ok(special.length >= 5, `setup: p31-unsupported has ${special.length} elements the editor does not edit`);
    const mv = d0.slides[0].elements.filter((e) => e.kind === 'shape' && MOVABLE(e)); const rs = [];
    for (let i = 0; i < Math.min(3, mv.length); i++) rs.push(await exec(log, 'element.nudge', { id: mv[i].id, dx: 7, dy: 7 }));
    rs.push(await exec(log, 'selection.align', { ids: mv.slice(0, 2).map((e) => e.id), mode: 'left' })); rs.push(await exec(log, 'element.add', { slide: 0, kind: 'rect' })); rs.push(await exec(log, 'element.delete', { id: d0.slides[0].elements.find((e) => e.kind === 'shape' && MOVABLE(e) && !e.parentId).id }));
    ok(rs.every((r) => r.ok), 'commands on the supported elements of the deck work', rs.map((r) => r.reason));
    const d1 = await eff(log, UNS); const left = new Set(d1.slides[0].elements.map((e) => e.id));
    ok(special.every((e) => left.has(e.id)) && special.every((e) => same(d1.slides[0].elements.find((x) => x.id === e.id).support, e.support) && same(d1.slides[0].elements.find((x) => x.id === e.id).reasons, e.reasons)), 'every element the editor does not understand is still in the effective state, with its support notes');
    const keys = new Set(log.entries().flatMap((e) => Object.values(e.patch.slots).flatMap((s) => s.ops.map((o) => o.key)))); ok(special.every((e) => !keys.has(e.id)), 'no patch of the sequence mentions an element nobody asked to change');
    const un = special.find((e) => e.kind === 'unknown'); const nr = await exec(log, 'selection.align', { ids: [un.id], mode: 'left' }); ok(!nr.ok && ['not-movable', 'unplaced'].includes(nr.reason), 'an arrange command refuses an element the editor cannot move, instead of guessing', nr.reason);
    for (let i = rs.length; i > 0; i--) await log.undo(); ok(EF.effectiveSignature(await eff(log, UNS)) === EF.effectiveSignature(d0), 'undoing everything gives the original effective state, unsupported content included');
  }

  // ---------- 10. align and distribute are measured in the effective state ----------
  {
    const log = mk(N4); const d0 = await eff(log, N4); const sh = d0.slides[0].elements.filter((e) => e.kind === 'shape' && MOVABLE(e) && !e.parentId).slice(0, 5); const W = d0.slides[0].width / E; const H = d0.slides[0].height / E;
    await exec(log, 'element.resize', { id: sh[0].id, frame: { w: sh[0].box.w / E + 30, h: sh[0].box.h / E + 15, tx: 0, ty: 0 } }); await exec(log, 'element.rotate', { id: sh[1].id, deg: 25 }); await exec(log, 'element.nudge', { id: sh[2].id, dx: 31, dy: -9 });
    const near = (a, b, t) => Math.abs(a - b) <= t;
    for (const [mode, f] of [['left', (b) => b.x / E], ['right', (b) => (b.x + b.w) / E - W], ['top', (b) => b.y / E], ['bottom', (b) => (b.y + b.h) / E - H], ['hcenter', (b) => (b.x + b.w / 2) / E - W / 2], ['vcenter', (b) => (b.y + b.h / 2) / E - H / 2]]) {
      const r = await exec(log, 'selection.align', { ids: sh.slice(0, 4).map((e) => e.id), mode }); const d = await eff(log, N4);
      ok(r.ok && sh.slice(0, 4).every((e) => near(f(d.slides[0].elements.find((x) => x.id === e.id).bounds), 0, 0.01)), `align ${mode}: every element's DRAWN bounds (rotated, resized and nudged ones included) end on the line`, r.reason);
    }
    const again = await exec(log, 'selection.align', { ids: sh.slice(0, 4).map((e) => e.id), mode: 'vcenter' }); ok(again.ok && again.changed === false, 'aligning what is already aligned changes nothing (no step)');
    const ids = [sh[0], sh[2], sh[3]].map((e) => e.id); for (const id of ids) await exec(log, 'element.reset', { id, what: 'move' }); await exec(log, 'element.move', { id: ids[2], dx: 20, dy: 0 });
    const dd = await exec(log, 'selection.distribute', { ids, axis: 'horizontal' }); const d = await eff(log, N4); const bs = ids.map((i) => d.slides[0].elements.find((x) => x.id === i).bounds).sort((a, b) => a.x - b.x); const gaps = bs.slice(1).map((b, i) => (b.x - (bs[i].x + bs[i].w)) / E);
    ok(dd.ok && gaps.every((g) => near(g, gaps[0], 0.02)), 'distribute: the gaps between the drawn bounds are equal', gaps);
    const mixed = await exec(log, 'selection.distribute', { ids: [ids[0], ids[1], d.slides[1].elements.find((e) => e.kind === 'shape' && e.box).id], axis: 'horizontal' }); ok(!mixed.ok && mixed.reason === 'mixed-slides', 'distribute across slides is refused');
  }

  // ---------- 11. the commands and the existing edit-state API work together ----------
  {
    const log = mk(N4); const d0 = await eff(log, N4); const sh = d0.slides[0].elements.filter((e) => e.kind === 'shape' && MOVABLE(e));
    await exec(log, 'element.nudge', { id: sh[0].id, dx: 6, dy: 6 });
    const c1 = snap(log); const u = log.edits.history.undo(); ok(u.ok && u.entry.label === 'Nudge' && snap(log).moves.length === 0, 'the N5 history (the UI\'s Undo) undoes a command as one step');
    const j = await log.undo(); ok(!j.ok && j.reason === 'conflict', 'and the journal then refuses to undo the same step twice (conflict)');
    log.edits.history.redo(); ok(P.sameContent(snap(log), c1), 'the UI\'s Redo brings it back');
    const j2 = await log.undo(); ok(j2.ok && log.edits.history.undoLabel === 'Undo Nudge' && snap(log).moves.length === 0, 'a journal undo is ONE step of the N5 history ("Undo Nudge")'); const back = log.edits.history.undo(); ok(back.ok && P.sameContent(snap(log), c1), 'and the UI\'s Undo undoes the journal\'s undo');
  }

  // ---------- 12. calls are queued; a foreign change during a command is a conflict ----------
  {
    const log = mk(N4); const d0 = await eff(log, N4); const sh = d0.slides[0].elements.filter((e) => e.kind === 'shape' && MOVABLE(e));
    const ps = [0, 1, 2, 3, 4].map((i) => log.execute('element.nudge', { id: sh[0].id, dx: i + 1, dy: 0 })); const rs = await Promise.all(ps);
    ok(rs.every((r) => r.ok) && same(rs.map((r) => r.seq), [1, 2, 3, 4, 5]) && log.entry(5).patch.slots.moves.ops[0].after.slideDelta.dx === 15, 'five execute() calls made without waiting run one after the other, in call order (1+2+3+4+5 = 15)');
    let release; const gate = new Promise((r) => { release = r; });
    const reg = CS.createDefaultRegistry().register({ name: 'test.slow', version: 1, summary: 'waits', args: { id: { type: 'string' } }, label: 'Slow', run: async (ctx, a) => { await gate; return { ok: true, result: ctx.edits.commit(await ctx.sceneOf(a.id), a.id, 50, 50).ok ? { done: true } : undefined }; } });
    const l2 = mk(N4, { registry: reg }); const p = l2.execute('test.slow', { id: sh[1].id }); const { buildScene } = await mod('js/model/scene.js'); const { resolveScene } = await mod('js/model/resolve.js');
    const sc = await buildScene(N4, 0, EF.sceneInputs(l2.edits, N4.slides[0].part)); await resolveScene(sc); l2.edits.commit(sc, sh[2].id, 9, 9); const mid = JSON.stringify(snap(l2)); release(); const r = await p;
    ok(!r.ok && r.reason === 'conflict' && JSON.stringify(snap(l2)) === mid && l2.length === 0, 'something else changed the edit-state while a command ran: the command is refused (conflict) and applies nothing');
  }

  {
    const log = mk(N4); const d0 = await eff(log, N4); const sh = d0.slides[0].elements.filter((e) => e.kind === 'shape' && MOVABLE(e));
    const ea = await log.executeAll([['element.nudge', { id: sh[0].id, dx: 1, dy: 1 }], ['element.nudge', { id: sh[1].id, dx: 2, dy: 2 }], ['element.move', { id: 'nope', dx: 1, dy: 1 }], ['element.nudge', { id: sh[2].id, dx: 3, dy: 3 }]]);
    ok(!ea.ok && ea.results.length === 3 && ea.results[0].ok && ea.results[1].ok && !ea.results[2].ok && log.length === 2, 'executeAll runs in order, each as its own step, and stops at the first refusal (the fourth never runs)');
    const j = log.journal(); j.entries[0].label = 'x'; j.entries.pop(); const ent = log.entries(); ok(log.entry(1).label === 'Nudge' && log.length === 2 && Object.isFrozen(ent[0]) && throws(() => { ent[0].label = 'x'; }), 'journal() and entries() give copies: changing them does not change the log');
    const jj = JSON.parse(JSON.stringify(log.journal())); const mig = CM.readJournal({ ...jj, schema: 1 }, { current: 2, migrations: { 1: (d) => ({ ...d, schema: 2 }) } }); ok(mig.ok && mig.journal.schema === 2 && mig.journal.entries.length === 2, 'readJournal reads an older journal through the migration it is given (the mechanism; there is no real older format yet)');
    ok(CM.readJournal({ ...jj, schema: 1 }, { current: 2 }).reason === 'no-migration', 'and refuses an older one for which no migration exists');
  }

  // ---------- 13. the registry can be extended, and what it adds is replayed without it ----------
  {
    const reg = CS.createDefaultRegistry().register({ name: 'test.shift', version: 3, summary: 'shift all given elements', args: { ids: { type: 'array', of: { type: 'string' }, minItems: 1 }, by: { type: 'number' } }, label: 'Shift', run: async (ctx, a) => { for (const id of a.ids) { const r = ctx.edits.commit(await ctx.sceneOf(id), id, a.by, a.by); if (!r.ok) return { ok: false, reason: r.reason }; } return { ok: true }; } });
    const log = mk(N4, { registry: reg }); const d0 = await eff(log, N4); const ids = d0.slides[0].elements.filter((e) => e.kind === 'shape' && MOVABLE(e)).slice(0, 3).map((e) => e.id);
    const r = await log.execute('test.shift', { ids, by: 9 }); ok(r.ok && log.entry(1).command.version === 3 && log.entry(1).patch.slots.moves.ops.length === 3, 'a command registered by the caller runs, and its version is in the entry');
    const rp = await CM.replayJournal(N4, JSON.parse(JSON.stringify(log.journal()))); ok(rp.ok && P.sameContent(snap(rp.log), snap(log)), 'the journal replays on code that has never heard of the command (patches only)');
    const bare = mk(N4, { effective: false }); const rb = await bare.execute('element.nudge', { id: ids[0], dx: 1, dy: 1 }); ok(rb.ok && !rb.effective && !bare.entry(1).effective, 'effective: false keeps no effective data in the entries');
    const rr = await CM.replayJournal(N4, JSON.parse(JSON.stringify(bare.journal())), { effective: false }); ok(rr.ok && P.sameContent(snap(rr.log), snap(bare)), '... and such a journal replays too');
  }

  // ---------- 14. a second kind of deck: pictures, groups, other decks ----------
  for (const [name, parsed] of [['n3-layers', N3], ['p326a-styles', ST], ['n3-images', IMG]]) {
    const run = await longRun(parsed, 4242 + name.length, 40); const J = JSON.parse(JSON.stringify(run.log.journal())); const rp = await CM.replayJournal(parsed, J, { registry: CR.createRegistry() });
    ok(run.accepted >= 15, `${name}: ${run.accepted} steps accepted in 40 attempts`, [run.accepted, run.refused]);
    ok(rp.ok && P.sameContent(snap(rp.log), snap(run.log)) && (await sig(rp.log, parsed)) === (await sig(run.log, parsed)), `${name}: the journal replays to the same content and the same effective state`, rp.reason || rp.detail);
    let back = 0; while (run.log.canUndo) { const u = await run.log.undo(); if (!u.ok) break; back++; } ok(P.contentDigest(snap(run.log)) === J.base.content, `${name}: undoing all ${back} steps gives the content the log began with`);
  }
  return R;
}
