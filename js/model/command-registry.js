// Command Registry (E2, ADR-1). Pure: no DOM, no I/O, no clock, no imports. A COMMAND is a named, versioned user intent ("align these elements to the left of the slide", "nudge this element by 5 pt") with a declared argument shape.
// The registry only knows what commands exist and what arguments they take; it does not run them (js/model/commands.js does, against the edit-state) and it does not hold patches (js/model/patch.js).
//
// A definition:
//   { name: 'element.move',            lower-case words joined by dots, at least two; unique
//     version: 1,                       a positive integer: bump it when the MEANING of the command or of its arguments changes (it is stored with every journal entry, for audit; replay never reads it)
//     summary: 'Move an element ...',   one line, for display
//     args: { id: { type: 'string' }, dx: { type: 'number' }, note: { type: 'string', optional: true } },
//     label: (args) => 'Move',          the name of the step in the history (a string works too)
//     intent: (args) => '...',          optional: a sentence about what the person asked for (the journal keeps it beside the arguments); default = the label
//     run: async (ctx, args) => { ok: true, result? } | { ok: false, reason, detail? }     see js/model/commands.js for ctx; it changes only ctx.edits (a throw-away copy of the deck's edit-state) }
//
// ARGUMENTS are checked and NORMALISED before anything runs, and the normalised copy is what the journal keeps: unknown keys are refused, numbers must be finite, nothing is coerced, and an object with declared fields comes back with its
// keys in the order the definition declares them, so the same intent always gives the same record. A spec is { type, optional?, nullable?, ... } with type:
//   'string' (non-empty unless allowEmpty; max), 'number' (finite; min, max), 'int' (min, max), 'boolean', 'enum' (values), 'array' (of: spec, minItems, maxItems), 'object' (fields: { name: spec } = strict, or no fields = free JSON), 'json' (any plain JSON).
const isObj = (v) => v !== null && typeof v === 'object' && !Array.isArray(v);
const NAME = /^[a-z][a-z0-9]*(\.[a-z][a-z0-9]*)+$/;
const TYPES = ['string', 'number', 'int', 'boolean', 'enum', 'array', 'object', 'json'];

/** Whether `v` is plain JSON (null, booleans, finite numbers, strings, arrays and plain objects, nothing else), to a depth of 64. */
export function jsonSafe(v, depth = 0) {
  if (depth > 64) return false;
  if (v === null || typeof v === 'string' || typeof v === 'boolean') return true;
  if (typeof v === 'number') return Number.isFinite(v);
  if (Array.isArray(v)) return v.every((x) => jsonSafe(x, depth + 1));
  if (isObj(v) && Object.getPrototypeOf(v) === Object.prototype) return Object.values(v).every((x) => jsonSafe(x, depth + 1));
  return false;
}
const clone = (v) => JSON.parse(JSON.stringify(v));

function checkValue(s, v, at) {
  const bad = (m) => ({ ok: false, detail: `${at}: ${m}` });
  if (v === null) return s.nullable ? { ok: true, value: null } : bad('must not be null');
  switch (s.type) {
    case 'string':
      if (typeof v !== 'string') return bad('must be a string');
      if (v === '' && !s.allowEmpty) return bad('must not be empty');
      if (s.max != null && v.length > s.max) return bad(`longer than ${s.max}`);
      return { ok: true, value: v };
    case 'number':
      if (typeof v !== 'number' || !Number.isFinite(v)) return bad('must be a finite number');
      if ((s.min != null && v < s.min) || (s.max != null && v > s.max)) return bad(`outside ${s.min ?? '-inf'}..${s.max ?? 'inf'}`);
      return { ok: true, value: v };
    case 'int':
      if (!Number.isInteger(v)) return bad('must be an integer');
      if ((s.min != null && v < s.min) || (s.max != null && v > s.max)) return bad(`outside ${s.min ?? '-inf'}..${s.max ?? 'inf'}`);
      return { ok: true, value: v };
    case 'boolean': return typeof v === 'boolean' ? { ok: true, value: v } : bad('must be true or false');
    case 'enum': return s.values.includes(v) ? { ok: true, value: v } : bad(`must be one of ${s.values.join(', ')}`);
    case 'array': {
      if (!Array.isArray(v)) return bad('must be a list');
      if ((s.minItems != null && v.length < s.minItems) || (s.maxItems != null && v.length > s.maxItems)) return bad(`needs ${s.minItems ?? 0}..${s.maxItems ?? 'any number of'} items`);
      const out = [];
      for (let i = 0; i < v.length; i++) { const r = checkValue(s.of, v[i], `${at}[${i}]`); if (!r.ok) return r; out.push(r.value); }
      return { ok: true, value: out };
    }
    case 'object': {
      if (!isObj(v)) return bad('must be an object');
      if (!s.fields) return jsonSafe(v) ? { ok: true, value: clone(v) } : bad('must be plain JSON');
      return checkFields(s.fields, v, at);
    }
    default: return jsonSafe(v) ? { ok: true, value: clone(v) } : bad('must be plain JSON'); // 'json'
  }
}
function checkFields(fields, v, at) {
  for (const k of Object.keys(v)) if (!(k in fields)) return { ok: false, detail: `${at ? at + '.' : ''}${k}: not an argument of this command` };
  const out = {};
  for (const [k, s] of Object.entries(fields)) {
    if (v[k] === undefined) { if (s.optional) continue; return { ok: false, detail: `${at ? at + '.' : ''}${k}: is required` }; }
    const r = checkValue(s, v[k], `${at ? at + '.' : ''}${k}`); if (!r.ok) return r; out[k] = r.value;
  }
  return { ok: true, value: out };
}
/** Check `args` against a definition's `spec` ({ name: spec }). Returns { ok: true, value } (the normalised copy) or { ok: false, detail }. `args` itself is never changed. */
export function checkArgs(spec, args) { if (!isObj(args)) return { ok: false, detail: 'arguments must be an object' }; return checkFields(spec, args, ''); }

function checkSpec(s, at) {
  if (!isObj(s) || !TYPES.includes(s.type)) throw new TypeError(`${at}: not an argument spec`);
  if (s.type === 'enum' && !(Array.isArray(s.values) && s.values.length && s.values.every((x) => typeof x === 'string'))) throw new TypeError(`${at}: an enum needs values`);
  if (s.type === 'array') checkSpec(s.of, `${at}.of`);
  if (s.type === 'object' && s.fields) for (const [k, f] of Object.entries(s.fields)) checkSpec(f, `${at}.${k}`);
}
const deepFreeze = (o) => { if (o && typeof o === 'object' && !Object.isFrozen(o)) { Object.freeze(o); for (const k of Object.keys(o)) deepFreeze(o[k]); } return o; };

/** A new, empty registry. Definitions are checked when registered and frozen; a name is registered once; after seal() nothing more can be added. */
export function createRegistry() {
  const defs = new Map(); let sealed = false;
  const reg = {
    register(def) {
      if (sealed) throw new Error('the registry is sealed');
      if (!isObj(def) || typeof def.name !== 'string' || !NAME.test(def.name)) throw new TypeError('a command needs a name like "element.move"');
      if (defs.has(def.name)) throw new Error(`command ${def.name} is already registered`);
      if (!Number.isInteger(def.version) || def.version < 1) throw new TypeError(`${def.name}: version must be a positive integer`);
      if (typeof def.summary !== 'string' || !def.summary) throw new TypeError(`${def.name}: a summary is required`);
      if (typeof def.run !== 'function') throw new TypeError(`${def.name}: run must be a function`);
      if (!(typeof def.label === 'string' || typeof def.label === 'function')) throw new TypeError(`${def.name}: label must be a string or a function`);
      if (def.intent !== undefined && typeof def.intent !== 'function') throw new TypeError(`${def.name}: intent must be a function`);
      if (!isObj(def.args)) throw new TypeError(`${def.name}: args must be an object of specs`);
      for (const [k, s] of Object.entries(def.args)) checkSpec(s, `${def.name}.${k}`);
      const label = def.label; const intent = def.intent;
      defs.set(def.name, Object.freeze({
        name: def.name, version: def.version, summary: def.summary, args: deepFreeze(clone(def.args)), run: def.run,
        label: (a) => String(typeof label === 'function' ? label(a) : label || def.name),
        intent: (a) => String(typeof intent === 'function' ? intent(a) : typeof label === 'function' ? label(a) : label),
      }));
      return reg;
    },
    has: (name) => defs.has(name),
    get: (name) => defs.get(name) || null,
    names: () => [...defs.keys()].sort(),
    /** Plain descriptions of every command (name, version, summary, args), sorted by name: what an AI or a person is shown. */
    list: () => [...defs.values()].sort((a, b) => (a.name < b.name ? -1 : 1)).map((d) => clone({ name: d.name, version: d.version, summary: d.summary, args: d.args })),
    seal() { sealed = true; return reg; },
    get sealed() { return sealed; },
    get size() { return defs.size; },
  };
  return reg;
}
