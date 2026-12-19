// E3 export: the package (the ZIP) as a whole. Reads the original's entries and writes a NEW archive: every entry of the original in the same order, with the same name, date and comment; the entries the writer replaced get
// their new bytes, every other entry gets exactly the bytes it had. The original archive object (parsed.zip) is only read, never added to or changed. No new entry is ever created by E3 (no new part, no new media),
// so [Content_Types].xml is carried unchanged.
//   sha256(u8)                         -> hex digest (Web Crypto, available in the browser and in Node)
//   readEntry(zip, name)               -> Uint8Array
//   entryNames(zip)                    -> every entry name in archive order (folders included)
//   assemble(zip, replaced, opts)      -> Uint8Array of the new archive;   replaced = Map(name -> string | Uint8Array)
//   relsPartOf(part)                   -> the name of a part's relationships part
//   resolveTarget(fromPart, target)    -> the package path a relationship target points at
const COMPRESSED = /\.(png|jpe?g|gif|webp|mp4|m4v|mov|mp3|m4a|wav|wma|wmv|avi|zip|pdf|docx|xlsx|pptx|jpx|heic|bin)$/i;
const enc = new TextEncoder();

export async function sha256(u8) {
  const d = await crypto.subtle.digest('SHA-256', u8);
  return [...new Uint8Array(d)].map((b) => b.toString(16).padStart(2, '0')).join('');
}
export const entryNames = (zip) => Object.keys(zip.files);
export async function readEntry(zip, name) { const f = zip.file(name); if (!f) throw new Error(`no entry ${name}`); return f.async('uint8array'); }
export const relsPartOf = (part) => { const i = part.lastIndexOf('/') + 1; return `${part.slice(0, i)}_rels/${part.slice(i)}.rels`; };
export function resolveTarget(fromPart, target) {
  if (target.startsWith('/')) return target.slice(1);
  const parts = fromPart.split('/').slice(0, -1);
  for (const seg of target.split('?')[0].split('/')) { if (seg === '..') parts.pop(); else if (seg && seg !== '.') parts.push(seg); }
  return parts.join('/');
}

/** A new archive: the entries of `zip` in their order; `replaced` (Map name -> string | Uint8Array) supplies new bytes for some. Throws when a replaced name is not an entry of the original (E3 creates no entry). */
export async function assemble(zip, replaced = new Map(), opts = {}) {
  const JSZip = opts.JSZip || globalThis.JSZip; if (!JSZip) throw new Error('the ZIP library is not available');
  const names = entryNames(zip);
  for (const n of replaced.keys()) if (!zip.files[n] || zip.files[n].dir) throw new Error(`cannot replace ${n}: not an entry of the original`);
  const out = new JSZip();
  for (const name of names) {
    const f = zip.files[name]; const meta = { date: f.date, comment: f.comment || undefined, createFolders: false };
    if (f.dir) { out.file(name, null, { ...meta, dir: true }); continue; }
    let data = replaced.get(name);
    data = data === undefined ? await f.async('uint8array') : typeof data === 'string' ? enc.encode(data) : data;
    out.file(name, data, { ...meta, binary: true, compression: COMPRESSED.test(name) ? 'STORE' : 'DEFLATE', compressionOptions: { level: 6 } });
  }
  return out.generateAsync({ type: 'uint8array', compression: 'DEFLATE', compressionOptions: { level: 6 }, comment: zip.comment || undefined });
}
