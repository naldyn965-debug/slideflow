// E3 export: XML helpers. Everything here works on DOM nodes (the browser's, or a DOM stand-in that has DOMParser / XMLSerializer); no project state, no I/O.
//   parseXml(text)            -> { doc, decl, bom, sep }   the document plus the XML declaration (and BOM, and the line break after it) of the text, so a part that is written back keeps its own declaration
//   serializeXml(doc, decl, bom, sep)                 the text of a document with that declaration (the serializer writes none)
//   canon(node, opts)         -> string               a canonical form of a node: namespace URI + local name, attributes sorted, namespace declarations left out, text as it is. Equal canon = equal content,
//                                                     whatever quoting, empty-tag style, prefix or attribute order the text had. Used to PROVE that an element the writer did not touch is unchanged.
//   canonChildren(node, opts)                         the canon of each child (white space between elements left out), as an array
// Nothing here changes a node.
const XMLNS = 'http://www.w3.org/2000/xmlns/';

export function parseXml(text) {
  let s = String(text); let bom = false;
  if (s.charCodeAt(0) === 0xfeff) { bom = true; s = s.slice(1); }
  const m = /^<\?xml[^?]*\?>(\r?\n)?/.exec(s);
  const doc = new DOMParser().parseFromString(s, 'application/xml');
  if (doc.getElementsByTagName('parsererror').length || !doc.documentElement) throw new Error('invalid XML');
  return { doc, decl: m ? m[0].replace(/\r?\n$/, '') : null, bom, sep: m && m[1] ? m[1] : '\r\n' };
}

/** The text of `doc` with the declaration `decl` (or the standard one when the part had none) and a BOM when the part had one. */
export function serializeXml(doc, decl, bom = false, sep = '\r\n') {
  const body = new XMLSerializer().serializeToString(doc.documentElement);
  const head = decl || '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
  return `${bom ? '\ufeff' : ''}${head}${sep}${body}`;
}

const esc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/\t/g, '&#9;').replace(/\n/g, '&#10;').replace(/\r/g, '&#13;');
const isBlank = (n) => n.nodeType === 3 && /^[ \t\r\n]*$/.test(n.nodeValue);

/**
 * Canonical string of a node. opts.skipBlank (default true): white space only text between elements is left out (it is layout, not content);
 * opts.skip(node) -> true leaves a child element out (used to compare an element without a part of it, e.g. its transform).
 */
export function canon(n, opts = {}) {
  const skipBlank = opts.skipBlank !== false;
  const go = (x) => {
    if (x.nodeType === 3 || x.nodeType === 4) return x.nodeValue; // text / CDATA: the characters
    if (x.nodeType === 8) return `<!--${x.nodeValue}-->`;
    if (x.nodeType === 7) return `<?${x.target} ${x.nodeValue}?>`;
    if (x.nodeType !== 1) return '';
    const attrs = [...x.attributes].filter((a) => a.namespaceURI !== XMLNS && a.name !== 'xmlns' && !a.name.startsWith('xmlns:')).map((a) => [`${a.namespaceURI || ''}|${a.localName}`, a.value]).sort((p, q) => (p[0] < q[0] ? -1 : p[0] > q[0] ? 1 : 0));
    let inner = '';
    for (const c of x.childNodes) {
      if (c.nodeType === 1 && opts.skip && opts.skip(c)) continue;
      if (skipBlank && isBlank(c)) continue;
      inner += go(c);
    }
    return `<${x.namespaceURI || ''}|${x.localName}${attrs.map(([k, v]) => ` ${k}="${esc(v)}"`).join('')}>${inner}</>`;
  };
  return go(n);
}

/** The canon of each element child of `node`, in order. */
export function canonChildren(node, opts = {}) { return [...node.children].map((c) => canon(c, opts)); }

/** Whether a string holds a character that cannot be written into XML text faithfully: one XML 1.0 does not allow (the part would no longer parse), or a carriage return (a parser turns it into a line feed, so it would not read back as written). */
export const hasIllegalXmlChar = (s) => /[\u0000-\u0008\u000b\u000c\u000d\u000e-\u001f\ufffe\uffff]|[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]/.test(String(s));
