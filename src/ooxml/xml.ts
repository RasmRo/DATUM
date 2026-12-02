/**
 * Minimal XML helpers that work in browsers (native DOM) and Node (xmldom).
 */

/** OOXML namespaces used by DATUM. */
export const NS = {
  p: 'http://schemas.openxmlformats.org/presentationml/2006/main',
  a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
  r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  rel: 'http://schemas.openxmlformats.org/package/2006/relationships',
  ct: 'http://schemas.openxmlformats.org/package/2006/content-types',
} as const;

interface XmlImpl {
  DOMParser: new () => { parseFromString(s: string, type: string): Document };
  XMLSerializer: new () => { serializeToString(n: Node): string };
}

// Browsers ship a DOM; Node gets xmldom (left out of the browser bundle).
const impl: XmlImpl =
  typeof globalThis.DOMParser === 'function'
    ? (globalThis as unknown as XmlImpl)
    : ((await import('@xmldom/xmldom')) as unknown as XmlImpl);

/**
 * Parses an XML string.
 *
 * Args:
 *   xml: Document text.
 *
 * Returns:
 *   The parsed document.
 */
export function parseXml(xml: string): Document {
  return new impl.DOMParser().parseFromString(xml, 'application/xml');
}

/**
 * Serialises a document or element back to text.
 *
 * Args:
 *   node: Document or element.
 *
 * Returns:
 *   XML text; documents get a standalone XML declaration.
 */
export function serializeXml(node: Node): string {
  const s = new impl.XMLSerializer().serializeToString(node);
  return node.nodeType === 9 && !s.startsWith('<?xml') ? `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${s}` : s;
}

/**
 * Lists descendant elements by namespace and local name.
 *
 * Args:
 *   root: Element or document to search.
 *   ns: Namespace URI.
 *   local: Local element name.
 *
 * Returns:
 *   Matching elements in document order.
 */
export function els(root: Document | Element, ns: string, local: string): Element[] {
  return Array.from(root.getElementsByTagNameNS(ns, local));
}

/** Returns the direct children of `parent` with the given namespace and local name. */
export function children(parent: Element, ns: string, local: string): Element[] {
  return Array.from(parent.childNodes).filter(
    (n): n is Element => n.nodeType === 1 && (n as Element).namespaceURI === ns && (n as Element).localName === local,
  );
}

/**
 * Parses an XML fragment that uses the standard `p:`, `a:` and `r:` prefixes.
 *
 * Args:
 *   doc: Owner document the fragment will be inserted into.
 *   xml: Fragment with a single root element.
 *
 * Returns:
 *   The fragment's root element, imported into `doc`.
 */
export function fragment(doc: Document, xml: string): Element {
  const wrapped = `<w xmlns:p="${NS.p}" xmlns:a="${NS.a}" xmlns:r="${NS.r}">${xml}</w>`;
  const root = parseXml(wrapped).documentElement.firstChild as Element;
  return doc.importNode(root, true) as Element;
}

/** Escapes text for use in XML content and attribute values. */
export function escapeXml(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}
