/*
 * Minimal DOM helpers that work with both the browser DOMParser and @xmldom/xmldom.
 * Only the standard DOM Level 2 surface is used (childNodes, localName, namespaceURI, getAttributeNS).
 */

export const NS = {
  w: "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
  wStrict: "http://purl.oclc.org/ooxml/wordprocessingml/main",
  wp: "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
  a: "http://schemas.openxmlformats.org/drawingml/2006/main",
  pic: "http://schemas.openxmlformats.org/drawingml/2006/picture",
  mc: "http://schemas.openxmlformats.org/markup-compatibility/2006",
  m: "http://schemas.openxmlformats.org/officeDocument/2006/math",
  v: "urn:schemas-microsoft-com:vml",
  o: "urn:schemas-microsoft-com:office:office",
};

/** Parses an XML string into a DOM Document. Injected so core code stays host-independent. */
export type XmlParser = (xml: string) => Document;

export function isW(el: Element, localName: string): boolean {
  return el.localName === localName && (el.namespaceURI === NS.w || el.namespaceURI === NS.wStrict);
}

export function isNs(el: Element, ns: string, localName: string): boolean {
  return el.localName === localName && el.namespaceURI === ns;
}

/** Element children (DOM `children` is not implemented by xmldom). */
export function kids(el: Element | Document): Element[] {
  const out: Element[] = [];
  const nodes = el.childNodes;
  for (let i = 0; i < nodes.length; i++) {
    const n = nodes[i];
    if (n.nodeType === 1) out.push(n as Element);
  }
  return out;
}

export function firstW(el: Element, localName: string): Element | undefined {
  const nodes = el.childNodes;
  for (let i = 0; i < nodes.length; i++) {
    const n = nodes[i];
    if (n.nodeType === 1 && isW(n as Element, localName)) return n as Element;
  }
  return undefined;
}

/** Reads a w:-namespaced attribute (falls back to the prefixed name). */
export function wAttr(el: Element, name: string): string | null {
  const v = el.getAttributeNS(NS.w, name);
  if (v !== null && v !== "") return v;
  const s = el.getAttributeNS(NS.wStrict, name);
  if (s !== null && s !== "") return s;
  const p = el.getAttribute("w:" + name);
  return p === "" ? null : p;
}

/** All descendants with the given namespace + local name. */
export function descendants(el: Element, ns: string, localName: string): Element[] {
  const list = el.getElementsByTagNameNS(ns, localName);
  const out: Element[] = [];
  for (let i = 0; i < list.length; i++) out.push(list[i]);
  return out;
}

export function textContent(el: Element): string {
  return el.textContent ?? "";
}

/** For mc:AlternateContent, return the children of the first mc:Choice (Word always writes the rich version there). */
export function alternateContentChoice(el: Element): Element[] {
  for (const k of kids(el)) {
    if (isNs(k, NS.mc, "Choice")) return kids(k);
  }
  for (const k of kids(el)) {
    if (isNs(k, NS.mc, "Fallback")) return kids(k);
  }
  return [];
}
