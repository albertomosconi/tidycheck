/*
 * A small, fast XML parser for the OOXML parts, plus helpers to read the resulting tree.
 *
 * Why not DOMParser: in Word's WebView2, DOMParser took ~150 ms per check on a 242-page thesis
 * (60 ms of it on styles.xml alone), about a sixth of the whole check. This parser builds a
 * minimal element tree (namespace-resolved names, attributes, character data) in a few ms, and
 * the same code runs in the browser and in the Node unit tests.
 *
 * Supported: elements, attributes, namespaces (prefixed and default), character data, CDATA,
 * the five predefined entities and character references, comments, processing instructions and
 * a DOCTYPE (skipped). Line endings are normalised like an XML parser does. Malformed input
 * (mismatched or unclosed tags, unterminated constructs) throws.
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
  xml: "http://www.w3.org/XML/1998/namespace",
};

export interface XmlElement {
  /** Namespace URI ("" when the element has no namespace). */
  ns: string;
  /** Local name (the qualified name when its prefix is not declared). */
  name: string;
  /** Flat list of attributes: namespace URI, local name, value, namespace URI, ... */
  attrs: string[];
  children: XmlElement[];
  /** Character data directly inside this element (entities decoded). */
  text: string;
}

/** Shared empty list for elements without attributes/children; never mutated. */
const NONE: never[] = [];

/** Known namespace URIs map to the NS constants, so comparisons are identity checks. */
const KNOWN_NS = new Map<string, string>(Object.values(NS).map((u) => [u, u]));

const ENTITIES: Record<string, string> = { lt: "<", gt: ">", amp: "&", quot: '"', apos: "'" };

function decodeEntities(s: string): string {
  return s.replace(/&(#x[0-9a-fA-F]+|#[0-9]+|[A-Za-z]+);/g, (m, e: string) => {
    if (e.charCodeAt(0) === 35 /* # */) {
      const code =
        e.charCodeAt(1) === 120 /* x */ ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10);
      return code >= 0 && code <= 0x10ffff ? String.fromCodePoint(code) : m;
    }
    const v = ENTITIES[e];
    if (v === undefined) throw new Error(`XML parse error: unknown entity &${e};`);
    return v;
  });
}

function charData(s: string): string {
  if (s.indexOf("\r") >= 0) s = s.replace(/\r\n?/g, "\n");
  return s.indexOf("&") >= 0 ? decodeEntities(s) : s;
}

function attrValue(s: string): string {
  // Attribute-value normalisation: literal tabs/newlines become spaces (character references survive).
  if (/[\t\n\r]/.test(s)) s = s.replace(/\r\n|[\t\n\r]/g, " ");
  return s.indexOf("&") >= 0 ? decodeEntities(s) : s;
}

const isSpace = (c: number) => c === 32 || c === 10 || c === 9 || c === 13;

function fail(msg: string, xml: string, pos: number): never {
  const line = xml.slice(0, pos).split("\n").length;
  throw new Error(`XML parse error: ${msg} (line ${line})`);
}

/** Parses an XML document and returns its root element. */
export function parseXml(xml: string): XmlElement {
  const len = xml.length;
  const doc: XmlElement = { ns: "", name: "#document", attrs: NONE, children: [], text: "" };
  let cur = doc;
  const open: XmlElement[] = [];
  const openNames: string[] = [];
  /** Namespace scope per open element (the parent's scope when it declares nothing). */
  const scopes: Map<string, string>[] = [];
  let scope = new Map<string, string>([["xml", NS.xml]]);
  const resolve = (prefix: string): string | undefined => scope.get(prefix);

  let pos = xml.charCodeAt(0) === 0xfeff ? 1 : 0;
  while (pos < len) {
    const lt = xml.indexOf("<", pos);
    if (lt < 0) {
      if (cur !== doc) cur.text += charData(xml.slice(pos));
      break;
    }
    if (lt > pos && cur !== doc) cur.text += charData(xml.slice(pos, lt));
    const c = xml.charCodeAt(lt + 1);

    if (c === 47 /* / */) {
      const gt = xml.indexOf(">", lt + 2);
      if (gt < 0) fail("unterminated end tag", xml, lt);
      const qn = xml.slice(lt + 2, gt).trimEnd();
      if (!open.length || qn !== openNames[openNames.length - 1]) {
        fail(`unexpected </${qn}>`, xml, lt);
      }
      open.pop();
      openNames.pop();
      scope = scopes.pop() as Map<string, string>;
      cur = open.length ? open[open.length - 1] : doc;
      pos = gt + 1;
      continue;
    }
    if (c === 63 /* ? */) {
      const e = xml.indexOf("?>", lt + 2);
      if (e < 0) fail("unterminated processing instruction", xml, lt);
      pos = e + 2;
      continue;
    }
    if (c === 33 /* ! */) {
      if (xml.startsWith("!--", lt + 1)) {
        const e = xml.indexOf("-->", lt + 4);
        if (e < 0) fail("unterminated comment", xml, lt);
        pos = e + 3;
      } else if (xml.startsWith("![CDATA[", lt + 1)) {
        const e = xml.indexOf("]]>", lt + 9);
        if (e < 0) fail("unterminated CDATA section", xml, lt);
        if (cur !== doc) cur.text += xml.slice(lt + 9, e);
        pos = e + 3;
      } else {
        // <!DOCTYPE ...>, possibly with an internal subset in [...]
        let p = lt + 2;
        let depth = 0;
        for (; p < len; p++) {
          const ch = xml.charCodeAt(p);
          if (ch === 91 /* [ */) depth++;
          else if (ch === 93 /* ] */) depth--;
          else if (ch === 62 /* > */ && depth <= 0) break;
        }
        if (p >= len) fail("unterminated declaration", xml, lt);
        pos = p + 1;
      }
      continue;
    }

    // Start tag
    let p = lt + 1;
    while (p < len) {
      const ch = xml.charCodeAt(p);
      if (isSpace(ch) || ch === 47 || ch === 62) break;
      p++;
    }
    const qn = xml.slice(lt + 1, p);
    if (!qn) fail("invalid tag", xml, lt);
    let raw: string[] | null = null;
    let declared: Map<string, string> | null = null;
    let selfClosing = false;
    for (;;) {
      let ch = xml.charCodeAt(p);
      while (isSpace(ch)) ch = xml.charCodeAt(++p);
      if (ch === 62 /* > */) {
        p++;
        break;
      }
      if (ch === 47 /* / */ && xml.charCodeAt(p + 1) === 62) {
        selfClosing = true;
        p += 2;
        break;
      }
      if (p >= len) fail(`unterminated start tag <${qn}>`, xml, lt);
      const eq = xml.indexOf("=", p);
      if (eq < 0) fail(`attribute without value in <${qn}>`, xml, p);
      const an = xml.slice(p, eq).trimEnd();
      p = eq + 1;
      while (isSpace(xml.charCodeAt(p))) p++;
      const q = xml.charCodeAt(p);
      if (q !== 34 && q !== 39) fail(`unquoted attribute ${an} in <${qn}>`, xml, p);
      const end = xml.indexOf(q === 34 ? '"' : "'", p + 1);
      if (end < 0) fail(`unterminated attribute ${an} in <${qn}>`, xml, p);
      const value = attrValue(xml.slice(p + 1, end));
      p = end + 1;
      if (an === "xmlns" || an.startsWith("xmlns:")) {
        if (!declared) declared = new Map(scope);
        declared.set(an.length === 5 ? "" : an.slice(6), KNOWN_NS.get(value) ?? value);
      } else {
        (raw ??= []).push(an, value);
      }
    }

    scopes.push(scope);
    if (declared) scope = declared;
    const colon = qn.indexOf(":");
    let ns: string;
    let name = qn;
    if (colon < 0) ns = resolve("") ?? "";
    else {
      const u = resolve(qn.slice(0, colon));
      if (u === undefined) ns = "";
      else {
        ns = u;
        name = qn.slice(colon + 1);
      }
    }
    let attrs: string[] = NONE;
    if (raw) {
      attrs = [];
      for (let i = 0; i < raw.length; i += 2) {
        const an = raw[i];
        const ac = an.indexOf(":");
        const u = ac < 0 ? undefined : resolve(an.slice(0, ac));
        attrs.push(u ?? "", u === undefined ? an : an.slice(ac + 1), raw[i + 1]);
      }
    }
    const el: XmlElement = { ns, name, attrs, children: NONE, text: "" };
    if (cur.children === NONE) cur.children = [el];
    else cur.children.push(el);
    if (selfClosing) {
      scope = scopes.pop() as Map<string, string>;
    } else {
      open.push(el);
      openNames.push(qn);
      cur = el;
    }
    pos = p;
  }
  if (open.length) fail(`<${openNames[openNames.length - 1]}> is not closed`, xml, len);
  if (doc.children.length !== 1) fail("expected exactly one root element", xml, 0);
  return doc.children[0];
}

/* ----------------------------------------------------------------- reading */

export function isW(el: XmlElement, localName: string): boolean {
  return el.name === localName && (el.ns === NS.w || el.ns === NS.wStrict);
}

export function isNs(el: XmlElement, ns: string, localName: string): boolean {
  return el.name === localName && el.ns === ns;
}

/** Element children (the element's own list: do not modify). */
export function kids(el: XmlElement): XmlElement[] {
  return el.children;
}

export function firstW(el: XmlElement, localName: string): XmlElement | undefined {
  const c = el.children;
  for (let i = 0; i < c.length; i++) if (isW(c[i], localName)) return c[i];
  return undefined;
}

/** Attribute by namespace + local name, or null. */
export function attrNS(el: XmlElement, ns: string, name: string): string | null {
  const a = el.attrs;
  for (let i = 0; i < a.length; i += 3) if (a[i + 1] === name && a[i] === ns) return a[i + 2];
  return null;
}

/** Attribute without a namespace (e.g. cx, uri, style), or null. */
export function attr(el: XmlElement, name: string): string | null {
  return attrNS(el, "", name);
}

/** Reads a w:-namespaced attribute (transitional or strict; falls back to an undeclared "w:" prefix). Empty = null. */
export function wAttr(el: XmlElement, name: string): string | null {
  const a = el.attrs;
  for (let i = 0; i < a.length; i += 3) {
    if (a[i + 1] !== name || a[i + 2] === "") continue;
    if (a[i] === NS.w || a[i] === NS.wStrict) return a[i + 2];
  }
  const p = attrNS(el, "", "w:" + name);
  return p === "" ? null : p;
}

/** All descendants with the given namespace + local name, in document order. */
export function descendants(el: XmlElement, ns: string, localName: string): XmlElement[] {
  const out: XmlElement[] = [];
  const visit = (e: XmlElement) => {
    const c = e.children;
    for (let i = 0; i < c.length; i++) {
      const k = c[i];
      if (k.name === localName && k.ns === ns) out.push(k);
      if (k.children.length) visit(k);
    }
  };
  visit(el);
  return out;
}

/** Text of the element and its descendants (own character data first: OOXML has no meaningful mixed content). */
export function textContent(el: XmlElement): string {
  if (!el.children.length) return el.text;
  let s = el.text;
  for (const k of el.children) s += textContent(k);
  return s;
}

/** For mc:AlternateContent, return the children of the first mc:Choice (Word always writes the rich version there). */
export function alternateContentChoice(el: XmlElement): XmlElement[] {
  for (const k of el.children) {
    if (isNs(k, NS.mc, "Choice")) return k.children;
  }
  for (const k of el.children) {
    if (isNs(k, NS.mc, "Fallback")) return k.children;
  }
  return [];
}
