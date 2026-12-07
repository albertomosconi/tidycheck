/** Unit tests for the XML parser (src/core/ooxml/xml.ts), cross-checked against @xmldom/xmldom. */
import path from "node:path";
import { DOMParser } from "@xmldom/xmldom";
import { describe, expect, test } from "vitest";
import { attr, descendants, NS, parseXml, textContent, wAttr, XmlElement } from "../src/core/ooxml/xml";
import { DOCS_DIR, loadDocxParts } from "./helpers/docx";

const W = NS.w;

describe("XML parser", () => {
  test("resolves prefixed and default namespaces, also when redeclared", () => {
    const root = parseXml(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
        `<w:document xmlns:w="${W}" xmlns="urn:default"><w:body><x a="1"/><w:p xmlns:w="urn:other"/></w:body></w:document>`
    );
    expect(root).toMatchObject({ ns: W, name: "document" });
    const [x, p] = root.children[0].children;
    expect(x).toMatchObject({ ns: "urn:default", name: "x", attrs: ["", "a", "1"] });
    expect(p).toMatchObject({ ns: "urn:other", name: "p" });
  });

  test("known namespaces are the NS constants themselves (identity comparisons)", () => {
    const root = parseXml(`<w:p xmlns:w="${"http://schemas.openxmlformats.org/" + "wordprocessingml/2006/main"}"/>`);
    expect(Object.is(root.ns, NS.w)).toBe(true);
  });

  test("an undeclared prefix keeps the qualified name and no namespace", () => {
    const root = parseXml(`<w:p w:val="x"/>`);
    expect(root).toMatchObject({ ns: "", name: "w:p" });
    expect(wAttr(root, "val")).toBe("x");
  });

  test("attributes: namespaced, plain, single quotes, entities, whitespace normalisation", () => {
    const root = parseXml(
      `<w:r xmlns:w="${W}" w:val = 'a &amp; b' cx="12" style="a:1;&#10;b:2" t="x\ty"/>`
    );
    expect(wAttr(root, "val")).toBe("a & b");
    expect(attr(root, "cx")).toBe("12");
    expect(attr(root, "style")).toBe("a:1;\nb:2");
    expect(attr(root, "t")).toBe("x y");
    expect(attr(root, "missing")).toBeNull();
  });

  test("wAttr ignores empty values and reads the strict namespace", () => {
    const root = parseXml(`<w:p xmlns:w="${NS.wStrict}" w:a="" w:b="1"/>`);
    expect(wAttr(root, "a")).toBeNull();
    expect(wAttr(root, "b")).toBe("1");
  });

  test("character data: entities, character references, CDATA, line endings; comments and PIs skipped", () => {
    const root = parseXml(
      `<!DOCTYPE t [<!ENTITY x "y">]><t>a &lt;b&gt; &quot;&apos; &#x263A;&#65;<!-- c --><?pi x?><![CDATA[<raw>&amp;]]>\r\nz</t>`
    );
    expect(root.text).toBe(`a <b> "' ☺A<raw>&amp;\nz`);
  });

  test("keeps whitespace-only text (xml:space=preserve runs)", () => {
    const root = parseXml(`<w:t xmlns:w="${W}" xml:space="preserve"> </w:t>`);
    expect(root.text).toBe(" ");
    expect(root.attrs).toEqual([NS.xml, "space", "preserve"]);
  });

  test("textContent and descendants", () => {
    const root = parseXml(`<a><b>1</b><c><b>2</b></c><b/></a>`);
    expect(descendants(root, "", "b").map((b) => b.text)).toEqual(["1", "2", ""]);
    expect(textContent(root)).toBe("12");
  });

  test.each([
    [`<a><b></a>`, /unexpected <\/a>/],
    [`<a>`, /<a> is not closed/],
    [`<a b="1></a>`, /unterminated attribute/],
    [`<a b=1/>`, /unquoted attribute/],
    [`<a>&nbsp;</a>`, /unknown entity/],
    [`<a/><b/>`, /exactly one root element/],
    [`<a><!-- x</a>`, /unterminated comment/],
    [``, /exactly one root element/],
  ])("rejects malformed XML: %s", (xml, err) => {
    expect(() => parseXml(xml)).toThrow(err);
  });
});

/* ------------------------------------------------- cross-check with xmldom */

interface Plain {
  ns: string;
  name: string;
  attrs: string[];
  text: string;
  children: Plain[];
}

function fromOurs(el: XmlElement): Plain {
  const attrs: string[] = [];
  for (let i = 0; i < el.attrs.length; i += 3) attrs.push(`${el.attrs[i]}|${el.attrs[i + 1]}=${el.attrs[i + 2]}`);
  return { ns: el.ns, name: el.name, attrs: attrs.sort(), text: el.text, children: el.children.map(fromOurs) };
}

function fromDom(el: Element): Plain {
  const attrs: string[] = [];
  for (let i = 0; i < el.attributes.length; i++) {
    const a = el.attributes[i];
    if (a.namespaceURI === "http://www.w3.org/2000/xmlns/") continue;
    attrs.push(`${a.namespaceURI ?? ""}|${a.localName}=${a.value}`);
  }
  let text = "";
  const children: Plain[] = [];
  for (let i = 0; i < el.childNodes.length; i++) {
    const n = el.childNodes[i];
    if (n.nodeType === 1) children.push(fromDom(n as Element));
    else if (n.nodeType === 3 || n.nodeType === 4) text += (n as Text).data;
  }
  return { ns: el.namespaceURI ?? "", name: el.localName ?? "", attrs: attrs.sort(), text, children };
}

describe("same tree as a standard DOM parser on the test documents", () => {
  for (const doc of ["captions.docx", "styles.docx", "long-thesis.docx"]) {
    test(doc, async () => {
      const parts = await loadDocxParts(path.join(DOCS_DIR, doc));
      expect(parts.size).toBeGreaterThanOrEqual(3);
      for (const [name, xml] of parts) {
        const dom = new DOMParser().parseFromString(xml, "text/xml") as unknown as Document;
        expect(fromOurs(parseXml(xml)), name).toEqual(fromDom(dom.documentElement));
      }
    });
  }
});
