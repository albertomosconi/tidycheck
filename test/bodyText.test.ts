/** Splitting Word's body.text into paragraph texts (src/core/bodyText.ts). */
import fs from "node:fs";
import path from "node:path";
import { describe, expect, test } from "vitest";
import { splitBodyText } from "../src/core/bodyText";
import { buildDocModel, parseOoxml, trimToCount } from "../src/core/model";
import { DOCS_DIR, loadDocxParts, partsFromXml } from "./helpers/docx";
import { h, p, pageBreak, run, table } from "./helpers/xml";

const shapes = (body: string) => parseOoxml(partsFromXml(body))!.paragraphs;
/** A table whose only cell holds a table ("x") and a paragraph ("y"). */
const nested = `<w:tbl><w:tr><w:tc>${table([["x"]])}${p("y")}</w:tc></w:tr></w:tbl>`;

describe("table structure from the walker", () => {
  test("cell and row ends", () => {
    const ps = shapes(
      p("before") + table([["a", "b"], [p("c1") + p("c2"), "d"]]) + p("after")
    );
    expect(ps.map((x) => [x.text, x.tableDepth, x.cellEnd])).toEqual([
      ["before", 0, 0],
      ["a", 1, 1],
      ["b", 1, 2],
      ["c1", 1, 0],
      ["c2", 1, 1],
      ["d", 1, 2],
      ["after", 0, 0],
    ]);
  });

  test("nested tables", () => {
    const ps = shapes(nested);
    expect(ps.map((x) => [x.text, x.tableDepth, x.cellEnd])).toEqual([
      ["x", 2, 2],
      ["y", 1, 2],
    ]);
  });
});

describe("splitBodyText", () => {
  test("paragraphs end with \\r; the last one has no mark", () => {
    const ps = shapes(h(1, "Title") + p("One") + p("Two"));
    expect(splitBodyText("Title\rOne\rTwo", ps)).toEqual(["Title", "One", "Two"]);
  });

  test("table cells end with \\t and rows with one more; no \\r after a table", () => {
    const ps = shapes(p("before") + table([["a", "b"], ["", "d"]]) + p("after"));
    expect(splitBodyText("before\ra\tb\t\t\td\t\tafter", ps)).toEqual(["before", "a", "b", "", "d", "after"]);
  });

  test("a cell containing a tab is cut using the XML text", () => {
    const ps = shapes(table([[p([run("x"), "<w:r><w:tab/></w:r>", run("y")]), "z"]]) + p("after"));
    expect(ps[0].text).toBe("x\ty");
    expect(splitBodyText("x\ty\tz\t\tafter", ps)).toEqual(["x\ty", "z", "after"]);
  });

  test("Word's occasional \\n instead of a separator is accepted", () => {
    const ps = shapes(p("a") + table([["1", "2", "3"]]) + p("b"));
    expect(splitBodyText("a\n1\t2\n3\t\tb", ps)).toEqual(["a", "1", "2", "3", "b"]);
  });

  test("Word's text wins where it differs slightly from the XML (page break characters)", () => {
    const ps = shapes(p("a") + pageBreak() + p("b"));
    expect(splitBodyText("a\r\f\rb", ps)).toEqual(["a", "\f", "b"]);
  });

  test.each([
    ["too few paragraphs", "a\rb\rc"],
    ["text left over", "a\rb\rc\rd\re"],
    ["paragraphs that don't match", "w\rx\ry\rz"],
  ])("returns null: %s", (_, text) => {
    expect(splitBodyText(text, shapes(p("a") + p("b") + p("c") + p("d")))).toBeNull();
  });

  test("returns null for nested tables and for broken cell separators", () => {
    expect(splitBodyText("x\t\ty\t\t", shapes(nested))).toBeNull();
    expect(splitBodyText("a\rb\rafter", shapes(table([["a", "b"]]) + p("after")))).toBeNull();
  });
});

describe("Word's real body.text (captured from Word desktop)", () => {
  const captured = JSON.parse(fs.readFileSync(path.join(DOCS_DIR, "word-text.json"), "utf8")) as Record<
    string,
    { bodyText: string; paragraphs: string[] }
  >;
  for (const [doc, c] of Object.entries(captured).filter(([k]) => k.endsWith(".docx"))) {
    test(`${doc}: same texts as paragraph.text, model identical to the per-paragraph load`, async () => {
      const parts = await loadDocxParts(path.join(DOCS_DIR, doc));
      const ooxml = parseOoxml(parts)!;
      const paras = trimToCount(ooxml.paragraphs, c.paragraphs.length);
      expect(paras).toHaveLength(c.paragraphs.length);
      const texts = splitBodyText(c.bodyText, paras);
      expect(texts).toEqual(c.paragraphs);
      const viaBody = buildDocModel({ parts, ooxml, api: texts!.map((text) => ({ text, style: "" })), aligned: true });
      const viaParagraphs = buildDocModel({ parts, api: c.paragraphs.map((text) => ({ text, style: "" })) });
      expect(viaBody.paragraphs).toEqual(viaParagraphs.paragraphs);
      expect(viaBody.notes).toEqual([]);
    });
  }
});
