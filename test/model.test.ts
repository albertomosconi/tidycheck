/** Unit tests for OOXML parsing and model building. */
import { describe, expect, test } from "vitest";
import { alignSequences, buildDocModel } from "../src/core/model";
import { partsFromFlatOpc } from "../src/core/ooxml/package";
import { builtInKeyFromName, displayNameForBuiltIn, StyleSheetImpl } from "../src/core/ooxml/styles";
import { parseThemeFonts } from "../src/core/ooxml/styles";
import { modelFromXml, parseXml } from "./helpers/docx";
import { caption, complexField, figure, h, p, pageBreak, run, simpleField, STYLES_XML, table, textbox, THEME_XML } from "./helpers/xml";

describe("flat OPC package", () => {
  test("extracts XML parts and skips binary parts", () => {
    const flat =
      `<?xml version="1.0"?><pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">` +
      `<pkg:part pkg:name="/_rels/.rels" pkg:contentType="x"><pkg:xmlData><Relationships/></pkg:xmlData></pkg:part>` +
      `<pkg:part pkg:name="/word/document.xml" pkg:contentType="x"><pkg:xmlData><w:document xmlns:w="w"/></pkg:xmlData></pkg:part>` +
      `<pkg:part pkg:name="/word/media/image1.png" pkg:contentType="image/png" pkg:compression="store"><pkg:binaryData>iVBORw0KGgo=</pkg:binaryData></pkg:part>` +
      `<pkg:part pkg:name="/word/styles.xml" pkg:contentType="x"><pkg:xmlData><w:styles xmlns:w="w"/></pkg:xmlData></pkg:part>` +
      `<pkg:part pkg:name="/word/theme/theme1.xml" pkg:contentType="x"><pkg:xmlData><a:theme xmlns:a="a"/></pkg:xmlData></pkg:part>` +
      `</pkg:package>`;
    const parts = partsFromFlatOpc(flat);
    expect([...parts.keys()].sort()).toEqual(["/word/document.xml", "/word/styles.xml", "/word/theme/theme1.xml"]);
    expect(parts.get("/word/document.xml")).toBe(`<w:document xmlns:w="w"/>`);
  });
});

describe("styles", () => {
  const sheet = new StyleSheetImpl(STYLES_XML, parseThemeFonts(THEME_XML, parseXml), parseXml);
  test("built-in keys and display names are language independent", () => {
    expect(builtInKeyFromName("heading 1")).toBe("Heading1");
    expect(builtInKeyFromName("TOC Heading")).toBe("TocHeading");
    expect(displayNameForBuiltIn("toc 2")).toBe("TOC 2");
    expect(displayNameForBuiltIn("table of figures")).toBe("Table of Figures");
    expect(sheet.get("Heading1")?.builtInKey).toBe("Heading1");
    expect(sheet.get("FigureCaption")?.builtIn).toBe(false);
  });
  test("inheritance, doc defaults and theme fonts", () => {
    const run = sheet.resolvedRun("FigureCaption");
    expect(run.italic).toBe(true); // from Caption
    expect(run.sizeHalfPt).toBe(18);
    expect(run.font).toBe("Calibri"); // docDefaults minorHAnsi -> theme
    expect(sheet.resolvedRun("Heading1").font).toBe("Calibri Light"); // majorHAnsi
    expect(sheet.resolvedRun("Normal", "Strong").bold).toBe(true);
    expect(sheet.resolvedPara("ChapterTitle").outlineLevel).toBe(0);
    expect(sheet.resolvedPara("ChapterTitle").pageBreakBefore).toBe(true);
    expect(sheet.resolvedPara("Normal").spaceAfter).toBe(160);
    expect(sheet.inheritsFrom("FigureCaption", "Caption")).toBe(true);
  });
});

describe("document walker", () => {
  test("tables, headings, text and runs", () => {
    const m = modelFromXml([h(1, "Title"), table([["a", "b"], ["c", "d"]]), p([run("Hello "), run("world", { bold: true })])].join(""), STYLES_XML);
    expect(m.paragraphs.map((x) => x.text)).toEqual(["Title", "a", "b", "c", "d", "Hello world"]);
    expect(m.paragraphs[0].headingLevel).toBe(1);
    expect(m.paragraphs[1].inTable).toBe(true);
    expect(m.paragraphs[1].tableIndex).toBe(0);
    expect(m.tables[0]).toMatchObject({ firstParagraph: 1, lastParagraph: 4, rows: 2, cols: 2 });
    expect(m.paragraphs[5].runs[1].direct.bold).toBe(true);
  });
  test("text boxes are not body paragraphs and the VML fallback is not counted twice", () => {
    const m = modelFromXml([p([run("Anchor"), textbox(p("Inside box"))]), p("After")].join(""), STYLES_XML);
    expect(m.paragraphs.map((x) => x.text)).toEqual(["Anchor", "After"]);
    expect(m.paragraphs[0].drawings).toHaveLength(1);
    expect(m.paragraphs[0].drawings[0].textboxTexts.map((t) => t.text)).toEqual(["Inside box"]);
  });
  test("fields: codes are recorded, only results are text", () => {
    const m = modelFromXml(
      [caption("Figure", "Figure", 7, "x"), p([run("See "), simpleField("REF _Ref1 \\h", "Figure 7"), run(".")])].join(""),
      STYLES_XML
    );
    expect(m.paragraphs[0].text).toBe("Figure 7: x");
    expect(m.paragraphs[0].fields[0]).toMatchObject({ type: "SEQ" });
    expect(m.paragraphs[0].fields[0].code).toMatch(/^SEQ Figure/);
    expect(m.paragraphs[0].runs.find((r) => r.text === "7")?.inFieldResult).toBe(true);
    expect(m.paragraphs[1].text).toBe("See Figure 7.");
    expect(m.paragraphs[1].fields[0].type).toBe("REF");
  });
  test("fields spanning paragraphs (e.g. TOC)", () => {
    const begin = `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>TOC \\o "1-3"</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>`;
    const end = `<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
    const m = modelFromXml([p(begin + run("Intro\t1")), p(run("Methods\t3") + end), p("Body")].join(""), STYLES_XML);
    expect(m.paragraphs.map((x) => x.text)).toEqual(["Intro\t1", "Methods\t3", "Body"]);
    expect(m.paragraphs[0].fields[0].type).toBe("TOC");
    expect(m.paragraphs[1].runs[0].inFieldResult).toBe(true);
    expect(m.paragraphs[2].runs[0].inFieldResult).toBe(false);
  });
  test("page breaks and drawings", () => {
    const m = modelFromXml([pageBreak(), p(`<w:r><w:br w:type="page"/></w:r>${run("X")}`), figure()].join(""), STYLES_XML);
    expect(m.paragraphs[0].pageBreaks).toEqual({ count: 1, atStart: true, atEnd: true });
    expect(m.paragraphs[1].pageBreaks).toEqual({ count: 1, atStart: true, atEnd: false });
    expect(m.paragraphs[0].isEmpty).toBe(true);
    expect(m.paragraphs[2].isEmpty).toBe(false);
    expect(m.paragraphs[2].drawings[0]).toMatchObject({ kind: "picture", floating: false, isFigure: true });
  });
  test("complex field nested inside a hyperlink", () => {
    const m = modelFromXml(p(`<w:hyperlink w:anchor="x">${complexField("PAGEREF x", "12")}</w:hyperlink>`), STYLES_XML);
    expect(m.paragraphs[0].text).toBe("12");
  });
});

describe("alignment with Word's paragraph list", () => {
  test("identical sequences map 1:1", () => {
    expect([...alignSequences(["a", "b", "c"], ["a", "b", "c"])]).toEqual([0, 1, 2]);
  });
  test("an extra paragraph on either side is skipped", () => {
    expect([...alignSequences(["a", "b", "c", "d"], ["a", "x", "b", "c", "d"])]).toEqual([0, 2, 3, 4]);
    expect([...alignSequences(["a", "x", "b", "c"], ["a", "b", "c"])]).toEqual([0, -1, 1, 2]);
  });
  test("API data wins for text and style names; trailing getOoxml paragraph is dropped", () => {
    const doc = `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${h(1, "Einleitung")}${p("Text")}<w:p/></w:body></w:document>`;
    const parts = new Map([
      ["/word/document.xml", doc],
      ["/word/styles.xml", STYLES_XML],
    ]);
    const m = buildDocModel({
      parts,
      parseXml,
      api: [
        { text: "Einleitung", style: "Überschrift 1", styleBuiltIn: "Heading1", uid: "u1" },
        { text: "Text", style: "Standard", styleBuiltIn: "Normal", uid: "u2" },
      ],
    });
    expect(m.notes).toEqual([]);
    expect(m.paragraphs).toHaveLength(2);
    expect(m.paragraphs[0]).toMatchObject({ styleName: "Überschrift 1", builtInKey: "Heading1", headingLevel: 1, uid: "u1", hasOoxml: true });
    expect(m.paragraphs[1].styleName).toBe("Standard");
  });
  test("without OOXML, headings still come from the API", () => {
    const m = buildDocModel({
      parts: new Map(),
      parseXml,
      api: [
        { text: "A", style: "Heading 1", styleBuiltIn: "Heading1" },
        { text: "B", style: "Heading 3", styleBuiltIn: "Heading3" },
      ],
    });
    expect(m.ooxmlAvailable).toBe(false);
    expect(m.paragraphs.map((x) => x.headingLevel)).toEqual([1, 3]);
    expect(m.notes[0]).toMatch(/not available/);
  });
});
