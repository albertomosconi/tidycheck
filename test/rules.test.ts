/** Unit tests for each rule on small OOXML fragments (no Word needed). */
import { describe, expect, test } from "vitest";
import { defaultConfig, LinterConfig } from "../src/core/config";
import { buildDocModel } from "../src/core/model";
import { ALL_RULES } from "../src/core/rules";
import { renderMsg } from "../src/i18n";
import { lint, modelFromXml } from "./helpers/docx";
import {
  caption,
  complexField,
  empty,
  figure,
  h,
  p,
  pageBreak,
  picture,
  run,
  simpleField,
  STYLES_XML,
  table,
  textbox,
  THEME_XML,
} from "./helpers/xml";

const BODY = "This is an ordinary body paragraph with enough words to look like real running text in a thesis.";

/** Runs a single rule on a body fragment and returns its issues, with message and snippet in English. */
function check(ruleId: string, body: string | string[], tweak?: (c: LinterConfig) => void, stylesXml = STYLES_XML) {
  const model = modelFromXml(Array.isArray(body) ? body.join("") : body, stylesXml, THEME_XML);
  const cfg = defaultConfig(ALL_RULES);
  if (!cfg.rules[ruleId]) throw new Error(`unknown rule ${ruleId}`);
  for (const id of Object.keys(cfg.rules)) cfg.rules[id].enabled = id === ruleId;
  tweak?.(cfg);
  return lint(model, cfg).issues.map((i) => ({ ...i, message: renderMsg(i.message), snippet: renderMsg(i.snippet) }));
}
const opt = (ruleId: string, values: Record<string, unknown>) => (c: LinterConfig) =>
  Object.assign(c.rules[ruleId].options, values);

/* ================================================================ headings */

describe("heading-skipped-level", () => {
  const R = "heading-skipped-level";
  test("H1 -> H3 is reported", () => {
    const issues = check(R, [h(1, "A"), h(3, "B")]);
    expect(issues).toHaveLength(1);
    expect(issues[0].target.paragraphIndex).toBe(1);
    expect(issues[0].message).toContain("level 2 is missing");
  });
  test("going back up is fine", () => {
    expect(check(R, [h(1, "A"), h(2, "B"), h(3, "C"), h(1, "D"), h(2, "E")])).toHaveLength(0);
  });
  test("several missing levels", () => {
    expect(check(R, [h(1, "A"), h(4, "B")])[0].message).toContain("levels 2–3 are missing");
  });
  test("custom style based on Heading 1 counts as level 1", () => {
    expect(check(R, [p("Chapter", { style: "ChapterTitle" }), h(3, "B")])).toHaveLength(1);
  });
});

describe("heading-first-level", () => {
  const R = "heading-first-level";
  test("first heading H2 is reported", () => {
    expect(check(R, [p(BODY), h(2, "A"), h(1, "B")])).toHaveLength(1);
  });
  test("configurable top level", () => {
    expect(check(R, [h(2, "A"), h(3, "B")], opt(R, { topLevel: 2 }))).toHaveLength(0);
  });
  test("no headings, no issue", () => {
    expect(check(R, [p(BODY)])).toHaveLength(0);
  });
});

describe("heading-empty", () => {
  const R = "heading-empty";
  test("empty and whitespace-only headings", () => {
    const issues = check(R, [h(1, "A"), p("", { style: "Heading2" }), h(2, "   "), h(2, "B")]);
    expect(issues.map((i) => i.target.paragraphIndex)).toEqual([1, 2]);
  });
});

describe("heading-fake", () => {
  const R = "heading-fake";
  test("bold short Normal paragraph", () => {
    const issues = check(R, [p(run("Results of the pilot", { bold: true })), p(BODY)]);
    expect(issues).toHaveLength(1);
    expect(issues[0].message).toContain("bold");
  });
  test("bold through the Strong character style", () => {
    expect(check(R, [p(run("Results", { charStyle: "Strong" })), p(BODY)])).toHaveLength(1);
  });
  test("bold through a custom paragraph style", () => {
    expect(check(R, [p("Looks like a heading", { style: "BoldBody" })])[0].message).toContain("Bold Body");
  });
  test("enlarged text", () => {
    expect(check(R, [p(run("Methods", { size: 28 }))])[0].message).toContain("14 pt");
  });
  test("slightly larger text (< 2 pt) is not a heading", () => {
    expect(check(R, [p(run("Methods", { size: 24 }))])).toHaveLength(0);
  });
  test("bold sentences, long paragraphs, partial bold are not headings", () => {
    expect(
      check(R, [
        p(run("This bold line ends with a period.", { bold: true })),
        p(run("one two three four five six seven eight nine ten eleven twelve thirteen", { bold: true })),
        p([run("Partly ", { bold: true }), run("bold")]),
      ])
    ).toHaveLength(0);
  });
  test("tables, Title style and real headings are skipped", () => {
    expect(
      check(R, [table([[p(run("Header", { bold: true }))]]), p("Big title", { style: "Title" }), h(1, "Real")])
    ).toHaveLength(0);
  });
  test("detectBold can be turned off", () => {
    expect(check(R, [p(run("Results", { bold: true }))], opt(R, { detectBold: false }))).toHaveLength(0);
  });
});

describe("heading-direct-formatting", () => {
  const R = "heading-direct-formatting";
  test("color different from the style is reported", () => {
    expect(check(R, p([run("A", { color: "FF0000" })], { style: "Heading1" }))).toHaveLength(1);
  });
  test("redundant formatting equal to the style is not reported", () => {
    expect(check(R, p([run("A", { color: "2F5496", size: 32, font: "Calibri Light" })], { style: "Heading1" }))).toHaveLength(0);
  });
  test("partial italic is allowed, whole italic is not", () => {
    expect(check(R, p([run("Growth of "), run("E. coli", { italic: true })], { style: "Heading2" }))).toHaveLength(0);
    expect(check(R, p([run("Whole heading", { italic: true })], { style: "Heading2" }))[0].message).toContain("italic");
    expect(
      check(R, p([run("Growth of "), run("E. coli", { italic: true })], { style: "Heading2" }), opt(R, { allowPartialEmphasis: false }))
    ).toHaveLength(1);
  });
  test("paragraph overrides: page break before, alignment", () => {
    const issues = check(R, p("A", { style: "Heading1", pPr: `<w:pageBreakBefore/><w:jc w:val="center"/>` }));
    expect(issues[0].message).toMatch(/Page break before.*on/);
    expect(issues[0].message).toContain("alignment centered");
  });
  test("keep-with-next equal to the style is not reported", () => {
    expect(check(R, p("A", { style: "Heading1", pPr: `<w:keepNext/>` }))).toHaveLength(0);
  });
});

/* ================================================================ captions */

describe("caption-missing", () => {
  const R = "caption-missing";
  test("figure with caption below is fine", () => {
    expect(check(R, [figure(), caption("Figure", "Figure", 1, "x")])).toHaveLength(0);
  });
  test("figure without caption", () => {
    const issues = check(R, [p(BODY), figure(), p(BODY)]);
    expect(issues).toHaveLength(1);
    expect(issues[0].target.kind).toBe("figure");
    expect(issues[0].message).toContain("without a caption below");
  });
  test("caption on the wrong side", () => {
    expect(check(R, [caption("Figure", "Figure", 1, "x"), figure(), p(BODY)])[0].message).toContain("above this figure");
  });
  test("position is configurable", () => {
    const body = [caption("Figure", "Figure", 1, "x"), figure(), p(BODY)];
    expect(check(R, body, opt(R, { figurePosition: "above" }))).toHaveLength(0);
    expect(check(R, body, opt(R, { figurePosition: "either" }))).toHaveLength(0);
  });
  test("empty paragraphs between figure and caption (maxGap)", () => {
    expect(check(R, [figure(), empty(), caption("Figure", "Figure", 1, "x")])).toHaveLength(0);
    expect(check(R, [figure(), empty(), empty(), caption("Figure", "Figure", 1, "x")])).toHaveLength(1);
  });
  test("icons and pictures inside text are not figures", () => {
    expect(check(R, [p([run("Click "), picture({ wCm: 0.4, hCm: 0.4 }), run(" to continue.")]), p(BODY)])).toHaveLength(0);
    expect(check(R, [p([run("An inline "), picture(), run(" picture in a sentence.")]), p(BODY)])).toHaveLength(0);
  });
  test("consecutive picture paragraphs share one caption", () => {
    expect(check(R, [figure(), figure(), caption("Figure", "Figure", 1, "x")])).toHaveLength(0);
  });
  test("floating picture: caption in a nearby text box counts", () => {
    const tb = textbox(caption("Figure", "Figure", 1, "in a text box"));
    expect(check(R, [p(BODY), p([run(BODY), picture({ floating: true }), tb]), p(BODY)])).toHaveLength(0);
  });
  test("floating picture without caption", () => {
    const issues = check(R, [p(BODY), p(BODY), p([run(BODY), picture({ floating: true })]), p(BODY), p(BODY)]);
    expect(issues).toHaveLength(1);
    expect(issues[0].message).toContain("Floating picture");
  });
  test("a table caption does not count as the figure's caption", () => {
    const issues = check(R, [figure(), caption("Table", "Table", 1, "x"), table([["a", "b"], ["1", "2"]])]);
    expect(issues).toHaveLength(1);
    expect(issues[0].target.kind).toBe("figure");
  });
  test("tables: caption above is fine, missing is reported", () => {
    expect(check(R, [caption("Table", "Table", 1, "x"), table([["a", "b"], ["1", "2"]])])).toHaveLength(0);
    const issues = check(R, [p(BODY), table([["a", "b"], ["1", "2"]]), p(BODY)]);
    expect(issues).toHaveLength(1);
    expect(issues[0].target.kind).toBe("table");
  });
  test("single-cell and equation tables are ignored", () => {
    const eq = `<w:p><m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>E=mc2</m:t></m:r></m:oMath></w:p>`;
    expect(check(R, [p(BODY), table([["note"]]), p(BODY), table([[eq, "(3.1)"]]), p(BODY)])).toHaveLength(0);
  });
  test("a sentence starting with 'Table 3 shows' is not a caption", () => {
    expect(check(R, [p("Table 3 shows the values used in this experiment and where they came from."), table([["a"], ["b"]])])).toHaveLength(1);
  });
});

describe("caption detection", () => {
  test("simple fields (w:fldSimple) and complex fields are both SEQ captions", () => {
    const simple = p([run("Figure "), simpleField("SEQ Figure \\* ARABIC", "1"), run(": x")], { style: "Normal" });
    const complex = p([run("Figure "), complexField("SEQ Figure", "2"), run(": y")], { style: "Normal" });
    // Both are captions in the wrong style.
    expect(check("caption-style", [figure(), simple, figure(), complex])).toHaveLength(2);
  });
});

describe("caption-style", () => {
  const R = "caption-style";
  test("SEQ caption in Normal style", () => {
    expect(check(R, [figure(), caption("Figure", "Figure", 1, "x", "Normal")])[0].message).toContain("instead of “Caption”");
  });
  test("styles based on the caption style are accepted", () => {
    expect(check(R, [figure(), caption("Figure", "Figure", 1, "x", "FigureCaption")])).toHaveLength(0);
  });
  test("configured caption style", () => {
    const set = (c: LinterConfig) => (c.conventions.captionStyle = "Figure Caption");
    expect(check(R, [figure(), caption("Figure", "Figure", 1, "x", "Caption")], set)).toHaveLength(1);
    expect(check(R, [figure(), caption("Figure", "Figure", 1, "x", "FigureCaption")], set)).toHaveLength(0);
  });
});

describe("caption-direct-formatting", () => {
  const R = "caption-direct-formatting";
  test("color override", () => {
    expect(check(R, [figure(), caption("Figure", "Figure", 1, "x", "Caption", { color: "FF0000" })])).toHaveLength(1);
  });
  test("bold label only is allowed; whole caption bold is not", () => {
    const partial = p([run("Figure ", { bold: true }), complexField("SEQ Figure", "1", { bold: true }), run(": the rest")], { style: "Caption" });
    expect(check(R, [figure(), partial])).toHaveLength(0);
    expect(check(R, [figure(), caption("Figure", "Figure", 1, "x", "Caption", { bold: true })])[0].message).toContain("bold");
  });
});

describe("caption-manual-number", () => {
  const R = "caption-manual-number";
  test("typed number", () => {
    const issues = check(R, [figure(), caption("Figure", null, 5, "typed")]);
    expect(issues).toHaveLength(1);
    expect(issues[0].target.highlightText).toBe("Figure 5");
  });
  test("SEQ numbers and chapter numbers (STYLEREF + SEQ) are fine", () => {
    const chapter = p([run("Figure "), complexField("STYLEREF 1 \\s", "2"), run("."), complexField("SEQ Figure \\* ARABIC \\s 1", "1"), run(": x")], {
      style: "Caption",
    });
    expect(check(R, [figure(), caption("Figure", "Figure", 1, "x"), figure(), chapter])).toHaveLength(0);
  });
});

describe("caption-mixed-labels", () => {
  const R = "caption-mixed-labels";
  const doc = [
    figure(),
    caption("Figure", "Figure", 1, "a"),
    figure(),
    caption("Fig.", "Figure", 2, "b"),
    figure(),
    caption("Figure", "Figure", 3, "c"),
  ];
  test("label differs from the configured one", () => {
    const issues = check(R, doc, (c) => (c.conventions.figureLabels = ["Figure"]));
    expect(issues).toHaveLength(1);
    expect(issues[0].message).toContain("“Fig.”");
    // Configured labels win over the majority.
    expect(check(R, doc, (c) => (c.conventions.figureLabels = ["Fig."]))).toHaveLength(2);
  });
  test("without configured labels (the default) the majority wins", () => {
    const issues = check(R, doc);
    expect(issues).toHaveLength(1);
    expect(issues[0].message).toContain("“Figure”");
  });
  test("captions in another language need no configuration", () => {
    const it = [figure(), caption("Figura", "Figura", 1, "a"), table([[p("x")]]), caption("Tabella", "Tabella", 1, "b")];
    expect(check(R, it)).toHaveLength(0);
    expect(check(R, it, (c) => (c.conventions.figureLabels = ["Figure"]))).toHaveLength(1);
  });
  test("different SEQ identifiers", () => {
    const issues = check(R, [figure(), caption("Figure", "Figure", 1, "a"), figure(), caption("Figure", "Fig", 1, "b"), figure(), caption("Figure", "Figure", 2, "c")]);
    expect(issues).toHaveLength(1);
    expect(issues[0].message).toContain("sequence “Fig”");
  });
});

/* ================================================================== styles */

describe("style-not-allowed", () => {
  const R = "style-not-allowed";
  test("custom style is reported, built-ins are allowed", () => {
    const issues = check(R, [h(1, "A"), p(BODY), p("x", { style: "BoldBody" }), figure(), caption("Figure", "Figure", 1, "x")]);
    expect(issues).toHaveLength(1);
    expect(issues[0].message).toContain("Bold Body");
  });
  test("styles can be allowed by name", () => {
    expect(check(R, p("x", { style: "BoldBody" }), (c) => (c.rules[R].options.allowedStyles as string[]).push("Bold Body"))).toHaveLength(0);
  });
  test("empty paragraphs are ignored by default", () => {
    expect(check(R, `<w:p><w:pPr><w:pStyle w:val="BoldBody"/></w:pPr></w:p>`)).toHaveLength(0);
  });
});

describe("body-direct-formatting", () => {
  const R = "body-direct-formatting";
  test("font, size and color overrides", () => {
    const issues = check(R, [p(run(BODY, { font: "Arial" })), p(run(BODY, { size: 28 })), p(run(BODY, { color: "FF0000" }))]);
    expect(issues.map((i) => i.message)).toEqual([
      expect.stringContaining("font “Arial” (style: “Calibri”)"),
      expect.stringContaining("font size 14 pt (style: 11 pt)"),
      expect.stringContaining("font color #FF0000"),
    ]);
  });
  test("a few bold words are allowed; long bold passages are not", () => {
    expect(check(R, p([run("Some "), run("important words", { bold: true }), run(" here.")]))).toHaveLength(0);
    const long = "one two three four five six seven eight nine ten eleven";
    expect(check(R, p([run("Start "), run(long, { bold: true })]))[0].message).toContain("bold (11 words)");
    expect(check(R, p([run("Some "), run("important", { bold: true })]), opt(R, { ignoreEmphasis: false }))).toHaveLength(1);
  });
  test("theme fonts, automatic vs black color and redundant spacing are not reported", () => {
    expect(
      check(R, [
        p(run(BODY, { font: "Calibri" })),
        p(run(BODY, { color: "000000" })),
        p(BODY, { pPr: `<w:spacing w:after="160" w:line="259" w:lineRule="auto"/>` }),
      ])
    ).toHaveLength(0);
  });
  test("paragraph overrides: line spacing, indent, alignment", () => {
    const issues = check(R, [
      p(BODY, { pPr: `<w:spacing w:line="360" w:lineRule="auto"/>` }),
      p(BODY, { pPr: `<w:ind w:left="720"/>` }),
      p(BODY, { pPr: `<w:jc w:val="center"/>` }),
    ]);
    expect(issues.map((i) => i.message)).toEqual([
      expect.stringContaining("line spacing 1.5 lines"),
      expect.stringContaining("left indent 1.27 cm"),
      expect.stringContaining("alignment centered"),
    ]);
  });
  test("superscript, highlight, tables, list indents", () => {
    expect(check(R, p([run("x"), `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:t>2</w:t></w:r>`]))).toHaveLength(0);
    expect(check(R, p(run(BODY, { highlight: "yellow" })))[0].message).toContain("highlight");
    expect(check(R, table([[p(run("cell", { size: 30 }))]]))).toHaveLength(0);
    const listItem = p(BODY, { pPr: `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:ind w:left="720" w:hanging="360"/>` });
    expect(check(R, listItem)).toHaveLength(0);
  });
  test("headings and captions are left to their own rules", () => {
    expect(check(R, [p(run("A", { color: "FF0000" }), { style: "Heading1" }), figure(), caption("Figure", "Figure", 1, "x", "Caption", { color: "FF0000" })])).toHaveLength(0);
  });
});

describe("body-alignment", () => {
  const R = "body-alignment";
  // Normal justified, plus a custom body style that is centered.
  const JUSTIFIED = STYLES_XML.replace(
    `<w:name w:val="Normal"/></w:style>`,
    `<w:name w:val="Normal"/><w:pPr><w:jc w:val="both"/></w:pPr></w:style>` +
      `<w:style w:type="paragraph" w:customStyle="1" w:styleId="Motto"><w:name w:val="Motto"/><w:basedOn w:val="Normal"/><w:pPr><w:jc w:val="center"/></w:pPr></w:style>`
  );
  const jc = (val: string) => ({ pPr: `<w:jc w:val="${val}"/>` });
  const H1 = h(1, "Introduction");

  test("a left-aligned style is reported once, at its first paragraph, with the count in the snippet", () => {
    const issues = check(R, [H1, p("First body paragraph."), p(BODY), p(BODY)]);
    expect(issues).toHaveLength(1);
    expect(issues[0].target.paragraphIndex).toBe(1);
    expect(issues[0].message).toBe(
      "Style “Normal” is left-aligned, so its paragraphs aren’t justified. Change the alignment in the style (Modify Style)."
    );
    expect(issues[0].snippet).toBe("3 paragraphs, from “First body paragraph.”");
  });
  test("an inherited alignment names the style where it is set", () => {
    const issues = check(R, [H1, p(BODY), p(BODY, { style: "BoldBody" })]);
    expect(issues.map((i) => i.message)).toEqual([
      expect.stringContaining("Style “Normal” is left-aligned, so"),
      "Style “Bold Body” is left-aligned (inherited from “Normal”), so its paragraphs aren’t justified. Change the alignment in “Normal” (Modify Style).",
    ]);
  });
  test("the style issue keeps its id when paragraphs are added", () => {
    const a = check(R, [H1, p("First body paragraph."), p(BODY)]);
    const b = check(R, [H1, p("First body paragraph."), p(BODY), p(BODY), p(BODY)]);
    expect(a[0].id).toBe(b[0].id);
  });
  test("justified style: only paragraphs aligned by direct formatting are reported", () => {
    expect(check(R, [H1, p(BODY), p(BODY, jc("both"))], undefined, JUSTIFIED)).toHaveLength(0);
    const issues = check(R, [H1, p(BODY), p(BODY, jc("center")), p(BODY, jc("left"))], undefined, JUSTIFIED);
    expect(issues.map((i) => [i.target.paragraphIndex, i.message])).toEqual([
      [2, "Centered by direct formatting instead of justified. Its style “Normal” is justified: clear the direct formatting (Ctrl+Q)."],
      [3, expect.stringContaining("Left-aligned by direct formatting instead of justified.")],
    ]);
  });
  test("a style that isn't justified, and direct formatting on top of it", () => {
    const issues = check(R, [H1, p(BODY, { style: "Motto" }), p(BODY, { style: "Motto", pPr: `<w:jc w:val="right"/>` })], undefined, JUSTIFIED);
    expect(issues.map((i) => i.message)).toEqual([
      expect.stringContaining("Style “Motto” is centered"),
      "Right-aligned by direct formatting instead of justified. Its style “Motto” is centered.",
    ]);
    // Direct alignment equal to the style's counts as the style's alignment.
    expect(check(R, [H1, p(BODY, { style: "Motto", pPr: `<w:jc w:val="center"/>` })], undefined, JUSTIFIED)[0].message).toContain("Style “Motto”");
  });
  test("the required alignment is configurable", () => {
    expect(check(R, [H1, p(BODY)], opt(R, { alignment: "left" }))).toHaveLength(0);
    expect(check(R, [H1, p(BODY)], opt(R, { alignment: "left" }), JUSTIFIED)[0].message).toContain("is justified, so its paragraphs aren’t left-aligned");
    expect(check(R, [H1, p(BODY, jc("center"))], opt(R, { alignment: "center" }))).toHaveLength(0);
  });
  test("title page (before the first heading) is ignored unless switched on; no headings: everything is checked", () => {
    const titlePage = [p("University of Somewhere", jc("center")), p("A Thesis", jc("center"))];
    expect(check(R, [...titlePage, H1, p(BODY)], undefined, JUSTIFIED)).toHaveLength(0);
    expect(check(R, [...titlePage, H1, p(BODY)], opt(R, { ignoreTitlePage: false }), JUSTIFIED)).toHaveLength(2);
    expect(check(R, titlePage, undefined, JUSTIFIED)).toHaveLength(2);
  });
  test("headings, captions, title, pictures, equations and tables are not body text", () => {
    const eq = `<w:p><w:pPr><w:jc w:val="center"/></w:pPr><m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>E=mc2</m:t></m:r></m:oMath>${run("(3.1)")}</w:p>`;
    const body = [
      H1,
      p("Centered heading", { style: "Heading2", pPr: `<w:jc w:val="center"/>` }),
      p("Big title", { style: "Title", pPr: `<w:jc w:val="center"/>` }),
      p(picture(), jc("center")),
      caption("Figure", "Figure", 1, "A picture."),
      eq,
      table([[p("cell", jc("center"))]]),
    ];
    expect(check(R, body, undefined, JUSTIFIED)).toHaveLength(0);
    expect(check(R, body, opt(R, { checkTables: true }), JUSTIFIED)).toHaveLength(1);
  });
  test("list items are checked unless switched off", () => {
    const item = p(BODY, { pPr: `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:jc w:val="left"/>` });
    expect(check(R, [H1, item], undefined, JUSTIFIED)).toHaveLength(1);
    expect(check(R, [H1, item], opt(R, { checkListItems: false }), JUSTIFIED)).toHaveLength(0);
  });
  test("distributed is not justified; unknown alignment values are not reported", () => {
    expect(check(R, [H1, p(BODY, jc("distribute"))], undefined, JUSTIFIED)[0].message).toContain("Distributed by direct formatting");
    expect(check(R, [H1, p(BODY, jc("highKashida"))], undefined, JUSTIFIED)).toHaveLength(0);
  });
});

describe("empty-paragraphs", () => {
  const R = "empty-paragraphs";
  test("more than one in a row is reported once", () => {
    const issues = check(R, [p(BODY), empty(), empty(), empty(), p(BODY), empty(), p(BODY)]);
    expect(issues).toHaveLength(1);
    expect(issues[0].message).toContain("3 empty paragraphs");
    expect(issues[0].target.paragraphIndex).toBe(1);
  });
  test("threshold is configurable", () => {
    expect(check(R, [p(BODY), empty(), p(BODY)], opt(R, { maxConsecutive: 0 }))).toHaveLength(1);
  });
  test("empty table cells and page breaks don't count", () => {
    expect(check(R, [table([["", "", ""], ["", "", ""]]), pageBreak(), empty(), p(BODY)])).toHaveLength(0);
  });
});

describe("double-spaces", () => {
  const R = "double-spaces";
  const MATH = `<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x</m:t></m:r></m:oMath>`;
  test("a double space is reported and selected with the words around it", () => {
    const issues = check(R, [p("The experiment ended.  The results were clear.")]);
    expect(issues).toHaveLength(1);
    expect(issues[0].message).toContain("Two or more spaces in a row");
    expect(issues[0].target.highlightText).toBe("ended.  The");
    expect(issues[0].snippet).toBe("The experiment ended.··The results were clear.");
  });
  test("spaces split over two runs count", () => {
    expect(check(R, [p([run("The experiment ended. "), run(" The results were clear.")])])).toHaveLength(1);
  });
  test("one issue per paragraph, at the first double space; the snippet counts them", () => {
    const issues = check(R, [p("One.  Two.   Three.  Four."), p(BODY)]);
    expect(issues).toHaveLength(1);
    expect(issues[0].target.highlightText).toBe("One.  Two.");
    expect(issues[0].snippet).toBe("3 times in this paragraph, the first: One.··Two. Three. Four.");
  });
  test("long context is shortened at word boundaries", () => {
    const long = "This sentence is long enough to need shortening on both sides of the gap";
    const [issue] = check(R, [p(`${long}.  ${long}.`)]);
    expect(issue.snippet).toBe("…on both sides of the gap.··This sentence is long enough…");
  });
  test("single, trailing and before-tab spaces are fine", () => {
    const tab = p([run("Name  "), `<w:r><w:tab/></w:r>`, run("Value")]);
    const issues = check(R, [p(BODY), p("Ends with spaces.   "), tab, p("   "), empty(), p("Control  case.")]);
    expect(issues.map((i) => i.target.paragraphIndex)).toEqual([5]); // only the control
  });
  test("no-break space next to a space counts (text pasted from web pages)", () => {
    const [issue] = check(R, [p("The end.\xa0 Next sentence.")]);
    expect(issue.snippet).toBe("The end.°·Next sentence.");
  });
  test("spaces at the start of a paragraph are reported separately, selecting the paragraph", () => {
    const issues = check(R, [p("      Centered with spaces.  And a double space.")]);
    expect(issues.map((i) => i.message)).toEqual([
      expect.stringContaining("starts with spaces"),
      expect.stringContaining("Two or more spaces"),
    ]);
    expect(issues[0].target.highlightText).toBeUndefined();
    expect(issues[0].snippet).toBe("······Centered with spaces. And a…");
    expect(check(R, [p("    Indented.")], opt(R, { checkLeading: false }))).toHaveLength(0);
  });
  test("pictures, equations, symbols and note references between two spaces don't count", () => {
    const sym = `<w:r><w:sym w:font="Symbol" w:char="F061"/></w:r>`;
    const note = `<w:r><w:footnoteReference w:id="1"/></w:r>`;
    const issues = check(R, [
      p([run("The icon "), picture({ wCm: 0.5, hCm: 0.5 }), run(" shows it.")]),
      p([run("where "), MATH, run(" is the input.")]),
      p([run("The angle "), sym, run(" is small.")]),
      p([run("As shown "), note, run(" before.")]),
      p([run("Control "), run(" case.")]),
    ]);
    expect(issues.map((i) => i.target.paragraphIndex)).toEqual([4]); // only the control
  });
  test("the selection stays within the text next to the spaces", () => {
    const [issue] = check(R, [p([run("where "), MATH, run(" is the input.  Next sentence.")])]);
    expect(issue.target.highlightText).toBe("input.  Next");
    expect(issue.snippet).toBe("is the input.··Next sentence.");
  });
  test("field results (citations, TOC...) are skipped, the text around them is not", () => {
    const cite = complexField("ADDIN ZOTERO_ITEM CSL_CITATION", "(Smith  2020)");
    expect(check(R, [p([run("As reported "), cite, run(".")])])).toHaveLength(0);
    expect(check(R, [p([run("As reported  "), cite, run(".")])])).toHaveLength(1);
  });
  test("code in a monospaced font (direct or from the style) is skipped unless configured", () => {
    const CODE_STYLE = STYLES_XML.replace(
      "</w:styles>",
      `<w:style w:type="paragraph" w:customStyle="1" w:styleId="Code"><w:name w:val="Code"/><w:basedOn w:val="Normal"/>` +
        `<w:rPr><w:rFonts w:ascii="Consolas" w:hAnsi="Consolas"/></w:rPr></w:style></w:styles>`
    );
    const code = p([run("for (i = 0;  i &lt; n;  i++)", { font: "Courier New" })]);
    const inline = p([run("Call "), run("f(a,  b)", { font: "Fira Code" }), run(" first.")]);
    const styled = p("if (x)  return;", { style: "Code" });
    expect(check(R, [code, inline, styled], undefined, CODE_STYLE)).toHaveLength(0);
    expect(check(R, [code, inline, styled], opt(R, { ignoreCode: false }), CODE_STYLE)).toHaveLength(3);
    expect(check(R, [p([run("Not  code.", { font: "Monotype Corsiva" })])])).toHaveLength(1);
  });
  test("tables are checked unless turned off", () => {
    expect(check(R, [table([["Value  one", "Two"]])])).toHaveLength(1);
    expect(check(R, [table([["Value  one", "Two"]])], opt(R, { checkTables: false }))).toHaveLength(0);
  });
  test("works without the document XML (paragraph text only)", () => {
    const model = buildDocModel({ parts: null, api: [{ text: "Plain  text.", style: "Normal" }] });
    const cfg = defaultConfig(ALL_RULES);
    const issues = lint(model, cfg).issues.filter((i) => i.ruleId === R);
    expect(issues).toHaveLength(1);
    expect(issues[0].target.highlightText).toBe("Plain  text.");
  });
});

describe("page-break-before-heading", () => {
  const R = "page-break-before-heading";
  test("page-break paragraph before a heading (also with empty paragraphs between)", () => {
    expect(check(R, [p(BODY), pageBreak(), h(1, "A")])).toHaveLength(1);
    expect(check(R, [p(BODY), pageBreak(), empty(), h(1, "A")])).toHaveLength(1);
  });
  test("page break at the start of the heading", () => {
    expect(check(R, [p(BODY), p(`<w:r><w:br w:type="page"/></w:r>${run("Chapter")}`, { style: "Heading1" })])).toHaveLength(1);
  });
  test("page break before via the style is fine", () => {
    expect(check(R, [p(BODY), p("Chapter", { style: "ChapterTitle" })])).toHaveLength(0);
  });
  test("maxLevel", () => {
    expect(check(R, [p(BODY), pageBreak(), h(2, "A")], opt(R, { maxLevel: 1 }))).toHaveLength(0);
  });
});
