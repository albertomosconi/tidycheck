import { Rule } from "../types";

/** Rule 3: headings without text (they appear as blank lines in the table of contents). */
export const headingEmpty: Rule = {
  id: "heading-empty",
  name: "Empty heading",
  description:
    "A paragraph uses a heading style but has no text. It shows up as a blank entry in the table of contents.",
  category: "headings",
  defaultSeverity: "error",
  defaultEnabled: true,
  defaultOptions: {},
  optionDefs: [],
  requiresOoxml: false,
  run({ shared }) {
    return shared
      .headings()
      .filter((h) => h.text.replace(/[\s\f\v\u00a0\u200b]/g, "") === "" && h.drawings.length === 0)
      .map((h) => ({
        paragraphIndex: h.index,
        message: `Empty Heading ${h.headingLevel} (style “${h.styleName}”). Delete it or type the heading text.`,
        snippet: "(empty paragraph)",
      }));
  },
};
