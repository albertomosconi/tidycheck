import { msg } from "../../i18n/msg";
import { Rule } from "../types";

/** Headings without text (they appear as blank lines in the table of contents). */
export const headingEmpty: Rule = {
  id: "heading-empty",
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
        message: msg("headingEmpty", { level: h.headingLevel as number, style: h.styleName }),
        snippet: msg("emptyParagraph"),
      }));
  },
};
