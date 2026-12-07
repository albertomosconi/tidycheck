import { describeDiffs, directFormattingDiffs, firstSample } from "../formatting";
import { RawIssue, Rule } from "../types";

interface Options extends Record<string, unknown> {
  allowPartialEmphasis: boolean;
  checkSpacing: boolean;
  checkPagination: boolean;
}

/** Rule 5: headings whose formatting was changed directly instead of through the heading style. */
export const headingDirectFormatting: Rule<Options> = {
  id: "heading-direct-formatting",
  name: "Heading with direct formatting",
  description:
    "A heading has formatting applied on top of its style (font, size, color, alignment, spacing...). Change the heading style instead so all headings stay consistent.",
  category: "headings",
  defaultSeverity: "warning",
  defaultEnabled: true,
  defaultOptions: { allowPartialEmphasis: true, checkSpacing: true, checkPagination: true },
  optionDefs: [
    {
      key: "allowPartialEmphasis",
      label: "Allow bold/italic on part of a heading",
      help: "E.g. an italic species name. Emphasis on the whole heading is still reported.",
      type: "boolean",
    },
    { key: "checkSpacing", label: "Check spacing and indents", type: "boolean" },
    {
      key: "checkPagination",
      label: "Check page-break / keep-with-next settings",
      type: "boolean",
    },
  ],
  requiresOoxml: true,
  run({ model, options, shared }) {
    const issues: RawIssue[] = [];
    for (const h of shared.headings()) {
      if (!h.hasOoxml) continue;
      // With allowPartialEmphasis, emphasis is reported only when it covers the whole heading;
      // otherwise any emphasis span (> 0 words) is reported.
      const diffs = directFormattingDiffs(h, model.styles, {
        ignoreEmphasis: true,
        emphasisMaxWords: 0,
        emphasisWholeOnly: options.allowPartialEmphasis,
        ignoreSuperSubscript: true,
        checkFonts: true,
        checkColors: true,
        checkHighlight: true,
        checkAlignment: true,
        checkIndents: options.checkSpacing,
        checkSpacing: options.checkSpacing,
        checkPagination: options.checkPagination,
      });
      if (!diffs.length) continue;
      issues.push({
        paragraphIndex: h.index,
        message: `Direct formatting on top of “${h.styleName}”: ${describeDiffs(diffs)}.`,
        highlightText: firstSample(diffs),
      });
    }
    return issues;
  },
};
