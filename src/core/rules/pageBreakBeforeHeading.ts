import { RawIssue, Rule } from "../types";

interface Options extends Record<string, unknown> {
  maxLevel: number;
}

/** Rule 13b: manual page breaks right before headings (use "Page break before" in the style). */
export const pageBreakBeforeHeading: Rule<Options> = {
  id: "page-break-before-heading",
  name: "Manual page break before heading",
  description:
    "A heading is pushed to a new page with a manual page break (Ctrl+Enter). Turn on “Page break before” in the heading style instead, so every chapter starts on a new page automatically.",
  category: "styles",
  defaultSeverity: "info",
  defaultEnabled: true,
  defaultOptions: { maxLevel: 9 },
  optionDefs: [
    {
      key: "maxLevel",
      label: "Check headings down to level",
      help: "1 = only Heading 1 (chapters).",
      type: "number",
      min: 1,
      max: 9,
    },
  ],
  requiresOoxml: true,
  run({ model, options, shared }) {
    const P = model.paragraphs;
    const issues: RawIssue[] = [];
    for (const h of shared.headings()) {
      if ((h.headingLevel as number) > options.maxLevel || !h.hasOoxml) continue;
      let manual = h.pageBreaks.count > 0 && h.pageBreaks.atStart;
      if (!manual) {
        let j = h.index - 1;
        while (j >= 0 && P[j].isEmpty && P[j].pageBreaks.count === 0 && !P[j].sectionBreak) j--;
        manual = j >= 0 && P[j].pageBreaks.count > 0 && P[j].pageBreaks.atEnd;
      }
      if (manual) {
        issues.push({
          paragraphIndex: h.index,
          message: `Manual page break before this Heading ${h.headingLevel}. Use “Page break before” in the heading style instead.`,
        });
      }
    }
    return issues;
  },
};
