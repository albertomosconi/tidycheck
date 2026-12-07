import { msg } from "../../i18n/msg";
import { RawIssue, Rule } from "../types";

interface Options extends Record<string, unknown> {
  maxLevel: number;
}

/** Manual page breaks right before headings (use "Page break before" in the style). */
export const pageBreakBeforeHeading: Rule<Options> = {
  id: "page-break-before-heading",
  category: "styles",
  defaultSeverity: "info",
  defaultEnabled: true,
  defaultOptions: { maxLevel: 9 },
  optionDefs: [{ key: "maxLevel", type: "number", min: 1, max: 9 }],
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
          message: msg("pageBreakBeforeHeading", { level: h.headingLevel as number }),
        });
      }
    }
    return issues;
  },
};
