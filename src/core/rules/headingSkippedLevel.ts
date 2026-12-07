import { msg } from "../../i18n/msg";
import { RawIssue, Rule } from "../types";

/** Heading levels must not be skipped going down (H1 -> H3). Going back up is fine. */
export const headingSkippedLevel: Rule = {
  id: "heading-skipped-level",
  category: "headings",
  defaultSeverity: "error",
  defaultEnabled: true,
  defaultOptions: {},
  optionDefs: [],
  requiresOoxml: false,
  run({ shared }) {
    const issues: RawIssue[] = [];
    let prev: number | null = null;
    for (const h of shared.headings()) {
      const level = h.headingLevel as number;
      if (prev !== null && level > prev + 1) {
        issues.push({ paragraphIndex: h.index, message: msg("headingSkipped", { level, prev }) });
      }
      prev = level;
    }
    return issues;
  },
};
