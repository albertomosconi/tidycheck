import { RawIssue, Rule } from "../types";

/** Rule 1: heading levels must not be skipped going down (H1 -> H3). Going back up is fine. */
export const headingSkippedLevel: Rule = {
  id: "heading-skipped-level",
  name: "Skipped heading level",
  description:
    "A heading goes down more than one level at once (e.g. Heading 1 followed by Heading 3). Going back up is fine.",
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
        const missing =
          prev + 1 === level - 1 ? `level ${prev + 1} is` : `levels ${prev + 1}–${level - 1} are`;
        issues.push({
          paragraphIndex: h.index,
          message: `Heading ${level} comes right after Heading ${prev} – ${missing} missing.`,
        });
      }
      prev = level;
    }
    return issues;
  },
};
