import { styleOverrideIssue, StyleOverrideOptions } from "../formatting";
import { RawIssue, Rule } from "../types";

/** Headings whose formatting was changed directly instead of through the heading style. */
export const headingDirectFormatting: Rule<StyleOverrideOptions> = {
  id: "heading-direct-formatting",
  category: "headings",
  defaultSeverity: "warning",
  defaultEnabled: true,
  defaultOptions: { allowPartialEmphasis: true, checkSpacing: true, checkPagination: true },
  optionDefs: [
    { key: "allowPartialEmphasis", type: "boolean" },
    { key: "checkSpacing", type: "boolean" },
    { key: "checkPagination", type: "boolean" },
  ],
  requiresOoxml: true,
  run({ model, options, shared }) {
    const issues: RawIssue[] = [];
    for (const h of shared.headings()) {
      const issue = styleOverrideIssue(h, model.styles, options);
      if (issue) issues.push(issue);
    }
    return issues;
  },
};
