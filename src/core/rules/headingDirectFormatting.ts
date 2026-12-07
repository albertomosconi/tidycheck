import { styleOverrideIssue, StyleOverrideOptions } from "../formatting";
import { RawIssue, Rule } from "../types";

/** Headings whose formatting was changed directly instead of through the heading style. */
export const headingDirectFormatting: Rule<StyleOverrideOptions> = {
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
      const issue = styleOverrideIssue(h, model.styles, options);
      if (issue) issues.push(issue);
    }
    return issues;
  },
};
