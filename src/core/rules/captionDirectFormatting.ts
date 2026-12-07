import { styleOverrideIssue, StyleOverrideOptions } from "../formatting";
import { RawIssue, Rule } from "../types";

/** Captions whose font, size, color, emphasis, alignment or spacing differ from the caption style. */
export const captionDirectFormatting: Rule<StyleOverrideOptions> = {
  id: "caption-direct-formatting",
  category: "captions",
  defaultSeverity: "info",
  defaultEnabled: true,
  defaultOptions: { allowPartialEmphasis: true, checkSpacing: true, checkPagination: false },
  optionDefs: [
    { key: "allowPartialEmphasis", type: "boolean" },
    { key: "checkSpacing", type: "boolean" },
    { key: "checkPagination", type: "boolean" },
  ],
  requiresOoxml: true,
  run({ model, options, shared }) {
    const issues: RawIssue[] = [];
    for (const c of shared.captions().values()) {
      if (!c.isCaption || !c.byStyle) continue; // wrong style is reported by caption-style
      const issue = styleOverrideIssue(model.paragraphs[c.index], model.styles, options);
      if (issue) issues.push(issue);
    }
    return issues;
  },
};
