import { describeDiffs, directFormattingDiffs, firstSample } from "../formatting";
import { RawIssue, Rule } from "../types";

interface Options extends Record<string, unknown> {
  allowPartialEmphasis: boolean;
  checkSpacing: boolean;
  checkPagination: boolean;
}

/** Rule 8: captions whose font, size, color, emphasis, alignment or spacing differ from the caption style. */
export const captionDirectFormatting: Rule<Options> = {
  id: "caption-direct-formatting",
  name: "Caption with direct formatting",
  description:
    "A caption has formatting applied on top of the caption style (font, size, color, italics, alignment, spacing). Change the caption style instead.",
  category: "captions",
  defaultSeverity: "info",
  defaultEnabled: true,
  defaultOptions: { allowPartialEmphasis: true, checkSpacing: true, checkPagination: false },
  optionDefs: [
    {
      key: "allowPartialEmphasis",
      label: "Allow bold/italic on part of a caption",
      help: "E.g. a bold label or an italic species name.",
      type: "boolean",
    },
    { key: "checkSpacing", label: "Check spacing and indents", type: "boolean" },
    {
      key: "checkPagination",
      label: "Check “keep with next” / page-break settings",
      help: "Off by default: “keep with next” is often set on captions above tables on purpose.",
      type: "boolean",
    },
  ],
  requiresOoxml: true,
  run({ model, options, shared }) {
    const issues: RawIssue[] = [];
    for (const c of shared.captions().values()) {
      if (!c.isCaption || !c.byStyle) continue; // wrong style is reported by caption-style
      const p = model.paragraphs[c.index];
      if (!p.hasOoxml) continue;
      const diffs = directFormattingDiffs(p, model.styles, {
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
        paragraphIndex: c.index,
        message: `Direct formatting on top of “${p.styleName}”: ${describeDiffs(diffs)}.`,
        highlightText: firstSample(diffs),
      });
    }
    return issues;
  },
};
