import { NON_BODY_STYLE } from "../analysis";
import { describeDiffs, directFormattingDiffs, firstSample } from "../formatting";
import { RawIssue, Rule } from "../types";

interface Options extends Record<string, unknown> {
  ignoreEmphasis: boolean;
  emphasisMaxWords: number;
  checkFonts: boolean;
  checkColors: boolean;
  checkHighlight: boolean;
  checkAlignment: boolean;
  checkSpacing: boolean;
  checkIndents: boolean;
  ignoreSuperSubscript: boolean;
  checkTables: boolean;
}

/** Rule 12: direct formatting in body text (font, size, color, line spacing, indents...). */
export const bodyDirectFormatting: Rule<Options> = {
  id: "body-direct-formatting",
  name: "Direct formatting in body text",
  description:
    "Body text has formatting applied by hand that overrides its paragraph style (font, size, color, line spacing, indents...). Bold or italic on a few words is allowed by default.",
  category: "styles",
  defaultSeverity: "info",
  defaultEnabled: true,
  defaultOptions: {
    ignoreEmphasis: true,
    emphasisMaxWords: 10,
    checkFonts: true,
    checkColors: true,
    checkHighlight: true,
    checkAlignment: true,
    checkSpacing: true,
    checkIndents: true,
    ignoreSuperSubscript: true,
    checkTables: false,
  },
  optionDefs: [
    { key: "ignoreEmphasis", label: "Allow bold/italic/underline on a few words", type: "boolean" },
    {
      key: "emphasisMaxWords",
      label: "“A few words” = at most",
      help: "Longer bold/italic/underlined passages are reported.",
      type: "number",
      min: 1,
      max: 100,
    },
    { key: "checkFonts", label: "Check font name and size", type: "boolean" },
    { key: "checkColors", label: "Check font color and shading", type: "boolean" },
    { key: "checkHighlight", label: "Check highlighting", type: "boolean" },
    { key: "checkAlignment", label: "Check alignment", type: "boolean" },
    { key: "checkSpacing", label: "Check spacing before/after and line spacing", type: "boolean" },
    { key: "checkIndents", label: "Check indents (not on list items)", type: "boolean" },
    { key: "ignoreSuperSubscript", label: "Allow superscript/subscript", type: "boolean" },
    { key: "checkTables", label: "Also check text inside tables", type: "boolean" },
  ],
  requiresOoxml: true,
  run({ model, options, shared }) {
    const issues: RawIssue[] = [];
    const captions = shared.captions();
    for (const p of model.paragraphs) {
      if (!p.hasOoxml || p.headingLevel !== null) continue;
      if (p.inTable && !options.checkTables) continue;
      if (p.builtInKey && NON_BODY_STYLE.test(p.builtInKey)) continue;
      if (shared.isCaptionStyle(p.styleId) || captions.get(p.index)?.isCaption) continue;
      if (!p.text.trim()) continue; // picture-only paragraphs are not body text
      const diffs = directFormattingDiffs(p, model.styles, {
        ignoreEmphasis: options.ignoreEmphasis,
        emphasisMaxWords: options.emphasisMaxWords,
        ignoreSuperSubscript: options.ignoreSuperSubscript,
        checkFonts: options.checkFonts,
        checkColors: options.checkColors,
        checkHighlight: options.checkHighlight,
        checkAlignment: options.checkAlignment,
        checkIndents: options.checkIndents,
        checkSpacing: options.checkSpacing,
        checkPagination: false,
      });
      if (!diffs.length) continue;
      issues.push({
        paragraphIndex: p.index,
        message: `Direct formatting overrides “${p.styleName}”: ${describeDiffs(diffs)}.`,
        highlightText: firstSample(diffs),
      });
    }
    return issues;
  },
};
