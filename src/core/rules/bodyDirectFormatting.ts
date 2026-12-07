import { msg } from "../../i18n/msg";
import { isBodyText } from "../analysis";
import { directFormattingDiffs, firstSample } from "../formatting";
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

/** Direct formatting in body text (font, size, color, line spacing, indents...). */
export const bodyDirectFormatting: Rule<Options> = {
  id: "body-direct-formatting",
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
    { key: "ignoreEmphasis", type: "boolean" },
    { key: "emphasisMaxWords", type: "number", min: 1, max: 100 },
    { key: "checkFonts", type: "boolean" },
    { key: "checkColors", type: "boolean" },
    { key: "checkHighlight", type: "boolean" },
    { key: "checkAlignment", type: "boolean" },
    { key: "checkSpacing", type: "boolean" },
    { key: "checkIndents", type: "boolean" },
    { key: "ignoreSuperSubscript", type: "boolean" },
    { key: "checkTables", type: "boolean" },
  ],
  requiresOoxml: true,
  run({ model, options, shared }) {
    const issues: RawIssue[] = [];
    for (const p of model.paragraphs) {
      if (!p.hasOoxml || (p.inTable && !options.checkTables)) continue;
      if (!isBodyText(p, shared)) continue;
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
        message: msg("bodyDirectFormatting", {
          style: p.styleName,
          diffs: diffs.map((d) => d.label),
        }),
        highlightText: firstSample(diffs),
      });
    }
    return issues;
  },
};
