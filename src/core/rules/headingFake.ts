import { Msg, msg } from "../../i18n/msg";
import { NON_BODY_STYLE } from "../analysis";
import { mergeProps } from "../ooxml/props";
import { DEFAULT_RUN } from "../ooxml/styles";
import { displayText, wordCount } from "../text";
import { RawIssue, Rule, RunProps } from "../types";

interface Options extends Record<string, unknown> {
  maxWords: number;
  maxChars: number;
  detectBold: boolean;
  detectEnlarged: boolean;
  minSizeIncreasePt: number;
  skipSentences: boolean;
  checkTables: boolean;
  ignoreBeforeFirstHeading: boolean;
}

/**
 * "fake headings" – short body-style paragraphs formatted to look like headings
 * (bold or enlarged) instead of using a heading style.
 */
export const headingFake: Rule<Options> = {
  id: "heading-fake",
  category: "headings",
  defaultSeverity: "warning",
  defaultEnabled: true,
  defaultOptions: {
    maxWords: 12,
    maxChars: 100,
    detectBold: true,
    detectEnlarged: true,
    minSizeIncreasePt: 2,
    skipSentences: true,
    checkTables: false,
    ignoreBeforeFirstHeading: false,
  },
  optionDefs: [
    { key: "maxWords", type: "number", min: 1, max: 50 },
    { key: "maxChars", type: "number", min: 10, max: 300 },
    { key: "detectBold", type: "boolean" },
    { key: "detectEnlarged", type: "boolean" },
    { key: "minSizeIncreasePt", type: "number", min: 0.5, max: 20, step: 0.5 },
    { key: "skipSentences", type: "boolean" },
    { key: "checkTables", type: "boolean" },
    { key: "ignoreBeforeFirstHeading", type: "boolean" },
  ],
  requiresOoxml: true,
  run({ model, options, shared }) {
    const { styles, paragraphs } = model;
    const issues: RawIssue[] = [];
    const bodyRun = mergeProps(
      DEFAULT_RUN as RunProps,
      styles.resolvedRun(styles.defaultParagraphStyleId())
    );
    const bodySize = (bodyRun.sizeHalfPt ?? 22) / 2;
    const captions = shared.captions();
    const firstHeading = shared.headings()[0]?.index ?? -1;

    for (const p of paragraphs) {
      if (p.headingLevel !== null || p.isEmpty || !p.hasOoxml) continue;
      if (p.inTable && !options.checkTables) continue;
      if (options.ignoreBeforeFirstHeading && firstHeading >= 0 && p.index < firstHeading) continue;
      if (p.builtInKey && NON_BODY_STYLE.test(p.builtInKey)) continue;
      if (shared.isCaptionStyle(p.styleId) || captions.get(p.index)?.isCaption) continue;
      const text = displayText(p.text);
      if (!text || text.length > options.maxChars || wordCount(text) > options.maxWords) continue;
      if (options.skipSentences && /[.,;:]$/.test(text)) continue;
      const runs = p.runs.filter((r) => r.text.trim() !== "");
      if (!runs.length) continue;

      const eff = runs.map((r) =>
        mergeProps(styles.resolvedRun(p.styleId, r.charStyleId), r.direct)
      );
      const allBold = eff.every((e) => e.bold === true);
      const minSize = Math.min(...eff.map((e) => (e.sizeHalfPt ?? bodySize * 2) / 2));
      const enlarged = minSize >= bodySize + options.minSizeIncreasePt;

      const looks: Msg[] = [];
      if (options.detectBold && allBold) looks.push(msg("looksBold"));
      if (options.detectEnlarged && enlarged) looks.push(msg("looksSize", { pt: minSize }));
      if (!looks.length) continue;
      issues.push({
        paragraphIndex: p.index,
        message: msg("headingFake", { looks, style: p.styleName }),
      });
    }
    return issues;
  },
};
