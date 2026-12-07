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
 * Rule 4: "fake headings" – short body-style paragraphs formatted to look like headings
 * (bold or enlarged) instead of using a heading style.
 */
export const headingFake: Rule<Options> = {
  id: "heading-fake",
  name: "Fake heading",
  description:
    "A short paragraph in a body style is bold or enlarged so it looks like a heading, but it is not a real heading (it won’t appear in the table of contents).",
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
    {
      key: "maxWords",
      label: "Maximum words",
      help: "Longer paragraphs are never reported.",
      type: "number",
      min: 1,
      max: 50,
    },
    { key: "maxChars", label: "Maximum characters", type: "number", min: 10, max: 300 },
    { key: "detectBold", label: "Report paragraphs that are entirely bold", type: "boolean" },
    { key: "detectEnlarged", label: "Report paragraphs with enlarged text", type: "boolean" },
    {
      key: "minSizeIncreasePt",
      label: "Enlarged = at least this many points above body text",
      type: "number",
      min: 0.5,
      max: 20,
      step: 0.5,
    },
    {
      key: "skipSentences",
      label: "Ignore paragraphs ending with . , ; or :",
      help: "Headings rarely end with punctuation; lead-in lines often end with a colon.",
      type: "boolean",
    },
    { key: "checkTables", label: "Also check text inside tables", type: "boolean" },
    {
      key: "ignoreBeforeFirstHeading",
      label: "Ignore everything before the first real heading (title page)",
      type: "boolean",
    },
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

      const looks: string[] = [];
      if (options.detectBold && allBold) looks.push("bold");
      if (options.detectEnlarged && enlarged) looks.push(`${minSize} pt`);
      if (!looks.length) continue;
      issues.push({
        paragraphIndex: p.index,
        message: `Looks like a heading (${looks.join(", ")}) but uses the style “${p.styleName}”. Apply a Heading style so it appears in the table of contents.`,
      });
    }
    return issues;
  },
};
