import { matchesStyleRef } from "../analysis";
import { RawIssue, Rule } from "../types";

interface Options extends Record<string, unknown> {
  allowedStyles: string[];
  ignoreEmpty: boolean;
  ignoreTables: boolean;
}

/** Built-in styles allowed by default ("builtin:<key>" matches regardless of Word's UI language). */
export const DEFAULT_ALLOWED_STYLES = [
  "builtin:Normal",
  ...Array.from({ length: 9 }, (_, i) => `builtin:Heading${i + 1}`),
  "builtin:Title",
  "builtin:Subtitle",
  "builtin:Caption",
  "builtin:ListParagraph",
  "builtin:ListBullet",
  "builtin:ListNumber",
  "builtin:Quote",
  "builtin:BodyText",
  "builtin:NoSpacing",
  ...Array.from({ length: 9 }, (_, i) => `builtin:Toc${i + 1}`),
  "builtin:TocHeading",
  "builtin:TableOfFigures",
  "builtin:Bibliography",
  "builtin:FootnoteText",
  "builtin:EndnoteText",
];

/** Rule 11: paragraphs whose style is not on the allowed list. */
export const styleNotAllowed: Rule<Options> = {
  id: "style-not-allowed",
  name: "Style not allowed",
  description:
    "A paragraph uses a style that is not on your list of allowed styles (e.g. styles pasted in from other documents).",
  category: "styles",
  defaultSeverity: "info",
  defaultEnabled: true,
  defaultOptions: { allowedStyles: DEFAULT_ALLOWED_STYLES, ignoreEmpty: true, ignoreTables: false },
  optionDefs: [
    {
      key: "allowedStyles",
      label: "Allowed paragraph styles",
      help: "Tick the styles your thesis may use. Styles marked “in use” appear in this document.",
      type: "styleList",
      styleType: "paragraph",
    },
    { key: "ignoreEmpty", label: "Ignore empty paragraphs", type: "boolean" },
    { key: "ignoreTables", label: "Ignore text inside tables", type: "boolean" },
  ],
  requiresOoxml: false,
  run({ model, options }) {
    const issues: RawIssue[] = [];
    const verdict = new Map<string, boolean>();
    for (const p of model.paragraphs) {
      if (options.ignoreEmpty && p.isEmpty) continue;
      if (options.ignoreTables && p.inTable) continue;
      const key = p.styleId + "\u0000" + p.styleName;
      let ok = verdict.get(key);
      if (ok === undefined) {
        ok = options.allowedStyles.some((ref) => matchesStyleRef(p, model.styles, ref));
        verdict.set(key, ok);
      }
      if (!ok) {
        issues.push({
          paragraphIndex: p.index,
          message: `Style “${p.styleName}” is not on the list of allowed styles.`,
        });
      }
    }
    return issues;
  },
};
