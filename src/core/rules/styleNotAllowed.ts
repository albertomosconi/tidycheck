import { msg } from "../../i18n/msg";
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

/** Paragraphs whose style is not on the allowed list. */
export const styleNotAllowed: Rule<Options> = {
  id: "style-not-allowed",
  category: "styles",
  defaultSeverity: "info",
  defaultEnabled: true,
  defaultOptions: { allowedStyles: DEFAULT_ALLOWED_STYLES, ignoreEmpty: true, ignoreTables: false },
  optionDefs: [
    { key: "allowedStyles", type: "styleList", styleType: "paragraph" },
    { key: "ignoreEmpty", type: "boolean" },
    { key: "ignoreTables", type: "boolean" },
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
          message: msg("styleNotAllowed", { style: p.styleName }),
        });
      }
    }
    return issues;
  },
};
