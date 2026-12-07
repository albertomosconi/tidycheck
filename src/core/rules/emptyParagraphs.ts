import { truncate } from "../text";
import { RawIssue, Rule } from "../types";

interface Options extends Record<string, unknown> {
  maxConsecutive: number;
}

/** Rule 13a: runs of empty paragraphs used as vertical spacing. */
export const emptyParagraphs: Rule<Options> = {
  id: "empty-paragraphs",
  name: "Empty paragraphs for spacing",
  description:
    "Several empty paragraphs in a row are used to create space. Use “Spacing before/after” or a page break instead, so the layout doesn’t shift when text changes.",
  category: "styles",
  defaultSeverity: "info",
  defaultEnabled: true,
  defaultOptions: { maxConsecutive: 1 },
  optionDefs: [
    {
      key: "maxConsecutive",
      label: "Allowed empty paragraphs in a row",
      help: "More than this many in a row are reported (0 = report every empty paragraph).",
      type: "number",
      min: 0,
      max: 10,
    },
  ],
  requiresOoxml: true,
  run({ model, options }) {
    const P = model.paragraphs;
    const issues: RawIssue[] = [];
    let start = -1;
    let count = 0;
    const flush = (end: number) => {
      if (count > options.maxConsecutive) {
        const next = P.slice(end, end + 50).find((p) => p.text.trim());
        issues.push({
          paragraphIndex: start,
          message: `${count} empty paragraph${count === 1 ? "" : "s"} in a row used for spacing.`,
          snippet: next
            ? `(empty) before “${truncate(next.text, 60)}”`
            : "(empty) at the end of the document",
        });
      }
      count = 0;
      start = -1;
    };
    for (const p of P) {
      // Table cells are often empty on purpose; page/section breaks are structural.
      const blank =
        p.isEmpty && !p.inTable && p.pageBreaks.count === 0 && !p.sectionBreak && p.hasOoxml;
      if (blank) {
        if (count === 0) start = p.index;
        count++;
      } else {
        flush(p.index);
      }
    }
    flush(P.length);
    return issues;
  },
};
