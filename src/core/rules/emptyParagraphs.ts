import { msg } from "../../i18n/msg";
import { truncate } from "../text";
import { RawIssue, Rule } from "../types";

interface Options extends Record<string, unknown> {
  maxConsecutive: number;
}

/** Runs of empty paragraphs used as vertical spacing. */
export const emptyParagraphs: Rule<Options> = {
  id: "empty-paragraphs",
  category: "styles",
  defaultSeverity: "info",
  defaultEnabled: true,
  defaultOptions: { maxConsecutive: 1 },
  optionDefs: [{ key: "maxConsecutive", type: "number", min: 0, max: 10 }],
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
          message: msg("emptyParagraphs", { count }),
          snippet: next
            ? msg("snippetEmptyBefore", { text: truncate(next.text, 60) })
            : msg("snippetEmptyAtEnd"),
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
