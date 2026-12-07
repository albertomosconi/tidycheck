import { CaptionInfo, RawIssue, Rule } from "../types";

interface Options extends Record<string, unknown> {
  checkSequences: boolean;
}

/** Most frequent value; ties go to `preferred` if it is among them, else to the first seen. */
function majority(values: string[], preferred?: string): string | undefined {
  const counts = new Map<string, number>();
  for (const v of values) counts.set(v, (counts.get(v) ?? 0) + 1);
  let best: string | undefined;
  let bestN = 0;
  for (const [v, n] of counts) {
    if (n > bestN || (n === bestN && v === preferred)) {
      best = v;
      bestN = n;
    }
  }
  return best;
}

/**
 * Rule 10: mixed caption labels ("Figure" vs "Fig.") and mixed SEQ identifiers
 * (SEQ Figure vs SEQ Fig, which Word numbers as two separate sequences).
 */
export const captionMixedLabels: Rule<Options> = {
  id: "caption-mixed-labels",
  name: "Mixed caption labels",
  description:
    "Captions of the same kind use different labels (e.g. “Figure” and “Fig.”), or different numbering sequences. The accepted labels are set under Document conventions; if none are set, the most common label wins.",
  category: "captions",
  defaultSeverity: "warning",
  defaultEnabled: true,
  defaultOptions: { checkSequences: true },
  optionDefs: [
    {
      key: "checkSequences",
      label: "Also check numbering sequences (SEQ field names)",
      type: "boolean",
    },
  ],
  requiresOoxml: true,
  run({ shared, conventions, options }) {
    const issues: RawIssue[] = [];
    const all = [...shared.captions().values()].filter((c) => c.isCaption);
    for (const kind of ["figure", "table"] as const) {
      const list = all.filter((c: CaptionInfo) => c.kind === kind);
      const accepted = kind === "figure" ? conventions.figureLabels : conventions.tableLabels;
      const noun = kind === "figure" ? "figure" : "table";

      const labelled = list.filter((c) => c.label);
      const preferred = accepted.length
        ? accepted[0]
        : majority(labelled.map((c) => c.label as string));
      for (const c of labelled) {
        const ok = accepted.length ? accepted.includes(c.label as string) : c.label === preferred;
        if (ok) continue;
        issues.push({
          paragraphIndex: c.index,
          message: `Caption label “${c.label}” differs from “${preferred}” used for ${noun}s.`,
          highlightText: c.label,
        });
      }

      if (options.checkSequences) {
        const ids = list.filter((c) => c.seqIds.length).map((c) => c.seqIds[0]);
        const main = majority(ids, preferred?.replace(/\.$/, ""));
        for (const c of list) {
          const id = c.seqIds[0];
          if (!id || id === main) continue;
          issues.push({
            paragraphIndex: c.index,
            message: `Numbered with the sequence “${id}” while other ${noun} captions use “${main}” – Word numbers the two separately.`,
          });
        }
      }
    }
    return issues.sort((a, b) => a.paragraphIndex - b.paragraphIndex);
  },
};
