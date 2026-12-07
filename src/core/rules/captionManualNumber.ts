import { Rule } from "../types";

/** Rule 9: caption numbers typed by hand instead of a SEQ field (they won't renumber). */
export const captionManualNumber: Rule = {
  id: "caption-manual-number",
  name: "Hand-typed caption number",
  description:
    "The number in a caption was typed by hand instead of inserted with References › Insert Caption (a SEQ field). It will not update when figures or tables are added, moved or deleted, and cross-references can’t point to it.",
  category: "captions",
  defaultSeverity: "error",
  defaultEnabled: true,
  defaultOptions: {},
  optionDefs: [],
  requiresOoxml: true,
  run({ shared }) {
    const out = [];
    for (const c of shared.captions().values()) {
      if (!c.isCaption || c.hasSeq || !c.byPattern || !c.label) continue;
      out.push({
        paragraphIndex: c.index,
        message: `“${c.label} ${c.number}”: the number was typed by hand. Re-insert the caption with References › Insert Caption so it updates automatically.`,
        highlightText: c.matchText,
      });
    }
    return out;
  },
};
