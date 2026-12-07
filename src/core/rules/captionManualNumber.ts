import { msg } from "../../i18n/msg";
import { Rule } from "../types";

/** Caption numbers typed by hand instead of a SEQ field (they won't renumber). */
export const captionManualNumber: Rule = {
  id: "caption-manual-number",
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
        message: msg("captionManualNumber", { label: c.label, number: String(c.number) }),
        highlightText: c.matchText,
      });
    }
    return out;
  },
};
