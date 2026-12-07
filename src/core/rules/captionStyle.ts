import { msg } from "../../i18n/msg";
import { styleRefLabel } from "../analysis";
import { Rule } from "../types";

/** Captions must use the configured caption style (or a style based on it). */
export const captionStyle: Rule = {
  id: "caption-style",
  category: "captions",
  defaultSeverity: "warning",
  defaultEnabled: true,
  defaultOptions: {},
  optionDefs: [],
  requiresOoxml: true,
  run({ model, shared, conventions }) {
    const want = styleRefLabel(model.styles, conventions.captionStyle);
    const out = [];
    for (const c of shared.captions().values()) {
      if (!c.isCaption || c.byStyle) continue;
      const p = model.paragraphs[c.index];
      out.push({
        paragraphIndex: c.index,
        message: msg("captionWrongStyle", { style: p.styleName, want }),
      });
    }
    return out;
  },
};
