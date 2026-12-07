import { styleRefLabel } from "../analysis";
import { Rule } from "../types";

/** Rule 7: captions must use the configured caption style (or a style based on it). */
export const captionStyle: Rule = {
  id: "caption-style",
  name: "Caption style",
  description:
    "A caption (“Figure 3: …”) does not use the caption style set under Document conventions, so it won’t look like the others or appear in the list of figures.",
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
        message: `Caption uses the style “${p.styleName}” instead of “${want}”.`,
      });
    }
    return out;
  },
};
