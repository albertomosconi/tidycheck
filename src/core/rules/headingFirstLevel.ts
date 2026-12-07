import { msg } from "../../i18n/msg";
import { Rule } from "../types";

interface Options extends Record<string, unknown> {
  topLevel: number;
}

/** The first heading of the document must be the configured top level. */
export const headingFirstLevel: Rule<Options> = {
  id: "heading-first-level",
  category: "headings",
  defaultSeverity: "warning",
  defaultEnabled: true,
  defaultOptions: { topLevel: 1 },
  optionDefs: [{ key: "topLevel", type: "number", min: 1, max: 9 }],
  requiresOoxml: false,
  run({ shared, options }) {
    const first = shared.headings()[0];
    if (!first || first.headingLevel === options.topLevel) return [];
    return [
      {
        paragraphIndex: first.index,
        message: msg("headingFirstLevel", {
          level: first.headingLevel as number,
          top: options.topLevel,
        }),
      },
    ];
  },
};
