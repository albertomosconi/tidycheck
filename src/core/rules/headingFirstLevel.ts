import { Rule } from "../types";

interface Options extends Record<string, unknown> {
  topLevel: number;
}

/** Rule 2: the first heading of the document must be the configured top level. */
export const headingFirstLevel: Rule<Options> = {
  id: "heading-first-level",
  name: "First heading level",
  description:
    "The first heading in the document is not the configured top level (usually Heading 1).",
  category: "headings",
  defaultSeverity: "warning",
  defaultEnabled: true,
  defaultOptions: { topLevel: 1 },
  optionDefs: [
    {
      key: "topLevel",
      label: "Top heading level",
      help: "Level the document's first heading should have (1 = Heading 1).",
      type: "number",
      min: 1,
      max: 9,
    },
  ],
  requiresOoxml: false,
  run({ shared, options }) {
    const first = shared.headings()[0];
    if (!first || first.headingLevel === options.topLevel) return [];
    return [
      {
        paragraphIndex: first.index,
        message: `The first heading is Heading ${first.headingLevel}, but the document should start with Heading ${options.topLevel}.`,
      },
    ];
  },
};
