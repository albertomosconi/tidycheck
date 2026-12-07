import { msg } from "../../i18n/msg";
import { isBodyText } from "../analysis";
import { truncate, wordCount } from "../text";
import { Alignment, ParagraphInfo, RawIssue, Rule, StyleInfo, StyleSheet } from "../types";

interface Options extends Record<string, unknown> {
  alignment: Alignment;
  ignoreTitlePage: boolean;
  checkListItems: boolean;
  checkTables: boolean;
}

/** A paragraph that is essentially an equation (possibly with a number such as "(3.1)"). */
const isDisplayEquation = (p: ParagraphInfo) =>
  p.hasMath && wordCount(p.runs.map((r) => r.text).join("")) <= 3;

/** Where a style's alignment is set: the nearest style in its basedOn chain that sets it, else the chain's root. */
function alignmentSource(styles: StyleSheet, styleId: string): StyleInfo | undefined {
  let s = styles.get(styleId);
  for (let i = 0; s && i < 20; i++) {
    const parent = s.basedOn ? styles.get(s.basedOn) : undefined;
    if (s.paraProps.alignment !== undefined || !parent) return s;
    s = parent;
  }
  return s;
}

/**
 * Body text not aligned as required (justified by default). Paragraphs that are wrong because of
 * their style are reported once per style; paragraphs aligned by direct formatting one by one.
 */
export const bodyAlignment: Rule<Options> = {
  id: "body-alignment",
  category: "styles",
  defaultSeverity: "warning",
  defaultEnabled: true,
  defaultOptions: {
    alignment: "justify",
    ignoreTitlePage: true,
    checkListItems: true,
    checkTables: false,
  },
  optionDefs: [
    {
      key: "alignment",
      type: "select",
      choices: ["justify", "left", "center", "right"],
    },
    { key: "ignoreTitlePage", type: "boolean" },
    { key: "checkListItems", type: "boolean" },
    { key: "checkTables", type: "boolean" },
  ],
  requiresOoxml: true,
  run({ model, options, shared }) {
    const want = options.alignment;
    const issues: RawIssue[] = [];
    const start = options.ignoreTitlePage ? (shared.headings()[0]?.index ?? 0) : 0;
    const byStyle = new Map<string, { first: ParagraphInfo; count: number; actual: Alignment }>();
    for (const p of model.paragraphs) {
      if (p.index < start || !p.hasOoxml) continue;
      if ((p.inTable && !options.checkTables) || (p.isListItem && !options.checkListItems))
        continue;
      if (!isBodyText(p, shared) || isDisplayEquation(p)) continue;
      const styleAlign = model.styles.resolvedPara(p.styleId).alignment ?? "left";
      const direct = p.directPara.alignment;
      const actual = direct ?? styleAlign;
      if (actual === want || actual === "other") continue; // "other": unknown value, don't guess
      if (direct !== undefined && direct !== styleAlign) {
        issues.push({
          paragraphIndex: p.index,
          message: msg("alignmentDirect", {
            actual: direct,
            want,
            style: p.styleName,
            styleAlignment: styleAlign,
          }),
        });
        continue;
      }
      const g = byStyle.get(p.styleId);
      if (g) g.count++;
      else byStyle.set(p.styleId, { first: p, count: 1, actual });
    }
    for (const { first, count, actual } of byStyle.values()) {
      const src = alignmentSource(model.styles, first.styleId);
      const inherited = src && src.id !== first.styleId ? src.displayName : null;
      issues.push({
        paragraphIndex: first.index,
        // The count goes in the snippet, not the message: the message is part of the issue's id.
        message: msg("alignmentStyle", {
          style: first.styleName,
          actual,
          want,
          inherited: inherited ?? undefined,
        }),
        snippet:
          count === 1
            ? truncate(first.text, 90)
            : msg("snippetParagraphs", { count, text: truncate(first.text, 60) }),
      });
    }
    return issues;
  },
};
