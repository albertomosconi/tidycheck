import { msg } from "../../i18n/msg";
import { ParagraphInfo, RawIssue, Rule, StyleSheet } from "../types";

interface Options extends Record<string, unknown> {
  checkLeading: boolean;
  ignoreCode: boolean;
  checkTables: boolean;
}

/** Fonts in which spaces line code up: Courier New, Consolas, "… Mono", Fira Code... (not Monotype Corsiva). */
const MONOSPACED =
  /\bmono(?:spaced?)?\b|courier|consolas|menlo|monaco|lucida (?:console|sans typewriter)|\bcode\b|inconsolata|iosevka|letter gothic|fixedsys|\bocr[- ]?[ab]\b/i;

/** A space: ordinary or no-break (pasted web text often has ".&nbsp; "). */
const SPACE = /[ \xa0]/g;
/** Spaces right before these don't show (end of a line, or swallowed by a tab). */
const LINE_END = /[\t\v\n\r\f]/;
/** Stands for an object between two runs (RunInfo.afterObject): the texts on either side don't touch. */
const OBJECT = String.fromCharCode(0xfffc);
/** Replaces the spaces of text that isn't checked. */
const SKIPPED = "\u0001";
/** Characters of context on each side of the spaces, in the snippet. */
const SIDE = 30;

/**
 * The paragraph's text as one string (objects become OBJECT), and the same string with the spaces of
 * field results and code replaced, so that only spaces the author typed in running text are found.
 */
function paragraphText(p: ParagraphInfo, styles: StyleSheet, ignoreCode: boolean) {
  if (!p.hasOoxml) return { text: p.text, check: p.text };
  let text = "";
  let check = "";
  for (const r of p.runs) {
    if (r.afterObject) {
      text += OBJECT;
      check += OBJECT;
    }
    const font = ignoreCode
      ? (r.direct.font ?? styles.resolvedRun(p.styleId, r.charStyleId).font)
      : undefined;
    const skip = r.inFieldResult || (!!font && MONOSPACED.test(font));
    text += r.text;
    check += skip ? r.text.replace(SPACE, SKIPPED) : r.text;
  }
  return { text, check };
}

/** "…end of the sentence.··Next sentence…": spaces shown as Word's formatting marks do (· and ° for no-break). */
function showSpaces(before: string, spaces: string, after: string): string {
  let b = before.replace(/\s+/g, " ").trimStart();
  let a = after.replace(/\s+/g, " ").trimEnd();
  if (b.length > SIDE) b = "…" + b.slice(-SIDE).replace(/^\S*\s(?=\S)/, "");
  if (a.length > SIDE) a = a.slice(0, SIDE).replace(/\s\S*$/, "") + "…";
  return b + spaces.replace(/ /g, "·").replace(/\xa0/g, "°") + a;
}

/**
 * Two or more spaces in a row: a double space between words (one issue per paragraph, at the first one),
 * and spaces at the start of a paragraph used to indent or center it. Spaces at the end of a paragraph
 * or line are invisible and not reported. Text produced by fields (citations, bibliography, table of
 * contents, cross-references) is skipped: it is rewritten when the field updates.
 */
export const doubleSpaces: Rule<Options> = {
  id: "double-spaces",
  category: "styles",
  defaultSeverity: "warning",
  defaultEnabled: true,
  defaultOptions: { checkLeading: true, ignoreCode: true, checkTables: true },
  optionDefs: [
    { key: "checkLeading", type: "boolean" },
    { key: "ignoreCode", type: "boolean" },
    { key: "checkTables", type: "boolean" },
  ],
  requiresOoxml: false, // uses the runs when available, else the paragraph text
  run({ model, options }) {
    const issues: RawIssue[] = [];
    for (const p of model.paragraphs) {
      if (p.inTable && !options.checkTables) continue;
      if (!/[ \xa0]{2}/.test(p.text)) continue; // Word's own text: nothing to find
      const { text, check } = paragraphText(p, model.styles, options.ignoreCode);
      let first: { start: number; end: number } | null = null;
      let count = 0;
      const gaps = /[ \xa0]{2,}/g;
      for (let m = gaps.exec(check); m; m = gaps.exec(check)) {
        const start = m.index;
        const end = start + m[0].length;
        if (end === check.length || LINE_END.test(check[end])) continue;
        if (start === 0) {
          if (options.checkLeading) {
            issues.push({
              paragraphIndex: p.index,
              message: msg("leadingSpaces"),
              snippet: showSpaces("", text.slice(start, end), text.slice(end).split(OBJECT)[0]),
            });
          }
          continue;
        }
        count++;
        first ??= { start, end };
      }
      if (!first) continue;
      // Context within the same stretch of text (not across an object, whose text Word shows differently).
      const { start, end } = first;
      const spaces = text.slice(start, end);
      const before = text.slice(text.lastIndexOf(OBJECT, start) + 1, start);
      const after = text.slice(end).split(OBJECT)[0];
      // Selected on click: the spaces with the words around them (Word can't search for spaces alone).
      const wordBefore = /\S{1,30}$/.exec(before)?.[0] ?? "";
      const wordAfter = /^\S{1,30}/.exec(after)?.[0] ?? "";
      const shown = showSpaces(before, spaces, after);
      issues.push({
        paragraphIndex: p.index,
        // The count goes in the snippet: the message is part of the issue's id.
        message: msg("doubleSpace"),
        snippet: count === 1 ? shown : msg("snippetDoubleSpaces", { count, text: shown }),
        highlightText: wordBefore || wordAfter ? wordBefore + spaces + wordAfter : undefined,
      });
    }
    return issues;
  },
};
