import { nearestNonEmpty } from "../analysis";
import { truncate } from "../text";
import { CaptionInfo, ParagraphInfo, RawIssue, Rule } from "../types";

type Position = "above" | "below" | "either";

interface Options extends Record<string, unknown> {
  checkFigures: boolean;
  checkTables: boolean;
  figurePosition: Position;
  tablePosition: Position;
  maxGap: number;
  ignoreSingleCellTables: boolean;
  ignoreEquationTables: boolean;
}

const POSITION_CHOICES = [
  { value: "below", label: "Below" },
  { value: "above", label: "Above" },
  { value: "either", label: "Above or below" },
];

const where = (p: Position) => (p === "either" ? "next to" : p);

/**
 * Rule 6: figures (inline and floating pictures, charts, SmartArt, drawing canvases) and tables
 * need a caption right next to them, on the configured side.
 *
 * Floating pictures are positioned relative to their anchor paragraph, so for them the check is
 * approximate: any caption within two paragraphs of the anchor, or in a text box next to it, counts.
 */
export const captionMissing: Rule<Options> = {
  id: "caption-missing",
  name: "Missing caption",
  description:
    "A figure or table has no caption directly next to it (or the caption is on the wrong side). Floating pictures are checked around the paragraph they are anchored to.",
  category: "captions",
  defaultSeverity: "warning",
  defaultEnabled: true,
  defaultOptions: {
    checkFigures: true,
    checkTables: true,
    figurePosition: "below",
    tablePosition: "above",
    maxGap: 1,
    ignoreSingleCellTables: true,
    ignoreEquationTables: true,
  },
  optionDefs: [
    { key: "checkFigures", label: "Check figures", type: "boolean" },
    {
      key: "figurePosition",
      label: "Figure captions go",
      type: "select",
      choices: POSITION_CHOICES,
    },
    { key: "checkTables", label: "Check tables", type: "boolean" },
    { key: "tablePosition", label: "Table captions go", type: "select", choices: POSITION_CHOICES },
    {
      key: "maxGap",
      label: "Empty paragraphs allowed between object and caption",
      type: "number",
      min: 0,
      max: 5,
    },
    { key: "ignoreSingleCellTables", label: "Ignore single-cell tables (boxes)", type: "boolean" },
    {
      key: "ignoreEquationTables",
      label: "Ignore one-row tables that hold equations",
      help: "Tables often used to lay out an equation and its number.",
      type: "boolean",
    },
  ],
  requiresOoxml: true,
  run({ model, options, shared }) {
    const P = model.paragraphs;
    const caps = shared.captions();
    const issues: RawIssue[] = [];

    const captionAt = (idx: number, kinds: CaptionInfo["kind"][]): boolean => {
      if (idx < 0) return false;
      const c = caps.get(idx);
      return (
        !!c &&
        (c.isCaption || c.byStyle || c.hasSeq) &&
        (c.kind === "other" || kinds.includes(c.kind))
      );
    };
    /** Any figure caption among the two nearest non-empty paragraphs in direction `dir`. */
    const nearbyCaption = (start: number, dir: 1 | -1): boolean => {
      for (let i = start + dir, n = 0; i >= 0 && i < P.length && n < 2; i += dir) {
        if (P[i].isEmpty) continue;
        n++;
        if (captionAt(i, ["figure"])) return true;
      }
      return false;
    };
    const before = (i: number) => nearestNonEmpty(P, i, -1, options.maxGap);
    const after = (i: number) => nearestNonEmpty(P, i, 1, options.maxGap);
    const context = (i: number) => {
      const prev = nearestNonEmpty(P, i, -1, 20);
      return prev >= 0 ? `after “${truncate(P[prev].text, 50)}”` : "at the start of the document";
    };

    /** Returns null when fine, otherwise "missing" or "wrongSide". */
    const verdict = (
      capAbove: boolean,
      capBelow: boolean,
      pos: Position
    ): "missing" | "wrongSide" | null => {
      if (pos === "either") return capAbove || capBelow ? null : "missing";
      const ok = pos === "above" ? capAbove : capBelow;
      if (ok) return null;
      return (pos === "above" ? capBelow : capAbove) ? "wrongSide" : "missing";
    };

    if (options.checkFigures) {
      for (const f of shared.figures()) {
        if (captionAt(f.first, ["figure"]) || captionAt(f.last, ["figure"])) continue; // caption in the same paragraph
        if (f.floating) {
          const found = f.textboxCaption || nearbyCaption(f.first, -1) || nearbyCaption(f.last, 1);
          if (!found) {
            issues.push({
              paragraphIndex: f.first,
              kind: "figure",
              message:
                "Floating picture without a caption nearby (checked the paragraphs around where it is anchored).",
              snippet: `[Picture] ${context(f.first)}`,
            });
          }
          continue;
        }
        const v = verdict(
          captionAt(before(f.first), ["figure"]),
          captionAt(after(f.last), ["figure"]),
          options.figurePosition
        );
        if (!v) continue;
        issues.push({
          paragraphIndex: f.first,
          kind: "figure",
          message:
            v === "missing"
              ? `Figure without a caption ${where(options.figurePosition)} it. Add one with References › Insert Caption.`
              : `The caption is ${options.figurePosition === "below" ? "above" : "below"} this figure; figure captions should be ${options.figurePosition}.`,
          snippet: `[Picture] ${context(f.first)}`,
        });
      }
    }

    if (options.checkTables) {
      for (const t of model.tables) {
        if (options.ignoreSingleCellTables && t.rows <= 1 && t.cols <= 1) continue;
        if (options.ignoreEquationTables && t.hasMath && t.rows <= 1) continue;
        const kinds: CaptionInfo["kind"][] = t.hasFigure ? ["figure", "table"] : ["table"];
        const pos = t.hasFigure ? options.figurePosition : options.tablePosition;
        // A caption may also sit in the table's own first/last row.
        const capAbove =
          captionAt(before(t.firstParagraph), kinds) || captionAt(t.firstParagraph, kinds);
        const capBelow =
          captionAt(after(t.lastParagraph), kinds) || captionAt(t.lastParagraph, kinds);
        const v = verdict(capAbove, capBelow, pos);
        if (!v) continue;
        const firstText =
          P.slice(t.firstParagraph, t.lastParagraph + 1).find((p: ParagraphInfo) => p.text.trim())
            ?.text ?? "";
        const label = t.hasFigure ? "Figure (laid out in a table)" : "Table";
        issues.push({
          paragraphIndex: t.firstParagraph,
          kind: "table",
          message:
            v === "missing"
              ? `${label} without a caption ${where(pos)} it. Add one with References › Insert Caption.`
              : `The caption is ${pos === "below" ? "above" : "below"} this ${t.hasFigure ? "figure" : "table"}; captions should be ${pos}.`,
          snippet: `[Table] “${truncate(firstText, 60)}”`,
        });
      }
    }
    return issues.sort((a, b) => a.paragraphIndex - b.paragraphIndex);
  },
};
