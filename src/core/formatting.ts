/**
 * Detects direct formatting: properties set on a paragraph or its runs that differ from what
 * the paragraph's style (and the run's character style) would give. Redundant direct formatting
 * (same value as the style) is not reported.
 */
import { DEFAULT_PARA, DEFAULT_RUN } from "./ooxml/styles";
import { wordCount } from "./text";
import { Alignment, ParagraphInfo, ParaProps, RawIssue, RunProps, StyleSheet } from "./types";

export interface FormatCheckOptions {
  /** Ignore bold/italic/underline spans of at most `emphasisMaxWords` words. */
  ignoreEmphasis: boolean;
  emphasisMaxWords: number;
  /** Only report emphasis when it covers the whole paragraph (used for headings and captions). */
  emphasisWholeOnly?: boolean;
  ignoreSuperSubscript: boolean;
  checkFonts: boolean;
  checkColors: boolean;
  checkHighlight: boolean;
  checkAlignment: boolean;
  checkIndents: boolean;
  checkSpacing: boolean;
  checkPagination: boolean;
}

export interface FormatDiff {
  kind: string;
  label: string;
  /** Text of the first run showing the difference (used to select it). */
  sample?: string;
}

const twToPt = (tw: number) => +(tw / 20).toFixed(1);
const twToCm = (tw: number) => +(tw / 566.929).toFixed(2);

const ALIGN_NAMES: Record<Alignment, string> = {
  left: "left",
  center: "centered",
  right: "right",
  justify: "justified",
  distribute: "distributed",
  other: "other",
};

export function lineSpacingName(line: number | undefined, rule: ParaProps["lineRule"]): string {
  const l = line ?? 240;
  if ((rule ?? "auto") === "auto") {
    const mult = +(l / 240).toFixed(2);
    if (mult === 1) return "single";
    if (mult === 2) return "double";
    return `${mult} lines`;
  }
  return `${rule === "exact" ? "exactly" : "at least"} ${twToPt(l)} pt`;
}

function sameFont(a: string, b: string): boolean {
  if (a.startsWith("theme:") || b.startsWith("theme:")) return true; // unknown theme: don't guess
  return a.toLowerCase() === b.toLowerCase();
}

function sameColor(a: string, b: string): boolean {
  const n = (c: string) => (c === "000000" ? "auto" : c);
  return n(a) === n(b);
}

type RunKey = keyof RunProps;
const EMPHASIS: RunKey[] = ["bold", "italic", "underline"];

function runLabel(k: RunKey, direct: RunProps, style: RunProps): string | null {
  const dv = direct[k];
  const sv = style[k] ?? (DEFAULT_RUN as RunProps)[k];
  switch (k) {
    case "font":
      return sameFont(String(dv), String(sv)) ? null : `font “${dv}” (style: “${sv}”)`;
    case "sizeHalfPt":
      return dv === sv
        ? null
        : `font size ${(dv as number) / 2} pt (style: ${(sv as number) / 2} pt)`;
    case "color":
      return sameColor(String(dv), String(sv))
        ? null
        : dv === "auto"
          ? "font color automatic"
          : `font color #${dv}`;
    case "highlight":
      return (dv ?? "none") === (sv ?? "none")
        ? null
        : dv === "none"
          ? "highlight removed"
          : `highlight (${dv})`;
    case "bold":
    case "italic":
    case "underline":
      return !!dv === !!sv ? null : dv ? k : `${k} removed`;
    case "strike":
      return !!dv === !!sv ? null : dv ? "strikethrough" : "strikethrough removed";
    case "caps":
      return !!dv === !!sv ? null : dv ? "all caps" : "all caps removed";
    case "smallCaps":
      return !!dv === !!sv ? null : dv ? "small caps" : "small caps removed";
    case "charSpacing":
      return (dv ?? 0) === (sv ?? 0) ? null : `character spacing ${twToPt((dv as number) ?? 0)} pt`;
    case "vertAlign":
      return (dv ?? "baseline") === (sv ?? "baseline") ? null : String(dv);
    default:
      return null;
  }
}

export function directFormattingDiffs(
  p: ParagraphInfo,
  styles: StyleSheet,
  o: FormatCheckOptions
): FormatDiff[] {
  const diffs: FormatDiff[] = [];
  const add = (kind: string, label: string, sample?: string) => {
    if (!diffs.some((d) => d.label === label)) diffs.push({ kind, label, sample });
  };

  /* ---- paragraph-level ---- */
  const sp = { ...DEFAULT_PARA, ...stripUndef(styles.resolvedPara(p.styleId)) };
  const d = p.directPara;
  if (o.checkAlignment && d.alignment !== undefined && d.alignment !== sp.alignment) {
    add(
      "alignment",
      `alignment ${ALIGN_NAMES[d.alignment]} (style: ${ALIGN_NAMES[sp.alignment ?? "left"]})`
    );
  }
  if (o.checkIndents && !p.isListItem) {
    if (d.indLeft !== undefined && d.indLeft !== sp.indLeft)
      add("indent", `left indent ${twToCm(d.indLeft)} cm (style: ${twToCm(sp.indLeft ?? 0)} cm)`);
    if (d.indRight !== undefined && d.indRight !== sp.indRight)
      add(
        "indent",
        `right indent ${twToCm(d.indRight)} cm (style: ${twToCm(sp.indRight ?? 0)} cm)`
      );
    if (d.indFirstLine !== undefined && d.indFirstLine !== sp.indFirstLine) {
      const v = d.indFirstLine;
      add("indent", `${v < 0 ? "hanging" : "first-line"} indent ${twToCm(Math.abs(v))} cm`);
    }
  }
  if (o.checkSpacing) {
    if (d.spaceBefore !== undefined && d.spaceBefore !== sp.spaceBefore)
      add(
        "spacing",
        `space before ${twToPt(d.spaceBefore)} pt (style: ${twToPt(sp.spaceBefore ?? 0)} pt)`
      );
    if (d.spaceAfter !== undefined && d.spaceAfter !== sp.spaceAfter)
      add(
        "spacing",
        `space after ${twToPt(d.spaceAfter)} pt (style: ${twToPt(sp.spaceAfter ?? 0)} pt)`
      );
    if (
      d.lineSpacing !== undefined &&
      (d.lineSpacing !== sp.lineSpacing || (d.lineRule ?? "auto") !== (sp.lineRule ?? "auto"))
    )
      add(
        "spacing",
        `line spacing ${lineSpacingName(d.lineSpacing, d.lineRule)} (style: ${lineSpacingName(sp.lineSpacing, sp.lineRule)})`
      );
  }
  if (o.checkPagination) {
    const flags: [keyof ParaProps, string][] = [
      ["pageBreakBefore", "“Page break before”"],
      ["keepNext", "“Keep with next”"],
      ["keepLines", "“Keep lines together”"],
    ];
    for (const [k, name] of flags) {
      if (d[k] !== undefined && !!d[k] !== !!sp[k])
        add("pagination", `${name} turned ${d[k] ? "on" : "off"}`);
    }
  }
  if (o.checkColors) {
    if (d.shading !== undefined && d.shading !== sp.shading) add("shading", "paragraph shading");
    if (d.borders !== undefined && !!d.borders !== !!sp.borders)
      add("shading", "paragraph borders");
  }

  /* ---- run-level ---- */
  const keys: RunKey[] = [];
  if (o.checkFonts) keys.push("font", "sizeHalfPt", "strike", "caps", "smallCaps", "charSpacing");
  if (o.checkColors) keys.push("color");
  if (o.checkHighlight) keys.push("highlight");
  if (!o.ignoreSuperSubscript) keys.push("vertAlign");

  const visibleRuns = p.runs.filter((r) => r.text.trim() !== "");
  let totalWords = -1; // computed only when needed (most paragraphs have no emphasis span)
  const total = () =>
    totalWords >= 0
      ? totalWords
      : (totalWords = wordCount(visibleRuns.map((r) => r.text).join("")));
  for (const r of visibleRuns) {
    const style = styles.resolvedRun(p.styleId, r.charStyleId);
    for (const k of keys) {
      if (r.direct[k] === undefined) continue;
      const label = runLabel(k, r.direct, style);
      if (label) add(k, label, r.text);
    }
  }

  // Emphasis: evaluate contiguous spans so "a few bold words" can be allowed.
  for (const k of EMPHASIS) {
    let spanText = "";
    let spanLabel: string | null = null;
    const close = () => {
      if (spanLabel) {
        const words = wordCount(spanText);
        const flagged = o.emphasisWholeOnly
          ? words >= total()
          : !o.ignoreEmphasis || words > o.emphasisMaxWords;
        if (flagged) add(k, spanLabel + (o.emphasisWholeOnly ? "" : ` (${words} words)`), spanText);
      }
      spanText = "";
      spanLabel = null;
    };
    for (const r of p.runs) {
      if (r.text.trim() === "") {
        if (spanLabel) spanText += r.text;
        continue;
      }
      const style = styles.resolvedRun(p.styleId, r.charStyleId);
      const label = r.direct[k] === undefined ? null : runLabel(k, r.direct, style);
      if (label && (spanLabel === null || spanLabel === label)) {
        spanLabel = label;
        spanText += r.text;
      } else {
        close();
        if (label) {
          spanLabel = label;
          spanText = r.text;
        }
      }
    }
    close();
  }
  return diffs;
}

function stripUndef<T extends object>(o: T): Partial<T> {
  const out: Partial<T> = {};
  for (const [k, v] of Object.entries(o))
    if (v !== undefined) (out as Record<string, unknown>)[k] = v;
  return out;
}

export function describeDiffs(diffs: FormatDiff[]): string {
  return diffs.map((d) => d.label).join("; ");
}

export function firstSample(diffs: FormatDiff[]): string | undefined {
  // Kept verbatim (not shortened): navigation searches for it in the paragraph to select it.
  const s = diffs.find((d) => d.sample)?.sample?.trim();
  return s || undefined;
}

/** Options of the rules that check headings and captions against their own style. */
export interface StyleOverrideOptions extends Record<string, unknown> {
  allowPartialEmphasis: boolean;
  checkSpacing: boolean;
  checkPagination: boolean;
}

/**
 * Direct formatting on a heading or caption, as one issue (null if there is none).
 * With allowPartialEmphasis, emphasis is reported only when it covers the whole paragraph;
 * otherwise any emphasis span is reported.
 */
export function styleOverrideIssue(
  p: ParagraphInfo,
  styles: StyleSheet,
  o: StyleOverrideOptions
): RawIssue | null {
  if (!p.hasOoxml) return null;
  const diffs = directFormattingDiffs(p, styles, {
    ignoreEmphasis: true,
    emphasisMaxWords: 0,
    emphasisWholeOnly: o.allowPartialEmphasis,
    ignoreSuperSubscript: true,
    checkFonts: true,
    checkColors: true,
    checkHighlight: true,
    checkAlignment: true,
    checkIndents: o.checkSpacing,
    checkSpacing: o.checkSpacing,
    checkPagination: o.checkPagination,
  });
  if (!diffs.length) return null;
  return {
    paragraphIndex: p.index,
    message: `Direct formatting on top of “${p.styleName}”: ${describeDiffs(diffs)}.`,
    highlightText: firstSample(diffs),
  };
}
