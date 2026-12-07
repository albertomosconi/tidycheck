/**
 * Detects direct formatting: properties set on a paragraph or its runs that differ from what
 * the paragraph's style (and the run's character style) would give. Redundant direct formatting
 * (same value as the style) is not reported.
 */
import { Msg, msg } from "../i18n/msg";
import { DEFAULT_PARA, DEFAULT_RUN } from "./ooxml/styles";
import { wordCount } from "./text";
import { ParagraphInfo, ParaProps, RawIssue, RunProps, StyleSheet } from "./types";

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
  label: Msg;
  /** Text of the first run showing the difference (used to select it). */
  sample?: string;
}

const twToPt = (tw: number) => +(tw / 20).toFixed(1);
const twToCm = (tw: number) => +(tw / 566.929).toFixed(2);

export function lineSpacingName(line: number | undefined, rule: ParaProps["lineRule"]): Msg {
  const l = line ?? 240;
  if ((rule ?? "auto") === "auto") return msg("lineSpacingLines", { lines: +(l / 240).toFixed(2) });
  return msg("lineSpacingFixed", { exact: rule === "exact", pt: twToPt(l) });
}

/** Messages are compared by content (two diffs are the same when their messages are). */
const sameMsg = (a: Msg | null, b: Msg | null) => JSON.stringify(a) === JSON.stringify(b);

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

const toggle = (
  prop: "bold" | "italic" | "underline" | "strike" | "caps" | "smallCaps",
  dv: unknown,
  sv: unknown
) => (!!dv === !!sv ? null : msg("fmtToggle", { prop, on: !!dv }));

function runLabel(k: RunKey, direct: RunProps, style: RunProps): Msg | null {
  const dv = direct[k];
  const sv = style[k] ?? (DEFAULT_RUN as RunProps)[k];
  switch (k) {
    case "font":
      return sameFont(String(dv), String(sv))
        ? null
        : msg("fmtFont", { value: String(dv), style: String(sv) });
    case "sizeHalfPt":
      return dv === sv
        ? null
        : msg("fmtSize", { value: (dv as number) / 2, style: (sv as number) / 2 });
    case "color":
      return sameColor(String(dv), String(sv))
        ? null
        : dv === "auto"
          ? msg("fmtColorAuto")
          : msg("fmtColor", { value: String(dv) });
    case "highlight":
      return (dv ?? "none") === (sv ?? "none")
        ? null
        : dv === "none"
          ? msg("fmtHighlightRemoved")
          : msg("fmtHighlight", { value: String(dv) });
    case "bold":
    case "italic":
    case "underline":
    case "strike":
    case "caps":
    case "smallCaps":
      return toggle(k, dv, sv);
    case "charSpacing":
      return (dv ?? 0) === (sv ?? 0)
        ? null
        : msg("fmtCharSpacing", { value: twToPt((dv as number) ?? 0) });
    case "vertAlign":
      return (dv ?? "baseline") === (sv ?? "baseline")
        ? null
        : msg("fmtVertAlign", { value: dv as "superscript" | "subscript" | "baseline" });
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
  const add = (kind: string, label: Msg, sample?: string) => {
    if (!diffs.some((d) => sameMsg(d.label, label))) diffs.push({ kind, label, sample });
  };

  /* ---- paragraph-level ---- */
  const sp = { ...DEFAULT_PARA, ...stripUndef(styles.resolvedPara(p.styleId)) };
  const d = p.directPara;
  if (o.checkAlignment && d.alignment !== undefined && d.alignment !== sp.alignment) {
    add("alignment", msg("fmtAlignment", { value: d.alignment, style: sp.alignment ?? "left" }));
  }
  if (o.checkIndents && !p.isListItem) {
    if (d.indLeft !== undefined && d.indLeft !== sp.indLeft)
      add(
        "indent",
        msg("fmtIndent", { side: "left", value: twToCm(d.indLeft), style: twToCm(sp.indLeft ?? 0) })
      );
    if (d.indRight !== undefined && d.indRight !== sp.indRight)
      add(
        "indent",
        msg("fmtIndent", {
          side: "right",
          value: twToCm(d.indRight),
          style: twToCm(sp.indRight ?? 0),
        })
      );
    if (d.indFirstLine !== undefined && d.indFirstLine !== sp.indFirstLine) {
      const v = d.indFirstLine;
      add("indent", msg("fmtFirstLineIndent", { hanging: v < 0, value: twToCm(Math.abs(v)) }));
    }
  }
  if (o.checkSpacing) {
    if (d.spaceBefore !== undefined && d.spaceBefore !== sp.spaceBefore)
      add(
        "spacing",
        msg("fmtSpace", {
          side: "before",
          value: twToPt(d.spaceBefore),
          style: twToPt(sp.spaceBefore ?? 0),
        })
      );
    if (d.spaceAfter !== undefined && d.spaceAfter !== sp.spaceAfter)
      add(
        "spacing",
        msg("fmtSpace", {
          side: "after",
          value: twToPt(d.spaceAfter),
          style: twToPt(sp.spaceAfter ?? 0),
        })
      );
    if (
      d.lineSpacing !== undefined &&
      (d.lineSpacing !== sp.lineSpacing || (d.lineRule ?? "auto") !== (sp.lineRule ?? "auto"))
    )
      add(
        "spacing",
        msg("fmtLineSpacing", {
          value: lineSpacingName(d.lineSpacing, d.lineRule),
          style: lineSpacingName(sp.lineSpacing, sp.lineRule),
        })
      );
  }
  if (o.checkPagination) {
    for (const k of ["pageBreakBefore", "keepNext", "keepLines"] as const) {
      if (d[k] !== undefined && !!d[k] !== !!sp[k])
        add("pagination", msg("fmtPagination", { prop: k, on: !!d[k] }));
    }
  }
  if (o.checkColors) {
    if (d.shading !== undefined && d.shading !== sp.shading) add("shading", msg("fmtShading"));
    if (d.borders !== undefined && !!d.borders !== !!sp.borders) add("shading", msg("fmtBorders"));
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
    let spanLabel: Msg | null = null;
    const close = () => {
      if (spanLabel) {
        const words = wordCount(spanText);
        const flagged = o.emphasisWholeOnly
          ? words >= total()
          : !o.ignoreEmphasis || words > o.emphasisMaxWords;
        if (flagged)
          add(
            k,
            o.emphasisWholeOnly ? spanLabel : msg("fmtWords", { label: spanLabel, words }),
            spanText
          );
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
      if (label && (spanLabel === null || sameMsg(spanLabel, label))) {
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
    message: msg("styleOverride", { style: p.styleName, diffs: diffs.map((d) => d.label) }),
    highlightText: firstSample(diffs),
  };
}
