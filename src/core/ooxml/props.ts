/** Parsing of w:rPr / w:pPr into normalised property objects. */
import { Alignment, ParaProps, RunProps } from "../types";
import { firstW, isW, kids, wAttr, XmlElement } from "./xml";

function toggle(el: XmlElement): boolean {
  const v = wAttr(el, "val");
  if (v === null) return true;
  return !(v === "0" || v === "false" || v === "off");
}

function int(v: string | null): number | undefined {
  if (v === null) return undefined;
  const n = parseInt(v, 10);
  return isNaN(n) ? undefined : n;
}

export interface ThemeFonts {
  minor?: string;
  major?: string;
}

export function parseRunProps(rPr: XmlElement | undefined, theme?: ThemeFonts): RunProps {
  const p: RunProps = {};
  if (!rPr) return p;
  for (const el of kids(rPr)) {
    switch (el.name) {
      case "rFonts": {
        if (!isW(el, "rFonts")) break;
        const themeRef = wAttr(el, "asciiTheme") ?? wAttr(el, "hAnsiTheme");
        if (themeRef) {
          const major = themeRef.startsWith("major");
          const name = major ? theme?.major : theme?.minor;
          p.font = name ?? (major ? "theme:major" : "theme:minor");
        } else {
          const f = wAttr(el, "ascii") ?? wAttr(el, "hAnsi");
          if (f) p.font = f;
        }
        break;
      }
      case "sz":
        p.sizeHalfPt = int(wAttr(el, "val"));
        break;
      case "color": {
        const v = wAttr(el, "val");
        if (v) p.color = v.toLowerCase() === "auto" ? "auto" : v.toUpperCase();
        break;
      }
      case "highlight": {
        const v = wAttr(el, "val");
        if (v) p.highlight = v;
        break;
      }
      case "b":
        p.bold = toggle(el);
        break;
      case "i":
        p.italic = toggle(el);
        break;
      case "u": {
        const v = wAttr(el, "val");
        p.underline = v !== "none";
        break;
      }
      case "strike":
      case "dstrike":
        p.strike = toggle(el) || p.strike === true;
        break;
      case "caps":
        p.caps = toggle(el);
        break;
      case "smallCaps":
        p.smallCaps = toggle(el);
        break;
      case "spacing":
        p.charSpacing = int(wAttr(el, "val"));
        break;
      case "vertAlign": {
        const v = wAttr(el, "val");
        if (v === "superscript" || v === "subscript" || v === "baseline") p.vertAlign = v;
        break;
      }
      case "vanish":
        p.hidden = toggle(el);
        break;
      default:
        break;
    }
  }
  return p;
}

function alignment(v: string | null): Alignment | undefined {
  switch (v) {
    case null:
      return undefined;
    case "left":
    case "start":
      return "left";
    case "right":
    case "end":
      return "right";
    case "center":
      return "center";
    case "both":
      return "justify";
    case "distribute":
      return "distribute";
    default:
      return "other";
  }
}

export interface ParsedParaProps {
  props: ParaProps;
  styleId?: string;
  /** Paragraph is numbered (w:numPr with a non-zero numId). */
  numbered?: boolean;
  /** The paragraph mark carries a w:sectPr (section break). */
  sectionBreak: boolean;
}

export function parseParaProps(pPr: XmlElement | undefined): ParsedParaProps {
  const out: ParsedParaProps = { props: {}, sectionBreak: false };
  if (!pPr) return out;
  const p = out.props;
  for (const el of kids(pPr)) {
    switch (el.name) {
      case "pStyle":
        out.styleId = wAttr(el, "val") ?? undefined;
        break;
      case "jc":
        p.alignment = alignment(wAttr(el, "val"));
        break;
      case "ind": {
        const left = int(wAttr(el, "left") ?? wAttr(el, "start"));
        const right = int(wAttr(el, "right") ?? wAttr(el, "end"));
        const first = int(wAttr(el, "firstLine"));
        const hanging = int(wAttr(el, "hanging"));
        if (left !== undefined) p.indLeft = left;
        if (right !== undefined) p.indRight = right;
        if (hanging !== undefined) p.indFirstLine = -hanging;
        else if (first !== undefined) p.indFirstLine = first;
        break;
      }
      case "spacing": {
        const before = int(wAttr(el, "before"));
        const after = int(wAttr(el, "after"));
        const line = int(wAttr(el, "line"));
        const rule = wAttr(el, "lineRule");
        if (before !== undefined) p.spaceBefore = before;
        if (after !== undefined) p.spaceAfter = after;
        if (line !== undefined) {
          p.lineSpacing = line;
          p.lineRule = rule === "exact" ? "exact" : rule === "atLeast" ? "atLeast" : "auto";
        }
        break;
      }
      case "keepNext":
        p.keepNext = toggle(el);
        break;
      case "keepLines":
        p.keepLines = toggle(el);
        break;
      case "pageBreakBefore":
        p.pageBreakBefore = toggle(el);
        break;
      case "outlineLvl":
        p.outlineLevel = int(wAttr(el, "val"));
        break;
      case "shd": {
        const fill = wAttr(el, "fill");
        if (fill && fill.toLowerCase() !== "auto") p.shading = fill.toUpperCase();
        break;
      }
      case "pBdr":
        p.borders = kids(el).length > 0;
        break;
      case "numPr": {
        const numId = firstW(el, "numId");
        const id = numId ? wAttr(numId, "val") : null;
        out.numbered = id !== null && id !== "0";
        break;
      }
      case "sectPr":
        out.sectionBreak = true;
        break;
      default:
        break;
    }
  }
  return out;
}

/** Merge b over a (b wins where defined). */
export function mergeProps<T extends object>(a: T, b: T): T {
  const out = { ...a } as Record<string, unknown>;
  for (const [k, v] of Object.entries(b)) {
    if (v !== undefined) out[k] = v;
  }
  return out as T;
}
