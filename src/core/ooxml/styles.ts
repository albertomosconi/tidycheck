/** Parses word/styles.xml (+ theme fonts) into a StyleSheet with inheritance resolved. */
import { ParaProps, RunProps, StyleInfo, StyleSheet, StyleType } from "../types";
import { mergeProps, parseParaProps, parseRunProps, ThemeFonts } from "./props";
import { descendants, firstW, isW, kids, NS, wAttr, XmlParser } from "./xml";

/** "heading 1" -> "Heading1", "TOC Heading" -> "TocHeading" (matches Word.BuiltInStyleName). */
export function builtInKeyFromName(name: string): string {
  return name
    .toLowerCase()
    .split(/\s+/)
    .filter(Boolean)
    .map((w) => w.charAt(0).toUpperCase() + w.slice(1))
    .join("");
}

const SMALL_WORDS = new Set(["of", "and", "or", "the", "a", "an", "in", "on", "to"]);

/** "heading 1" -> "Heading 1", "toc 2" -> "TOC 2", "table of figures" -> "Table of Figures". */
export function displayNameForBuiltIn(name: string): string {
  return name
    .split(/\s+/)
    .map((w, i) => {
      const lw = w.toLowerCase();
      if (lw === "toc") return "TOC";
      if (i > 0 && SMALL_WORDS.has(lw)) return lw;
      return w.charAt(0).toUpperCase() + w.slice(1);
    })
    .join(" ");
}

export const DEFAULT_RUN: Required<
  Pick<RunProps, "sizeHalfPt" | "color" | "bold" | "italic" | "underline">
> &
  RunProps = {
  font: "Times New Roman",
  sizeHalfPt: 20,
  color: "auto",
  highlight: "none",
  bold: false,
  italic: false,
  underline: false,
  strike: false,
  caps: false,
  smallCaps: false,
  charSpacing: 0,
  vertAlign: "baseline",
  hidden: false,
};

export const DEFAULT_PARA: ParaProps = {
  alignment: "left",
  indLeft: 0,
  indRight: 0,
  indFirstLine: 0,
  spaceBefore: 0,
  spaceAfter: 0,
  lineSpacing: 240,
  lineRule: "auto",
  keepNext: false,
  keepLines: false,
  pageBreakBefore: false,
  outlineLevel: 9,
  shading: undefined,
  borders: false,
};

export function parseThemeFonts(themeXml: string | undefined, parse: XmlParser): ThemeFonts {
  if (!themeXml) return {};
  const doc = parse(themeXml);
  const out: ThemeFonts = {};
  const pick = (tag: "minorFont" | "majorFont") => {
    const el = descendants(doc.documentElement, NS.a, tag)[0];
    if (!el) return undefined;
    const latin = descendants(el, NS.a, "latin")[0];
    return latin?.getAttribute("typeface") || undefined;
  };
  out.minor = pick("minorFont");
  out.major = pick("majorFont");
  return out;
}

interface RawStyle extends StyleInfo {
  isDefault: boolean;
  numbered?: boolean;
}

export class StyleSheetImpl implements StyleSheet {
  private byId = new Map<string, RawStyle>();
  private paraCache = new Map<string, ParaProps>();
  private runCache = new Map<string, RunProps>();
  private defaultParaId = "Normal";
  docRun: RunProps = { ...DEFAULT_RUN };
  docPara: ParaProps = { ...DEFAULT_PARA };

  constructor(stylesXml: string | undefined, theme: ThemeFonts, parse: XmlParser) {
    if (!stylesXml) return;
    const root = parse(stylesXml).documentElement;
    for (const el of kids(root)) {
      if (isW(el, "docDefaults")) {
        const rPrDef = firstW(el, "rPrDefault");
        const pPrDef = firstW(el, "pPrDefault");
        const rPr = rPrDef ? firstW(rPrDef, "rPr") : undefined;
        const pPr = pPrDef ? firstW(pPrDef, "pPr") : undefined;
        this.docRun = mergeProps(this.docRun, parseRunProps(rPr, theme));
        this.docPara = mergeProps(this.docPara, parseParaProps(pPr).props);
      } else if (isW(el, "style")) {
        const id = wAttr(el, "styleId");
        if (!id) continue;
        const type = (wAttr(el, "type") ?? "paragraph") as StyleType;
        const nameEl = firstW(el, "name");
        const name = (nameEl && wAttr(nameEl, "val")) || id;
        const basedOnEl = firstW(el, "basedOn");
        const custom = wAttr(el, "customStyle");
        const builtIn = !(custom === "1" || custom === "true");
        const pp = parseParaProps(firstW(el, "pPr"));
        const s: RawStyle = {
          id,
          name,
          displayName: builtIn ? displayNameForBuiltIn(name) : name,
          type,
          builtIn,
          builtInKey: builtIn ? builtInKeyFromName(name) : undefined,
          basedOn: (basedOnEl && wAttr(basedOnEl, "val")) || undefined,
          runProps: parseRunProps(firstW(el, "rPr"), theme),
          paraProps: pp.props,
          numbered: pp.numbered,
          isDefault: wAttr(el, "default") === "1" || wAttr(el, "default") === "true",
        };
        this.byId.set(id, s);
        if (type === "paragraph" && s.isDefault) this.defaultParaId = id;
      }
    }
  }

  get(id: string): StyleInfo | undefined {
    return this.byId.get(id);
  }

  all(): StyleInfo[] {
    return [...this.byId.values()];
  }

  defaultParagraphStyleId(): string {
    return this.defaultParaId;
  }

  /** Register a style that only Word's API knows about (no OOXML), so lookups don't fail. */
  ensure(id: string, displayName: string, builtInKey?: string): void {
    if (this.byId.has(id)) return;
    this.byId.set(id, {
      id,
      name: displayName,
      displayName,
      type: "paragraph",
      builtIn: !!builtInKey && builtInKey !== "Other",
      builtInKey: builtInKey && builtInKey !== "Other" ? builtInKey : undefined,
      runProps: {},
      paraProps: {},
      isDefault: false,
    });
  }

  setDisplayName(id: string, displayName: string): void {
    const s = this.byId.get(id);
    if (s && displayName) s.displayName = displayName;
  }

  private chain(id: string): RawStyle[] {
    const out: RawStyle[] = [];
    const seen = new Set<string>();
    let cur = this.byId.get(id);
    while (cur && !seen.has(cur.id) && out.length < 20) {
      seen.add(cur.id);
      out.unshift(cur);
      cur = cur.basedOn ? this.byId.get(cur.basedOn) : undefined;
    }
    return out;
  }

  inheritsFrom(styleId: string, ancestorId: string): boolean {
    return this.chain(styleId).some((s) => s.id === ancestorId);
  }

  /** True if the style (or its ancestors) applies list numbering, e.g. numbered headings. */
  styleIsNumbered(styleId: string): boolean {
    return this.chain(styleId).some((s) => s.numbered === true);
  }

  resolvedPara(styleId: string): ParaProps {
    const key = styleId || this.defaultParaId;
    let r = this.paraCache.get(key);
    if (!r) {
      r = { ...this.docPara };
      for (const s of this.chain(key)) r = mergeProps(r, s.paraProps);
      this.paraCache.set(key, r);
    }
    return r;
  }

  resolvedRun(paraStyleId: string, charStyleId?: string): RunProps {
    const pkey = paraStyleId || this.defaultParaId;
    const key = pkey + "\u0000" + (charStyleId ?? "");
    let r = this.runCache.get(key);
    if (!r) {
      r = { ...this.docRun };
      for (const s of this.chain(pkey)) r = mergeProps(r, s.runProps);
      if (charStyleId) {
        for (const s of this.chain(charStyleId)) {
          if (s.type === "character") r = mergeProps(r, s.runProps);
        }
      }
      this.runCache.set(key, r);
    }
    return r;
  }
}

/** Empty style sheet used when no OOXML is available. */
export function emptyStyleSheet(parse: XmlParser): StyleSheetImpl {
  return new StyleSheetImpl(undefined, {}, parse);
}
