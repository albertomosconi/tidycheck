/** Analyses shared by several rules (memoised per check run). */
import { escapeRegExp, wordCount } from "./text";
import {
  CaptionInfo,
  Conventions,
  DocModel,
  DrawingInfo,
  FigureBlock,
  ParagraphInfo,
  SharedAnalysis,
  StyleSheet,
  TextboxParagraph,
} from "./types";

export const FIGURE_LABEL_VARIANTS = [
  "Figure",
  "Fig.",
  "Fig",
  "Abbildung",
  "Abb.",
  "Figura",
  "Illustration",
];
export const TABLE_LABEL_VARIANTS = [
  "Table",
  "Tab.",
  "Tab",
  "Tabelle",
  "Tabella",
  "Tabla",
  "Tableau",
];

/** Built-in styles that are never body text. */
export const NON_BODY_STYLE =
  /^(Title|Subtitle|Toc[1-9]|TocHeading|TableOfFigures|Caption|Header|Footer|FootnoteText|EndnoteText|Index[1-9]|IndexHeading|Bibliography)$/;

/**
 * Running text: not a heading, caption, title/TOC/header-like style, or picture-only paragraph.
 * Callers decide about tables and list items.
 */
export function isBodyText(p: ParagraphInfo, shared: SharedAnalysis): boolean {
  if (p.headingLevel !== null) return false;
  if (p.builtInKey && NON_BODY_STYLE.test(p.builtInKey)) return false;
  if (shared.isCaptionStyle(p.styleId) || shared.captions().get(p.index)?.isCaption) return false;
  return p.text.trim() !== "";
}

/** 1 cm in EMU. Pictures smaller than this (icons, bullets) are not treated as figures. */
const EMU_PER_CM = 360000;

/** Resolves a style reference ("builtin:Caption" or a style name/id) to the matching style ids. */
export function resolveStyleRef(styles: StyleSheet, ref: string): string[] {
  if (!ref) return [];
  if (ref.startsWith("builtin:")) {
    const key = ref.slice(8);
    return styles
      .all()
      .filter((s) => s.builtInKey === key)
      .map((s) => s.id);
  }
  const l = ref.toLowerCase();
  return styles
    .all()
    .filter(
      (s) =>
        s.id.toLowerCase() === l || s.name.toLowerCase() === l || s.displayName.toLowerCase() === l
    )
    .map((s) => s.id);
}

/** Human-readable name of a style reference. */
export function styleRefLabel(styles: StyleSheet, ref: string): string {
  const ids = resolveStyleRef(styles, ref);
  const s = ids.length ? styles.get(ids[0]) : undefined;
  if (s) return s.displayName;
  return ref.startsWith("builtin:") ? ref.slice(8).replace(/([a-z])([A-Z0-9])/g, "$1 $2") : ref;
}

export function matchesStyleRef(p: ParagraphInfo, styles: StyleSheet, ref: string): boolean {
  if (ref.startsWith("builtin:")) {
    if (p.builtInKey === ref.slice(8)) return true;
  } else {
    const l = ref.toLowerCase();
    if (p.styleName.toLowerCase() === l || p.styleId.toLowerCase() === l) return true;
    const s = styles.get(p.styleId);
    if (s && s.name.toLowerCase() === l) return true;
  }
  return false;
}

/**
 * Index of the nearest paragraph in direction `dir` that is not empty, skipping at most
 * `maxGap` empty paragraphs. -1 if none.
 */
export function nearestNonEmpty(
  paragraphs: ParagraphInfo[],
  from: number,
  dir: 1 | -1,
  maxGap: number
): number {
  let gap = 0;
  for (let i = from + dir; i >= 0 && i < paragraphs.length; i += dir) {
    if (!paragraphs[i].isEmpty) return i;
    if (++gap > maxGap) return -1;
  }
  return -1;
}

function figureSized(d: DrawingInfo): boolean {
  if (d.widthEmu === undefined || d.heightEmu === undefined) return true;
  return (
    Math.max(d.widthEmu, d.heightEmu) >= 2 * EMU_PER_CM &&
    Math.min(d.widthEmu, d.heightEmu) >= 0.5 * EMU_PER_CM
  );
}

export function createSharedAnalysis(model: DocModel, conv: Conventions): SharedAnalysis {
  const { paragraphs, styles } = model;

  const captionStyleIds = resolveStyleRef(styles, conv.captionStyle);
  const captionStyleCache = new Map<string, boolean>();
  const isCaptionStyle = (styleId: string): boolean => {
    let r = captionStyleCache.get(styleId);
    if (r === undefined) {
      r = captionStyleIds.some((id) => styles.inheritsFrom(styleId, id));
      if (!r && !captionStyleIds.length && conv.captionStyle.startsWith("builtin:")) {
        r = styles.get(styleId)?.builtInKey === conv.captionStyle.slice(8);
      }
      captionStyleCache.set(styleId, r);
    }
    return r;
  };

  const labels = [
    ...new Set([
      ...conv.figureLabels,
      ...conv.tableLabels,
      ...FIGURE_LABEL_VARIANTS,
      ...TABLE_LABEL_VARIANTS,
    ]),
  ]
    .filter(Boolean)
    .sort((a, b) => b.length - a.length);
  const pattern = new RegExp(
    `^[\\s\\u00a0]*(${labels.map(escapeRegExp).join("|")})[\\s\\u00a0]*((?:[A-Z][.\\-\\u2013\\u2011])?\\d+(?:[.\\-\\u2013\\u2011]\\d+)*[a-z]?)(?=$|[\\s\\u00a0:.\\-\\u2013\\u2014)|,])`,
    "i"
  );
  const inList = (list: string[], label: string) => {
    const l = label.toLowerCase().replace(/\.$/, "");
    return list.some((x) => x.toLowerCase().replace(/\.$/, "") === l);
  };
  const labelKind = (label: string): CaptionInfo["kind"] => {
    if (inList(conv.figureLabels, label)) return "figure";
    if (inList(conv.tableLabels, label)) return "table";
    const l = label.toLowerCase();
    if (/^(fig|abb|illu)/.test(l)) return "figure";
    if (/^tab/.test(l)) return "table";
    return "other";
  };

  const textLooksLikeCaption = (text: string, styleId: string, fieldTypes: string[]) =>
    fieldTypes.includes("SEQ") || isCaptionStyle(styleId) || pattern.test(text);

  /* ---- figures ---- */
  let figuresMemo: FigureBlock[] | null = null;
  const figures = (): FigureBlock[] => {
    if (figuresMemo) return figuresMemo;
    const blocks: FigureBlock[] = [];
    for (const p of paragraphs) {
      if (p.inTable) continue;
      const figs = p.drawings.filter((d) => d.isFigure && figureSized(d));
      if (!figs.length) continue;
      const textChars = p.text.replace(/[\s\u00a0]/g, "").length;
      const floating = figs.every((d) => d.floating);
      const ownCaption = textLooksLikeCaption(
        p.text,
        p.styleId,
        p.fields.map((f) => f.type)
      );
      // An inline picture inside a line of text (e.g. an icon) is not a figure.
      if (!floating && textChars > 0 && !ownCaption) continue;
      const last = blocks[blocks.length - 1];
      if (last && last.last === p.index - 1 && textChars === 0 && !last.floating && !floating) {
        last.last = p.index;
      } else {
        blocks.push({ first: p.index, last: p.index, floating, textboxCaption: false });
      }
    }
    // Captions of floating pictures often live in a text box anchored next to the picture.
    for (const b of blocks) {
      for (
        let i = Math.max(0, b.first - 1);
        i <= Math.min(paragraphs.length - 1, b.last + 1);
        i++
      ) {
        const tb: TextboxParagraph[] = paragraphs[i].drawings.flatMap((d) => d.textboxTexts);
        if (tb.some((t) => textLooksLikeCaption(t.text, t.styleId, t.fieldTypes)))
          b.textboxCaption = true;
      }
    }
    figuresMemo = blocks;
    return blocks;
  };

  /* ---- captions ---- */
  let captionsMemo: Map<number, CaptionInfo> | null = null;
  const captions = (): Map<number, CaptionInfo> => {
    if (captionsMemo) return captionsMemo;
    // Paragraphs directly next to a figure or table (where a caption is expected).
    const near = new Set<number>();
    const addNeighbours = (first: number, last: number) => {
      const a = nearestNonEmpty(paragraphs, first, -1, 2);
      const b = nearestNonEmpty(paragraphs, last, 1, 2);
      if (a >= 0) near.add(a);
      if (b >= 0) near.add(b);
      near.add(first);
    };
    for (const f of figures()) addNeighbours(f.first, f.last);
    for (const t of model.tables) {
      addNeighbours(t.firstParagraph, t.lastParagraph);
      near.add(t.lastParagraph);
    }

    const out = new Map<number, CaptionInfo>();
    for (const p of paragraphs) {
      const seqIds = p.fields
        .filter((f) => f.type === "SEQ")
        .map((f) => f.code.split(/\s+/)[1] ?? "");
      const byStyle = isCaptionStyle(p.styleId);
      const m = pattern.exec(p.text);
      if (!seqIds.length && !byStyle && !m) continue;
      const label = m?.[1];
      const kind = label ? labelKind(label) : seqIds.length ? labelKind(seqIds[0]) : "other";
      let isCaption = seqIds.length > 0 || (byStyle && !!m);
      if (!isCaption && m && near.has(p.index) && !p.inTable && p.headingLevel === null) {
        // Pattern-only candidates need a caption-like shape: "Table 3: ...", "Table 3 - ...", "Table 3 Results ...",
        // but not a sentence such as "Table 3 shows the results ...".
        const rest = p.text.slice(m[0].length).trimStart();
        isCaption =
          rest === "" ||
          /^[:.\-–—|]/.test(rest) ||
          (/^[\p{Lu}\d"“(]/u.test(rest) && wordCount(p.text) <= 40);
      }
      out.set(p.index, {
        index: p.index,
        label,
        kind,
        number: m?.[2],
        matchText: m ? m[0].trim() : undefined,
        hasSeq: seqIds.length > 0,
        seqIds,
        byStyle,
        byPattern: !!m,
        isCaption,
      });
    }
    captionsMemo = out;
    return out;
  };

  let headingsMemo: ParagraphInfo[] | null = null;
  const headings = () => (headingsMemo ??= paragraphs.filter((p) => p.headingLevel !== null));

  return { captions, figures, isCaptionStyle, headings };
}
