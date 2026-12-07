/**
 * Builds the host-independent DocModel from
 *  - the document's OOXML parts (formatting, fields, drawings, tables), and optionally
 *  - Word's own paragraph list (text, localised style names, uniqueLocalId), which defines
 *    the paragraph indices used for navigation.
 */
import { walkDocument, OParagraph, OTable } from "./ooxml/document";
import { PartMap, themePart } from "./ooxml/package";
import { emptyStyleSheet, parseThemeFonts, StyleSheetImpl } from "./ooxml/styles";
import { normText } from "./text";
import { DocModel, ParagraphInfo, TableInfo } from "./types";

/** Paragraph data loaded through the Word API (one entry per item of body.paragraphs). */
export interface ApiParagraph {
  text: string;
  /** Localised style name (paragraph.style). */
  style: string;
  /** paragraph.styleBuiltIn, e.g. "Heading1" or "Other". */
  styleBuiltIn?: string;
  tableNestingLevel?: number;
  isListItem?: boolean;
  uid?: string;
}

export interface BuildInput {
  parts: PartMap | null;
  /** The parts already parsed with parseOoxml (so they aren't parsed twice). */
  ooxml?: OoxmlDoc;
  api?: ApiParagraph[];
  /** api[i] is known to belong to OOXML paragraph i (e.g. texts taken from splitBodyText): skip the alignment. */
  aligned?: boolean;
}

/** The document XML, parsed: style sheet and body paragraphs/tables in body.paragraphs order. */
export interface OoxmlDoc {
  styles: StyleSheetImpl;
  paragraphs: OParagraph[];
  tables: OTable[];
}

/** Parses the document parts; null when there is no main document part. Throws on malformed XML. */
export function parseOoxml(parts: PartMap): OoxmlDoc | null {
  const docXml = parts.get("/word/document.xml");
  if (!docXml) return null;
  const theme = parseThemeFonts(themePart(parts));
  const styles = new StyleSheetImpl(parts.get("/word/styles.xml"), theme);
  return { styles, ...walkDocument(docXml, theme) };
}

/**
 * body.getOoxml() ends with an extra empty paragraph that carries the final section properties:
 * drop trailing empty paragraphs beyond the number of paragraphs Word reports.
 */
export function trimToCount(paras: OParagraph[], count: number): OParagraph[] {
  let n = paras.length;
  while (n > count && paras[n - 1].text === "" && paras[n - 1].drawings.length === 0) n--;
  return n === paras.length ? paras : paras.slice(0, n);
}

/** Style id each OOXML paragraph uses (paragraphs without w:pStyle use the default paragraph style). */
export function paragraphStyleId(ooxml: OoxmlDoc, p: OParagraph): string {
  return p.styleId || ooxml.styles.defaultParagraphStyleId();
}

/**
 * Aligns two text sequences that should be identical but may differ slightly
 * (e.g. Word inserts special characters for footnote marks). Returns, for each index of `a`,
 * the matching index in `b` or -1.
 */
export function alignSequences(a: string[], b: string[]): Int32Array {
  const map = new Int32Array(a.length).fill(-1);
  if (a.length === b.length) {
    let mismatches = 0;
    for (let i = 0; i < a.length; i++) if (a[i] !== b[i]) mismatches++;
    if (mismatches <= Math.max(3, a.length * 0.05)) {
      for (let i = 0; i < a.length; i++) map[i] = i;
      return map;
    }
  }
  const W = 40;
  let i = 0;
  let j = 0;
  while (i < a.length && j < b.length) {
    if (a[i] === b[j]) {
      map[i++] = j++;
      continue;
    }
    let advanced = false;
    for (let k = 1; k <= W && !advanced; k++) {
      if (j + k < b.length && a[i] !== "" && a[i] === b[j + k]) {
        j += k;
        advanced = true;
      } else if (i + k < a.length && b[j] !== "" && a[i + k] === b[j]) {
        i += k;
        advanced = true;
      }
    }
    if (!advanced) map[i++] = j++; // treat as an edited paragraph
  }
  return map;
}

const HEADING_KEY = /^Heading([1-9])$/;

export function buildDocModel(input: BuildInput): DocModel {
  const { parts, api } = input;
  const notes: string[] = [];
  let styles: StyleSheetImpl;
  let oParas: OParagraph[] = [];
  let oTables: OTable[] = [];
  let ooxmlAvailable = false;

  let ooxml: OoxmlDoc | null = input.ooxml ?? null;
  if (!ooxml && parts) {
    try {
      ooxml = parseOoxml(parts);
    } catch (e) {
      notes.push(
        "The document XML could not be analysed (" +
          (e as Error).message +
          "). Formatting checks were skipped."
      );
    }
  }
  if (ooxml) {
    styles = ooxml.styles;
    oParas = ooxml.paragraphs;
    oTables = ooxml.tables;
    ooxmlAvailable = true;
  } else {
    styles = emptyStyleSheet();
    if (parts !== null && !notes.length)
      notes.push("The document XML was not available. Formatting checks were skipped.");
  }

  // Map API paragraph index -> OOXML paragraph.
  const count = api ? api.length : oParas.length;
  const oFor: (OParagraph | undefined)[] = new Array(count);
  if (api && ooxmlAvailable) {
    oParas = trimToCount(oParas, api.length);
    const map =
      input.aligned && oParas.length === api.length
        ? Int32Array.from({ length: count }, (_, i) => i)
        : alignSequences(
            api.map((p) => normText(p.text)),
            oParas.map((p) => normText(p.text))
          );
    let unmapped = 0;
    for (let i = 0; i < count; i++) {
      oFor[i] = map[i] >= 0 ? oParas[map[i]] : undefined;
      if (map[i] < 0) unmapped++;
    }
    if (unmapped > 0) {
      notes.push(
        `${unmapped} of ${api.length} paragraphs could not be matched with the document XML; they only get basic checks.`
      );
    }
  } else if (!api) {
    for (let i = 0; i < count; i++) oFor[i] = oParas[i];
  }

  // OOXML index -> API index (for tables).
  const apiIndexOf = new Map<OParagraph, number>();
  oFor.forEach((o, i) => o && apiIndexOf.set(o, i));

  const defaultStyle = styles.defaultParagraphStyleId();
  const paragraphs: ParagraphInfo[] = [];
  for (let i = 0; i < count; i++) {
    const o = oFor[i];
    const a = api?.[i];
    let styleId = o ? o.styleId || defaultStyle : "";
    if (!o && a) {
      // No OOXML for this paragraph: identify the style by its API name.
      const byName = styles.all().find((s) => s.displayName === a.style || s.name === a.style);
      styleId = byName?.id ?? "api:" + a.style;
      if (!byName) styles.ensure(styleId, a.style, a.styleBuiltIn);
    }
    if (a && o && a.style) styles.setDisplayName(styleId, a.style);
    const style = styles.get(styleId);
    const builtInKey =
      style?.builtInKey ??
      (a?.styleBuiltIn && a.styleBuiltIn !== "Other" ? a.styleBuiltIn : undefined);

    // Heading level: built-in "Heading N" styles, or any style/paragraph with an outline level.
    let headingLevel: number | null = null;
    const hk = builtInKey ? HEADING_KEY.exec(builtInKey) : null;
    if (hk) headingLevel = parseInt(hk[1], 10);
    else if (o) {
      const lvl = o.directPara.outlineLevel ?? styles.resolvedPara(styleId).outlineLevel;
      if (lvl !== undefined && lvl >= 0 && lvl <= 8) headingLevel = lvl + 1;
    }

    const text = a ? a.text : (o?.text ?? "");
    const drawings = o?.drawings ?? [];
    const visible = /\S/.test(text); // \s includes \f, \v and no-break spaces
    paragraphs.push({
      index: i,
      text,
      styleId,
      styleName: style?.displayName ?? a?.style ?? styleId,
      builtInKey,
      headingLevel,
      inTable: o ? o.inTable : (a?.tableNestingLevel ?? 0) > 0,
      tableIndex: null,
      isListItem: a?.isListItem ?? (o ? o.numbered || styles.styleIsNumbered(styleId) : false),
      hasOoxml: !!o,
      runs: o?.runs ?? [],
      directPara: o?.directPara ?? {},
      drawings,
      fields: o?.fields ?? [],
      pageBreaks: o?.pageBreaks ?? { count: 0, atStart: false, atEnd: false },
      sectionBreak: o?.sectionBreak ?? false,
      hasMath: o?.hasMath ?? false,
      isEmpty:
        !visible && drawings.length === 0 && !(o?.hasMath ?? false) && !(o?.hasObject ?? false),
      uid: a?.uid,
    });
  }

  // Tables, re-expressed in API paragraph indices.
  const tables: TableInfo[] = [];
  for (const t of oTables) {
    let first = -1;
    let last = -1;
    for (let k = t.firstParagraph; k <= t.lastParagraph; k++) {
      const idx = apiIndexOf.get(oParas[k]);
      if (idx === undefined) continue;
      if (first < 0) first = idx;
      last = idx;
    }
    if (first < 0) continue;
    const index = tables.length;
    tables.push({
      index,
      firstParagraph: first,
      lastParagraph: last,
      rows: t.rows,
      cols: t.cols,
      hasMath: t.hasMath,
      hasFigure: t.hasFigure,
    });
    for (let k = first; k <= last; k++) paragraphs[k].tableIndex = index;
  }

  return { paragraphs, tables, styles, ooxmlAvailable, notes };
}
