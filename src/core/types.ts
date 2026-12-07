/*
 * Core, host-independent types. Nothing in src/core may import Office.js, so the
 * rule logic can be unit-tested in Node without Word.
 */
import type { Msg } from "../i18n/msg";

export type Severity = "error" | "warning" | "info";
export const SEVERITIES: Severity[] = ["error", "warning", "info"];

/** Character (run) properties, normalised. `undefined` = not set at this level. */
export interface RunProps {
  /** Latin font name, or "theme:minor" / "theme:major" when the theme could not be resolved. */
  font?: string;
  /** Font size in half-points (w:sz). */
  sizeHalfPt?: number;
  /** "auto" or upper-case hex RRGGBB. */
  color?: string;
  highlight?: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  caps?: boolean;
  smallCaps?: boolean;
  /** Character spacing in twips. */
  charSpacing?: number;
  vertAlign?: "superscript" | "subscript" | "baseline";
  hidden?: boolean;
}

export type Alignment = "left" | "center" | "right" | "justify" | "distribute" | "other";

/** Paragraph properties, normalised. Lengths in twips (1/20 pt). */
export interface ParaProps {
  alignment?: Alignment;
  indLeft?: number;
  indRight?: number;
  /** Positive = first-line indent, negative = hanging indent. */
  indFirstLine?: number;
  spaceBefore?: number;
  spaceAfter?: number;
  /** For lineRule "auto": 240 = single. For "exact"/"atLeast": twips. */
  lineSpacing?: number;
  lineRule?: "auto" | "exact" | "atLeast";
  keepNext?: boolean;
  keepLines?: boolean;
  pageBreakBefore?: boolean;
  /** 0-8 = outline levels 1-9, 9 = body text. */
  outlineLevel?: number;
  shading?: string;
  borders?: boolean;
}

export interface RunInfo {
  text: string;
  /** Formatting applied directly to this run (w:rPr), excluding the character style reference. */
  direct: RunProps;
  /** Character style id (w:rStyle), if any. */
  charStyleId?: string;
  /** True when the run is the visible result of a field (e.g. the number produced by SEQ). */
  inFieldResult: boolean;
  /**
   * Set when something that has no text in `runs` (a picture, equation, symbol, note reference or page
   * break) sits between the previous run and this one, so their texts don't actually touch.
   */
  afterObject?: true;
}

export type DrawingKind =
  "picture" | "chart" | "diagram" | "canvas" | "group" | "shape" | "textbox" | "ole" | "other";

export interface DrawingInfo {
  kind: DrawingKind;
  floating: boolean;
  widthEmu?: number;
  heightEmu?: number;
  /** True if the drawing is or contains a picture/chart (a "figure"). */
  isFigure: boolean;
  /** Paragraph texts found inside a text box of this drawing (captions of floating pictures often live there). */
  textboxTexts: TextboxParagraph[];
}

export interface TextboxParagraph {
  text: string;
  styleId: string;
  fieldTypes: string[];
}

export interface FieldInfo {
  /** Full field code, e.g. "SEQ Figure \* ARABIC". */
  code: string;
  /** Upper-case field type, e.g. "SEQ", "STYLEREF", "TOC". */
  type: string;
}

export interface ParagraphInfo {
  /** Index in Word's body.paragraphs collection (used for navigation). */
  index: number;
  text: string;
  styleId: string;
  /** Style name as Word shows it (localised when coming from Word). */
  styleName: string;
  /** Language-independent built-in style key ("Heading1", "Caption", "Normal" ...); undefined for custom styles. */
  builtInKey?: string;
  /** 1-9 when the paragraph is a heading, otherwise null. */
  headingLevel: number | null;
  inTable: boolean;
  /** Index into DocModel.tables of the top-level table containing this paragraph. */
  tableIndex: number | null;
  isListItem: boolean;
  /** Whether detailed OOXML information was available for this paragraph. */
  hasOoxml: boolean;
  runs: RunInfo[];
  /** Paragraph formatting applied directly (w:pPr), excluding the style reference. */
  directPara: ParaProps;
  drawings: DrawingInfo[];
  /** Fields whose code starts in this paragraph. */
  fields: FieldInfo[];
  /** Manual page breaks (w:br w:type="page") in this paragraph. */
  pageBreaks: { count: number; atStart: boolean; atEnd: boolean };
  /** Paragraph ends a section (w:pPr/w:sectPr). */
  sectionBreak: boolean;
  hasMath: boolean;
  /** No visible text and no drawings/objects. */
  isEmpty: boolean;
  /** Word's paragraph.uniqueLocalId (WordApi 1.6) when available. */
  uid?: string;
}

export interface TableInfo {
  index: number;
  firstParagraph: number;
  lastParagraph: number;
  rows: number;
  /** Max number of cells in a row. */
  cols: number;
  hasMath: boolean;
  hasFigure: boolean;
}

export type StyleType = "paragraph" | "character" | "table" | "numbering";

export interface StyleInfo {
  id: string;
  /** Name as stored in the file (English canonical name for built-in styles, e.g. "heading 1"). */
  name: string;
  /** Name for display ("Heading 1"). Replaced by Word's localised name when available. */
  displayName: string;
  type: StyleType;
  builtIn: boolean;
  /** Language-independent key for built-in styles, e.g. "Heading1". */
  builtInKey?: string;
  basedOn?: string;
  runProps: RunProps;
  paraProps: ParaProps;
}

/** Read-only view of the document's style sheet with inheritance resolved. */
export interface StyleSheet {
  get(id: string): StyleInfo | undefined;
  all(): StyleInfo[];
  /** Fully resolved paragraph properties of a paragraph style (doc defaults + basedOn chain). */
  resolvedPara(styleId: string): ParaProps;
  /** Fully resolved run properties for text in a paragraph style, optionally with a character style. */
  resolvedRun(paraStyleId: string, charStyleId?: string): RunProps;
  /** True if `styleId` is `ancestorId` or inherits from it. */
  inheritsFrom(styleId: string, ancestorId: string): boolean;
  defaultParagraphStyleId(): string;
}

export interface DocModel {
  paragraphs: ParagraphInfo[];
  tables: TableInfo[];
  styles: StyleSheet;
  /** False when the document XML could not be read/mapped; rules needing it are then skipped. */
  ooxmlAvailable: boolean;
  /** Non-fatal problems found while building the model (shown to the user). */
  notes: Msg[];
}

/* ------------------------------------------------------------------ rules */

export type RuleCategory = "headings" | "captions" | "styles";

/** A rule option. Its label, help and choice labels are in the dictionaries (src/i18n), by rule id and key. */
export type OptionDef =
  | { key: string; type: "boolean" }
  | { key: string; type: "number"; min?: number; max?: number; step?: number }
  | { key: string; type: "select"; choices: string[] }
  | { key: string; type: "text" }
  | { key: string; type: "textList" }
  | { key: string; type: "style"; styleType?: StyleType }
  | { key: string; type: "styleList"; styleType?: StyleType };

export type OptionValues = Record<string, unknown>;

/** Document-wide conventions shared by several rules (shown at the top of Settings). */
export interface Conventions {
  /** Style reference: "builtin:Caption" or a style name. */
  captionStyle: string;
  /** Accepted caption labels for figures; the first one is the preferred label. */
  figureLabels: string[];
  tableLabels: string[];
}

export type IssueKind = "paragraph" | "table" | "figure";

/** What a rule returns. The engine adds id, severity and navigation data. */
export interface RawIssue {
  paragraphIndex: number;
  /** Also identifies the issue (its English rendering is part of the issue id). */
  message: Msg;
  /** Short text shown under the message; defaults to the start of the paragraph. */
  snippet?: Msg | string;
  /** Text inside the paragraph to select when navigating (falls back to the whole paragraph). */
  highlightText?: string;
  kind?: IssueKind;
}

export interface RuleContext<O extends OptionValues = OptionValues> {
  model: DocModel;
  options: O;
  conventions: Conventions;
  /** Shared, memoised analyses (captions, figures...). */
  shared: SharedAnalysis;
}

/** A check. Its name, description and option labels are in the dictionaries (src/i18n), by id. */
export interface Rule<O extends OptionValues = OptionValues> {
  id: string;
  category: RuleCategory;
  defaultSeverity: Severity;
  defaultEnabled: boolean;
  defaultOptions: O;
  optionDefs: OptionDef[];
  /** True if the rule needs OOXML details (formatting, fields, drawings). */
  requiresOoxml: boolean;
  run(ctx: RuleContext<O>): RawIssue[];
}

/** Navigation data captured at check time, used to re-find the paragraph at click time. */
export interface IssueTarget {
  paragraphIndex: number;
  /** Text of the paragraph at check time (Word's paragraph.text). */
  text: string;
  /** Text of the next non-empty paragraph: disambiguates short/empty paragraphs. */
  nextText: string;
  uid?: string;
  kind: IssueKind;
  highlightText?: string;
}

export interface Issue {
  /** Stable fingerprint: rule + paragraph text (+ occurrence), used for "ignore". */
  id: string;
  ruleId: string;
  severity: Severity;
  message: Msg;
  snippet: Msg | string;
  target: IssueTarget;
}

/* --------------------------------------------------------- shared analysis */

export interface CaptionInfo {
  index: number;
  /** Label as typed, e.g. "Figure", "Fig.". */
  label?: string;
  kind: "figure" | "table" | "other";
  number?: string;
  /** The matched "label number" text as typed, e.g. "Fig. 3". */
  matchText?: string;
  hasSeq: boolean;
  /** SEQ identifiers used in the paragraph, e.g. ["Figure"]. */
  seqIds: string[];
  /** Paragraph uses the configured caption style (or a style based on it). */
  byStyle: boolean;
  /** Text starts with "<label> <number>". */
  byPattern: boolean;
  /** Strong caption: SEQ field, or caption style + pattern, or pattern next to a figure/table. */
  isCaption: boolean;
}

export interface FigureBlock {
  /** First and last paragraph of the block (consecutive picture-only paragraphs form one block). */
  first: number;
  last: number;
  floating: boolean;
  /** Caption found inside a text box anchored near the figure. */
  textboxCaption: boolean;
}

export interface SharedAnalysis {
  captions(): Map<number, CaptionInfo>;
  figures(): FigureBlock[];
  isCaptionStyle(styleId: string): boolean;
  /** Paragraph indices of headings, in order. */
  headings(): ParagraphInfo[];
}
