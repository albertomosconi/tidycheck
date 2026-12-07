/**
 * English texts. This is the reference dictionary: `it.ts` must have exactly the same shape (TypeScript
 * checks it). Issue ids are hashed from the English messages, so changing a message's wording resets
 * "ignore" for the issues it produces.
 */
import type { Alignment, RuleCategory, Severity } from "../core/types";
import type { OptionText, RuleText } from "./types";

type Side = "above" | "below" | "either";
type Toggle = "bold" | "italic" | "underline" | "strike" | "caps" | "smallCaps";
type Pagination = "pageBreakBefore" | "keepNext" | "keepLines";
type Kind = "figure" | "table";

/** Alignment as an adjective ("Style “X” is centered"). */
const ALIGNED: Record<Alignment, string> = {
  left: "left-aligned",
  center: "centered",
  right: "right-aligned",
  justify: "justified",
  distribute: "distributed",
  other: "aligned differently",
};
/** Alignment in a list of formatting differences ("alignment centered (style: left)"). */
const ALIGN: Record<Alignment, string> = {
  left: "left",
  center: "centered",
  right: "right",
  justify: "justified",
  distribute: "distributed",
  other: "other",
};
const TOGGLE: Record<Toggle, string> = {
  bold: "bold",
  italic: "italic",
  underline: "underline",
  strike: "strikethrough",
  caps: "all caps",
  smallCaps: "small caps",
};
const PAGINATION: Record<Pagination, string> = {
  pageBreakBefore: "“Page break before”",
  keepNext: "“Keep with next”",
  keepLines: "“Keep lines together”",
};
const SEVERITY_COUNT: Record<Severity, [string, string]> = {
  error: ["error", "errors"],
  warning: ["warning", "warnings"],
  info: ["info", "info"],
};

const cap = (s: string) => s[0].toUpperCase() + s.slice(1);
const where = (p: Side) => (p === "either" ? "next to" : p);
const opposite = (p: Side) => (p === "below" ? "above" : "below");
const yesNo = (b: boolean) => (b ? "yes" : "no");

const CHECK_TABLES = { label: "Also check text inside tables" };
const SPACING = { label: "Check spacing and indents" };
const POSITIONS = { below: "Below", above: "Above", either: "Above or below" };

const rules = {
  "heading-skipped-level": {
    name: "Skipped heading level",
    description:
      "A heading goes down more than one level at once (e.g. Heading 1 followed by Heading 3). Going back up is fine.",
  },
  "heading-first-level": {
    name: "First heading level",
    description:
      "The first heading in the document is not the configured top level (usually Heading 1).",
    options: {
      topLevel: {
        label: "Top heading level",
        help: "Level the document's first heading should have (1 = Heading 1).",
      },
    },
  },
  "heading-empty": {
    name: "Empty heading",
    description:
      "A paragraph uses a heading style but has no text. It shows up as a blank entry in the table of contents.",
  },
  "heading-fake": {
    name: "Fake heading",
    description:
      "A short paragraph in a body style is bold or enlarged so it looks like a heading, but it is not a real heading (it won’t appear in the table of contents).",
    options: {
      maxWords: { label: "Maximum words", help: "Longer paragraphs are never reported." },
      maxChars: { label: "Maximum characters" },
      detectBold: { label: "Report paragraphs that are entirely bold" },
      detectEnlarged: { label: "Report paragraphs with enlarged text" },
      minSizeIncreasePt: { label: "Enlarged = at least this many points above body text" },
      skipSentences: {
        label: "Ignore paragraphs ending with . , ; or :",
        help: "Headings rarely end with punctuation; lead-in lines often end with a colon.",
      },
      checkTables: CHECK_TABLES,
      ignoreBeforeFirstHeading: {
        label: "Ignore everything before the first real heading (title page)",
      },
    },
  },
  "heading-direct-formatting": {
    name: "Heading with direct formatting",
    description:
      "A heading has formatting applied on top of its style (font, size, color, alignment, spacing...). Change the heading style instead so all headings stay consistent.",
    options: {
      allowPartialEmphasis: {
        label: "Allow bold/italic on part of a heading",
        help: "E.g. an italic species name. Emphasis on the whole heading is still reported.",
      },
      checkSpacing: SPACING,
      checkPagination: { label: "Check page-break / keep-with-next settings" },
    },
  },
  "caption-missing": {
    name: "Missing caption",
    description:
      "A figure or table has no caption directly next to it (or the caption is on the wrong side). Floating pictures are checked around the paragraph they are anchored to.",
    options: {
      checkFigures: { label: "Check figures" },
      figurePosition: { label: "Figure captions go", choices: POSITIONS },
      checkTables: { label: "Check tables" },
      tablePosition: { label: "Table captions go", choices: POSITIONS },
      maxGap: { label: "Empty paragraphs allowed between object and caption" },
      ignoreSingleCellTables: { label: "Ignore single-cell tables (boxes)" },
      ignoreEquationTables: {
        label: "Ignore one-row tables that hold equations",
        help: "Tables often used to lay out an equation and its number.",
      },
    },
  },
  "caption-style": {
    name: "Caption style",
    description:
      "A caption (“Figure 3: …”) does not use the caption style set under Document conventions, so it won’t look like the others or appear in the list of figures.",
  },
  "caption-direct-formatting": {
    name: "Caption with direct formatting",
    description:
      "A caption has formatting applied on top of the caption style (font, size, color, italics, alignment, spacing). Change the caption style instead.",
    options: {
      allowPartialEmphasis: {
        label: "Allow bold/italic on part of a caption",
        help: "E.g. a bold label or an italic species name.",
      },
      checkSpacing: SPACING,
      checkPagination: {
        label: "Check “keep with next” / page-break settings",
        help: "Off by default: “keep with next” is often set on captions above tables on purpose.",
      },
    },
  },
  "caption-manual-number": {
    name: "Hand-typed caption number",
    description:
      "The number in a caption was typed by hand instead of inserted with References › Insert Caption (a SEQ field). It will not update when figures or tables are added, moved or deleted, and cross-references can’t point to it.",
  },
  "caption-mixed-labels": {
    name: "Mixed caption labels",
    description:
      "Captions of the same kind use different labels (e.g. “Figure” and “Fig.”), or different numbering sequences. The accepted labels are set under Document conventions; if none are set, the most common label wins.",
    options: {
      checkSequences: { label: "Also check numbering sequences (SEQ field names)" },
    },
  },
  "style-not-allowed": {
    name: "Style not allowed",
    description:
      "A paragraph uses a style that is not on your list of allowed styles (e.g. styles pasted in from other documents).",
    options: {
      allowedStyles: {
        label: "Allowed paragraph styles",
        help: "Tick the styles that may be used. Styles marked “in use” appear in this document.",
      },
      ignoreEmpty: { label: "Ignore empty paragraphs" },
      ignoreTables: { label: "Ignore text inside tables" },
    },
  },
  "body-direct-formatting": {
    name: "Direct formatting in body text",
    description:
      "Body text has formatting applied by hand that overrides its paragraph style (font, size, color, line spacing, indents...). Bold or italic on a few words is allowed by default.",
    options: {
      ignoreEmphasis: { label: "Allow bold/italic/underline on a few words" },
      emphasisMaxWords: {
        label: "“A few words” = at most",
        help: "Longer bold/italic/underlined passages are reported.",
      },
      checkFonts: { label: "Check font name and size" },
      checkColors: { label: "Check font color and shading" },
      checkHighlight: { label: "Check highlighting" },
      checkAlignment: { label: "Check alignment" },
      checkSpacing: { label: "Check spacing before/after and line spacing" },
      checkIndents: { label: "Check indents (not on list items)" },
      ignoreSuperSubscript: { label: "Allow superscript/subscript" },
      checkTables: CHECK_TABLES,
    },
  },
  "body-alignment": {
    name: "Body text alignment",
    description:
      "Body text isn’t aligned as required (justified by default). When the paragraph style is the cause, one issue is reported for the style: change the alignment there.",
    options: {
      alignment: {
        label: "Body text alignment",
        choices: { justify: "Justified", left: "Left", center: "Centered", right: "Right" },
      },
      ignoreTitlePage: {
        label: "Ignore the title page",
        help: "Text before the first heading isn’t checked.",
      },
      checkListItems: { label: "Also check list items" },
      checkTables: CHECK_TABLES,
    },
  },
  "empty-paragraphs": {
    name: "Empty paragraphs for spacing",
    description:
      "Several empty paragraphs in a row are used to create space. Use “Spacing before/after” or a page break instead, so the layout doesn’t shift when text changes.",
    options: {
      maxConsecutive: {
        label: "Allowed empty paragraphs in a row",
        help: "More than this many in a row are reported (0 = report every empty paragraph).",
      },
    },
  },
  "double-spaces": {
    name: "Double spaces",
    description:
      "Two or more spaces in a row, e.g. two spaces after a period, or spaces used to indent or line up text. To fix them all at once, use Find and Replace (Ctrl+H): replace two spaces with one, and repeat until nothing is found. Text produced by fields (citations, bibliography, table of contents) is not checked.",
    options: {
      checkLeading: {
        label: "Report spaces at the start of a paragraph",
        help: "Spaces typed to indent or center a paragraph.",
      },
      ignoreCode: { label: "Ignore text in a monospaced font (code)" },
      checkTables: CHECK_TABLES,
    },
  },
  "page-break-before-heading": {
    name: "Manual page break before heading",
    description:
      "A heading is pushed to a new page with a manual page break (Ctrl+Enter). Turn on “Page break before” in the heading style instead, so every chapter starts on a new page automatically.",
    options: {
      maxLevel: { label: "Check headings down to level", help: "1 = only Heading 1 (chapters)." },
    },
  },
} satisfies Record<string, RuleText>;

const ruleName = (id: string) => (rules as Record<string, RuleText>)[id]?.name ?? id;

export const en = {
  /** The language's own name, shown in the language picker. */
  langName: "English",

  categories: {
    headings: "Headings",
    captions: "Figures, tables & captions",
    styles: "Styles & formatting",
  } satisfies Record<RuleCategory, string>,

  severity: { error: "Error", warning: "Warning", info: "Info" } satisfies Record<Severity, string>,

  conventions: {
    captionStyle: {
      label: "Caption style",
      help: "Paragraph style your captions should use. Styles based on it are accepted too.",
    },
    figureLabels: {
      label: "Figure caption labels",
      help: "Comma-separated; the first is the preferred one, e.g. “Figure”. Leave empty to accept the label the document uses most.",
    },
    tableLabels: {
      label: "Table caption labels",
      help: "Comma-separated, e.g. “Table”. Leave empty to accept the label the document uses most.",
    },
  } satisfies Record<string, OptionText>,

  rules,

  ui: {
    tabIssues: "Issues",
    tabSettings: "Settings",
    dedication: "for Agnese with ❤️",

    runCheck: "Run check",
    runAgain: "Run again",
    checking: "Checking…",
    resultMeta: (p: { paragraphs: number; seconds: number; auto: boolean }) =>
      `${p.paragraphs} paragraphs · ${p.seconds.toFixed(1)} s${p.auto ? " · auto" : ""}`,
    dismiss: "Dismiss",
    filterBySeverity: "Filter by severity",
    severityCount: (sev: Severity, n: number) => `${n} ${SEVERITY_COUNT[sev][n === 1 ? 0 : 1]}`,
    ignoredCount: (n: number) => `${n} ignored`,
    skippedChecks: (n: number) =>
      n === 1
        ? "1 check was skipped because the document XML could not be read."
        : `${n} checks were skipped because the document XML could not be read.`,
    noProblems: "No problems found.",
    noMatch: "No issues match the current filter.",
    showAll: "Show all",
    listHint: "Click a problem to select it in the document.",
    issueCount: (n: number) => (n === 1 ? "1 issue" : `${n} issues`),
    checkDone: (summary: string) => `Check complete: ${summary}.`,
    checkDoneNone: "Check complete: no problems found.",
    ignore: "Ignore this issue",
    unignore: "Stop ignoring",
    ignoredTag: "Ignored",
    issueIgnored: "Issue ignored.",
    undo: "Undo",
    showMore: (shown: number, rest: number) => `Show ${shown} more of ${rest}`,
    unignoreAll: "Stop ignoring all",
    introBefore: "Click ",
    introAfter:
      " to look for structure and formatting problems. Click a problem to jump to it in the document.",

    general: "General",
    language: "Language",
    languageAuto: (name: string) => `Automatic (${name})`,
    languageHint: "Automatic follows Word’s language. Saved on this computer, not in the document.",
    autoRecheck: "Re-check automatically when the document changes",
    autoRecheckUnavailable: "Not available in this version of Word (needs Word API 1.6).",
    saving: "Saving…",
    saveError: "Could not save settings in the document.",
    savedInDocument: "Settings are stored inside this document (saved with the file).",
    documentConventions: "Document conventions",
    severityFor: (rule: string) => `Severity for ${rule}`,
    options: "Options",
    reuse: "Reuse this configuration",
    reuseHint: "Export the settings to a file and import them into another document.",
    export: "Export",
    copy: "Copy",
    importFile: "Import file",
    hideText: "Hide text",
    showText: "Show / paste text",
    configText: "Current settings (JSON)",
    pasteLabel: "Settings to import",
    pastePlaceholder: "Paste a configuration here…",
    importPasted: "Import pasted text",
    imported: "Imported.",
    downloadHint:
      "If no download appeared, use “Copy” and paste the text into a file named tidycheck-config.json.",
    copied: "Configuration copied to the clipboard.",
    copyFailed: "Copy failed – select the text below and press Ctrl+C.",
    resetDefaults: "Reset to defaults",
    resetConfirmTitle: "Reset all settings?",
    resetConfirmBody:
      "Every check, severity and option in this document goes back to its default. Ignored issues stay ignored.",
    reset: "Reset",
    cancel: "Cancel",
    capabilities: (c: {
      host: string;
      styles: boolean;
      ids: boolean;
      events: boolean;
      file: boolean;
    }) =>
      `Word: ${c.host} · optional features: styles list ${yesNo(c.styles)}, stable paragraph ids ${yesNo(c.ids)}, ` +
      `change events ${yesNo(c.events)}, fast file reading ${yesNo(c.file)}`,

    inUse: "in use",
    styleListHint: "Run a check first to see the styles used in this document.",
    addStylePlaceholder: "Add a style name…",
    addStyleLabel: "Style to add",
    add: "Add",
  },

  /** Messages built by the core and the controller (see msg.ts). */
  msg: {
    /* ---- engine, model, controller ---- */
    emptyParagraph: "(empty paragraph)",
    ruleFailed: (p: { ruleId: string; error: string }) =>
      `Rule “${ruleName(p.ruleId)}” failed: ${p.error}`,
    xmlUnreadable: (p: { error: string }) =>
      `The document XML could not be analysed (${p.error}). Formatting checks were skipped.`,
    xmlMissing: "The document XML was not available. Formatting checks were skipped.",
    xmlUnmatched: (p: { unmatched: number; total: number }) =>
      `${p.unmatched} of ${p.total} paragraphs could not be matched with the document XML; they only get basic checks.`,
    wordTooOld: "This version of Word is too old for TidyCheck (Word API 1.3 is required).",
    checkFailed: (p: { error: string }) => `The check failed: ${p.error}`,
    configImported: "Configuration imported and saved in this document.",
    importNotJson: "This file is not valid JSON.",
    importNotConfig: "This file is not a TidyCheck configuration.",
    navUnknownIssue: "Unknown issue",
    navNotFound:
      "This paragraph can’t be found any more – it was probably edited or deleted. Run the check again.",
    navMoved: (p: { from: number; to: number }) =>
      `The document changed since the check: this paragraph moved (from #${p.from} to #${p.to}). Run the check again to refresh the list.`,
    navEdited:
      "This paragraph was edited after the check. Run the check again to see if the problem is fixed.",
    navFailed: (p: { error: string }) => `Could not select the paragraph: ${p.error}`,

    /* ---- headings ---- */
    headingSkipped: (p: { level: number; prev: number }) => {
      const missing =
        p.prev + 1 === p.level - 1
          ? `level ${p.prev + 1} is`
          : `levels ${p.prev + 1}–${p.level - 1} are`;
      return `Heading ${p.level} comes right after Heading ${p.prev} – ${missing} missing.`;
    },
    headingFirstLevel: (p: { level: number; top: number }) =>
      `The first heading is Heading ${p.level}, but the document should start with Heading ${p.top}.`,
    headingEmpty: (p: { level: number; style: string }) =>
      `Empty Heading ${p.level} (style “${p.style}”). Delete it or type the heading text.`,
    headingFake: (p: { looks: string[]; style: string }) =>
      `Looks like a heading (${p.looks.join(", ")}) but uses the style “${p.style}”. Apply a Heading style so it appears in the table of contents.`,
    looksBold: "bold",
    looksSize: (p: { pt: number }) => `${p.pt} pt`,
    pageBreakBeforeHeading: (p: { level: number }) =>
      `Manual page break before this Heading ${p.level}. Use “Page break before” in the heading style instead.`,

    /* ---- captions ---- */
    captionManualNumber: (p: { label: string; number: string }) =>
      `“${p.label} ${p.number}”: the number was typed by hand. Re-insert the caption with References › Insert Caption so it updates automatically.`,
    captionFloatingMissing:
      "Floating picture without a caption nearby (checked the paragraphs around where it is anchored).",
    captionFigureMissing: (p: { pos: Side }) =>
      `Figure without a caption ${where(p.pos)} it. Add one with References › Insert Caption.`,
    captionFigureWrongSide: (p: { pos: Side }) =>
      `The caption is ${opposite(p.pos)} this figure; figure captions should be ${p.pos}.`,
    captionTableMissing: (p: { pos: Side; figure: boolean }) =>
      `${p.figure ? "Figure (laid out in a table)" : "Table"} without a caption ${where(p.pos)} it. Add one with References › Insert Caption.`,
    captionTableWrongSide: (p: { pos: Side; figure: boolean }) =>
      `The caption is ${opposite(p.pos)} this ${p.figure ? "figure" : "table"}; captions should be ${p.pos}.`,
    captionLabelDiffers: (p: { label: string; preferred: string; kind: Kind }) =>
      `Caption label “${p.label}” differs from “${p.preferred}” used for ${p.kind}s.`,
    captionSequenceDiffers: (p: { id: string; main: string; kind: Kind }) =>
      `Numbered with the sequence “${p.id}” while other ${p.kind} captions use “${p.main}” – Word numbers the two separately.`,
    captionWrongStyle: (p: { style: string; want: string }) =>
      `Caption uses the style “${p.style}” instead of “${p.want}”.`,
    snippetPicture: (p: { where: string }) => `[Picture] ${p.where}`,
    snippetAfter: (p: { text: string }) => `after “${p.text}”`,
    snippetDocStart: "at the start of the document",
    snippetTable: (p: { text: string }) => `[Table] “${p.text}”`,

    /* ---- styles and formatting ---- */
    styleNotAllowed: (p: { style: string }) =>
      `Style “${p.style}” is not on the list of allowed styles.`,
    bodyDirectFormatting: (p: { style: string; diffs: string[] }) =>
      `Direct formatting overrides “${p.style}”: ${p.diffs.join("; ")}.`,
    styleOverride: (p: { style: string; diffs: string[] }) =>
      `Direct formatting on top of “${p.style}”: ${p.diffs.join("; ")}.`,
    alignmentDirect: (p: {
      actual: Alignment;
      want: Alignment;
      style: string;
      styleAlignment: Alignment;
    }) =>
      `${cap(ALIGNED[p.actual])} by direct formatting instead of ${ALIGNED[p.want]}. ` +
      (p.styleAlignment === p.want
        ? `Its style “${p.style}” is ${ALIGNED[p.want]}: clear the direct formatting (Ctrl+Q).`
        : `Its style “${p.style}” is ${ALIGNED[p.styleAlignment]}.`),
    alignmentStyle: (p: {
      style: string;
      actual: Alignment;
      want: Alignment;
      inherited?: string;
    }) =>
      `Style “${p.style}” is ${ALIGNED[p.actual]}${p.inherited ? ` (inherited from “${p.inherited}”)` : ""}, ` +
      `so its paragraphs aren’t ${ALIGNED[p.want]}. Change the alignment in ${p.inherited ? `“${p.inherited}”` : "the style"} (Modify Style).`,
    snippetParagraphs: (p: { count: number; text: string }) =>
      `${p.count} paragraphs, from “${p.text}”`,
    emptyParagraphs: (p: { count: number }) =>
      `${p.count} empty paragraph${p.count === 1 ? "" : "s"} in a row used for spacing.`,
    snippetEmptyBefore: (p: { text: string }) => `(empty) before “${p.text}”`,
    snippetEmptyAtEnd: "(empty) at the end of the document",
    doubleSpace: "Two or more spaces in a row. Delete the extra space; to line text up, use a tab.",
    leadingSpaces:
      "The paragraph starts with spaces. To indent or center it, use the paragraph’s indent or alignment instead.",
    snippetDoubleSpaces: (p: { count: number; text: string }) =>
      `${p.count} times in this paragraph, the first: ${p.text}`,

    /* ---- direct formatting differences (listed in the messages above) ---- */
    fmtAlignment: (p: { value: Alignment; style: Alignment }) =>
      `alignment ${ALIGN[p.value]} (style: ${ALIGN[p.style]})`,
    fmtIndent: (p: { side: "left" | "right"; value: number; style: number }) =>
      `${p.side} indent ${p.value} cm (style: ${p.style} cm)`,
    fmtFirstLineIndent: (p: { hanging: boolean; value: number }) =>
      `${p.hanging ? "hanging" : "first-line"} indent ${p.value} cm`,
    fmtSpace: (p: { side: "before" | "after"; value: number; style: number }) =>
      `space ${p.side} ${p.value} pt (style: ${p.style} pt)`,
    fmtLineSpacing: (p: { value: string; style: string }) =>
      `line spacing ${p.value} (style: ${p.style})`,
    lineSpacingLines: (p: { lines: number }) =>
      p.lines === 1 ? "single" : p.lines === 2 ? "double" : `${p.lines} lines`,
    lineSpacingFixed: (p: { exact: boolean; pt: number }) =>
      `${p.exact ? "exactly" : "at least"} ${p.pt} pt`,
    fmtPagination: (p: { prop: Pagination; on: boolean }) =>
      `${PAGINATION[p.prop]} turned ${p.on ? "on" : "off"}`,
    fmtShading: "paragraph shading",
    fmtBorders: "paragraph borders",
    fmtFont: (p: { value: string; style: string }) => `font “${p.value}” (style: “${p.style}”)`,
    fmtSize: (p: { value: number; style: number }) =>
      `font size ${p.value} pt (style: ${p.style} pt)`,
    fmtColorAuto: "font color automatic",
    fmtColor: (p: { value: string }) => `font color #${p.value}`,
    fmtHighlightRemoved: "highlight removed",
    fmtHighlight: (p: { value: string }) => `highlight (${p.value})`,
    fmtToggle: (p: { prop: Toggle; on: boolean }) =>
      p.on ? TOGGLE[p.prop] : `${TOGGLE[p.prop]} removed`,
    fmtCharSpacing: (p: { value: number }) => `character spacing ${p.value} pt`,
    fmtVertAlign: (p: { value: "superscript" | "subscript" | "baseline" }): string => p.value,
    fmtWords: (p: { label: string; words: number }) => `${p.label} (${p.words} words)`,
  },
};

export type Dict = typeof en;
