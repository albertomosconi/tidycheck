# TidyCheck for Word

A Word task-pane add-in that checks long documents (theses, reports) for structure and styling problems
and jumps to each one on click. Office.js + TypeScript + React (Fluent UI v9), XML manifest.

<p>
  <img src="docs/images/issues-panel.png" alt="Issues tab: counts by severity and issues grouped by check" width="300">
  <img src="docs/images/settings-panel.png" alt="Settings tab: conventions and per-check switches, severity and options" width="300">
</p>

- **End users:** open the hosted page, copy one command and paste it into Windows+R (no admin rights);
  see [INSTALL.md](INSTALL.md).
- **Languages:** English and Italian, in the panel (follows Word's language) and on the install page
  (follows the system's); see [Languages](#languages).
- **Speed:** a 242-page thesis (1,776 paragraphs) is checked in about 0.4 s in Word desktop, including a 69 MB
  version full of photos (about 0.5 s for the first check after opening the document).

## Checks

Every check can be switched off, has a configurable severity and its own options (Settings tab).

| Check | Id | Default | What it reports |
| --- | --- | --- | --- |
| Skipped heading level | `heading-skipped-level` | error | Heading 1 followed by Heading 3 (going down more than one level). |
| First heading level | `heading-first-level` | warning | The first heading isn't the configured top level. |
| Empty heading | `heading-empty` | error | Heading style without text (blank TOC entry). |
| Fake heading | `heading-fake` | warning | Short body-style paragraph that is bold or enlarged (directly, by character style or by a custom paragraph style). |
| Heading with direct formatting | `heading-direct-formatting` | warning | Font, size, color, alignment, spacing… applied on top of a heading style. |
| Missing caption | `caption-missing` | warning | Picture/chart/table without a caption next to it (position above/below configurable separately). |
| Caption style | `caption-style` | warning | Caption not in the configured caption style (styles based on it are accepted). |
| Caption with direct formatting | `caption-direct-formatting` | info | Direct formatting on top of the caption style. |
| Hand-typed caption number | `caption-manual-number` | error | "Figure 5" typed instead of a SEQ field (won't renumber, not in the list of figures). |
| Mixed caption labels | `caption-mixed-labels` | warning | "Fig." vs "Figure", or different SEQ identifiers for the same kind. The accepted labels can be set under Document conventions; by default the label the document uses most wins, so "Figura"/"Tabella" work as well as "Figure"/"Table". |
| Style not allowed | `style-not-allowed` | info | Paragraph style not on the allowed list (pick from the document's styles). |
| Direct formatting in body text | `body-direct-formatting` | info | Direct formatting in body paragraphs; bold/italic on a few words is ignored by default. |
| Body text alignment | `body-alignment` | warning | Body text not justified (or left/centered/right, configurable). A style that isn't aligned that way is reported once, naming the style it inherits the alignment from; paragraphs aligned by hand are reported one by one. The title page (before the first heading), tables, equations, headings and captions are skipped. |
| Empty paragraphs for spacing | `empty-paragraphs` | info | More than *N* empty paragraphs in a row. |
| Double spaces | `double-spaces` | warning | Two or more spaces in a row (also with a no-break space), once per paragraph, and spaces typed at the start of a paragraph to indent or center it. Spaces at the end of a line, text produced by fields (citations, bibliography, TOC) and text in a monospaced font (code) are skipped; pictures, equations, symbols and note references between two spaces don't count. |
| Manual page break before heading | `page-break-before-heading` | info | Page-break characters before a heading instead of "page break before" in the style. |

### Where the checks are approximate (Word API limits)

- **Floating pictures** (wrapped, "in front of text"): Word gives no reliable on-page position, so a floating
  picture is judged by its *anchor paragraph*: a caption within two non-empty paragraphs of the anchor, or a
  caption inside a text box next to it, counts. Above/below isn't checked for floating pictures.
- **Text boxes, headers, footers, footnotes and comments** aren't part of `body.paragraphs`, so they aren't
  checked. A caption inside a text box satisfies "missing caption" but isn't checked by the other caption rules;
  clicking jumps to the anchor paragraph.
- **Inline pictures inside a sentence** (icons, symbols) and very small pictures (< 2 cm, or < 0.5 cm on a side)
  aren't treated as figures.
- **Fake headings** is a heuristic (short, no final period, bold/enlarged, not in a table). Tune the word limit,
  size increase or switch bold detection off if it is noisy.
- **Direct formatting** is computed from the OOXML (`w:rPr`/`w:pPr` vs. the resolved style chain incl.
  document defaults and theme fonts). Table-style conditional formatting isn't resolved, so tables are skipped
  by default; toggle properties (bold in the style *and* directly) are approximated.
- **Click-to-jump after edits:** with WordApi 1.6 the paragraph is found by its `uniqueLocalId` (only valid for
  the current Word session); otherwise by stored index + text, searching nearby if it moved. Edited or
  deleted paragraphs are reported, with a hint to re-run.
- **Ignored issues** are remembered by a fingerprint of rule + paragraph text (+ next paragraph for short
  ones) + the English message, so they survive edits elsewhere and reopening, are the same in every language,
  but come back if that paragraph's text changes.
- **Settings** live in `Office.context.document.settings`, which Word persists only when the document is saved.
  Changing a setting re-runs the rules at once on the model of the last check (no new read from Word), so the
  list follows the settings but not edits made since that check.

## Accessibility

- **Keyboard:** each group's list of issues is one Tab stop; ↑/↓ move between issues and ←/→ reach the
  ignore button (Fluent `useArrowNavigationGroup`, grid). Ignoring an issue moves focus to the next one and
  offers Undo. The Run button stays focusable while a check runs.
- **Screen readers:** group headers are level-2 headings named "check, severity, *n* issues"; issues are list
  items, each one button (the ignore button is a sibling, not nested). The outcome of each check (except automatic
  re-checks while typing) is announced, as are message bars, through Fluent's `AriaLiveAnnouncer`. In Settings each
  check is a group named after it, its description is read with its switch, and option help is visible text.
- **Visual:** severity is never shown by color alone (icon shape and text); a hidden severity filter gets a
  dashed outline; in Windows high-contrast mode the selected issue is outlined. In a narrow or zoomed-in pane
  the toolbar scrolls with the list instead of staying fixed.

## Languages

English and Italian.

- **Panel:** *Automatic* uses Word's display language (`Office.context.displayLanguage`), else the first
  supported system language, else English. *Settings › General › Language* overrides it; that choice is
  stored on the computer (`localStorage`), not in the document, so people sharing a document each keep theirs.
  Switching re-renders everything at once, including the issues of the last check.
- **Ribbon button and add-in description:** `<Override Locale="it-IT">` entries in `manifest.xml`. Word picks
  them by its own language, so the panel's language setting doesn't affect them.
- **Install page** (`site/index.html`): both languages are in the HTML and a small script shows the one
  matching the browser/system language before the page is drawn (English without JavaScript). The page's
  language picker is remembered in the browser. The commands print their messages in the page's language
  (`COMMAND_TEXTS` in `webpack.config.js`, ASCII only for the console).

Texts live in `src/i18n/`: `en.ts` is the reference, `it.ts` must have the same shape (TypeScript enforces it),
and `test/i18n.test.ts` checks that every rule and option has its texts. The core never builds sentences: rules
return a message key with its values (`msg("headingSkipped", { level, prev })`) and the panel renders it in the
current language. Issue ids hash the English rendering, so rewording an English message resets "ignore" for
its issues (a test pins one id). Italian uses Italian Word's names for commands and styles (*Titolo 1*,
*Riferimenti › Inserisci didascalia*, *Anteponi interruzione*).

To add a language: add `xx.ts` typed as `Dict`, register it in `LANGS`/`DICTS` (`src/i18n/index.ts`) and
`loadLangPref` (`src/taskpane/language.ts`), add a block and the texts to `site/index.html` and
`COMMAND_TEXTS`, and manifest overrides.

## Word API requirements

The manifest requires **WordApi 1.3**; everything newer is detected at runtime and the UI degrades:

| Feature | Requirement set | Without it |
| --- | --- | --- |
| Paragraph text, style, built-in style, table nesting, list items, select | WordApi 1.3 (required) | — |
| Style list for pickers (`document.getStyles`) | WordApi 1.5 | Pickers list only styles seen in the last check. |
| `paragraph.uniqueLocalId`, `getParagraphByUniqueLocalId` | WordApi 1.6 | Navigation by index + text; every paragraph's text and style are loaded instead of `body.text` (slower). |
| Auto re-check (`onParagraphAdded/Changed/Deleted`) | WordApi 1.6 | Switch disabled, with an explanation. |
| Fast XML read from the .docx (`getFileAsync` slices) | CompressedFile 1.1 + `DecompressionStream` | `body.getOoxml()` (WordApi 1.1): same results, slower with many pictures. |

## How it works

```
Word ──(1) body.text + paragraphs.load(uniqueLocalId, isListItem)       one sync, answered while Word writes (2)
     ──(2) document XML: getFileAsync → zip central directory → only document/styles/theme slices
           (fallback: body.getOoxml(), XML parts sliced out of the flat OPC without touching base64 pictures)
     ──(3) localised style names: one paragraph per style, by uniqueLocalId     one sync
           (without WordApi 1.6, or if body.text doesn't line up with the XML: paragraphs.load(text, style, ...))
        │
        ▼
src/core (no Office.js, runs in Node for tests)
  ooxml/zip.ts, package.ts      read the parts
  ooxml/xml.ts                  small XML parser (DOMParser cost ~150 ms per check in Word's WebView2)
  ooxml/styles.ts, props.ts     style sheet: docDefaults + basedOn chain + theme fonts
  ooxml/document.ts             paragraph walker matching Word's body.paragraphs order
                                (tables, content controls, fields, drawings, page/section breaks)
  bodyText.ts                   cuts body.text into paragraph texts along the XML's paragraphs, cells and rows
  model.ts                      DocModel: API paragraphs aligned with OOXML paragraphs
  analysis.ts, formatting.ts    shared analyses: headings, captions, figures, direct-formatting diffs
  rules/*.ts                    one module per check
  engine.ts                     runs enabled rules → issues with stable ids and navigation targets
  config.ts                     defaults, validation, JSON import/export
        │
src/i18n      English and Italian texts; messages from the core are rendered in the panel's language
        │
        ▼
src/word      Office.js glue: capabilities, extract, docxFile, navigate, settingsStore, changeWatcher
src/taskpane  React UI (Issues and Settings tabs) + controller (state, check on open, debounced saving,
              re-run queue, settings applied to the last check's model)
```

No `context.sync()` in loops: a check is two small batched loads plus a few file-slice reads. Paragraph properties are
expensive in Word (loading `text` for every paragraph costs about four times as much as `body.text`), so only what
the XML can't provide is loaded per paragraph.

## Development

Requirements: Windows with Word desktop, Node.js 20+ (CI uses 24).

```bash
npm install
npm start          # dev server on https://localhost:3000, sideloads manifest.xml, opens Word
npm stop           # stop debugging and unregister
```

`npm start` (office-addin-debugging) creates a localhost certificate and installs it in your user certificate
store the first time; Windows asks you to confirm.

| Script | |
| --- | --- |
| `npm run dev-server` | Dev server only (https://localhost:3000). |
| `npm run build` | Production build into `dist/` (set `ADDIN_BASE_URL`, see below). |
| `npm run build:dev` | Development build (localhost URLs). |
| `npm test` | Unit tests (Vitest, no Word needed). |
| `npm run typecheck` | `tsc --noEmit`. |
| `npm run lint` / `lint:fix` | ESLint + Prettier (office-addin-lint with `eslint.config.mjs`). |
| `npm run make-test-docs` | Regenerates the .docx files in `test/docs/`. |
| `npm run e2e` | End-to-end test in Word desktop (see below). |
| `node scripts/make-icons.mjs` | Redraws `assets/icon-*.png`. |

### Tests

- **Unit tests** (`test/*.test.ts`) run the real pipeline on hand-written OOXML fragments
  (`test/helpers/xml.ts`): every rule's edge cases, style resolution, the paragraph walker, alignment,
  the zip reader, config validation, issue fingerprints and translations (`test/i18n.test.ts`). The XML parser is cross-checked against xmldom on the
  test documents; splitting `body.text` is checked against texts captured from Word (`test/docs/word-text.json`).
- **Test documents** (`test/docs/`, generated by `scripts/make-test-docs.mjs`): `clean.docx` (must give zero
  issues), `headings.docx`, `captions.docx`, `styles.docx` (together they trigger every rule) and
  `long-thesis.docx` (242 pages). Expected issues are in `test/docs/expected.json`; after an intended change
  run `UPDATE_EXPECTED=1 npx vitest run test/docs.test.ts` and review the diff.
- **End-to-end** (`npm run e2e`, Windows + Word desktop): close Word first. It builds, serves `dist/` with a
  throw-away certificate, sideloads the add-in for your user, opens a copy of each test document with the
  panel open, and drives the panel through the WebView2 DevTools protocol: issues must equal `expected.json`,
  the check that starts when the panel opens, every click must select the right text, navigation after
  insert/edit/delete, auto re-check, a check switched off leaving the list at once, settings and
  ignored issues surviving save + reopen, export/import, paragraph texts taken from `body.text`, and timing of the
  long document (also via the per-paragraph load and the `getOoxml` fallback, which must find the same issues).
  Nothing is installed; the previous sideload registration is restored. Options:
  `--doc headings.docx`, `--no-build`, `--heavy` (adds a generated 69 MB photo-heavy thesis).
  Output: `.e2e/report.json` and panel screenshots in `.e2e/screenshots/`.

### Adding a rule

1. Create `src/core/rules/myRule.ts`:

   ```ts
   import { msg } from "../../i18n/msg";
   import { wordCount } from "../text";
   import { Rule } from "../types";

   type Options = { maxWords: number };

   export const headingTooLong: Rule<Options> = {
     id: "heading-too-long",
     category: "headings", // headings | captions | styles: the Settings section it appears in
     defaultSeverity: "info",
     defaultEnabled: true,
     defaultOptions: { maxWords: 15 },
     optionDefs: [{ key: "maxWords", type: "number", min: 3, max: 50 }],
     requiresOoxml: false, // true if you use runs, direct formatting, fields or drawings
     run({ shared, options }) {
       return shared
         .headings()
         .filter((h) => wordCount(h.text) > options.maxWords)
         .map((h) => ({
           paragraphIndex: h.index,
           message: msg("headingTooLong", { level: h.headingLevel as number, words: wordCount(h.text), max: options.maxWords }),
         }));
     },
   };
   ```

   `run` gets the `DocModel` (`model.paragraphs` with text, style, heading level, runs with direct formatting,
   fields, drawings, page breaks; `model.tables`; `model.styles`), the rule's options, the document
   conventions (caption style and labels) and `shared` (memoised headings, captions and figure blocks).
   Return `{ paragraphIndex, message, snippet?, highlightText?, kind? }`; the engine adds the id, severity and
   navigation data. Option types: `boolean`, `number`, `select` (`choices: [...values]`), `text`, `textList`,
   `style`, `styleList` — the Settings tab renders them automatically and imported configs are validated against them.
2. Add its texts to `src/i18n/en.ts`, then the same keys to `it.ts` (TypeScript lists what's missing):

   ```ts
   // in `rules`
   "heading-too-long": {
     name: "Long heading",
     description: "Headings longer than the limit are hard to read in the table of contents.",
     options: { maxWords: { label: "Maximum words" } },
   },
   // in `msg`
   headingTooLong: (p: { level: number; words: number; max: number }) =>
     `Heading ${p.level} has ${p.words} words (limit ${p.max}).`,
   ```
3. Register it in `ALL_RULES` in `src/core/rules/index.ts` (the order there is the order in the panel).
4. Add unit tests to `test/rules.test.ts` (`check("heading-too-long", [h(1, "…")])`).
5. Add content that triggers it to `scripts/make-test-docs.mjs`, regenerate, update `expected.json`, and
   add a row to the table above.

## Deployment

The add-in is a set of static files; any HTTPS static host works.

**GitHub Pages (included):** push the repository to GitHub, then in *Settings → Pages* set *Source* to
**GitHub Actions**. Every push to `main` runs `.github/workflows/deploy.yml`: typecheck, unit tests, build with
`ADDIN_BASE_URL=https://<owner>.github.io/<repo>/`, deploy. (For a custom domain set the repository variable
`ADDIN_BASE_URL`.) Give users the site's URL: its start page (`site/index.html`) is the installer.

**How end users install:** the start page shows a one-line command, generated at build time from
`ADDIN_BASE_URL` (`endUserCommands` in `webpack.config.js`), to paste into Windows+R. It downloads the manifest
to `%APPDATA%\TidyCheck.xml` and registers it under `HKCU\Software\Microsoft\Office\16.0\WEF\Developer`
(value `TidyCheck`), which Word reads at startup: no admin rights, network share or Trust Center needed. The
value must be a local path (Word ignores an https URL there), and the Run box takes at most 259 characters,
counted after it expands `%VARIABLES%`. So the commands write `!APPDATA!`, which only `cmd /v` expands, and
their length doesn't depend on the user name; the build drops the custom success message for a longer
`ADDIN_BASE_URL` and fails if the command still doesn't fit. The English and Italian pages each have their own commands, which print their messages in that
language (`COMMAND_TEXTS`). When built in GitHub Actions the page links to INSTALL.md on GitHub; local builds
leave the link out.

**Elsewhere:** `ADDIN_BASE_URL=https://example.org/tidycheck/ npm run build` and upload `dist/`.
The build rewrites every `https://localhost:3000/` URL in `manifest.xml` to that address.

**Updating:** code changes reach users automatically the next time Word starts (bundles have content hashes;
Word may cache for a while — users can clear `%LOCALAPPDATA%\Microsoft\Office\16.0\Wef\`). When
`manifest.xml` changes (name, ribbon, permissions, icons URLs), bump `<Version>` in `manifest.xml` and
`version` in `package.json`, deploy, and ask users to run the install command again (or, with the shared
folder, to download the manifest again).

## Configuration file

Settings → Export writes JSON like this (Import accepts the same format, validates every value and ignores
unknown keys):

```json
{
  "format": "tidycheck-config",
  "version": 1,
  "conventions": { "captionStyle": "builtin:Caption", "figureLabels": ["Figure", "Fig."], "tableLabels": [] },
  "rules": {
    "empty-paragraphs": { "enabled": true, "severity": "info", "options": { "maxConsecutive": 1 } }
  },
  "autoRecheck": false
}
```

Style references are language independent: `builtin:Heading1` matches *Heading 1*, *Überschrift 1*,
*Titre 1*…; custom styles are referenced by name.

## Privacy

Everything runs inside Word's task pane on the user's computer. The add-in makes no network requests of its
own (it only loads its files and Office.js); document content is never sent anywhere.
