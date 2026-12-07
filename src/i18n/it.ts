/**
 * Italian texts. Same shape as en.ts (checked by TypeScript). Word commands and styles are named as in
 * Italian Word: Titolo 1, Didascalia, Riferimenti › Inserisci didascalia, Anteponi interruzione...
 */
import type { Alignment, Severity } from "../core/types";
import type { Dict } from "./en";
import type { RuleText } from "./types";

type Side = "above" | "below" | "either";
type Toggle = "bold" | "italic" | "underline" | "strike" | "caps" | "smallCaps";
type Pagination = "pageBreakBefore" | "keepNext" | "keepLines";
type Kind = "figure" | "table";

const NUM = new Intl.NumberFormat("it-IT", { maximumFractionDigits: 3, useGrouping: false });
const NUM1 = new Intl.NumberFormat("it-IT", { minimumFractionDigits: 1, maximumFractionDigits: 1 });
/** Decimal comma: 1,5 righe, 0,63 cm. */
const n = (x: number) => NUM.format(x);

const ALIGNED: Record<Alignment, string> = {
  left: "allineato a sinistra",
  center: "centrato",
  right: "allineato a destra",
  justify: "giustificato",
  distribute: "distribuito",
  other: "allineato in altro modo",
};
const ALIGN: Record<Alignment, string> = {
  left: "a sinistra",
  center: "centrato",
  right: "a destra",
  justify: "giustificato",
  distribute: "distribuito",
  other: "altro",
};
const TOGGLE: Record<Toggle, string> = {
  bold: "grassetto",
  italic: "corsivo",
  underline: "sottolineato",
  strike: "barrato",
  caps: "tutto maiuscole",
  smallCaps: "maiuscoletto",
};
const PAGINATION: Record<Pagination, string> = {
  pageBreakBefore: "“Anteponi interruzione”",
  keepNext: "“Mantieni con il successivo”",
  keepLines: "“Mantieni insieme le righe”",
};
/** Word's highlight colours (w:highlight values). */
const HIGHLIGHT: Record<string, string> = {
  yellow: "giallo",
  green: "verde",
  cyan: "turchese",
  magenta: "rosa",
  blue: "blu",
  red: "rosso",
  darkBlue: "blu scuro",
  darkCyan: "verde acqua",
  darkGreen: "verde scuro",
  darkMagenta: "viola",
  darkRed: "rosso scuro",
  darkYellow: "giallo scuro",
  darkGray: "grigio scuro",
  lightGray: "grigio chiaro",
  black: "nero",
  white: "bianco",
};
const SEVERITY_COUNT: Record<Severity, [string, string]> = {
  error: ["errore", "errori"],
  warning: ["avviso", "avvisi"],
  info: ["info", "info"],
};

const cap = (s: string) => s[0].toUpperCase() + s.slice(1);
const sideWord = (p: Side) => (p === "above" ? "sopra" : "sotto");
const opposite = (p: Side) => (p === "below" ? "sopra" : "sotto");
/** "sotto la figura", "accanto alla tabella" (both nouns are feminine). */
const near = (p: Side, noun: string) =>
  p === "either" ? `accanto alla ${noun}` : `${sideWord(p)} la ${noun}`;
const noun = (k: Kind) => (k === "figure" ? "figure" : "tabelle");
const yesNo = (b: boolean) => (b ? "sì" : "no");

const CHECK_TABLES = { label: "Controlla anche il testo nelle tabelle" };
const SPACING = { label: "Controlla spaziatura e rientri" };
const POSITIONS = { below: "Sotto", above: "Sopra", either: "Sopra o sotto" };

const rules: Dict["rules"] = {
  "heading-skipped-level": {
    name: "Livello di titolo saltato",
    description:
      "Un titolo scende di più di un livello alla volta (ad es. Titolo 1 seguito da Titolo 3). Risalire di livello va bene.",
  },
  "heading-first-level": {
    name: "Livello del primo titolo",
    description:
      "Il primo titolo del documento non è del livello principale impostato (di solito Titolo 1).",
    options: {
      topLevel: {
        label: "Livello principale dei titoli",
        help: "Livello che deve avere il primo titolo del documento (1 = Titolo 1).",
      },
    },
  },
  "heading-empty": {
    name: "Titolo vuoto",
    description:
      "Un paragrafo usa uno stile di titolo ma non contiene testo. Compare come voce vuota nel sommario.",
  },
  "heading-fake": {
    name: "Falso titolo",
    description:
      "Un paragrafo breve in uno stile del corpo del testo è in grassetto o ingrandito e sembra un titolo, ma non lo è (non comparirà nel sommario).",
    options: {
      maxWords: {
        label: "Numero massimo di parole",
        help: "I paragrafi più lunghi non vengono mai segnalati.",
      },
      maxChars: { label: "Numero massimo di caratteri" },
      detectBold: { label: "Segnala i paragrafi interamente in grassetto" },
      detectEnlarged: { label: "Segnala i paragrafi con testo ingrandito" },
      minSizeIncreasePt: { label: "Ingrandito = almeno questi punti in più del corpo del testo" },
      skipSentences: {
        label: "Ignora i paragrafi che terminano con . , ; o :",
        help: "I titoli raramente terminano con la punteggiatura; le frasi introduttive spesso terminano con i due punti.",
      },
      checkTables: CHECK_TABLES,
      ignoreBeforeFirstHeading: {
        label: "Ignora tutto ciò che precede il primo vero titolo (frontespizio)",
      },
    },
  },
  "heading-direct-formatting": {
    name: "Titolo con formattazione diretta",
    description:
      "Un titolo ha una formattazione applicata sopra il suo stile (carattere, dimensione, colore, allineamento, spaziatura...). Modifica invece lo stile del titolo, così tutti i titoli restano uniformi.",
    options: {
      allowPartialEmphasis: {
        label: "Consenti grassetto/corsivo su una parte del titolo",
        help: "Ad es. il nome di una specie in corsivo. L’enfasi sull’intero titolo viene comunque segnalata.",
      },
      checkSpacing: SPACING,
      checkPagination: { label: "Controlla interruzione di pagina e “Mantieni con il successivo”" },
    },
  },
  "caption-missing": {
    name: "Didascalia mancante",
    description:
      "Una figura o una tabella non ha una didascalia subito accanto (o la didascalia è dal lato sbagliato). Per le immagini non in linea con il testo si controllano i paragrafi attorno a quello a cui sono ancorate.",
    options: {
      checkFigures: { label: "Controlla le figure" },
      figurePosition: { label: "Le didascalie delle figure vanno", choices: POSITIONS },
      checkTables: { label: "Controlla le tabelle" },
      tablePosition: { label: "Le didascalie delle tabelle vanno", choices: POSITIONS },
      maxGap: { label: "Paragrafi vuoti consentiti tra oggetto e didascalia" },
      ignoreSingleCellTables: { label: "Ignora le tabelle con una sola cella (riquadri)" },
      ignoreEquationTables: {
        label: "Ignora le tabelle di una riga che contengono equazioni",
        help: "Tabelle usate spesso per impaginare un’equazione e il suo numero.",
      },
    },
  },
  "caption-style": {
    name: "Stile della didascalia",
    description:
      "Una didascalia (“Figura 3: …”) non usa lo stile impostato in Convenzioni del documento, quindi non avrà l’aspetto delle altre e non comparirà nell’indice delle figure.",
  },
  "caption-direct-formatting": {
    name: "Didascalia con formattazione diretta",
    description:
      "Una didascalia ha una formattazione applicata sopra il suo stile (carattere, dimensione, colore, corsivo, allineamento, spaziatura). Modifica invece lo stile della didascalia.",
    options: {
      allowPartialEmphasis: {
        label: "Consenti grassetto/corsivo su una parte della didascalia",
        help: "Ad es. un’etichetta in grassetto o il nome di una specie in corsivo.",
      },
      checkSpacing: SPACING,
      checkPagination: {
        label: "Controlla “Mantieni con il successivo” e interruzione di pagina",
        help: "Disattivato per impostazione predefinita: “Mantieni con il successivo” viene spesso impostato di proposito sulle didascalie sopra le tabelle.",
      },
    },
  },
  "caption-manual-number": {
    name: "Numero di didascalia scritto a mano",
    description:
      "Il numero di una didascalia è stato digitato a mano invece di essere inserito con Riferimenti › Inserisci didascalia (un campo SEQ). Non si aggiorna quando si aggiungono, spostano o eliminano figure o tabelle, e i riferimenti incrociati non possono puntarvi.",
  },
  "caption-mixed-labels": {
    name: "Etichette delle didascalie miste",
    description:
      "Didascalie dello stesso tipo usano etichette diverse (ad es. “Figura” e “Fig.”) o sequenze di numerazione diverse. Le etichette accettate si impostano in Convenzioni del documento; se non ce ne sono, vale l’etichetta più usata.",
    options: {
      checkSequences: { label: "Controlla anche le sequenze di numerazione (nomi dei campi SEQ)" },
    },
  },
  "style-not-allowed": {
    name: "Stile non consentito",
    description:
      "Un paragrafo usa uno stile che non è nel tuo elenco di stili consentiti (ad es. stili incollati da altri documenti).",
    options: {
      allowedStyles: {
        label: "Stili di paragrafo consentiti",
        help: "Seleziona gli stili che si possono usare. Quelli contrassegnati “in uso” compaiono in questo documento.",
      },
      ignoreEmpty: { label: "Ignora i paragrafi vuoti" },
      ignoreTables: { label: "Ignora il testo nelle tabelle" },
    },
  },
  "body-direct-formatting": {
    name: "Formattazione diretta nel corpo del testo",
    description:
      "Il corpo del testo ha una formattazione applicata a mano che si sovrappone al suo stile di paragrafo (carattere, dimensione, colore, interlinea, rientri...). Grassetto o corsivo su poche parole sono consentiti per impostazione predefinita.",
    options: {
      ignoreEmphasis: { label: "Consenti grassetto/corsivo/sottolineato su poche parole" },
      emphasisMaxWords: {
        label: "“Poche parole” = al massimo",
        help: "I passaggi più lunghi in grassetto, corsivo o sottolineato vengono segnalati.",
      },
      checkFonts: { label: "Controlla tipo e dimensione del carattere" },
      checkColors: { label: "Controlla colore del carattere e sfondo" },
      checkHighlight: { label: "Controlla l’evidenziazione" },
      checkAlignment: { label: "Controlla l’allineamento" },
      checkSpacing: { label: "Controlla spaziatura prima/dopo e interlinea" },
      checkIndents: { label: "Controlla i rientri (non sugli elementi di elenco)" },
      ignoreSuperSubscript: { label: "Consenti apice/pedice" },
      checkTables: CHECK_TABLES,
    },
  },
  "body-alignment": {
    name: "Allineamento del corpo del testo",
    description:
      "Il corpo del testo non è allineato come richiesto (giustificato per impostazione predefinita). Quando la causa è lo stile di paragrafo, viene segnalato un solo problema per lo stile: cambia lì l’allineamento.",
    options: {
      alignment: {
        label: "Allineamento del corpo del testo",
        choices: {
          justify: "Giustificato",
          left: "A sinistra",
          center: "Centrato",
          right: "A destra",
        },
      },
      ignoreTitlePage: {
        label: "Ignora il frontespizio",
        help: "Il testo prima del primo titolo non viene controllato.",
      },
      checkListItems: { label: "Controlla anche gli elementi di elenco" },
      checkTables: CHECK_TABLES,
    },
  },
  "empty-paragraphs": {
    name: "Paragrafi vuoti come spaziatura",
    description:
      "Più paragrafi vuoti di seguito sono usati per creare spazio. Usa invece “Spaziatura prima/dopo” o un’interruzione di pagina, così l’impaginazione non si sposta quando il testo cambia.",
    options: {
      maxConsecutive: {
        label: "Paragrafi vuoti consentiti di seguito",
        help: "Se ce ne sono di più di seguito vengono segnalati (0 = segnala ogni paragrafo vuoto).",
      },
    },
  },
  "double-spaces": {
    name: "Doppi spazi",
    description:
      "Due o più spazi di seguito, ad esempio due spazi dopo il punto, o spazi usati per rientrare o allineare il testo. Per correggerli tutti insieme usa Trova e sostituisci (Ctrl+H): sostituisci due spazi con uno e ripeti finché non ne trova più. Il testo prodotto dai campi (citazioni, bibliografia, sommario) non viene controllato.",
    options: {
      checkLeading: {
        label: "Segnala gli spazi all’inizio di un paragrafo",
        help: "Spazi digitati per rientrare o centrare un paragrafo.",
      },
      ignoreCode: { label: "Ignora il testo in un font a spaziatura fissa (codice)" },
      checkTables: CHECK_TABLES,
    },
  },
  "page-break-before-heading": {
    name: "Interruzione di pagina manuale prima di un titolo",
    description:
      "Un titolo viene portato su una nuova pagina con un’interruzione di pagina manuale (Ctrl+Invio). Attiva invece “Anteponi interruzione” nello stile del titolo, così ogni capitolo inizia automaticamente su una nuova pagina.",
    options: {
      maxLevel: {
        label: "Controlla i titoli fino al livello",
        help: "1 = solo Titolo 1 (capitoli).",
      },
    },
  },
};

const ruleName = (id: string) => (rules as Record<string, RuleText>)[id]?.name ?? id;

export const it: Dict = {
  langName: "Italiano",

  categories: {
    headings: "Titoli",
    captions: "Figure, tabelle e didascalie",
    styles: "Stili e formattazione",
  },

  severity: { error: "Errore", warning: "Avviso", info: "Info" },

  conventions: {
    captionStyle: {
      label: "Stile delle didascalie",
      help: "Stile di paragrafo che devono usare le didascalie. Sono accettati anche gli stili basati su di esso.",
    },
    figureLabels: {
      label: "Etichette delle didascalie di figura",
      help: "Separate da virgole; la prima è quella preferita, ad es. “Figura”. Lascia vuoto per accettare l’etichetta più usata nel documento.",
    },
    tableLabels: {
      label: "Etichette delle didascalie di tabella",
      help: "Separate da virgole, ad es. “Tabella”. Lascia vuoto per accettare l’etichetta più usata nel documento.",
    },
  },

  rules,

  ui: {
    tabIssues: "Problemi",
    tabSettings: "Impostazioni",
    dedication: "per Agnese con ❤️",

    runCheck: "Avvia controllo",
    runAgain: "Ricontrolla",
    checking: "Controllo in corso…",
    resultMeta: (p) =>
      `${p.paragraphs} paragrafi · ${NUM1.format(p.seconds)} s${p.auto ? " · automatico" : ""}`,
    dismiss: "Chiudi",
    filterBySeverity: "Filtra per gravità",
    severityCount: (sev, count) => `${count} ${SEVERITY_COUNT[sev][count === 1 ? 0 : 1]}`,
    ignoredCount: (count) => `${count} ${count === 1 ? "ignorato" : "ignorati"}`,
    skippedChecks: (count) =>
      count === 1
        ? "1 controllo è stato saltato perché non è stato possibile leggere l’XML del documento."
        : `${count} controlli sono stati saltati perché non è stato possibile leggere l’XML del documento.`,
    noProblems: "Nessun problema trovato.",
    noMatch: "Nessun problema corrisponde al filtro attuale.",
    showAll: "Mostra tutti",
    listHint: "Fai clic su un problema per selezionarlo nel documento.",
    issueCount: (count) => (count === 1 ? "1 problema" : `${count} problemi`),
    checkDone: (summary) => `Controllo completato: ${summary}.`,
    checkDoneNone: "Controllo completato: nessun problema trovato.",
    ignore: "Ignora questo problema",
    unignore: "Non ignorare più",
    ignoredTag: "Ignorato",
    issueIgnored: "Problema ignorato.",
    undo: "Annulla",
    showMore: (shown, rest) => `Mostra altri ${shown} su ${rest}`,
    unignoreAll: "Non ignorare più nessun problema",
    introBefore: "Fai clic su ",
    introAfter:
      " per cercare problemi di struttura e formattazione. Fai clic su un problema per raggiungerlo nel documento.",

    general: "Generali",
    language: "Lingua",
    languageAuto: (name) => `Automatica (${name})`,
    languageHint:
      "Automatica segue la lingua di Word. Salvata su questo computer, non nel documento.",
    autoRecheck: "Ricontrolla automaticamente quando il documento cambia",
    autoRecheckUnavailable: "Non disponibile in questa versione di Word (serve Word API 1.6).",
    saving: "Salvataggio…",
    saveError: "Impossibile salvare le impostazioni nel documento.",
    savedInDocument: "Le impostazioni sono memorizzate in questo documento (salvate con il file).",
    documentConventions: "Convenzioni del documento",
    severityFor: (rule) => `Gravità per ${rule}`,
    options: "Opzioni",
    reuse: "Riusa questa configurazione",
    reuseHint: "Esporta le impostazioni in un file e importale in un altro documento.",
    export: "Esporta",
    copy: "Copia",
    importFile: "Importa file",
    hideText: "Nascondi testo",
    showText: "Mostra / incolla testo",
    configText: "Impostazioni attuali (JSON)",
    pasteLabel: "Impostazioni da importare",
    pastePlaceholder: "Incolla qui una configurazione…",
    importPasted: "Importa il testo incollato",
    imported: "Importata.",
    downloadHint:
      "Se non è partito nessun download, usa “Copia” e incolla il testo in un file chiamato tidycheck-config.json.",
    copied: "Configurazione copiata negli appunti.",
    copyFailed: "Copia non riuscita: seleziona il testo qui sotto e premi Ctrl+C.",
    resetDefaults: "Ripristina le impostazioni predefinite",
    resetConfirmTitle: "Ripristinare tutte le impostazioni?",
    resetConfirmBody:
      "Tutti i controlli, le gravità e le opzioni di questo documento tornano ai valori predefiniti. I problemi ignorati restano ignorati.",
    reset: "Ripristina",
    cancel: "Annulla",
    capabilities: (c) =>
      `Word: ${c.host} · funzioni opzionali: elenco degli stili ${yesNo(c.styles)}, id stabili dei paragrafi ${yesNo(c.ids)}, ` +
      `eventi di modifica ${yesNo(c.events)}, lettura rapida del file ${yesNo(c.file)}`,

    inUse: "in uso",
    styleListHint: "Avvia prima un controllo per vedere gli stili usati in questo documento.",
    addStylePlaceholder: "Aggiungi il nome di uno stile…",
    addStyleLabel: "Stile da aggiungere",
    add: "Aggiungi",
  },

  msg: {
    /* ---- engine, model, controller ---- */
    emptyParagraph: "(paragrafo vuoto)",
    ruleFailed: (p) => `La regola “${ruleName(p.ruleId)}” non è riuscita: ${p.error}`,
    xmlUnreadable: (p) =>
      `Non è stato possibile analizzare l’XML del documento (${p.error}). I controlli di formattazione sono stati saltati.`,
    xmlMissing:
      "L’XML del documento non era disponibile. I controlli di formattazione sono stati saltati.",
    xmlUnmatched: (p) =>
      `${p.unmatched} paragrafi su ${p.total} non corrispondono all’XML del documento; ricevono solo i controlli di base.`,
    wordTooOld: "Questa versione di Word è troppo vecchia per TidyCheck (serve Word API 1.3).",
    checkFailed: (p) => `Il controllo non è riuscito: ${p.error}`,
    configImported: "Configurazione importata e salvata in questo documento.",
    importNotJson: "Questo file non è un JSON valido.",
    importNotConfig: "Questo file non è una configurazione di TidyCheck.",
    navUnknownIssue: "Problema sconosciuto",
    navNotFound:
      "Questo paragrafo non si trova più: probabilmente è stato modificato o eliminato. Avvia di nuovo il controllo.",
    navMoved: (p) =>
      `Il documento è cambiato dopo il controllo: questo paragrafo si è spostato (dal n. ${p.from} al n. ${p.to}). Avvia di nuovo il controllo per aggiornare l’elenco.`,
    navEdited:
      "Questo paragrafo è stato modificato dopo il controllo. Avvia di nuovo il controllo per vedere se il problema è risolto.",
    navFailed: (p) => `Impossibile selezionare il paragrafo: ${p.error}`,

    /* ---- headings ---- */
    headingSkipped: (p) => {
      const missing =
        p.prev + 1 === p.level - 1
          ? `manca il livello ${p.prev + 1}`
          : `mancano i livelli ${p.prev + 1}–${p.level - 1}`;
      return `Titolo ${p.level} subito dopo Titolo ${p.prev}: ${missing}.`;
    },
    headingFirstLevel: (p) =>
      `Il primo titolo è Titolo ${p.level}, ma il documento dovrebbe iniziare con Titolo ${p.top}.`,
    headingEmpty: (p) =>
      `Titolo ${p.level} vuoto (stile “${p.style}”). Eliminalo o scrivi il testo del titolo.`,
    headingFake: (p) =>
      `Sembra un titolo (${p.looks.join(", ")}) ma usa lo stile “${p.style}”. Applica uno stile Titolo perché compaia nel sommario.`,
    looksBold: "grassetto",
    looksSize: (p) => `${n(p.pt)} pt`,
    pageBreakBeforeHeading: (p) =>
      `Interruzione di pagina manuale prima di questo Titolo ${p.level}. Usa invece “Anteponi interruzione” nello stile del titolo.`,

    /* ---- captions ---- */
    captionManualNumber: (p) =>
      `“${p.label} ${p.number}”: il numero è stato digitato a mano. Reinserisci la didascalia con Riferimenti › Inserisci didascalia, così si aggiorna automaticamente.`,
    captionFloatingMissing:
      "Immagine non in linea con il testo senza una didascalia vicina (controllati i paragrafi attorno al punto di ancoraggio).",
    captionFigureMissing: (p: { pos: Side }) =>
      `Manca la didascalia ${near(p.pos, "figura")}. Aggiungila con Riferimenti › Inserisci didascalia.`,
    captionFigureWrongSide: (p: { pos: Side }) =>
      `La didascalia è ${opposite(p.pos)} questa figura; le didascalie delle figure vanno ${sideWord(p.pos)}.`,
    captionTableMissing: (p: { pos: Side; figure: boolean }) =>
      `Manca la didascalia ${near(p.pos, p.figure ? "figura (impaginata in una tabella)" : "tabella")}. Aggiungila con Riferimenti › Inserisci didascalia.`,
    captionTableWrongSide: (p: { pos: Side; figure: boolean }) =>
      `La didascalia è ${opposite(p.pos)} questa ${p.figure ? "figura" : "tabella"}; le didascalie vanno ${sideWord(p.pos)}.`,
    captionLabelDiffers: (p: { label: string; preferred: string; kind: Kind }) =>
      `L’etichetta “${p.label}” è diversa da “${p.preferred}”, usata per le ${noun(p.kind)}.`,
    captionSequenceDiffers: (p: { id: string; main: string; kind: Kind }) =>
      `Numerata con la sequenza “${p.id}”, mentre le altre didascalie delle ${noun(p.kind)} usano “${p.main}”: Word le numera separatamente.`,
    captionWrongStyle: (p) => `La didascalia usa lo stile “${p.style}” invece di “${p.want}”.`,
    snippetPicture: (p) => `[Immagine] ${p.where}`,
    snippetAfter: (p) => `dopo “${p.text}”`,
    snippetDocStart: "all’inizio del documento",
    snippetTable: (p) => `[Tabella] “${p.text}”`,

    /* ---- styles and formatting ---- */
    styleNotAllowed: (p) => `Lo stile “${p.style}” non è nell’elenco degli stili consentiti.`,
    bodyDirectFormatting: (p) =>
      `La formattazione diretta si sovrappone a “${p.style}”: ${p.diffs.join("; ")}.`,
    styleOverride: (p) =>
      `Formattazione diretta sopra lo stile “${p.style}”: ${p.diffs.join("; ")}.`,
    alignmentDirect: (p) =>
      `${cap(ALIGNED[p.actual])} con formattazione diretta invece che ${ALIGNED[p.want]}. ` +
      (p.styleAlignment === p.want
        ? `Il suo stile “${p.style}” è ${ALIGNED[p.want]}: cancella la formattazione diretta (Ctrl+Q).`
        : `Il suo stile “${p.style}” è ${ALIGNED[p.styleAlignment]}.`),
    alignmentStyle: (p) =>
      `Lo stile “${p.style}” è ${ALIGNED[p.actual]}${p.inherited ? ` (ereditato da “${p.inherited}”)` : ""}, ` +
      `quindi i suoi paragrafi non sono ${ALIGNED[p.want]}. Cambia l’allineamento ${p.inherited ? `in “${p.inherited}”` : "nello stile"} (Modifica stile).`,
    snippetParagraphs: (p) => `${p.count} paragrafi, da “${p.text}”`,
    emptyParagraphs: (p) =>
      p.count === 1
        ? "1 paragrafo vuoto usato come spaziatura."
        : `${p.count} paragrafi vuoti di seguito usati come spaziatura.`,
    snippetEmptyBefore: (p) => `(vuoto) prima di “${p.text}”`,
    snippetEmptyAtEnd: "(vuoto) alla fine del documento",
    doubleSpace:
      "Due o più spazi di seguito. Elimina lo spazio in più; per allineare il testo usa una tabulazione.",
    leadingSpaces:
      "Il paragrafo inizia con degli spazi. Per rientrarlo o centrarlo usa il rientro o l’allineamento del paragrafo.",
    snippetDoubleSpaces: (p) => `${n(p.count)} volte in questo paragrafo, la prima: ${p.text}`,

    /* ---- direct formatting differences ---- */
    fmtAlignment: (p) => `allineamento ${ALIGN[p.value]} (stile: ${ALIGN[p.style]})`,
    fmtIndent: (p) =>
      `rientro ${p.side === "left" ? "sinistro" : "destro"} ${n(p.value)} cm (stile: ${n(p.style)} cm)`,
    fmtFirstLineIndent: (p) => `rientro ${p.hanging ? "sporgente" : "prima riga"} ${n(p.value)} cm`,
    fmtSpace: (p) =>
      `spaziatura ${p.side === "before" ? "prima" : "dopo"} ${n(p.value)} pt (stile: ${n(p.style)} pt)`,
    fmtLineSpacing: (p) => `interlinea ${p.value} (stile: ${p.style})`,
    lineSpacingLines: (p) =>
      p.lines === 1 ? "singola" : p.lines === 2 ? "doppia" : `${n(p.lines)} righe`,
    lineSpacingFixed: (p) => `${p.exact ? "esatta" : "minima"} ${n(p.pt)} pt`,
    fmtPagination: (p: { prop: Pagination; on: boolean }) =>
      `${PAGINATION[p.prop]} ${p.on ? "attivato" : "disattivato"}`,
    fmtShading: "sfondo del paragrafo",
    fmtBorders: "bordi del paragrafo",
    fmtFont: (p) => `carattere “${p.value}” (stile: “${p.style}”)`,
    fmtSize: (p) => `dimensione carattere ${n(p.value)} pt (stile: ${n(p.style)} pt)`,
    fmtColorAuto: "colore carattere automatico",
    fmtColor: (p) => `colore carattere #${p.value}`,
    fmtHighlightRemoved: "evidenziazione rimossa",
    fmtHighlight: (p) => `evidenziazione (${HIGHLIGHT[p.value] ?? p.value})`,
    fmtToggle: (p: { prop: Toggle; on: boolean }) =>
      p.on ? TOGGLE[p.prop] : `${TOGGLE[p.prop]} rimosso`,
    fmtCharSpacing: (p) => `spaziatura caratteri ${n(p.value)} pt`,
    fmtVertAlign: (p) =>
      ({ superscript: "apice", subscript: "pedice", baseline: "normale" })[p.value],
    fmtWords: (p) => `${p.label} (${p.words === 1 ? "1 parola" : `${p.words} parole`})`,
  },
};
