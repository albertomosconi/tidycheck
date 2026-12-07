#!/usr/bin/env node
/**
 * Generates the test documents in test/docs/:
 *   clean.docx       - well-formed thesis excerpt, must produce zero issues with the default config
 *   headings.docx    - triggers the heading rules
 *   captions.docx    - triggers the figure/table/caption rules
 *   styles.docx      - triggers the style/formatting rules
 *   long-thesis.docx - 150+ pages for performance, with a few known issues
 *
 * Usage: node scripts/make-test-docs.mjs [outDir]
 *        node scripts/make-test-docs.mjs --heavy [outDir]   heavy-thesis.docx: the long thesis with 36 large,
 *                                                         poorly compressible photos (~75 MB; default outDir .e2e/docs)
 */
import fs from "node:fs";
import path from "node:path";
import zlib from "node:zlib";
import JSZip from "jszip";
import {
  AlignmentType,
  Document,
  HeadingLevel,
  HorizontalPositionAlign,
  HorizontalPositionRelativeFrom,
  ImageRun,
  LevelFormat,
  Packer,
  PageBreak,
  Paragraph,
  SimpleField,
  Table,
  TableCell,
  TableRow,
  TextRun,
  TextWrappingType,
  VerticalPositionRelativeFrom,
  WidthType,
} from "docx";

const HEAVY = process.argv.includes("--heavy");
const OUT = path.resolve(process.argv.slice(2).find((a) => !a.startsWith("--")) ?? (HEAVY ? ".e2e/docs" : "test/docs"));
fs.mkdirSync(OUT, { recursive: true });

/* ------------------------------------------------------------------ PNG */

function crc32(buf) {
  return zlib.crc32(buf) >>> 0;
}
function chunk(type, data) {
  const len = Buffer.alloc(4);
  len.writeUInt32BE(data.length);
  const td = Buffer.concat([Buffer.from(type, "ascii"), data]);
  const crc = Buffer.alloc(4);
  crc.writeUInt32BE(crc32(td));
  return Buffer.concat([len, td, crc]);
}
/** Deterministic "photo": smooth colour field plus strong per-pixel noise, so it compresses like a real photo. */
function makePhoto(w, h, seed) {
  let x = (seed * 0x9e3779b1) | 1;
  const rnd = () => {
    x ^= x << 13;
    x ^= x >>> 17;
    x ^= x << 5;
    return (x >>> 0) / 4294967296;
  };
  const raw = Buffer.alloc((w * 3 + 1) * h);
  for (let y = 0; y < h; y++) {
    raw[y * (w * 3 + 1)] = 0;
    for (let i = 0; i < w; i++) {
      const o = y * (w * 3 + 1) + 1 + i * 3;
      const base = [120 + 100 * Math.sin((i + seed * 37) / 90), 110 + 90 * Math.cos((y + seed * 11) / 70), 140];
      for (let c = 0; c < 3; c++) raw[o + c] = Math.max(0, Math.min(255, base[c] + (rnd() - 0.5) * 90));
    }
  }
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(w, 0);
  ihdr.writeUInt32BE(h, 4);
  ihdr[8] = 8;
  ihdr[9] = 2;
  return Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk("IHDR", ihdr),
    chunk("IDAT", zlib.deflateSync(raw, { level: 6 })),
    chunk("IEND", Buffer.alloc(0)),
  ]);
}

/** Deterministic RGB PNG: a gradient "chart" with some noise (noise makes it less compressible). */
function makePng(w, h, seed = 1, noise = 0.15) {
  let s = seed * 2654435761;
  const rnd = () => ((s = (s * 1103515245 + 12345) >>> 0) / 4294967296);
  const raw = Buffer.alloc((w * 3 + 1) * h);
  for (let y = 0; y < h; y++) {
    raw[y * (w * 3 + 1)] = 0;
    for (let x = 0; x < w; x++) {
      const o = y * (w * 3 + 1) + 1 + x * 3;
      const bar = Math.floor(x / (w / 8));
      const barH = h * (0.2 + 0.7 * ((Math.sin(bar * 1.7 + seed) + 1) / 2));
      const inBar = h - y < barH && x % Math.floor(w / 8) > 4;
      const base = inBar ? [40 + ((seed * 50) % 160), 90, 180] : [245, 245, 248];
      for (let c = 0; c < 3; c++) {
        const n = (rnd() - 0.5) * 255 * noise;
        raw[o + c] = Math.max(0, Math.min(255, base[c] + n));
      }
    }
  }
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(w, 0);
  ihdr.writeUInt32BE(h, 4);
  ihdr[8] = 8;
  ihdr[9] = 2;
  return Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk("IHDR", ihdr),
    chunk("IDAT", zlib.deflateSync(raw, { level: 9 })),
    chunk("IEND", Buffer.alloc(0)),
  ]);
}

/* ----------------------------------------------------------------- text */

const WORDS = (
  "the model results analysis method data sample approach significant observed proposed framework study " +
  "experimental measurement performance structure behaviour process theory evaluation parameter variation " +
  "distribution response effect comparison literature system design boundary condition simulation estimate " +
  "consistent relevant previous further current method values range domain accuracy robust validation"
).split(" ");
let textSeed = 7;
function rnd() {
  textSeed = (textSeed * 1103515245 + 12345) >>> 0;
  return textSeed / 4294967296;
}
function sentence(n = 12 + Math.floor(rnd() * 10)) {
  const w = Array.from({ length: n }, () => WORDS[Math.floor(rnd() * WORDS.length)]);
  w[0] = w[0][0].toUpperCase() + w[0].slice(1);
  return w.join(" ") + ".";
}
function para(sentences = 4 + Math.floor(rnd() * 4)) {
  return Array.from({ length: sentences }, () => sentence()).join(" ");
}

/* ------------------------------------------------------------ builders */

function makeStyles({ chapterPageBreak = false } = {}) {
  return {
  default: {
    document: { run: { font: "Calibri", size: 22 }, paragraph: { spacing: { after: 160, line: 276 } } },
    title: { run: { font: "Calibri Light", size: 56 } },
    heading1: {
      run: { font: "Calibri Light", size: 32, bold: true, color: "1F3864" },
      paragraph: { spacing: { before: 360, after: 240 }, keepNext: true, outlineLevel: 0, pageBreakBefore: chapterPageBreak },
    },
    heading2: {
      run: { font: "Calibri Light", size: 26, bold: true, color: "2F5496" },
      paragraph: { spacing: { before: 240, after: 120 }, keepNext: true, outlineLevel: 1 },
    },
    heading3: {
      run: { size: 24, bold: true, color: "1F3763" },
      paragraph: { spacing: { before: 200, after: 80 }, keepNext: true, outlineLevel: 2 },
    },
    listParagraph: { paragraph: { indent: { left: 720 } } },
  },
  paragraphStyles: [
    {
      id: "Caption",
      name: "caption",
      basedOn: "Normal",
      next: "Normal",
      quickFormat: true,
      run: { italics: true, size: 18, color: "44546A" },
      paragraph: { spacing: { after: 200 } },
    },
    {
      id: "ChapterHeading",
      name: "Chapter Heading",
      basedOn: "Heading1",
      next: "Normal",
      quickFormat: true,
      paragraph: { pageBreakBefore: true },
    },
    {
      id: "MyBody",
      name: "My Body Text",
      basedOn: "Normal",
      next: "MyBody",
      quickFormat: true,
      run: { font: "Georgia" },
    },
  ],
  };
}
const CUSTOM_STYLE_IDS = ["ChapterHeading", "MyBody"];

const NUMBERING = {
  config: [
    {
      reference: "bullets",
      levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }],
    },
  ],
};

const HL = [null, HeadingLevel.HEADING_1, HeadingLevel.HEADING_2, HeadingLevel.HEADING_3, HeadingLevel.HEADING_4];

const H = (level, text, run = {}, para = {}) =>
  new Paragraph({ heading: HL[level], children: text === "" ? [] : [new TextRun({ text, ...run })], ...para });
const P = (text, run = {}, para = {}) => new Paragraph({ children: [new TextRun({ text, ...run })], ...para });
const Runs = (runs, para = {}) => new Paragraph({ children: runs.map((r) => (typeof r === "string" ? new TextRun(r) : new TextRun(r))), ...para });
const Empty = () => new Paragraph({});
const Bullet = (text) => new Paragraph({ style: "ListParagraph", numbering: { reference: "bullets", level: 0 }, children: [new TextRun(text)] });
const PageBreakPara = () => new Paragraph({ children: [new PageBreak()] });

let imageSeed = 1;
function Figure({ floating = false, w = 420, h = 260, img } = {}) {
  const data = img ?? makePng(160, 100, imageSeed++, 0.1);
  const opts = { type: "png", data, transformation: { width: w, height: h } };
  if (floating) {
    opts.floating = {
      horizontalPosition: { relative: HorizontalPositionRelativeFrom.COLUMN, align: HorizontalPositionAlign.CENTER },
      verticalPosition: { relative: VerticalPositionRelativeFrom.PARAGRAPH, offset: 0 },
      wrap: { type: TextWrappingType.TOP_AND_BOTTOM },
    };
  }
  return new Paragraph({ alignment: AlignmentType.CENTER, keepNext: true, children: [new ImageRun(opts)] });
}

/** Marker replaced by a real complex field (fldChar/instrText) with a cached result in postProcess(). */
const seqRun = (id, n) => new TextRun(`[[SEQ:${id}:${n}]]`);

function Caption(label, seqId, n, text, { style = "Caption", run = {}, para = {}, simple = false } = {}) {
  const children = [new TextRun({ text: `${label} `, ...run })];
  children.push(simple ? new SimpleField(`SEQ ${seqId} \\* ARABIC`, String(n)) : seqRun(seqId, n));
  children.push(new TextRun({ text: `: ${text}`, ...run }));
  return new Paragraph({ style, children, ...para });
}
const ManualCaption = (text, style = "Caption", run = {}) => new Paragraph({ style, children: [new TextRun({ text, ...run })] });

function DataTable(rows = 4, cols = 3, seed = 1) {
  const r = [];
  for (let i = 0; i < rows; i++) {
    const cells = [];
    for (let j = 0; j < cols; j++) {
      const text = i === 0 ? `Column ${j + 1}` : (((i * 7 + j * 13 + seed * 3) % 97) / 10).toFixed(1);
      cells.push(new TableCell({ children: [new Paragraph({ children: [new TextRun({ text, bold: i === 0 })] })] }));
    }
    r.push(new TableRow({ children: cells }));
  }
  return new Table({ width: { size: 100, type: WidthType.PERCENTAGE }, rows: r });
}

/* ------------------------------------------------------- post-process */

const BS = String.fromCharCode(92);
function complexField(code, result, rPr = "") {
  return (
    `<w:r>${rPr}<w:fldChar w:fldCharType="begin"/></w:r>` +
    `<w:r>${rPr}<w:instrText xml:space="preserve"> ${code} </w:instrText></w:r>` +
    `<w:r>${rPr}<w:fldChar w:fldCharType="separate"/></w:r>` +
    `<w:r>${rPr}<w:t>${result}</w:t></w:r>` +
    `<w:r>${rPr}<w:fldChar w:fldCharType="end"/></w:r>`
  );
}

async function save(name, doc) {
  const buf = await Packer.toBuffer(doc);
  const zip = await JSZip.loadAsync(buf);
  let xml = await zip.file("word/document.xml").async("string");
  xml = xml.replace(
    /<w:r>(<w:rPr>(?:(?!<\/w:rPr>).)*<\/w:rPr>)?<w:t xml:space="preserve">\[\[SEQ:([^:]+):(\d+)\]\]<\/w:t><\/w:r>/g,
    (_, rPr, id, n) => complexField(`SEQ ${id} ${BS}* ARABIC`, n, rPr ?? "")
  );
  // docx marks fields dirty, which makes Word offer to update them on open; we provide cached results instead.
  xml = xml.replace(/ w:dirty="true"/g, "");
  zip.file("word/document.xml", xml);
  let styles = await zip.file("word/styles.xml").async("string");
  for (const id of CUSTOM_STYLE_IDS) styles = styles.replace(`w:styleId="${id}"`, `w:customStyle="1" w:styleId="${id}"`);
  // Body text is justified, as most thesis templates require (and body-alignment expects by default).
  const normal = /(<w:style w:type="paragraph" w:styleId="Normal"[^>]*>(?:(?!<\/w:style>).)*?)<\/w:style>/;
  if (!normal.test(styles)) throw new Error("Normal style not found in styles.xml");
  styles = styles.replace(normal, `$1<w:pPr><w:jc w:val="both"/></w:pPr></w:style>`);
  zip.file("word/styles.xml", styles);
  const out = await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
  fs.writeFileSync(path.join(OUT, name), out);
  console.log(`wrote ${name} (${(out.length / 1024).toFixed(0)} KB)`);
}

function makeDoc(children, title, styleOpts = {}) {
  return new Document({
    creator: "TidyCheck test generator",
    title,
    styles: makeStyles(styleOpts),
    numbering: NUMBERING,
    sections: [{ children }],
  });
}

/* ------------------------------------------------------------ clean.docx */

function cleanChapter(n, figStart, tabStart) {
  const c = [];
  c.push(H(1, `Chapter ${n}: ${["Introduction", "Background", "Methods", "Results"][n - 1] ?? "More"}`));
  c.push(P(para()));
  c.push(Runs([sentence(), " ", { text: "Important", bold: true }, " ", sentence(), " ", { text: "et al.", italics: true }, " ", sentence()]));
  c.push(H(2, `${n}.1 Overview`));
  c.push(P(para()));
  c.push(Bullet(sentence(8)));
  c.push(Bullet(sentence(9)));
  c.push(P(para()));
  c.push(Figure());
  c.push(Caption("Figure", "Figure", figStart, sentence(7)));
  c.push(P(para()));
  c.push(H(3, `${n}.1.1 Details`));
  c.push(P(para()));
  c.push(Caption("Table", "Table", tabStart, sentence(6)));
  c.push(DataTable(4, 3, n));
  c.push(P(para()));
  c.push(H(2, `${n}.2 Discussion`));
  c.push(P(para()));
  c.push(Figure({ floating: true }));
  c.push(P(para()));
  c.push(Caption("Figure", "Figure", figStart + 1, sentence(6), { simple: true }));
  c.push(P(para()));
  return c;
}

async function clean() {
  const c = [new Paragraph({ style: "Title", children: [new TextRun("A Clean Thesis Excerpt")] }), P(para(2))];
  for (let i = 1; i <= 3; i++) c.push(...cleanChapter(i, i * 2 - 1, i));
  await save("clean.docx", makeDoc(c, "Clean"));
}

/* -------------------------------------------------------- headings.docx */

async function headings() {
  const c = [
    H(2, "Preface"), // heading-first-level (first heading is H2)
    P(para()),
    H(1, "Chapter 1 Introduction"),
    P(para()),
    H(3, "1.0.1 Skipped a level"), // heading-skipped-level (H1 -> H3)
    P(para()),
    H(2, "1.1 Fine again"),
    P(para()),
    H(2, ""), // heading-empty
    P(para()),
    P("Results of the pilot study", { bold: true }), // heading-fake (bold)
    P(para()),
    P("Methodology Overview", { size: 32 }), // heading-fake (enlarged 16 pt) + body direct formatting (size)
    P(para()),
    P("This bold line ends with a period.", { bold: true }), // not fake (sentence) - but bold span 7 words is allowed
    P(para()),
    H(1, "Chapter 2 Formatted heading", { color: "FF0000" }), // heading-direct-formatting (color)
    P(para()),
    H(2, "2.1 Centered heading", {}, { alignment: AlignmentType.CENTER }), // heading-direct-formatting (alignment)
    P(para()),
    new Paragraph({ heading: HL[2], children: [new TextRun("2.3 Growth of "), new TextRun({ text: "E. coli", italics: true })] }),
    P(para()),
    H(4, "2.3.0.1 Deep skip"), // heading-skipped-level (H2 -> H4)
    P(para()),
  ];
  await save("headings.docx", makeDoc(c, "Headings"));
}

/* -------------------------------------------------------- captions.docx */

async function captions() {
  const c = [
    H(1, "Chapter 1 Figures and tables"),
    P(para()),
    Figure(),
    Caption("Figure", "Figure", 1, "A correct caption below the figure."),
    P(para()),
    Figure(), // caption-missing (no caption)
    P(para()),
    Caption("Figure", "Figure", 2, "Caption above the figure (wrong side)."),
    Figure(), // caption-missing (wrong side)
    P(para()),
    Caption("Table", "Table", 1, "A correct table caption above."),
    DataTable(3, 3, 1),
    P(para()),
    DataTable(3, 3, 2), // caption-missing (table without caption)
    P(para()),
    Figure(),
    Caption("Figure", "Figure", 3, "Caption in Normal style.", { style: "Normal" }), // caption-style
    P(para()),
    Figure(),
    Caption("Figure", "Figure", 4, "Caption with direct formatting.", { run: { bold: true, color: "C00000" } }), // caption-direct-formatting
    P(para()),
    Figure(),
    ManualCaption("Figure 5: Number typed by hand."), // caption-manual-number
    P(para()),
    Figure(),
    Caption("Fig.", "Figure", 6, "Abbreviated label."), // caption-mixed-labels (label)
    P(para()),
    Figure(),
    Caption("Figure", "Fig", 1, "Different SEQ identifier."), // caption-mixed-labels (sequence)
    P(para()),
    P(para()),
    P(para()),
    Figure({ floating: true }), // floating, no caption nearby -> caption-missing
    P(para()),
    P(para()),
    P(para()),
    Caption("Table", "Table", 2, "Caption with right alignment.", { para: { alignment: AlignmentType.RIGHT } }), // caption-direct-formatting
    DataTable(3, 2, 3),
    P(para()),
    P("Table 3 below summarises all of the parameter values that were used in the experiment and their sources."),
    DataTable(3, 2, 4), // has a sentence above, not a caption -> caption-missing
    P(para()),
  ];
  await save("captions.docx", makeDoc(c, "Captions"));
}

/* ---------------------------------------------------------- styles.docx */

async function styles() {
  const c = [
    H(1, "Chapter 1 Styles and formatting"),
    P(para()),
    new Paragraph({ style: "MyBody", children: [new TextRun(para())] }), // style-not-allowed
    P(para(), { font: "Arial" }), // body-direct-formatting (font)
    P(para(), { size: 28 }), // body-direct-formatting (size)
    P(para(), { color: "FF0000" }), // body-direct-formatting (color)
    P(para(), {}, { spacing: { line: 360 } }), // body-direct-formatting (line spacing)
    P(para(), {}, { indent: { left: 1440 } }), // body-direct-formatting (indent)
    Runs([sentence(), " ", { text: "a few bold words", bold: true }, " ", sentence()]), // allowed emphasis
    Runs([sentence(), " ", { text: para(2), bold: true }]), // body-direct-formatting (long bold span)
    P(para(), {}, { alignment: AlignmentType.CENTER }), // body-alignment + body-direct-formatting (alignment)
    Empty(),
    Empty(),
    Empty(), // empty-paragraphs (3 in a row)
    P(para()),
    Empty(), // single empty paragraph: allowed by default
    P(para()),
    P("The experiment ended.  The results were clear and the method worked."), // double-spaces
    Runs(["The samples were dried overnight. ", " Then they were weighed twice."]), // double-spaces (over two runs)
    P("Several sentences.  Each one is followed.  By two spaces."), // double-spaces (one issue, 2 places)
    P("Text pasted from a web page.\xa0 It has a no-break space before the space."), // double-spaces
    P("      This line was centered with spaces instead of alignment."), // double-spaces (at the start)
    P("This sentence has single spaces only and ends with two spaces.  "), // OK (trailing)
    PageBreakPara(),
    H(1, "Chapter 2 After a manual page break"), // page-break-before-heading
    P(para()),
    new Paragraph({ heading: HL[1], children: [new PageBreak(), new TextRun("Chapter 3 Break inside heading")] }), // page-break-before-heading
    P(para()),
    new Paragraph({ style: "ChapterHeading", children: [new TextRun("Chapter 4 Uses a style with page break before")] }), // OK (style)
    P(para()),
  ];
  await save("styles.docx", makeDoc(c, "Styles"));
}

/* ----------------------------------------------------- long-thesis.docx */

async function longThesis({ heavy = false } = {}) {
  textSeed = 12345;
  const images = Array.from({ length: 12 }, (_, i) => makePng(240, 150, 100 + i, 0.35));
  const c = [new Paragraph({ style: "Title", children: [new TextRun("A Long Thesis for Performance Testing")] }), P(para(3))];
  let fig = 0;
  let tab = 0;
  for (let ch = 1; ch <= 9; ch++) {
    c.push(H(1, `Chapter ${ch} ${sentence(3).replace(".", "")}`));
    c.push(P(para()));
    for (let s = 1; s <= 4; s++) {
      c.push(H(2, `${ch}.${s} ${sentence(4).replace(".", "")}`));
      c.push(P(para()));
      // Known issues, one per chapter (expected results in test/docs/expected.json)
      if (s === 1) {
        if (ch === 2) c.push(H(4, "Too deep a heading"), P(para())); // heading-skipped-level (H2 -> H4)
        if (ch === 3) c.push(H(2, ""), P(para())); // heading-empty
        if (ch === 4) c.push(P("Preliminary observations", { bold: true }), P(para())); // heading-fake
        if (ch === 5) c.push(P(para(), { size: 28 })); // body-direct-formatting
        if (ch === 6) c.push(Figure({ img: images[0] }), P(para())); // caption-missing
        if (ch === 7) c.push(Figure({ img: images[1] }), ManualCaption("Figure 99: A manually numbered caption."), P(para())); // caption-manual-number
        if (ch === 8) c.push(Empty(), Empty(), Empty(), P(para())); // empty-paragraphs
      }
      for (let ss = 1; ss <= 3; ss++) {
        c.push(H(3, `${ch}.${s}.${ss} ${sentence(3).replace(".", "")}`));
        for (let k = 0; k < 9; k++) {
          if (k === 4 && rnd() < 0.3) c.push(Bullet(sentence(8)), Bullet(sentence(8)), Bullet(sentence(8)));
          c.push(P(para(3 + Math.floor(rnd() * 5))));
        }
        if ((s + ss) % 3 === 0) {
          fig++;
          c.push(Figure({ img: heavy ? makePhoto(1000, 700, 1000 + fig) : images[fig % images.length] }));
          // caption-mixed-labels: one "Fig." label in chapter 9
          c.push(Caption(ch === 9 && s === 1 && ss === 2 ? "Fig." : "Figure", "Figure", fig, sentence(8)));
        }
        if (ss === 2 && s % 2 === 0) {
          tab++;
          c.push(Caption("Table", "Table", tab, sentence(6)));
          c.push(DataTable(6, 4, tab));
        }
      }
    }
  }
  await save(heavy ? "heavy-thesis.docx" : "long-thesis.docx", makeDoc(c, "Long thesis", { chapterPageBreak: true }));
}

if (HEAVY) {
  await longThesis({ heavy: true });
} else {
  await clean();
  await headings();
  await captions();
  await styles();
  await longThesis();
}
