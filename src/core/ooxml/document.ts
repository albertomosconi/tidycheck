/**
 * Walks word/document.xml and produces one record per body paragraph, in the same order as
 * Word's body.paragraphs collection (paragraphs in table cells and content controls included,
 * paragraphs inside text boxes excluded).
 */
import {
  DrawingInfo,
  DrawingKind,
  FieldInfo,
  ParaProps,
  RunInfo,
  TextboxParagraph,
} from "../types";
import { parseParaProps, parseRunProps, ThemeFonts } from "./props";
import {
  alternateContentChoice,
  attr,
  descendants,
  firstW,
  isNs,
  isW,
  kids,
  NS,
  parseXml,
  textContent,
  wAttr,
  XmlElement,
} from "./xml";

export interface OParagraph {
  text: string;
  styleId: string;
  runs: RunInfo[];
  directPara: ParaProps;
  numbered: boolean;
  drawings: DrawingInfo[];
  fields: FieldInfo[];
  pageBreaks: { count: number; atStart: boolean; atEnd: boolean };
  sectionBreak: boolean;
  hasMath: boolean;
  /** Embedded OLE objects / VML shapes that are not classified as drawings. */
  hasObject: boolean;
  inTable: boolean;
  tableIndex: number | null;
  /** Table nesting depth (0 = not in a table). */
  tableDepth: number;
  /** In a table: 1 = last paragraph of its cell, 2 = last paragraph of its row's last cell, else 0. */
  cellEnd: 0 | 1 | 2;
}

export interface OTable {
  firstParagraph: number;
  lastParagraph: number;
  rows: number;
  cols: number;
  hasMath: boolean;
  hasFigure: boolean;
}

interface FieldFrame {
  info: FieldInfo | null;
  state: "code" | "result";
}

const URI_KIND: Record<string, DrawingKind> = {
  "http://schemas.openxmlformats.org/drawingml/2006/picture": "picture",
  "http://schemas.openxmlformats.org/drawingml/2006/chart": "chart",
  "http://schemas.microsoft.com/office/drawing/2014/chartex": "chart",
  "http://schemas.openxmlformats.org/drawingml/2006/diagram": "diagram",
  "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas": "canvas",
  "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup": "group",
  "http://schemas.microsoft.com/office/word/2010/wordprocessingShape": "shape",
};

function fieldType(code: string): string {
  const m = /^\s*([A-Za-z]+)/.exec(code);
  return m ? m[1].toUpperCase() : "";
}

/** "width:120pt;height:3in" -> EMU sizes. */
function vmlSize(style: string | null): { w?: number; h?: number } {
  if (!style) return {};
  const toEmu = (v: string | undefined): number | undefined => {
    if (!v) return undefined;
    const m = /^([\d.]+)(pt|in|cm|mm|px)?$/.exec(v.trim());
    if (!m) return undefined;
    const n = parseFloat(m[1]);
    const unit = m[2] ?? "px";
    const f =
      unit === "pt"
        ? 12700
        : unit === "in"
          ? 914400
          : unit === "cm"
            ? 360000
            : unit === "mm"
              ? 36000
              : 9525;
    return Math.round(n * f);
  };
  const get = (k: string) => new RegExp(`(?:^|;)\\s*${k}\\s*:\\s*([^;]+)`, "i").exec(style)?.[1];
  return { w: toEmu(get("width")), h: toEmu(get("height")) };
}

class Walker {
  readonly paragraphs: OParagraph[] = [];
  readonly tables: OTable[] = [];
  private fieldStack: FieldFrame[] = [];
  private tableDepth = 0;
  private currentTable: number | null = null;
  private cur!: OParagraph;
  private textBuf: string[] = [];

  constructor(private theme: ThemeFonts) {}

  walkBlocks(container: XmlElement): void {
    this.walkBlockList(kids(container));
  }

  private walkBlockList(list: XmlElement[]): void {
    for (const el of list) {
      if (isW(el, "p")) this.paragraph(el);
      else if (isW(el, "tbl")) this.table(el);
      else if (isW(el, "sdt")) {
        const content = firstW(el, "sdtContent");
        if (content) this.walkBlocks(content);
      } else if (isW(el, "customXml") || isW(el, "ins") || isW(el, "moveTo")) this.walkBlocks(el);
      else if (isNs(el, NS.mc, "AlternateContent")) this.walkBlockList(alternateContentChoice(el));
    }
  }

  private table(tbl: XmlElement): void {
    const top = this.tableDepth === 0;
    let tIndex = this.currentTable;
    if (top) {
      tIndex = this.tables.length;
      this.tables.push({
        firstParagraph: this.paragraphs.length,
        lastParagraph: this.paragraphs.length - 1,
        rows: 0,
        cols: 0,
        hasMath: false,
        hasFigure: false,
      });
      this.currentTable = tIndex;
    }
    this.tableDepth++;
    const t = this.tables[tIndex as number];
    const rows = this.rowsOf(tbl);
    if (top) t.rows = rows.length;
    for (const tr of rows) {
      const cells = this.cellsOf(tr);
      if (top) t.cols = Math.max(t.cols, cells.length);
      let last: OParagraph | undefined;
      for (const tc of cells) {
        const before = this.paragraphs.length;
        this.walkBlocks(tc);
        if (this.paragraphs.length > before) {
          last = this.paragraphs[this.paragraphs.length - 1];
          last.cellEnd = 1;
        }
      }
      if (last) last.cellEnd = 2;
    }
    this.tableDepth--;
    if (top) {
      t.lastParagraph = this.paragraphs.length - 1;
      for (let i = t.firstParagraph; i <= t.lastParagraph; i++) {
        const p = this.paragraphs[i];
        if (p.hasMath) t.hasMath = true;
        if (p.drawings.some((d) => d.isFigure)) t.hasFigure = true;
      }
      this.currentTable = null;
    }
  }

  private rowsOf(tbl: XmlElement): XmlElement[] {
    const out: XmlElement[] = [];
    for (const el of kids(tbl)) {
      if (isW(el, "tr")) out.push(el);
      else if (isW(el, "sdt") || isW(el, "customXml")) {
        const inner = isW(el, "sdt") ? firstW(el, "sdtContent") : el;
        if (inner) out.push(...kids(inner).filter((k) => isW(k, "tr")));
      }
    }
    return out;
  }

  private cellsOf(tr: XmlElement): XmlElement[] {
    const out: XmlElement[] = [];
    for (const el of kids(tr)) {
      if (isW(el, "tc")) out.push(el);
      else if (isW(el, "sdt") || isW(el, "customXml")) {
        const inner = isW(el, "sdt") ? firstW(el, "sdtContent") : el;
        if (inner) out.push(...kids(inner).filter((k) => isW(k, "tc")));
      }
    }
    return out;
  }

  private paragraph(p: XmlElement): void {
    const pp = parseParaProps(firstW(p, "pPr"));
    this.cur = {
      text: "",
      styleId: pp.styleId ?? "",
      runs: [],
      directPara: pp.props,
      numbered: pp.numbered === true,
      drawings: [],
      fields: [],
      pageBreaks: { count: 0, atStart: false, atEnd: false },
      sectionBreak: pp.sectionBreak,
      hasMath: false,
      hasObject: false,
      inTable: this.tableDepth > 0,
      tableIndex: this.tableDepth > 0 ? this.currentTable : null,
      tableDepth: this.tableDepth,
      cellEnd: 0,
    };
    this.textBuf = [];
    this.lastBreakOffset = 0;
    this.objectPending = false;
    this.inline(p);
    const text = this.textBuf.join("");
    this.cur.text = text;
    if (this.cur.pageBreaks.count > 0) {
      // atEnd: no visible text after the last page break
      const lastBreak = this.lastBreakOffset;
      this.cur.pageBreaks.atEnd = text.slice(lastBreak).trim() === "";
    }
    this.paragraphs.push(this.cur);
  }

  private lastBreakOffset = 0;
  /** An object without run text (picture, equation, symbol...) came after the last run: see RunInfo.afterObject. */
  private objectPending = false;

  private inFieldCode(): boolean {
    return this.fieldStack.some((f) => f.state === "code");
  }

  private inFieldResult(): boolean {
    return this.fieldStack.some((f) => f.state === "result");
  }

  private inline(container: XmlElement): void {
    this.inlineList(kids(container));
  }

  private inlineList(list: XmlElement[]): void {
    for (const el of list) {
      const ln = el.name;
      if (el.ns === NS.w || el.ns === NS.wStrict) {
        switch (ln) {
          case "r":
            this.run(el);
            break;
          case "hyperlink":
          case "smartTag":
          case "customXml":
          case "ins":
          case "moveTo":
          case "dir":
          case "bdo":
            this.inline(el);
            break;
          case "sdt": {
            const c = firstW(el, "sdtContent");
            if (c) this.inline(c);
            break;
          }
          case "fldSimple": {
            const code = wAttr(el, "instr") ?? "";
            this.cur.fields.push({ code: code.trim(), type: fieldType(code) });
            this.fieldStack.push({ info: null, state: "result" });
            this.inline(el);
            this.fieldStack.pop();
            break;
          }
          default:
            // pPr, del, moveFrom, bookmarks, proofErr, commentRange* ...
            break;
        }
      } else if (el.ns === NS.m && (ln === "oMath" || ln === "oMathPara")) {
        this.cur.hasMath = true;
        this.objectPending = true;
        for (const t of descendants(el, NS.m, "t")) this.textBuf.push(textContent(t));
      } else if (isNs(el, NS.mc, "AlternateContent")) {
        this.inlineList(alternateContentChoice(el));
      }
    }
  }

  private run(r: XmlElement): void {
    const rPrEl = firstW(r, "rPr");
    const direct = parseRunProps(rPrEl, this.theme);
    let charStyleId: string | undefined;
    if (rPrEl) {
      const rs = firstW(rPrEl, "rStyle");
      charStyleId = rs ? (wAttr(rs, "val") ?? undefined) : undefined;
    }
    let runText = "";
    const flush = () => {
      if (runText) {
        this.cur.runs.push({
          text: runText,
          direct,
          charStyleId,
          inFieldResult: this.inFieldResult(),
          ...(this.objectPending ? { afterObject: true as const } : {}),
        });
        runText = "";
        this.objectPending = false;
      }
    };
    const object = () => {
      flush();
      this.objectPending = true;
    };
    const pushText = (s: string) => {
      if (this.inFieldCode()) return;
      runText += s;
      this.textBuf.push(s);
    };
    const process = (children: XmlElement[]): void => {
      for (const el of children) {
        const ln = el.name;
        if (el.ns === NS.w || el.ns === NS.wStrict) {
          switch (ln) {
            case "t":
              pushText(textContent(el));
              break;
            case "tab":
            case "ptab":
              pushText("\t");
              break;
            case "br": {
              const type = wAttr(el, "type");
              if (type === "page") {
                object();
                const pb = this.cur.pageBreaks;
                if (pb.count === 0 && this.textBuf.join("").trim() === "") pb.atStart = true;
                pb.count++;
                this.lastBreakOffset = this.textBuf.join("").length;
              } else if (type === "column") {
                object();
              } else {
                pushText("\v");
              }
              break;
            }
            case "sym":
            case "footnoteReference":
            case "endnoteReference":
              object();
              break;
            case "cr":
              pushText("\v");
              break;
            case "noBreakHyphen":
              pushText("-");
              break;
            case "fldChar": {
              const t = wAttr(el, "fldCharType");
              flush();
              if (t === "begin") {
                const info: FieldInfo = { code: "", type: "" };
                this.cur.fields.push(info);
                this.fieldStack.push({ info, state: "code" });
              } else if (t === "separate") {
                const top = this.fieldStack[this.fieldStack.length - 1];
                if (top) {
                  top.state = "result";
                  if (top.info) top.info.type = fieldType(top.info.code);
                }
              } else if (t === "end") {
                const top = this.fieldStack.pop();
                if (top?.info) {
                  top.info.code = top.info.code.trim();
                  top.info.type = fieldType(top.info.code);
                }
              }
              break;
            }
            case "instrText": {
              const top = this.fieldStack[this.fieldStack.length - 1];
              if (top?.info && top.state === "code") top.info.code += textContent(el);
              break;
            }
            case "drawing": {
              object();
              const d = parseDrawing(el, this.theme);
              if (d) this.cur.drawings.push(d);
              break;
            }
            case "pict": {
              object();
              const d = parseVml(el, this.theme);
              if (d) this.cur.drawings.push(d);
              else this.cur.hasObject = true;
              break;
            }
            case "object": {
              object();
              const ole = descendants(el, NS.o, "OLEObject")[0];
              const progId = (ole && attr(ole, "ProgID")) ?? "";
              if (/^Equation/i.test(progId)) this.cur.hasMath = true;
              else {
                const shape = descendants(el, NS.v, "shape")[0];
                const size = vmlSize(shape ? attr(shape, "style") : null);
                this.cur.drawings.push({
                  kind: "ole",
                  floating: false,
                  widthEmu: size.w,
                  heightEmu: size.h,
                  isFigure: true,
                  textboxTexts: [],
                });
              }
              break;
            }
            default:
              break;
          }
        } else if (isNs(el, NS.mc, "AlternateContent")) {
          flush();
          process(alternateContentChoice(el));
        }
      }
    };
    process(kids(r));
    flush();
  }
}

function textboxParagraphs(container: XmlElement, theme: ThemeFonts): TextboxParagraph[] {
  const out: TextboxParagraph[] = [];
  for (const tx of descendants(container, NS.w, "txbxContent")) {
    const w = new Walker(theme);
    w.walkBlocks(tx);
    for (const p of w.paragraphs) {
      out.push({ text: p.text, styleId: p.styleId, fieldTypes: p.fields.map((f) => f.type) });
    }
  }
  return out;
}

function parseDrawing(drawing: XmlElement, theme: ThemeFonts): DrawingInfo | null {
  const container = kids(drawing).find(
    (k) => k.ns === NS.wp && (k.name === "inline" || k.name === "anchor")
  );
  if (!container) return null;
  const floating = container.name === "anchor";
  const extent = kids(container).find((k) => isNs(k, NS.wp, "extent"));
  const cx = extent ? parseInt(attr(extent, "cx") ?? "", 10) : NaN;
  const cy = extent ? parseInt(attr(extent, "cy") ?? "", 10) : NaN;
  const gd = descendants(container, NS.a, "graphicData")[0];
  const uri = (gd && attr(gd, "uri")) ?? "";
  let kind: DrawingKind = URI_KIND[uri] ?? "other";
  const hasPic = descendants(container, NS.pic, "pic").length > 0;
  const textboxTexts = textboxParagraphs(container, theme);
  if (kind === "shape" && textboxTexts.length) kind = "textbox";
  // Pictures, charts, SmartArt, drawing canvases and grouped shapes are treated as figures;
  // plain shapes and text boxes are not.
  const isFigure =
    kind === "picture" ||
    kind === "chart" ||
    kind === "diagram" ||
    kind === "canvas" ||
    kind === "group" ||
    hasPic;
  return {
    kind,
    floating,
    widthEmu: isNaN(cx) ? undefined : cx,
    heightEmu: isNaN(cy) ? undefined : cy,
    isFigure,
    textboxTexts,
  };
}

function parseVml(pict: XmlElement, theme: ThemeFonts): DrawingInfo | null {
  const shapes = [...descendants(pict, NS.v, "shape"), ...descendants(pict, NS.v, "rect")];
  const group = descendants(pict, NS.v, "group")[0];
  const top = group ?? shapes[0];
  if (!top) return null;
  const style = attr(top, "style");
  const floating = !!style && /position\s*:\s*absolute/i.test(style);
  const size = vmlSize(style);
  const hasImage = descendants(pict, NS.v, "imagedata").length > 0;
  const textboxTexts = textboxParagraphs(pict, theme);
  const kind: DrawingKind = hasImage
    ? group
      ? "group"
      : "picture"
    : textboxTexts.length
      ? "textbox"
      : "shape";
  return { kind, floating, widthEmu: size.w, heightEmu: size.h, isFigure: hasImage, textboxTexts };
}

export function walkDocument(
  docXml: string,
  theme: ThemeFonts
): { paragraphs: OParagraph[]; tables: OTable[] } {
  const root = parseXml(docXml);
  const body = kids(root).find((k) => isW(k, "body"));
  const w = new Walker(theme);
  if (body) w.walkBlocks(body);
  return { paragraphs: w.paragraphs, tables: w.tables };
}
