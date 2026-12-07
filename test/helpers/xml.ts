/** Tiny builders for OOXML fragments used in unit tests. */

export interface RunOpts {
  bold?: boolean;
  italic?: boolean;
  size?: number; // half-points
  color?: string;
  font?: string;
  highlight?: string;
  charStyle?: string;
}

export function rPr(o: RunOpts = {}): string {
  const parts: string[] = [];
  if (o.charStyle) parts.push(`<w:rStyle w:val="${o.charStyle}"/>`);
  if (o.font) parts.push(`<w:rFonts w:ascii="${o.font}" w:hAnsi="${o.font}"/>`);
  if (o.bold) parts.push(`<w:b/>`);
  if (o.italic) parts.push(`<w:i/>`);
  if (o.color) parts.push(`<w:color w:val="${o.color}"/>`);
  if (o.size) parts.push(`<w:sz w:val="${o.size}"/>`);
  if (o.highlight) parts.push(`<w:highlight w:val="${o.highlight}"/>`);
  return parts.length ? `<w:rPr>${parts.join("")}</w:rPr>` : "";
}

export const run = (text: string, o: RunOpts = {}) => `<w:r>${rPr(o)}<w:t xml:space="preserve">${text}</w:t></w:r>`;

export interface ParaOpts {
  style?: string;
  pPr?: string; // extra raw pPr content
}

export function p(content: string | string[], o: ParaOpts = {}): string {
  const body = Array.isArray(content) ? content.join("") : content.startsWith("<") ? content : run(content);
  const pPr = (o.style ? `<w:pStyle w:val="${o.style}"/>` : "") + (o.pPr ?? "");
  return `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ""}${body}</w:p>`;
}

export const h = (level: number, text: string, extraRuns = "") => p(run(text) + extraRuns, { style: `Heading${level}` });

export const empty = () => `<w:p/>`;

export const pageBreak = () => `<w:p><w:r><w:br w:type="page"/></w:r></w:p>`;

export function complexField(code: string, result: string, o: RunOpts = {}): string {
  const r = rPr(o);
  return (
    `<w:r>${r}<w:fldChar w:fldCharType="begin"/></w:r><w:r>${r}<w:instrText xml:space="preserve"> ${code} </w:instrText></w:r>` +
    `<w:r>${r}<w:fldChar w:fldCharType="separate"/></w:r><w:r>${r}<w:t>${result}</w:t></w:r><w:r>${r}<w:fldChar w:fldCharType="end"/></w:r>`
  );
}

export const simpleField = (code: string, result: string) =>
  `<w:fldSimple w:instr="${code}"><w:r><w:t>${result}</w:t></w:r></w:fldSimple>`;

/** A caption paragraph: "<label> <SEQ n>: text". */
export function caption(label: string, seqId: string | null, n: number, text: string, style = "Caption", o: RunOpts = {}) {
  return p([run(`${label} `, o), seqId ? complexField(`SEQ ${seqId} \\* ARABIC`, String(n), o) : run(String(n), o), run(`: ${text}`, o)], {
    style,
  });
}

/** Inline (or floating) picture drawing of the given size in cm. */
export function picture({ floating = false, wCm = 10, hCm = 6 } = {}): string {
  const cx = Math.round(wCm * 360000);
  const cy = Math.round(hCm * 360000);
  const tag = floating ? "wp:anchor" : "wp:inline";
  return (
    `<w:r><w:drawing><${tag}><wp:extent cx="${cx}" cy="${cy}"/>` +
    `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic/></a:graphicData></a:graphic>` +
    `</${tag}></w:drawing></w:r>`
  );
}

export const figure = (o?: Parameters<typeof picture>[0]) => p(picture(o));

/** Floating text box containing the given paragraphs (as Word writes it, with a VML fallback). */
export function textbox(paragraphs: string): string {
  return (
    `<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:anchor><wp:extent cx="3600000" cy="400000"/>` +
    `<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">` +
    `<wps:wsp><wps:txbx><w:txbxContent>${paragraphs}</w:txbxContent></wps:txbx></wps:wsp>` +
    `</a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice>` +
    `<mc:Fallback><w:pict><v:shape style="position:absolute;width:280pt;height:30pt"><v:textbox><w:txbxContent>${paragraphs}</w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback>` +
    `</mc:AlternateContent></w:r>`
  );
}

export function table(rows: string[][]): string {
  return (
    `<w:tbl>` +
    rows.map((r) => `<w:tr>${r.map((c) => `<w:tc>${c.startsWith("<w:p") ? c : p(c)}</w:tc>`).join("")}</w:tr>`).join("") +
    `</w:tbl>`
  );
}

/** A small styles.xml similar to Word's defaults (Calibri 11 pt body). */
export const STYLES_XML = `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi"/><w:sz w:val="22"/></w:rPr></w:rPrDefault>
<w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:keepNext/><w:spacing w:before="240" w:after="0"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:rFonts w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi"/><w:color w:val="2F5496"/><w:sz w:val="32"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:pPr><w:keepNext/><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:sz w:val="26"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:basedOn w:val="Normal"/><w:pPr><w:keepNext/><w:outlineLvl w:val="2"/></w:pPr><w:rPr><w:sz w:val="24"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading4"><w:name w:val="heading 4"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="3"/></w:pPr><w:rPr><w:i/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Caption"><w:name w:val="caption"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:after="200"/></w:pPr><w:rPr><w:i/><w:color w:val="44546A"/><w:sz w:val="18"/></w:rPr></w:style>
<w:style w:type="paragraph" w:customStyle="1" w:styleId="FigureCaption"><w:name w:val="Figure Caption"/><w:basedOn w:val="Caption"/></w:style>
<w:style w:type="paragraph" w:customStyle="1" w:styleId="ChapterTitle"><w:name w:val="Chapter Title"/><w:basedOn w:val="Heading1"/><w:pPr><w:pageBreakBefore/></w:pPr></w:style>
<w:style w:type="paragraph" w:customStyle="1" w:styleId="BoldBody"><w:name w:val="Bold Body"/><w:basedOn w:val="Normal"/><w:rPr><w:b/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:rPr><w:sz w:val="56"/></w:rPr></w:style>
<w:style w:type="character" w:styleId="Strong"><w:name w:val="Strong"/><w:rPr><w:b/></w:rPr></w:style>
</w:styles>`;

export const THEME_XML = `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:fontScheme name="Office">
<a:majorFont><a:latin typeface="Calibri Light"/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/></a:minorFont>
</a:fontScheme></a:themeElements></a:theme>`;
