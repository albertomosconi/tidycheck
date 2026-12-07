/* global Word, DOMParser */
/**
 * Builds the DocModel from the open Word document.
 *
 * Performance: a fixed number of round-trips to Word, regardless of document size:
 *   1. all paragraph properties in one batched load;
 *   2. the document XML: preferably read from the .docx (getFileAsync), fetching only the slices that hold
 *      document.xml/styles.xml/theme, so pictures are never transferred; otherwise (older hosts, or if that
 *      fails) one body.getOoxml() call, which includes every picture as base64 and is slower for
 *      picture-heavy documents (about 5 s for 70 MB of photos).
 */
import { ApiParagraph, buildDocModel } from "../core/model";
import { partsFromFlatOpc, PartMap } from "../core/ooxml/package";
import { DocModel } from "../core/types";
import { Capabilities } from "./capabilities";
import { readDocxParts } from "./docxFile";

export function browserXmlParser(xml: string): Document {
  const doc = new DOMParser().parseFromString(xml, "application/xml");
  const err = doc.getElementsByTagName("parsererror")[0];
  if (err) throw new Error("XML parse error: " + (err.textContent ?? "").slice(0, 200));
  return doc;
}

export interface ExtractTimings {
  paragraphsMs: number;
  /** Time to get the document XML. */
  xmlMs: number;
  /** Where the XML came from: the .docx file (only the needed slices) or body.getOoxml(). */
  xmlSource: "file" | "ooxml" | "none";
  /** Data transferred from Word for the XML (bytes of slices, or characters of OOXML). */
  xmlTransferred: number;
  modelMs: number;
}

async function readBodyOoxml(): Promise<{ parts: PartMap; chars: number }> {
  return Word.run(async (context) => {
    const ooxml = context.document.body.getOoxml();
    await context.sync();
    // getOoxml() returns a ClientResult (filled by sync), not a proxy object that needs load().
    // eslint-disable-next-line office-addins/load-object-before-read
    const xml = ooxml.value;
    return { parts: partsFromFlatOpc(xml), chars: xml.length };
  });
}

export async function extractModel(
  caps: Capabilities
): Promise<{ model: DocModel; timings: ExtractTimings }> {
  const t0 = performance.now();
  const api = await Word.run(async (context) => {
    const paragraphs = context.document.body.paragraphs;
    const props = ["text", "style", "styleBuiltIn", "tableNestingLevel", "isListItem"];
    if (caps.uniqueLocalId) props.push("uniqueLocalId");
    paragraphs.load(props.join(","));
    await context.sync();
    return paragraphs.items.map((p): ApiParagraph => ({
      text: p.text,
      style: p.style,
      styleBuiltIn: p.styleBuiltIn as string,
      tableNestingLevel: p.tableNestingLevel,
      isListItem: p.isListItem,
      uid: caps.uniqueLocalId ? p.uniqueLocalId : undefined,
    }));
  });
  const t1 = performance.now();

  let parts: PartMap = new Map(); // empty = "requested but unavailable": only basic checks run
  let xmlSource: ExtractTimings["xmlSource"] = "none";
  let xmlTransferred = 0;
  if (caps.docxFile) {
    try {
      const r = await readDocxParts();
      parts = r.parts;
      xmlSource = "file";
      xmlTransferred = r.bytesRead;
    } catch (e) {
      console.warn("Reading the .docx failed, using getOoxml instead", e);
    }
  }
  if (xmlSource === "none") {
    try {
      const r = await readBodyOoxml();
      parts = r.parts;
      xmlSource = "ooxml";
      xmlTransferred = r.chars;
    } catch (e) {
      console.warn("getOoxml failed", e);
    }
  }
  const t2 = performance.now();

  const model = buildDocModel({ parts, parseXml: browserXmlParser, api });
  const t3 = performance.now();
  return {
    model,
    timings: {
      paragraphsMs: Math.round(t1 - t0),
      xmlMs: Math.round(t2 - t1),
      xmlSource,
      xmlTransferred,
      modelMs: Math.round(t3 - t2),
    },
  };
}

export interface DocStyle {
  name: string;
  builtIn: boolean;
  type: string;
  inUse: boolean;
}

/** Paragraph styles defined in the document (WordApi 1.5), for the settings pickers. */
export async function loadDocumentStyles(caps: Capabilities): Promise<DocStyle[] | null> {
  if (!caps.styles) return null;
  try {
    return await Word.run(async (context) => {
      const styles = context.document.getStyles();
      styles.load("items/nameLocal,items/builtIn,items/type,items/inUse");
      await context.sync();
      return styles.items.map((s) => ({
        name: s.nameLocal,
        builtIn: s.builtIn,
        type: String(s.type),
        inUse: s.inUse,
      }));
    });
  } catch (e) {
    console.warn("getStyles failed", e);
    return null;
  }
}
