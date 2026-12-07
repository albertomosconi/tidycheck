/* global Word */
/**
 * Builds the DocModel from the open Word document.
 *
 * Performance: a fixed number of round-trips to Word, regardless of document size. With WordApi 1.6
 * (the normal case):
 *   1. body.text plus each paragraph's uniqueLocalId and isListItem, in one batched load, running
 *      while Word writes the .docx for step 2 (the two overlap well; a full paragraph load does not);
 *   2. the document XML, read from the .docx (getFileAsync), fetching only the slices that hold
 *      document.xml/styles.xml/theme, so pictures are never transferred;
 *   3. body.text is cut into paragraph texts along the XML's paragraph/table structure, and the
 *      localised style names are read from one paragraph per style.
 * Paragraph properties are expensive in Word (each one costs about as much as body.text for a whole
 * thesis), so only the ones the XML can't provide are loaded. If body.text doesn't line up with the
 * XML, every paragraph's text and style are loaded instead (as on hosts without WordApi 1.6).
 * Without the .docx (older hosts, or if reading it fails) the XML comes from body.getOoxml(), which
 * includes every picture as base64 and is slower for picture-heavy documents.
 */
import { splitBodyText } from "../core/bodyText";
import {
  ApiParagraph,
  buildDocModel,
  OoxmlDoc,
  paragraphStyleId,
  parseOoxml,
  trimToCount,
} from "../core/model";
import { partsFromFlatOpc, PartMap } from "../core/ooxml/package";
import { DocModel } from "../core/types";
import { Capabilities } from "./capabilities";
import { readDocxParts } from "./docxFile";

export interface ExtractTimings {
  /** Time spent loading paragraph data from Word (it overlaps with xmlMs when both run at once). */
  paragraphsMs: number;
  /** Time until the document XML was available. */
  xmlMs: number;
  /** Where the XML came from: the .docx file (only the needed slices) or body.getOoxml(). */
  xmlSource: "file" | "ooxml" | "none";
  /** Data transferred from Word for the XML (bytes of slices, or characters of OOXML). */
  xmlTransferred: number;
  /** Where paragraph texts came from: body.text split along the XML, or paragraph.text of every paragraph. */
  textSource: "body" | "paragraphs";
  /** Parsing the XML and building the model. */
  modelMs: number;
}

const now = () => performance.now();

/** Every paragraph property the model can use (slow: one property per paragraph each). */
async function loadParagraphs(caps: Capabilities): Promise<ApiParagraph[]> {
  return Word.run(async (context) => {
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
}

interface BodySnapshot {
  text: string;
  uids: string[];
  isListItem: boolean[];
}

/** body.text plus the cheap per-paragraph properties (WordApi 1.6). */
async function loadBody(): Promise<BodySnapshot> {
  return Word.run(async (context) => {
    const body = context.document.body;
    body.load("text");
    const paragraphs = body.paragraphs;
    paragraphs.load("uniqueLocalId,isListItem");
    await context.sync();
    return {
      text: body.text,
      uids: paragraphs.items.map((p) => p.uniqueLocalId),
      isListItem: paragraphs.items.map((p) => p.isListItem),
    };
  });
}

type StyleNames = Map<string, { style: string; styleBuiltIn: string }>;

/** Localised style name and built-in key of one paragraph per style id ({styleId: uniqueLocalId}). */
async function loadStyleNames(sample: Map<string, string>): Promise<StyleNames> {
  return Word.run(async (context) => {
    const loaded = [...sample].map(([styleId, uid]) => {
      const p = context.document.getParagraphByUniqueLocalId(uid);
      p.load("style,styleBuiltIn");
      return [styleId, p] as const;
    });
    await context.sync();
    return new Map(
      loaded.map(([id, p]) => [id, { style: p.style, styleBuiltIn: p.styleBuiltIn as string }])
    );
  });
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

interface XmlResult {
  /** Empty = "requested but unavailable": only basic checks run. */
  parts: PartMap;
  source: ExtractTimings["xmlSource"];
  transferred: number;
}

async function readXml(caps: Capabilities): Promise<XmlResult> {
  if (caps.docxFile) {
    try {
      const r = await readDocxParts();
      return { parts: r.parts, source: "file", transferred: r.bytesRead };
    } catch (e) {
      console.warn("Reading the .docx failed, using getOoxml instead", e);
    }
  }
  try {
    const r = await readBodyOoxml();
    return { parts: r.parts, source: "ooxml", transferred: r.chars };
  } catch (e) {
    console.warn("getOoxml failed", e);
  }
  return { parts: new Map(), source: "none", transferred: 0 };
}

export async function extractModel(
  caps: Capabilities
): Promise<{ model: DocModel; timings: ExtractTimings }> {
  const t0 = now();
  let paragraphsMs = 0;
  let modelMs = 0;
  let api: ApiParagraph[] | undefined;
  let body: BodySnapshot | undefined;
  let xml: XmlResult;

  if (caps.uniqueLocalId) {
    const bodyRead = loadBody().then((b) => {
      paragraphsMs = now() - t0;
      return b;
    });
    [body, xml] = await Promise.all([bodyRead, readXml(caps)]);
  } else {
    // A full paragraph load slows down getFileAsync when both run at once: one after the other.
    api = await loadParagraphs(caps);
    paragraphsMs = now() - t0;
    xml = await readXml(caps);
  }
  const xmlMs = now() - t0;

  let ooxml: OoxmlDoc | undefined;
  let aligned = false;
  if (body) {
    const tp = now();
    try {
      ooxml = xml.parts.size ? (parseOoxml(xml.parts) ?? undefined) : undefined;
    } catch {
      ooxml = undefined; // buildDocModel parses again and reports the error
    }
    const paras = ooxml && trimToCount(ooxml.paragraphs, body.uids.length);
    const texts =
      paras && paras.length === body.uids.length ? splitBodyText(body.text, paras) : null;
    modelMs += now() - tp;
    const tw = now();
    if (ooxml && paras && texts) {
      const doc = ooxml;
      const styleOf = paras.map((p) => paragraphStyleId(doc, p));
      const sample = new Map<string, string>(); // style id -> first paragraph using it
      for (let i = styleOf.length - 1; i >= 0; i--) sample.set(styleOf[i], body.uids[i]);
      // Without the names, styles show their English names from the XML: not worth failing the check.
      const names: StyleNames = await loadStyleNames(sample).catch(() => new Map());
      api = texts.map((text, i) => {
        const n = names.get(styleOf[i]);
        return {
          text,
          style: n?.style ?? "",
          styleBuiltIn: n?.styleBuiltIn,
          isListItem: body.isListItem[i],
          uid: body.uids[i],
        };
      });
      aligned = true;
    } else {
      api = await loadParagraphs(caps);
    }
    paragraphsMs += now() - tw;
  }

  const tm = now();
  const model = buildDocModel({ parts: xml.parts, ooxml, api, aligned });
  modelMs += now() - tm;
  return {
    model,
    timings: {
      paragraphsMs: Math.round(paragraphsMs),
      xmlMs: Math.round(xmlMs),
      xmlSource: xml.source,
      xmlTransferred: xml.transferred,
      textSource: aligned ? "body" : "paragraphs",
      modelMs: Math.round(modelMs),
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
