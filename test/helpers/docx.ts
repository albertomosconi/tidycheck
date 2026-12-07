/** Test helpers: load a .docx into the same DocModel the add-in builds (without Word). */
import fs from "node:fs";
import path from "node:path";
import JSZip from "jszip";
import { defaultConfig, LinterConfig } from "../../src/core/config";
import { runRules } from "../../src/core/engine";
import { buildDocModel } from "../../src/core/model";
import { PartMap } from "../../src/core/ooxml/package";
import { ALL_RULES } from "../../src/core/rules";
import { DocModel } from "../../src/core/types";

export const DOCS_DIR = path.resolve(__dirname, "../docs");

export async function loadDocxParts(file: string): Promise<PartMap> {
  const zip = await JSZip.loadAsync(fs.readFileSync(file));
  const parts: PartMap = new Map();
  for (const name of Object.keys(zip.files)) {
    if (/^word\/(document|styles)\.xml$|^word\/theme\/theme\d*\.xml$/.test(name)) {
      parts.set("/" + name, await zip.file(name)!.async("string"));
    }
  }
  return parts;
}

export async function modelFromDocx(file: string): Promise<DocModel> {
  return buildDocModel({ parts: await loadDocxParts(file) });
}

/** Parts from a document.xml body fragment (wrapped automatically) and optional styles.xml / theme. */
export function partsFromXml(bodyXml: string, stylesXml?: string, themeXml?: string): PartMap {
  const parts: PartMap = new Map();
  parts.set(
    "/word/document.xml",
    `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ` +
      `xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ` +
      `xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ` +
      `xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" ` +
      `xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ` +
      `xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" ` +
      `xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" ` +
      `xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office">` +
      `<w:body>${bodyXml}</w:body></w:document>`
  );
  if (stylesXml) parts.set("/word/styles.xml", stylesXml);
  if (themeXml) parts.set("/word/theme/theme1.xml", themeXml);
  return parts;
}

/** Model from a document.xml body fragment (wrapped automatically) and optional styles.xml / theme. */
export function modelFromXml(bodyXml: string, stylesXml?: string, themeXml?: string): DocModel {
  return buildDocModel({ parts: partsFromXml(bodyXml, stylesXml, themeXml) });
}

export function lint(model: DocModel, config: LinterConfig = defaultConfig(ALL_RULES)) {
  return runRules(model, config, ALL_RULES);
}

export function countByRule(issues: { ruleId: string }[]): Record<string, number> {
  const out: Record<string, number> = {};
  for (const i of issues) out[i.ruleId] = (out[i.ruleId] ?? 0) + 1;
  return out;
}
