/* global Office, DecompressionStream */
/**
 * Requirement-set detection. The add-in needs WordApi 1.3 (declared in the manifest); everything
 * newer is optional and the UI degrades when it is missing.
 */
export interface Capabilities {
  /** paragraph.styleBuiltIn, tableNestingLevel, isListItem, parentTable (minimum). */
  wordApi13: boolean;
  /** document.getStyles(): list of all styles for the style pickers. */
  styles: boolean;
  /** paragraph.uniqueLocalId + document.getParagraphByUniqueLocalId(): robust navigation. */
  uniqueLocalId: boolean;
  /** document.onParagraphAdded/Changed/Deleted: auto re-check. */
  paragraphEvents: boolean;
  /** body.shapes (floating objects) – WordApiDesktop 1.2. */
  shapes: boolean;
  /** Reading the .docx in slices (CompressedFile 1.1 + DecompressionStream): fast path for picture-heavy documents. */
  docxFile: boolean;
  host: string;
}

function has(set: string, version: string): boolean {
  try {
    return Office.context.requirements.isSetSupported(set, version);
  } catch {
    return false;
  }
}

export function detectCapabilities(): Capabilities {
  const diag = Office.context.diagnostics;
  return {
    wordApi13: has("WordApi", "1.3"),
    styles: has("WordApi", "1.5"),
    uniqueLocalId: has("WordApi", "1.6"),
    paragraphEvents: has("WordApi", "1.6"),
    shapes: has("WordApiDesktop", "1.2"),
    docxFile:
      has("CompressedFile", "1.1") &&
      typeof DecompressionStream !== "undefined" &&
      typeof Office.context.document.getFileAsync === "function",
    host: diag ? `${diag.host} ${diag.platform} ${diag.version}` : "unknown",
  };
}
