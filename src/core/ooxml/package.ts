/**
 * Extracts the XML parts we need from Word's getOoxml() result (a "flat OPC" pkg:package).
 *
 * The package can be tens of MB because pictures are embedded as base64 (pkg:binaryData).
 * Instead of parsing the whole thing, we slice out only the XML parts by string search.
 */

export type PartMap = Map<string, string>;

const WANTED = /^\/word\/(document\.xml|styles\.xml|numbering\.xml|theme\/theme\d*\.xml)$/;

export function partsFromFlatOpc(flat: string): PartMap {
  const parts: PartMap = new Map();
  let pos = 0;
  for (;;) {
    const start = flat.indexOf("<pkg:part ", pos);
    if (start < 0) break;
    const end = flat.indexOf("</pkg:part>", start);
    if (end < 0) break;
    pos = end + 11;
    const headEnd = flat.indexOf(">", start);
    const head = flat.slice(start, headEnd);
    const m = /pkg:name="([^"]+)"/.exec(head);
    if (!m || !WANTED.test(m[1])) continue;
    const dataStart = flat.indexOf("<pkg:xmlData>", headEnd);
    if (dataStart < 0 || dataStart > end) continue;
    const dataEnd = flat.lastIndexOf("</pkg:xmlData>", end);
    if (dataEnd < dataStart) continue;
    parts.set(m[1], flat.slice(dataStart + 13, dataEnd));
  }
  return parts;
}

/** Finds the theme part regardless of its number (theme1.xml, theme.xml ...). */
export function themePart(parts: PartMap): string | undefined {
  for (const [name, xml] of parts) {
    if (name.startsWith("/word/theme/")) return xml;
  }
  return undefined;
}
