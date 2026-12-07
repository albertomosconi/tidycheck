/** The random-access .docx reader used to skip pictures when reading large documents. */
import zlib from "node:zlib";
import JSZip from "jszip";
import { describe, expect, test } from "vitest";
import { partsFromDocx, slicedReader } from "../src/core/ooxml/zip";

const inflate = async (b: Uint8Array) => new Uint8Array(zlib.inflateRawSync(b));

async function makeDocx(opts: { mainName?: string; mediaBytes?: number } = {}) {
  const main = opts.mainName ?? "word/document.xml";
  const zip = new JSZip();
  zip.file("[Content_Types].xml", "<Types/>");
  zip.file(
    "_rels/.rels",
    `<Relationships><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="${main}"/></Relationships>`
  );
  zip.file(main, `<w:document>${"<w:p><w:r><w:t>Hello ünïcode</w:t></w:r></w:p>".repeat(2000)}</w:document>`);
  // Incompressible "picture" between the parts, stored without compression like many images.
  const media = new Uint8Array(opts.mediaBytes ?? 300_000).map((_, i) => (i * 2654435761) >>> 24);
  zip.file("word/media/image1.png", media, { compression: "STORE" });
  zip.file("word/styles.xml", "<w:styles/>", { compression: "STORE" });
  zip.file("word/theme/theme1.xml", "<a:theme/>");
  zip.file("word/numbering.xml", "<w:numbering/>");
  zip.file("word/settings.xml", "<w:settings/>");
  return new Uint8Array(await zip.generateAsync({ type: "uint8array", compression: "DEFLATE" }));
}

function reader(bytes: Uint8Array, sliceSize: number) {
  const requested: number[] = [];
  const r = slicedReader(bytes.length, sliceSize, async (i) => {
    requested.push(i);
    return bytes.subarray(i * sliceSize, Math.min(bytes.length, (i + 1) * sliceSize));
  });
  return { r, requested };
}

describe("docx reader", () => {
  test("reads the XML parts (deflated and stored) with UTF-8 text", async () => {
    const bytes = await makeDocx();
    const { r } = reader(bytes, 4096);
    const parts = await partsFromDocx(r, inflate);
    expect([...parts.keys()].sort()).toEqual(["/word/document.xml", "/word/numbering.xml", "/word/styles.xml", "/word/theme/theme1.xml"]);
    expect(parts.get("/word/document.xml")).toContain("Hello ünïcode");
    expect(parts.get("/word/styles.xml")).toBe("<w:styles/>");
  });

  test("skips the slices that only hold pictures", async () => {
    const bytes = await makeDocx({ mediaBytes: 2_000_000 });
    const sliceSize = 64 * 1024;
    const { r, requested } = reader(bytes, sliceSize);
    await partsFromDocx(r, inflate);
    const total = Math.ceil(bytes.length / sliceSize);
    expect(r.slicesRead).toBe(new Set(requested).size); // each slice fetched once
    expect(r.slicesRead).toBeLessThan(total / 4);
  });

  test("finds a main part with another name through _rels/.rels", async () => {
    const bytes = await makeDocx({ mainName: "word/document2.xml" });
    const parts = await partsFromDocx(reader(bytes, 1000).r, inflate);
    expect(parts.get("/word/document.xml")).toContain("<w:document>");
  });

  test("a single slice and odd slice sizes work", async () => {
    const bytes = await makeDocx({ mediaBytes: 10 });
    for (const size of [bytes.length + 10, 777, 13]) {
      const parts = await partsFromDocx(reader(bytes, size).r, inflate);
      expect(parts.get("/word/theme/theme1.xml")).toBe("<a:theme/>");
    }
  });

  test("rejects files that are not zips", async () => {
    const junk = new TextEncoder().encode("not a zip at all".repeat(10));
    await expect(partsFromDocx(reader(junk, 64).r, inflate)).rejects.toThrow(/not a zip/);
  });
});

describe("docx reader on the generated test documents", () => {
  test("gives the same parts as unzipping the whole file", async () => {
    const fs = await import("node:fs");
    const path = await import("node:path");
    const { DOCS_DIR, loadDocxParts } = await import("./helpers/docx");
    for (const doc of ["clean.docx", "captions.docx", "long-thesis.docx"]) {
      const file = path.join(DOCS_DIR, doc);
      const bytes = new Uint8Array(fs.readFileSync(file));
      const parts = await partsFromDocx(reader(bytes, 256 * 1024).r, inflate);
      expect(parts).toEqual(await loadDocxParts(file));
    }
  });
});
