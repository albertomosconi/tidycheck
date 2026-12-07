/**
 * Minimal random-access .docx (zip) reader: reads the central directory at the end of the file and
 * then only the entries we need, so the pictures in a 100 MB thesis are never transferred.
 * Host independent: the caller supplies byte access (Word's getFileAsync slices) and raw inflate.
 */
import { PartMap } from "./package";

export interface RandomAccess {
  size: number;
  read(offset: number, length: number): Promise<Uint8Array>;
}

export type Inflate = (raw: Uint8Array) => Promise<Uint8Array>;

interface Entry {
  name: string;
  method: number;
  compressedSize: number;
  localOffset: number;
}

const u16 = (b: Uint8Array, o: number) => b[o] | (b[o + 1] << 8);
const u32 = (b: Uint8Array, o: number) =>
  (b[o] | (b[o + 1] << 8) | (b[o + 2] << 16) | (b[o + 3] << 24)) >>> 0;

const EOCD_SIG = 0x06054b50;
const CEN_SIG = 0x02014b50;
const LOC_SIG = 0x04034b50;

async function centralDirectory(file: RandomAccess): Promise<Entry[]> {
  const tailLen = Math.min(file.size, 22 + 0xffff);
  const tail = await file.read(file.size - tailLen, tailLen);
  let eocd = -1;
  for (let i = tail.length - 22; i >= 0; i--) {
    if (u32(tail, i) === EOCD_SIG) {
      eocd = i;
      break;
    }
  }
  if (eocd < 0) throw new Error("not a zip file");
  const count = u16(tail, eocd + 10);
  const cdSize = u32(tail, eocd + 12);
  const cdOffset = u32(tail, eocd + 16);
  if (cdOffset === 0xffffffff || count === 0xffff) throw new Error("zip64 is not supported");
  const cd = await file.read(cdOffset, cdSize);
  const entries: Entry[] = [];
  const dec = new TextDecoder("utf-8");
  let p = 0;
  for (let i = 0; i < count; i++) {
    if (u32(cd, p) !== CEN_SIG) throw new Error("corrupt zip central directory");
    const nameLen = u16(cd, p + 28);
    entries.push({
      method: u16(cd, p + 10),
      compressedSize: u32(cd, p + 20),
      localOffset: u32(cd, p + 42),
      name: dec.decode(cd.subarray(p + 46, p + 46 + nameLen)),
    });
    p += 46 + nameLen + u16(cd, p + 30) + u16(cd, p + 32);
  }
  return entries;
}

async function entryBytes(file: RandomAccess, e: Entry, inflate: Inflate): Promise<Uint8Array> {
  const head = await file.read(e.localOffset, 30);
  if (u32(head, 0) !== LOC_SIG) throw new Error("corrupt zip entry " + e.name);
  const start = e.localOffset + 30 + u16(head, 26) + u16(head, 28);
  const raw = await file.read(start, e.compressedSize);
  if (e.method === 0) return raw;
  if (e.method === 8) return inflate(raw);
  throw new Error(`unsupported compression ${e.method} for ${e.name}`);
}

/** Path of the main document part from _rels/.rels (normally word/document.xml). */
function mainDocumentName(rels: string): string | null {
  for (const m of rels.matchAll(/<Relationship\b[^>]*>/g)) {
    const tag = m[0];
    if (!/Type="[^"]*\/officeDocument"/.test(tag)) continue;
    const target = /Target="([^"]+)"/.exec(tag)?.[1];
    if (target) return target.replace(/^\//, "");
  }
  return null;
}

/**
 * Reads the parts the linter needs from a .docx. Keys are like the flat-OPC names
 * ("/word/document.xml", "/word/styles.xml", ...), whatever the main part is really called.
 */
export async function partsFromDocx(file: RandomAccess, inflate: Inflate): Promise<PartMap> {
  const entries = await centralDirectory(file);
  const byName = new Map(entries.map((e) => [e.name, e]));
  const dec = new TextDecoder("utf-8");
  const text = async (e: Entry) => dec.decode(await entryBytes(file, e, inflate));

  const relsEntry = byName.get("_rels/.rels");
  const main = (relsEntry && mainDocumentName(await text(relsEntry))) || "word/document.xml";
  const mainEntry = byName.get(main);
  if (!mainEntry) throw new Error("main document part not found");
  const dir = main.includes("/") ? main.slice(0, main.lastIndexOf("/") + 1) : "";

  const parts: PartMap = new Map();
  parts.set("/word/document.xml", await text(mainEntry));
  for (const e of entries) {
    if (!e.name.startsWith(dir)) continue;
    const rest = e.name.slice(dir.length);
    if (rest === "styles.xml" || rest === "numbering.xml" || /^theme\/theme\d*\.xml$/.test(rest)) {
      parts.set("/word/" + rest, await text(e));
    }
  }
  return parts;
}

/** RandomAccess over a file that can only be fetched in fixed-size slices (Office getFileAsync). */
export function slicedReader(
  size: number,
  sliceSize: number,
  getSlice: (index: number) => Promise<Uint8Array>
): RandomAccess & { slicesRead: number } {
  const cache = new Map<number, Uint8Array>();
  const reader = {
    size,
    slicesRead: 0,
    async read(offset: number, length: number): Promise<Uint8Array> {
      if (length <= 0) return new Uint8Array(0);
      if (offset < 0 || offset + length > size) throw new Error("read outside the file");
      const first = Math.floor(offset / sliceSize);
      const last = Math.floor((offset + length - 1) / sliceSize);
      const out = new Uint8Array(length);
      for (let i = first; i <= last; i++) {
        let s = cache.get(i);
        if (!s) {
          s = await getSlice(i);
          cache.set(i, s);
          reader.slicesRead++;
        }
        const sliceStart = i * sliceSize;
        const from = Math.max(offset, sliceStart);
        const to = Math.min(offset + length, sliceStart + s.length);
        out.set(s.subarray(from - sliceStart, to - sliceStart), from - offset);
      }
      return out;
    },
  };
  return reader;
}
