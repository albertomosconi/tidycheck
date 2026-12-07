/* global Office, DecompressionStream, Blob, Response */
/**
 * Reads the document's XML parts from the .docx that Word produces with getFileAsync, fetching
 * only the slices that contain them. Much faster than body.getOoxml() for documents with many
 * pictures, because getOoxml() returns every picture as base64 text.
 */
import { PartMap } from "../core/ooxml/package";
import { partsFromDocx, slicedReader } from "../core/ooxml/zip";

/**
 * Word writes document.xml first and styles/theme last, with the pictures in between: small slices
 * skip the pictures (1 MB slices transferred 2 MB of a 69 MB photo-heavy thesis, 256 KB slices 0.5 MB).
 */
const SLICE_SIZE = 256 * 1024;

async function inflateRaw(raw: Uint8Array): Promise<Uint8Array> {
  const stream = new Blob([raw as BlobPart])
    .stream()
    .pipeThrough(new DecompressionStream("deflate-raw"));
  return new Uint8Array(await new Response(stream).arrayBuffer());
}

function getFile(): Promise<Office.File> {
  return new Promise((resolve, reject) =>
    Office.context.document.getFileAsync(
      Office.FileType.Compressed,
      { sliceSize: SLICE_SIZE },
      (r) =>
        r.status === Office.AsyncResultStatus.Succeeded
          ? resolve(r.value)
          : reject(new Error(r.error.message))
    )
  );
}

function getSlice(file: Office.File, index: number): Promise<Uint8Array> {
  return new Promise((resolve, reject) =>
    file.getSliceAsync(index, (r) =>
      r.status === Office.AsyncResultStatus.Succeeded
        ? resolve(
            r.value.data instanceof Uint8Array
              ? r.value.data
              : new Uint8Array(r.value.data as number[])
          )
        : reject(new Error(r.error.message))
    )
  );
}

export interface DocxReadResult {
  parts: PartMap;
  bytesRead: number;
}

export async function readDocxParts(): Promise<DocxReadResult> {
  const file = await getFile();
  try {
    const reader = slicedReader(file.size, SLICE_SIZE, (i) => getSlice(file, i));
    const parts = await partsFromDocx(reader, inflateRaw);
    return {
      parts,
      bytesRead: Math.min(file.size, reader.slicesRead * SLICE_SIZE),
    };
  } finally {
    await new Promise<void>((resolve) => file.closeAsync(() => resolve()));
  }
}
