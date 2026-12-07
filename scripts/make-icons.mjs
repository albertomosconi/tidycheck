/**
 * Draws the add-in icons (assets/icon-*.png): a page with text lines and a green check badge.
 * No image libraries needed: shapes are rasterised with 4x4 supersampling and written as PNG with zlib.
 *   node scripts/make-icons.mjs
 */
import fs from "node:fs";
import path from "node:path";
import zlib from "node:zlib";
import { fileURLToPath } from "node:url";

const OUT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../assets");

const hex = (h) => [parseInt(h.slice(1, 3), 16), parseInt(h.slice(3, 5), 16), parseInt(h.slice(5, 7), 16), 255];
const BG = hex("#1f4e8c");
const PAGE = hex("#ffffff");
const LINE = hex("#9fb4d4");
const HEAD = hex("#1f4e8c");
const GREEN = hex("#2e9d5b");
const WHITE = hex("#ffffff");

function roundRect(x0, y0, x1, y1, r) {
  return (x, y) => {
    const dx = Math.max(x0 + r - x, 0, x - (x1 - r));
    const dy = Math.max(y0 + r - y, 0, y - (y1 - r));
    return x >= x0 && x <= x1 && y >= y0 && y <= y1 && dx * dx + dy * dy <= r * r;
  };
}
const circle = (cx, cy, r) => (x, y) => (x - cx) ** 2 + (y - cy) ** 2 <= r * r;
function segment(ax, ay, bx, by, w) {
  return (x, y) => {
    const vx = bx - ax;
    const vy = by - ay;
    const t = Math.max(0, Math.min(1, ((x - ax) * vx + (y - ay) * vy) / (vx * vx + vy * vy)));
    return (x - ax - t * vx) ** 2 + (y - ay - t * vy) ** 2 <= (w / 2) ** 2;
  };
}

/** Painter's order; small icons drop the text lines that would only blur. */
function layers(size) {
  const L = [
    [roundRect(0.03, 0.03, 0.97, 0.97, 0.18), BG],
    [roundRect(0.2, 0.13, 0.7, 0.83, 0.05), PAGE],
  ];
  if (size >= 32) {
    L.push([roundRect(0.28, 0.24, 0.55, 0.31, 0.02), HEAD]);
    for (const y of [0.4, 0.5, 0.6]) L.push([roundRect(0.28, y, 0.62, y + 0.05, 0.02), LINE]);
  } else {
    L.push([roundRect(0.3, 0.27, 0.6, 0.36, 0.02), HEAD]);
  }
  L.push(
    [circle(0.7, 0.72, 0.25), BG],
    [circle(0.7, 0.72, 0.205), GREEN],
    [segment(0.6, 0.725, 0.67, 0.795, 0.065), WHITE],
    [segment(0.67, 0.795, 0.8, 0.645, 0.065), WHITE]
  );
  return L;
}

function render(size) {
  const ss = 4;
  const L = layers(size);
  const px = Buffer.alloc(size * size * 4);
  for (let y = 0; y < size; y++) {
    for (let x = 0; x < size; x++) {
      const acc = [0, 0, 0, 0];
      for (let sy = 0; sy < ss; sy++) {
        for (let sx = 0; sx < ss; sx++) {
          const u = (x + (sx + 0.5) / ss) / size;
          const v = (y + (sy + 0.5) / ss) / size;
          let c = [0, 0, 0, 0];
          for (const [inside, color] of L) if (inside(u, v)) c = color;
          // premultiplied accumulation keeps the transparent corners clean
          acc[0] += c[0] * c[3];
          acc[1] += c[1] * c[3];
          acc[2] += c[2] * c[3];
          acc[3] += c[3];
        }
      }
      const a = acc[3] / (ss * ss);
      const i = (y * size + x) * 4;
      px[i] = acc[3] ? Math.round(acc[0] / acc[3]) : 0;
      px[i + 1] = acc[3] ? Math.round(acc[1] / acc[3]) : 0;
      px[i + 2] = acc[3] ? Math.round(acc[2] / acc[3]) : 0;
      px[i + 3] = Math.round(a);
    }
  }
  return png(size, size, px);
}

const CRC = new Int32Array(256).map((_, n) => {
  let c = n;
  for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
  return c;
});
function crc32(buf) {
  let c = -1;
  for (const b of buf) c = CRC[(c ^ b) & 0xff] ^ (c >>> 8);
  return (c ^ -1) >>> 0;
}
function chunk(type, data) {
  const len = Buffer.alloc(4);
  len.writeUInt32BE(data.length);
  const td = Buffer.concat([Buffer.from(type), data]);
  const crc = Buffer.alloc(4);
  crc.writeUInt32BE(crc32(td));
  return Buffer.concat([len, td, crc]);
}
function png(w, h, rgba) {
  const raw = Buffer.alloc((w * 4 + 1) * h);
  for (let y = 0; y < h; y++) rgba.copy(raw, y * (w * 4 + 1) + 1, y * w * 4, (y + 1) * w * 4);
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(w, 0);
  ihdr.writeUInt32BE(h, 4);
  ihdr[8] = 8; // bit depth
  ihdr[9] = 6; // RGBA
  return Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk("IHDR", ihdr),
    chunk("IDAT", zlib.deflateSync(raw, { level: 9 })),
    chunk("IEND", Buffer.alloc(0)),
  ]);
}

for (const size of [16, 32, 64, 80, 128]) fs.writeFileSync(path.join(OUT, `icon-${size}.png`), render(size));
fs.writeFileSync(path.join(OUT, "logo-filled.png"), render(300));
console.log("icons written to", OUT);
