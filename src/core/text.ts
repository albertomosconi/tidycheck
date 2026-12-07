/** Text helpers shared by the model builder, rules and navigation. */

// eslint-disable-next-line no-control-regex
const INVISIBLE = /[\s\u0000-\u001f\u007f\u00a0\u00ad\u200b-\u200f\u2028\u2029\ufeff]+/g;

/** Normalise for comparisons: drop whitespace/control/zero-width characters, lower-case. */
export function normText(s: string): string {
  return s.replace(INVISIBLE, "").toLowerCase();
}

/** Collapse whitespace and control characters for display. */
export function displayText(s: string): string {
  // eslint-disable-next-line no-control-regex
  return s.replace(/[\s\u0000-\u001f\u00a0]+/g, " ").trim();
}

export function truncate(s: string, max: number): string {
  const t = displayText(s);
  return t.length <= max ? t : t.slice(0, max - 1).trimEnd() + "…";
}

export function wordCount(s: string): number {
  const t = displayText(s);
  return t ? t.split(" ").length : 0;
}

/** FNV-1a 32-bit hash, base36. Used for stable issue fingerprints. */
export function hash(s: string): string {
  let h = 0x811c9dc5;
  for (let i = 0; i < s.length; i++) {
    h ^= s.charCodeAt(i);
    h = Math.imul(h, 0x01000193);
  }
  return (h >>> 0).toString(36);
}

export function escapeRegExp(s: string): string {
  return s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}
