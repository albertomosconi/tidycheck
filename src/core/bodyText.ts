/**
 * Paragraph texts from Word's body.text.
 *
 * Loading paragraph.text for every paragraph costs Word a property per paragraph (about 120 ms on a
 * 1,800-paragraph thesis); body.text returns the same characters as one string in a quarter of that.
 * In body.text, a paragraph ends with "\r"; inside a table, a cell ends with "\t" instead and every
 * row with one more "\t" (Word occasionally reports "\n" for either separator). The OOXML walker
 * knows where the paragraphs, cells and rows are, so the string can be cut back into paragraphs.
 */
import { normText } from "./text";

export interface ParagraphShape {
  /** Text as seen in the OOXML (used to verify the split and to find cell ends when a cell contains tabs). */
  text: string;
  /** Table nesting depth, 0 outside tables. */
  tableDepth: number;
  /** In a table: 1 = last paragraph of a cell, 2 = last paragraph of a row, 0 = followed by another paragraph of the cell. */
  cellEnd: 0 | 1 | 2;
}

const CR = 13;
const LF = 10;
const TAB = 9;

/**
 * Splits body.text into one text per paragraph of `shapes` (same order as body.paragraphs).
 * Returns null when the text does not line up with the structure (nested tables, content that Word
 * and the XML disagree on); the caller then loads paragraph.text instead.
 */
export function splitBodyText(bodyText: string, shapes: ParagraphShape[]): string[] | null {
  const n = shapes.length;
  const len = bodyText.length;
  const out = new Array<string>(n);
  let pos = 0;
  let mismatches = 0;
  for (let k = 0; k < n; k++) {
    const s = shapes[k];
    if (s.tableDepth > 1) return null; // nested tables: separator format not established
    let end: number;
    let seps: number;
    if (s.tableDepth === 0 || s.cellEnd === 0) {
      end = pos;
      while (end < len) {
        const c = bodyText.charCodeAt(end);
        if (c === CR || c === LF) break;
        end++;
      }
      if (end === len && k !== n - 1) return null;
      seps = end < len ? 1 : 0;
    } else {
      // A cell's text can contain tabs: use the OOXML text when Word's matches it, else the next separator.
      seps = s.cellEnd;
      const exp = s.text;
      if (bodyText.startsWith(exp, pos) && cellSeparators(bodyText, pos + exp.length, seps)) {
        end = pos + exp.length;
      } else {
        end = pos;
        while (end < len) {
          const c = bodyText.charCodeAt(end);
          if (c === TAB || c === LF || c === CR) break;
          end++;
        }
        if (!cellSeparators(bodyText, end, seps)) return null;
      }
    }
    const text = bodyText.slice(pos, end);
    if (text !== s.text && normText(text) !== normText(s.text)) mismatches++;
    out[k] = text;
    pos = end + seps;
  }
  if (pos < len) return null;
  // Word and the XML legitimately differ on a few paragraphs (e.g. footnote marks); many differences
  // mean the split went wrong.
  if (mismatches > Math.max(3, n * 0.05)) return null;
  return out;
}

function cellSeparators(text: string, at: number, count: number): boolean {
  if (at + count > text.length) return false;
  for (let i = 0; i < count; i++) {
    const c = text.charCodeAt(at + i);
    if (c !== TAB && c !== LF) return false;
  }
  return true;
}
