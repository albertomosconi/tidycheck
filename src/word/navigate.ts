/* global Word */
/**
 * Click-to-jump. The paragraph is re-found at click time so edits made after the check don't
 * break navigation:
 *   1. by uniqueLocalId (WordApi 1.6) when available,
 *   2. otherwise by the stored index, verified against the stored text,
 *   3. otherwise by searching for the same text nearest to the stored index ("moved").
 */
import { normText } from "../core/text";
import { IssueTarget } from "../core/types";
import { Capabilities } from "./capabilities";

export type NavStatus = "ok" | "moved" | "edited" | "notFound" | "error";

export interface NavResult {
  status: NavStatus;
  /** Index where the paragraph was found (for "moved"). */
  index?: number;
  message?: string;
}

function textMatches(texts: string[], i: number, key: string, nextKey: string): boolean {
  if (normText(texts[i]) !== key) return false;
  if (key.length >= 12 || !nextKey) return true;
  // Short/empty paragraph: also check the next non-empty paragraph.
  for (let j = i + 1; j < texts.length && j <= i + 50; j++) {
    const n = normText(texts[j]);
    if (n) return n === nextKey;
  }
  return false;
}

/** Word search strings are limited to 255 characters and ^ is a special character. */
const MAX_SEARCH = 200;
const escapeSearch = (t: string) => t.replace(/\^/g, "^^");

/**
 * Selects `text` inside the paragraph. Long text is found by searching its start and its end and
 * expanding the first range to the second. Returns false when the text can't be found.
 */
async function selectWithin(
  context: Word.RequestContext,
  para: Word.Paragraph,
  text: string
): Promise<boolean> {
  // Tabs and line breaks can't be searched as typed; use the text before the first / after the last one.
  const parts = text.split(/[\t\v\r\n\f]+/).filter((s) => s.trim());
  if (!parts.length) return false;
  const first = parts[0].trimStart();
  const last = parts[parts.length - 1].trimEnd();
  const opts = { matchCase: true };
  try {
    if (parts.length === 1 && first.length <= MAX_SEARCH) {
      const found = para.search(escapeSearch(first), opts);
      found.load("items");
      await context.sync();
      if (!found.items.length) return false;
      found.items[0].select("Select");
      return true;
    }
    const headText =
      first.length <= MAX_SEARCH ? first : first.slice(0, MAX_SEARCH).replace(/\s+\S*$/, "");
    const tailText =
      last.length <= MAX_SEARCH ? last : last.slice(-MAX_SEARCH).replace(/^\S*\s+/, "");
    const head = para.search(escapeSearch(headText), opts);
    const tail = para.search(escapeSearch(tailText), opts);
    head.load("items");
    tail.load("items");
    await context.sync();
    if (!head.items.length) return false;
    const start = head.items[0];
    const order = tail.items.map((r) => r.compareLocationWith(start));
    await context.sync();
    const end = tail.items.find(
      (_, i) => order[i].value !== "Before" && order[i].value !== "AdjacentBefore"
    );
    (end ? start.expandTo(end) : start).select("Select");
    return true;
  } catch {
    return false;
  }
}

export async function navigateTo(target: IssueTarget, caps: Capabilities): Promise<NavResult> {
  try {
    return await Word.run(async (context) => {
      let para: Word.Paragraph | null = null;
      let result: NavResult = { status: "ok", index: target.paragraphIndex };
      const key = normText(target.text);
      const nextKey = normText(target.nextText);

      if (caps.uniqueLocalId && target.uid) {
        try {
          const p = context.document.getParagraphByUniqueLocalId(target.uid);
          p.load("text");
          await context.sync();
          para = p;
          if (normText(p.text) !== key) result = { status: "edited" };
        } catch {
          para = null; // deleted (or id unknown): fall back to index + text
        }
      }

      if (!para) {
        const paragraphs = context.document.body.paragraphs;
        paragraphs.load("items/text");
        await context.sync();
        const texts = paragraphs.items.map((p) => p.text);
        const i = target.paragraphIndex;
        if (i < texts.length && textMatches(texts, i, key, nextKey)) {
          para = paragraphs.items[i];
        } else {
          for (let d = 1; d < texts.length; d++) {
            const cands = [i - d, i + d].filter((k) => k >= 0 && k < texts.length);
            if (!cands.length && i - d < 0 && i + d >= texts.length) break;
            const hit = cands.find((k) => textMatches(texts, k, key, nextKey));
            if (hit !== undefined) {
              para = paragraphs.items[hit];
              result = { status: "moved", index: hit };
              break;
            }
          }
        }
      }

      if (!para) {
        return {
          status: "notFound",
          message:
            "This paragraph can’t be found any more – it was probably edited or deleted. Run the check again.",
        } as NavResult;
      }

      let selected = false;
      if (target.kind === "table") {
        const table = para.parentTableOrNullObject;
        table.load("isNullObject");
        await context.sync();
        if (!table.isNullObject) {
          table.select("Select");
          selected = true;
        }
      } else if (target.highlightText && normText(target.highlightText) !== normText(para.text)) {
        selected = await selectWithin(context, para, target.highlightText); // else: select the paragraph
      }
      if (!selected) para.select("Select");
      await context.sync();

      if (result.status === "moved") {
        result.message = `The document changed since the check: this paragraph moved (from #${target.paragraphIndex + 1} to #${(result.index ?? 0) + 1}). Run the check again to refresh the list.`;
      } else if (result.status === "edited") {
        result.message =
          "This paragraph was edited after the check. Run the check again to see if the problem is fixed.";
      }
      return result;
    });
  } catch (e) {
    return { status: "error", message: "Could not select the paragraph: " + (e as Error).message };
  }
}
