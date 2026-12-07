/**
 * Runs the full pipeline (docx -> OOXML -> DocModel -> rules) on the generated test documents and
 * compares with test/docs/expected.json. The same expectations are checked inside Word by the e2e test.
 *
 * After an intended change, regenerate with:  UPDATE_EXPECTED=1 npx vitest run test/docs.test.ts
 * and review the diff of expected.json.
 */
import fs from "node:fs";
import path from "node:path";
import { describe, expect, test } from "vitest";
import { normText } from "../src/core/text";
import { DOCS_DIR, lint, modelFromDocx } from "./helpers/docx";

const EXPECTED_FILE = path.join(DOCS_DIR, "expected.json");
const DOCS = ["clean.docx", "headings.docx", "captions.docx", "styles.docx", "long-thesis.docx"];

type Expected = Record<string, { rule: string; text: string }[]>;

/** Issue signature independent of paragraph indices: rule + start of the paragraph text. */
export function signature(ruleId: string, paragraphText: string) {
  return { rule: ruleId, text: normText(paragraphText).slice(0, 30) };
}

const update = process.env.UPDATE_EXPECTED === "1";
const expected: Expected = fs.existsSync(EXPECTED_FILE) ? JSON.parse(fs.readFileSync(EXPECTED_FILE, "utf8")) : {};
const actualAll: Expected = {};

describe("generated test documents", () => {
  for (const doc of DOCS) {
    test(doc, async () => {
      const model = await modelFromDocx(path.join(DOCS_DIR, doc));
      const result = lint(model);
      expect(model.notes).toEqual([]);
      const actual = result.issues.map((i) => signature(i.ruleId, i.target.text));
      actualAll[doc] = actual;
      if (update) return;
      expect(actual).toEqual(expected[doc]);
    });
  }

  test("clean document has no issues", () => {
    expect(expected["clean.docx"]).toEqual([]);
  });

  test("every rule is triggered by at least one document", async () => {
    const { ALL_RULES } = await import("../src/core/rules");
    const triggered = new Set(Object.values(expected).flatMap((list) => list.map((i) => i.rule)));
    for (const r of ALL_RULES) expect(triggered.has(r.id), r.id).toBe(true);
  });

  test("long document is analysed quickly", async () => {
    const t0 = performance.now();
    const model = await modelFromDocx(path.join(DOCS_DIR, "long-thesis.docx"));
    lint(model);
    const ms = performance.now() - t0;
    expect(model.paragraphs.length).toBeGreaterThan(1500);
    expect(ms).toBeLessThan(3000);
  });

  test.runIf(update)("write expected.json", () => {
    fs.writeFileSync(EXPECTED_FILE, JSON.stringify(actualAll, null, 1) + "\n");
  });
});
