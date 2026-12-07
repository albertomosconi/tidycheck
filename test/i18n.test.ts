/** Translations: completeness, language choice, and messages rendered in every language. */
import fs from "node:fs";
import path from "node:path";
import { describe, expect, test } from "vitest";
import { CONVENTION_DEFS } from "../src/core/config";
import { ALL_RULES } from "../src/core/rules";
import { Issue } from "../src/core/types";
import { DICTS, LANGS, Msg, optionText, renderMsg, resolveLang, ruleText } from "../src/i18n";
import { DOCS_DIR, lint, modelFromDocx, modelFromXml } from "./helpers/docx";
import { h, p, run, STYLES_XML } from "./helpers/xml";

describe("dictionaries", () => {
  test.each(LANGS)("%s has a name, description and option texts for every rule", (lang) => {
    const t = DICTS[lang];
    expect(Object.keys(t.rules).sort()).toEqual(ALL_RULES.map((r) => r.id).sort());
    for (const rule of ALL_RULES) {
      const text = ruleText(t, rule.id);
      expect(text.name, rule.id).toBeTruthy();
      expect(text.description, rule.id).toBeTruthy();
      expect(Object.keys(text.options ?? {}).sort(), rule.id).toEqual(rule.optionDefs.map((d) => d.key).sort());
      for (const def of rule.optionDefs) {
        const o = optionText(t, rule.id, def.key);
        expect(o.label, `${rule.id}.${def.key}`).toBeTruthy();
        if (def.type === "select") expect(Object.keys(o.choices ?? {}).sort()).toEqual([...def.choices].sort());
      }
    }
    for (const def of CONVENTION_DEFS) expect(optionText(t, null, def.key).label, def.key).toBeTruthy();
  });
});

describe("language choice", () => {
  test("an explicit choice wins", () => {
    expect(resolveLang("it", "en-US", ["en-US"])).toBe("it");
    expect(resolveLang("en", "it-IT", ["it-IT"])).toBe("en");
  });
  test("automatic: Word's language, then the system's, then English", () => {
    expect(resolveLang("auto", "it-IT", ["en-US"])).toBe("it");
    expect(resolveLang("auto", "en-GB", ["it-IT"])).toBe("en");
    expect(resolveLang("auto", "de-DE", ["fr-FR", "it-CH", "en"])).toBe("it");
    expect(resolveLang("auto", undefined, ["IT"])).toBe("it");
    expect(resolveLang("auto", "de-DE", ["fr-FR"])).toBe("en");
    expect(resolveLang("auto")).toBe("en");
  });
});

async function allDocIssues(): Promise<{ issues: Issue[]; notes: Msg[] }> {
  const issues: Issue[] = [];
  const notes: Msg[] = [];
  for (const f of fs.readdirSync(DOCS_DIR).filter((x) => x.endsWith(".docx"))) {
    const r = lint(await modelFromDocx(path.join(DOCS_DIR, f)));
    issues.push(...r.issues);
    notes.push(...r.notes);
  }
  return { issues, notes };
}

describe("rendering", () => {
  test("every issue of the test documents (all rules) renders in Italian, unlike its English text", async () => {
    const { issues } = await allDocIssues();
    expect(new Set(issues.map((i) => i.ruleId)).size).toBe(ALL_RULES.length);
    const msgKeys = new Set<string>();
    for (const i of issues) {
      const en = renderMsg(i.message, "en");
      const it = renderMsg(i.message, "it");
      expect(it, en).not.toBe(en);
      expect(it, en).not.toMatch(/undefined|NaN|\[object/);
      expect(renderMsg(i.snippet, "it")).not.toMatch(/undefined|NaN|\[object/);
      msgKeys.add(i.message.key);
    }
    expect(msgKeys.size).toBeGreaterThan(15);
  });

  test("Italian uses decimal commas and Italian Word names", () => {
    const issues = lint(
      modelFromXml(
        [h(1, "A"), h(3, "B"), p("x x x x x x x x x x x x x", { pPr: `<w:spacing w:line="360" w:lineRule="auto"/>` })].join(""),
        STYLES_XML
      )
    ).issues;
    const it = issues.map((i) => renderMsg(i.message, "it"));
    expect(it).toContain("Titolo 3 subito dopo Titolo 1: manca il livello 2.");
    expect(it.find((m) => m.includes("interlinea"))).toContain("interlinea 1,5 righe");
  });

  test("ids don't depend on the language: they hash the English message", () => {
    const issue = lint(modelFromXml([h(1, "A"), h(3, "Skipped"), p(run("x"))].join(""), STYLES_XML)).issues.find(
      (i) => i.ruleId === "heading-skipped-level"
    )!;
    // Changing the English wording of a message changes this id (and resets "ignore" for that issue).
    expect(issue.id).toMatchInlineSnapshot(`"heading-skipped-level|lswqf|1y7mkjr|1k9tuuj"`);
  });
});
