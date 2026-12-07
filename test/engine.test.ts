/** Engine, fingerprints and configuration handling. */
import { describe, expect, test } from "vitest";
import { defaultConfig, exportConfig, importConfig, normalizeConfig } from "../src/core/config";
import { runRules } from "../src/core/engine";
import { buildDocModel } from "../src/core/model";
import { ALL_RULES } from "../src/core/rules";
import { renderMsg } from "../src/i18n";
import { lint, modelFromXml } from "./helpers/docx";
import { empty, h, p, STYLES_XML } from "./helpers/xml";

describe("engine", () => {
  test("issue ids are stable when unrelated paragraphs are inserted", () => {
    const a = lint(modelFromXml([h(1, "A"), h(3, "Skipped"), p("x")].join(""), STYLES_XML));
    const b = lint(modelFromXml([p("new intro"), p("more"), h(1, "A"), h(3, "Skipped"), p("x")].join(""), STYLES_XML));
    const idA = a.issues.find((i) => i.ruleId === "heading-skipped-level")!.id;
    const idB = b.issues.find((i) => i.ruleId === "heading-skipped-level")!.id;
    expect(idA).toBe(idB);
  });
  test("identical issues get distinct ids; navigation targets carry text context", () => {
    const r = lint(modelFromXml([p("a"), empty(), empty(), p("b"), empty(), empty(), p("c")].join(""), STYLES_XML));
    const empties = r.issues.filter((i) => i.ruleId === "empty-paragraphs");
    expect(empties).toHaveLength(2);
    expect(empties[0].id).not.toBe(empties[1].id);
    expect(empties[0].target.nextText).toBe("b");
  });
  test("disabled rules don't run; counts by severity", () => {
    const cfg = defaultConfig(ALL_RULES);
    cfg.rules["heading-skipped-level"].enabled = false;
    cfg.rules["heading-first-level"].severity = "error";
    const r = lint(modelFromXml([h(2, "A"), h(4, "B")].join(""), STYLES_XML), cfg);
    expect(r.issues.map((i) => i.ruleId)).toEqual(["heading-first-level"]);
    expect(r.counts).toEqual({ error: 1, warning: 0, info: 0 });
  });
  test("rules needing OOXML are skipped (and listed) without it", () => {
    const model = buildDocModel({ parts: new Map(), api: [{ text: "A", style: "Heading 2", styleBuiltIn: "Heading2" }] });
    const r = lint(model);
    expect(r.issues.map((i) => i.ruleId)).toEqual(["heading-first-level"]);
    expect(r.skipped.map((s) => s.ruleId)).toContain("caption-missing");
  });
  test("a crashing rule is reported as a note, not an exception", () => {
    const boom = { ...ALL_RULES[0], id: "boom", run: () => { throw new Error("kaput"); } };
    const cfg = defaultConfig([boom]);
    const r = runRules(modelFromXml(p("x"), STYLES_XML), cfg, [boom]);
    expect(renderMsg(r.notes[0])).toBe("Rule “boom” failed: kaput");
  });
});

describe("configuration", () => {
  test("defaults cover every rule with its default severity", () => {
    const cfg = defaultConfig(ALL_RULES);
    for (const r of ALL_RULES) expect(cfg.rules[r.id]).toMatchObject({ enabled: r.defaultEnabled, severity: r.defaultSeverity });
    expect(cfg.autoRecheck).toBe(false);
  });
  test("normalize drops unknown keys, coerces and clamps values", () => {
    const cfg = normalizeConfig(
      {
        autoRecheck: "yes",
        conventions: { figureLabels: "Figure, Fig.", captionStyle: 42 },
        rules: {
          "heading-first-level": { enabled: false, severity: "fatal", options: { topLevel: 99, bogus: 1 } },
          "caption-missing": { options: { figurePosition: "sideways", tablePosition: "below" } },
          "not-a-rule": { enabled: true },
        },
      },
      ALL_RULES
    );
    expect(cfg.autoRecheck).toBe(false);
    expect(cfg.conventions.figureLabels).toEqual(["Figure", "Fig."]);
    expect(cfg.conventions.captionStyle).toBe("builtin:Caption");
    expect(cfg.rules["heading-first-level"]).toMatchObject({ enabled: false, severity: "warning", options: { topLevel: 9 } });
    expect(cfg.rules["heading-first-level"].options).not.toHaveProperty("bogus");
    expect(cfg.rules["caption-missing"].options).toMatchObject({ figurePosition: "below", tablePosition: "below" });
    expect(cfg.rules).not.toHaveProperty("not-a-rule");
  });
  test("export / import round trip", () => {
    const cfg = defaultConfig(ALL_RULES);
    cfg.rules["empty-paragraphs"].options.maxConsecutive = 3;
    cfg.conventions.tableLabels = ["Tabelle"];
    expect(importConfig(exportConfig(cfg), ALL_RULES)).toEqual(cfg);
  });
  test("import rejects other JSON", () => {
    expect(() => importConfig("{nope", ALL_RULES)).toThrow(/not valid JSON/);
    expect(() => importConfig(JSON.stringify({ rules: {} }), ALL_RULES)).toThrow(/not a TidyCheck configuration/);
  });
});
