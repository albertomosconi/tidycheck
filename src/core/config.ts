/** Linter configuration: defaults, validation/merging, JSON import/export. */
import { Conventions, OptionDef, OptionValues, Rule, Severity, SEVERITIES } from "./types";

export interface RuleConfig {
  enabled: boolean;
  severity: Severity;
  options: OptionValues;
}

export interface LinterConfig {
  version: 1;
  conventions: Conventions;
  rules: Record<string, RuleConfig>;
  /** Re-run the check automatically (debounced) when the document changes. */
  autoRecheck: boolean;
}

export const DEFAULT_CONVENTIONS: Conventions = {
  captionStyle: "builtin:Caption",
  figureLabels: ["Figure"],
  tableLabels: ["Table"],
};

export const CONVENTION_DEFS: OptionDef[] = [
  {
    key: "captionStyle",
    label: "Caption style",
    help: "Paragraph style your captions should use. Styles based on it are accepted too.",
    type: "style",
    styleType: "paragraph",
  },
  {
    key: "figureLabels",
    label: "Figure caption labels",
    help: "Comma-separated. The first is the preferred label, e.g. “Figure”.",
    type: "textList",
  },
  {
    key: "tableLabels",
    label: "Table caption labels",
    help: "Comma-separated, e.g. “Table”.",
    type: "textList",
  },
];

export function defaultConfig(rules: Rule[]): LinterConfig {
  const cfg: LinterConfig = {
    version: 1,
    conventions: { ...DEFAULT_CONVENTIONS },
    rules: {},
    autoRecheck: false,
  };
  for (const r of rules) {
    cfg.rules[r.id] = {
      enabled: r.defaultEnabled,
      severity: r.defaultSeverity,
      options: structuredCopy(r.defaultOptions),
    };
  }
  return cfg;
}

function structuredCopy<T>(v: T): T {
  return JSON.parse(JSON.stringify(v)) as T;
}

/** Coerces a value to the option's type; returns undefined when it can't be used. */
export function coerceOption(def: OptionDef, v: unknown): unknown {
  switch (def.type) {
    case "boolean":
      return typeof v === "boolean" ? v : undefined;
    case "number": {
      const n = typeof v === "number" ? v : typeof v === "string" ? parseFloat(v) : NaN;
      if (!isFinite(n)) return undefined;
      return Math.min(def.max ?? Infinity, Math.max(def.min ?? -Infinity, n));
    }
    case "select":
      return typeof v === "string" && def.choices.some((c) => c.value === v) ? v : undefined;
    case "text":
    case "style":
      return typeof v === "string" ? v : undefined;
    case "textList":
    case "styleList":
      if (Array.isArray(v))
        return v
          .filter((x) => typeof x === "string")
          .map((x: string) => x.trim())
          .filter(Boolean);
      if (typeof v === "string")
        return v
          .split(",")
          .map((x) => x.trim())
          .filter(Boolean);
      return undefined;
    default:
      return undefined;
  }
}

/**
 * Merges an untrusted/partial config (from the document or an imported file) over the defaults.
 * Unknown rules/options are dropped, invalid values fall back to defaults.
 */
export function normalizeConfig(raw: unknown, rules: Rule[]): LinterConfig {
  const cfg = defaultConfig(rules);
  if (!raw || typeof raw !== "object") return cfg;
  const r = raw as Partial<LinterConfig> & Record<string, unknown>;
  if (typeof r.autoRecheck === "boolean") cfg.autoRecheck = r.autoRecheck;
  if (r.conventions && typeof r.conventions === "object") {
    for (const def of CONVENTION_DEFS) {
      const v = coerceOption(def, (r.conventions as unknown as Record<string, unknown>)[def.key]);
      if (v !== undefined) (cfg.conventions as unknown as Record<string, unknown>)[def.key] = v;
    }
  }
  if (r.rules && typeof r.rules === "object") {
    for (const rule of rules) {
      const rc = (r.rules as Record<string, Partial<RuleConfig>>)[rule.id];
      if (!rc || typeof rc !== "object") continue;
      const target = cfg.rules[rule.id];
      if (typeof rc.enabled === "boolean") target.enabled = rc.enabled;
      if (typeof rc.severity === "string" && SEVERITIES.includes(rc.severity as Severity))
        target.severity = rc.severity as Severity;
      if (rc.options && typeof rc.options === "object") {
        for (const def of rule.optionDefs) {
          const v = coerceOption(def, (rc.options as OptionValues)[def.key]);
          if (v !== undefined) target.options[def.key] = v;
        }
      }
    }
  }
  return cfg;
}

const EXPORT_MARKER = "thesis-linter-config";

export function exportConfig(cfg: LinterConfig): string {
  return JSON.stringify({ format: EXPORT_MARKER, ...cfg }, null, 2);
}

export function importConfig(json: string, rules: Rule[]): LinterConfig {
  let raw: unknown;
  try {
    raw = JSON.parse(json);
  } catch {
    throw new Error("This file is not valid JSON.");
  }
  if (
    !raw ||
    typeof raw !== "object" ||
    (raw as Record<string, unknown>).format !== EXPORT_MARKER
  ) {
    throw new Error("This file is not a Thesis Linter configuration.");
  }
  return normalizeConfig(raw, rules);
}
