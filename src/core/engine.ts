/** Runs the enabled rules over a DocModel and turns raw results into navigable issues. */
import { Msg, msg, renderMsg } from "../i18n";
import { createSharedAnalysis } from "./analysis";
import { LinterConfig } from "./config";
import { hash, normText, truncate } from "./text";
import { DocModel, Issue, IssueTarget, RawIssue, Rule, Severity } from "./types";

export interface EngineResult {
  issues: Issue[];
  counts: Record<Severity, number>;
  /** Rules that could not run (e.g. need document XML that was unavailable), with the reason. */
  skipped: { ruleId: string; reason: string }[];
  notes: Msg[];
  ms: number;
}

const now = () => (typeof performance !== "undefined" ? performance.now() : Date.now());

function nextNonEmptyText(model: DocModel, index: number): string {
  for (let i = index + 1; i < model.paragraphs.length && i <= index + 50; i++) {
    const t = model.paragraphs[i].text;
    if (normText(t)) return truncate(t, 200);
  }
  return "";
}

export function runRules(model: DocModel, config: LinterConfig, rules: Rule[]): EngineResult {
  const t0 = now();
  const shared = createSharedAnalysis(model, config.conventions);
  const issues: Issue[] = [];
  const skipped: EngineResult["skipped"] = [];
  const notes = [...model.notes];
  const seen = new Map<string, number>();

  for (const rule of rules) {
    const rc = config.rules[rule.id];
    if (!rc?.enabled) continue;
    if (rule.requiresOoxml && !model.ooxmlAvailable) {
      skipped.push({ ruleId: rule.id, reason: "needs the document XML, which could not be read" });
      continue;
    }
    let raw: RawIssue[] = [];
    try {
      raw = rule.run({
        model,
        options: { ...rule.defaultOptions, ...rc.options },
        conventions: config.conventions,
        shared,
      });
    } catch (e) {
      notes.push(msg("ruleFailed", { ruleId: rule.id, error: (e as Error).message }));
    }
    raw.sort((a, b) => a.paragraphIndex - b.paragraphIndex);
    for (const ri of raw) {
      const p = model.paragraphs[ri.paragraphIndex];
      if (!p) continue;
      const nextText = nextNonEmptyText(model, p.index);
      const textKey = normText(p.text);
      // Fingerprint: stable across edits elsewhere in the document; short texts use their neighbour too.
      // The message counts in its English form, so the id is the same in every language.
      const base = `${rule.id}|${hash(textKey)}|${textKey.length < 12 ? hash(normText(nextText)) : ""}|${hash(renderMsg(ri.message))}`;
      const n = (seen.get(base) ?? 0) + 1;
      seen.set(base, n);
      const target: IssueTarget = {
        paragraphIndex: p.index,
        text: p.text,
        nextText,
        uid: p.uid,
        kind: ri.kind ?? "paragraph",
        highlightText: ri.highlightText,
      };
      issues.push({
        id: n > 1 ? `${base}#${n}` : base,
        ruleId: rule.id,
        severity: rc.severity,
        message: ri.message,
        snippet: ri.snippet ?? (truncate(p.text, 90) || msg("emptyParagraph")),
        target,
      });
    }
  }

  const counts: Record<Severity, number> = { error: 0, warning: 0, info: 0 };
  for (const i of issues) counts[i.severity]++;
  return { issues, counts, skipped, notes, ms: Math.round(now() - t0) };
}
