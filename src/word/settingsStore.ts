/* global Office */
/**
 * Persists the configuration inside the document (Office.context.document.settings), so it
 * travels with the .docx. Changes are written when the user saves the document.
 */
import { LinterConfig, normalizeConfig } from "../core/config";
import { Rule } from "../core/types";

const CONFIG_KEY = "thesisLinter.config";
const IGNORED_KEY = "thesisLinter.ignored";

function settings(): Office.Settings | null {
  try {
    return Office.context.document.settings ?? null;
  } catch {
    return null;
  }
}

function save(): Promise<void> {
  const s = settings();
  if (!s) return Promise.resolve();
  return new Promise((resolve, reject) =>
    s.saveAsync((r) =>
      r.status === Office.AsyncResultStatus.Succeeded ? resolve() : reject(r.error)
    )
  );
}

export function loadConfig(rules: Rule[]): { config: LinterConfig; fromDocument: boolean } {
  const raw = settings()?.get(CONFIG_KEY);
  return { config: normalizeConfig(raw, rules), fromDocument: raw !== null && raw !== undefined };
}

export async function saveConfig(cfg: LinterConfig): Promise<void> {
  settings()?.set(CONFIG_KEY, cfg);
  await save();
}

export async function clearConfig(): Promise<void> {
  settings()?.remove(CONFIG_KEY);
  await save();
}

export function loadIgnored(): string[] {
  const raw = settings()?.get(IGNORED_KEY);
  return Array.isArray(raw) ? raw.filter((x) => typeof x === "string") : [];
}

export async function saveIgnored(ids: string[]): Promise<void> {
  settings()?.set(IGNORED_KEY, ids);
  await save();
}
