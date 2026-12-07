/** Languages, dictionaries and message rendering. Host independent (no Office.js). */
import { Dict, en } from "./en";
import { it } from "./it";
import { isMsg, Msg } from "./msg";
import { Lang, LangPref, OptionText, RuleText } from "./types";

export { msg, isMsg } from "./msg";
export type { Msg, MsgKey, MsgParam } from "./msg";
export type { Dict } from "./en";
export type { Lang, LangPref, OptionText, RuleText } from "./types";

export const LANGS: Lang[] = ["en", "it"];
export const DICTS: Record<Lang, Dict> = { en, it };

/** "it-IT", "it", "IT_ch" -> "it"; undefined when the language isn't supported. */
export function matchLang(tag: string | null | undefined): Lang | undefined {
  const base = (tag ?? "").trim().toLowerCase().split(/[-_]/)[0];
  return LANGS.find((l) => l === base);
}

/**
 * The language to show: the user's choice, else the host's language (Word's display language),
 * else the first supported system/browser language, else English.
 */
export function resolveLang(
  pref: LangPref,
  hostLang?: string,
  systemLangs: readonly string[] = []
): Lang {
  if (pref !== "auto") return pref;
  return matchLang(hostLang) ?? systemLangs.map(matchLang).find((l): l is Lang => !!l) ?? "en";
}

/** Renders a message (or passes plain text through) in the given dictionary. */
export function renderWith(dict: Dict, m: Msg | string): string {
  if (typeof m === "string") return m;
  const entry = (
    dict.msg as unknown as Record<string, string | ((p: Record<string, unknown>) => string)>
  )[m.key];
  if (entry === undefined) return m.key;
  if (typeof entry === "string") return entry;
  const params: Record<string, unknown> = {};
  for (const [k, v] of Object.entries(m.params ?? {})) {
    params[k] = Array.isArray(v)
      ? v.map((x) => renderWith(dict, x))
      : isMsg(v)
        ? renderWith(dict, v)
        : v;
  }
  return entry(params);
}

/** Renders a message in a language (English by default: the form used for issue ids and errors). */
export function renderMsg(m: Msg | string, lang: Lang = "en"): string {
  return renderWith(DICTS[lang], m);
}

/** An error carrying a translatable message; `message` is the English text. */
export class MsgError extends Error {
  constructor(readonly msg: Msg) {
    super(renderMsg(msg));
    this.name = "MsgError";
  }
}

/** Texts of a rule; falls back to the id for an unknown rule. */
export function ruleText(dict: Dict, ruleId: string): RuleText {
  return (dict.rules as Record<string, RuleText>)[ruleId] ?? { name: ruleId, description: "" };
}

/** Texts of a rule option, or of a document convention when `ruleId` is null. */
export function optionText(dict: Dict, ruleId: string | null, key: string): OptionText {
  const texts =
    ruleId === null
      ? (dict.conventions as Record<string, OptionText>)
      : ruleText(dict, ruleId).options;
  return texts?.[key] ?? { label: key };
}
