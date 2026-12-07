/* global Office, localStorage, navigator */
/**
 * The panel's language: the user's choice (kept on this computer, not in the document, since a
 * document is often shared between people using different languages), else Word's display language,
 * else the system's.
 */
import { LangPref } from "../i18n";

const KEY = "tidyCheck.language";

export function loadLangPref(): LangPref {
  try {
    const v = localStorage.getItem(KEY);
    return v === "en" || v === "it" ? v : "auto";
  } catch {
    return "auto";
  }
}

export function saveLangPref(pref: LangPref): void {
  try {
    if (pref === "auto") localStorage.removeItem(KEY);
    else localStorage.setItem(KEY, pref);
  } catch {
    // Storage blocked: the choice lasts until the panel closes.
  }
}

/** Word's user-interface language, e.g. "it-IT". */
export function wordLanguage(): string | undefined {
  try {
    return Office.context.displayLanguage || undefined;
  } catch {
    return undefined;
  }
}

/** The system's (in Word on the web: the browser's) preferred languages. */
export function systemLanguages(): readonly string[] {
  try {
    return navigator.languages?.length ? navigator.languages : [navigator.language];
  } catch {
    return [];
  }
}
