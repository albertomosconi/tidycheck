/** Languages of the user interface. */
export type Lang = "en" | "it";
/** What the user chose: a language, or "auto" (Word's language, then the system's). */
export type LangPref = "auto" | Lang;

/** Texts of a rule in one language (keyed by rule id in the dictionaries). */
export interface RuleText {
  name: string;
  description: string;
  options?: Record<string, OptionText>;
}

/** Texts of a rule option or document convention; `choices` labels the values of a select. */
export interface OptionText {
  label: string;
  help?: string;
  choices?: Record<string, string>;
}
