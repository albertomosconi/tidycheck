/** React access to the current language: `const { t, m, rule, option } = useI18n()`. */
import * as React from "react";
import { DICTS, Dict, Lang, Msg, optionText, OptionText, renderWith, ruleText, RuleText } from "../i18n";

export interface I18n {
  lang: Lang;
  /** The dictionary (UI texts in `t.ui`). */
  t: Dict;
  /** Renders a message from the core or the controller (plain strings pass through). */
  m(x: Msg | string): string;
  rule(ruleId: string): RuleText;
  /** Texts of a rule option, or of a document convention when `ruleId` is null. */
  option(ruleId: string | null, key: string): OptionText;
}

export function makeI18n(lang: Lang): I18n {
  const t = DICTS[lang];
  return {
    lang,
    t,
    m: (x) => renderWith(t, x),
    rule: (id) => ruleText(t, id),
    option: (id, key) => optionText(t, id, key),
  };
}

const I18nContext = React.createContext<I18n>(makeI18n("en"));

export const I18nProvider = I18nContext.Provider;

export function useI18n(): I18n {
  return React.useContext(I18nContext);
}
