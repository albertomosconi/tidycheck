/**
 * Task-pane state and actions, independent of React (the UI subscribes to it, and the
 * end-to-end tests drive it through window.__tidyCheck).
 */
import { defaultConfig, exportConfig, importConfig, LinterConfig } from "../core/config";
import { EngineResult, runRules } from "../core/engine";
import { ALL_RULES } from "../core/rules";
import { Issue } from "../core/types";
import { Lang, LangPref, Msg, msg, resolveLang } from "../i18n";
import { Capabilities, detectCapabilities } from "../word/capabilities";
import { ChangeWatcher } from "../word/changeWatcher";
import { DocStyle, extractModel, ExtractTimings, loadDocumentStyles } from "../word/extract";
import { navigateTo, NavResult } from "../word/navigate";
import {
  clearConfig,
  loadConfig,
  loadIgnored,
  saveConfig,
  saveIgnored,
} from "../word/settingsStore";
import { loadLangPref, saveLangPref, systemLanguages, wordLanguage } from "./language";

export interface CheckResult extends EngineResult {
  timings: ExtractTimings;
  totalMs: number;
  paragraphCount: number;
  finishedAt: number;
  auto: boolean;
  /** Paragraph styles used in the document: [display name, built-in key]. */
  stylesInUse: { name: string; builtInKey?: string }[];
}

export interface Notice {
  intent: "info" | "warning" | "error" | "success";
  text: Msg | string;
}

export interface LinterState {
  caps: Capabilities;
  config: LinterConfig;
  configFromDocument: boolean;
  ignored: string[];
  result: CheckResult | null;
  running: boolean;
  notice: Notice | null;
  /** Issue id last navigated to (highlighted in the list). */
  activeIssueId: string | null;
  docStyles: DocStyle[] | null;
  saveState: "saved" | "saving" | "error";
  /** Language of the panel, the user's choice, and what "auto" resolves to (Word's, else the system's). */
  lang: Lang;
  langPref: LangPref;
  autoLang: Lang;
}

export interface StyleOption {
  value: string;
  label: string;
  inUse: boolean;
}

type Listener = () => void;

export class LinterController {
  private state: LinterState;
  private listeners = new Set<Listener>();
  private watcher: ChangeWatcher;
  private saveTimer: ReturnType<typeof setTimeout> | undefined;
  private rerunRequested = false;

  constructor() {
    const caps = detectCapabilities();
    const { config, fromDocument } = loadConfig(ALL_RULES);
    const langPref = loadLangPref();
    const autoLang = resolveLang("auto", wordLanguage(), systemLanguages());
    if (!caps.paragraphEvents) config.autoRecheck = false;
    this.state = {
      caps,
      config,
      configFromDocument: fromDocument,
      ignored: loadIgnored(),
      result: null,
      running: false,
      notice: caps.wordApi13 ? null : { intent: "error", text: msg("wordTooOld") },
      activeIssueId: null,
      docStyles: null,
      saveState: "saved",
      lang: langPref === "auto" ? autoLang : langPref,
      langPref,
      autoLang,
    };
    this.watcher = new ChangeWatcher(caps, () => void this.runCheck({ auto: true }));
  }

  async init(): Promise<void> {
    if (this.state.config.autoRecheck) await this.watcher.setActive(true).catch(() => undefined);
    const docStyles = await loadDocumentStyles(this.state.caps);
    this.set({ docStyles });
  }

  /* ---------------------------------------------------------------- store */

  getState = (): LinterState => this.state;

  subscribe = (l: Listener): (() => void) => {
    this.listeners.add(l);
    return () => this.listeners.delete(l);
  };

  private set(patch: Partial<LinterState>): void {
    this.state = { ...this.state, ...patch };
    this.listeners.forEach((l) => l());
  }

  /* ------------------------------------------------------------- language */

  setLanguage(pref: LangPref): void {
    saveLangPref(pref);
    this.set({ langPref: pref, lang: pref === "auto" ? this.state.autoLang : pref });
  }

  /** The system language changed (Word's own language only changes on restart). */
  refreshAutoLanguage(): void {
    const autoLang = resolveLang("auto", wordLanguage(), systemLanguages());
    if (autoLang === this.state.autoLang) return;
    this.set({ autoLang, lang: this.state.langPref === "auto" ? autoLang : this.state.lang });
  }

  /* --------------------------------------------------------------- checks */

  async runCheck(opts: { auto?: boolean } = {}): Promise<CheckResult | null> {
    if (this.state.running) {
      this.rerunRequested = true;
      return null;
    }
    if (!this.state.caps.wordApi13) return null;
    this.set({ running: true, notice: opts.auto ? this.state.notice : null });
    const t0 = performance.now();
    try {
      const { model, timings } = await extractModel(this.state.caps);
      const res = runRules(model, this.state.config, ALL_RULES);
      const styles = new Map<string, string | undefined>();
      for (const p of model.paragraphs)
        if (!styles.has(p.styleName)) styles.set(p.styleName, p.builtInKey);
      const result: CheckResult = {
        ...res,
        timings,
        totalMs: Math.round(performance.now() - t0),
        paragraphCount: model.paragraphs.length,
        finishedAt: Date.now(),
        auto: !!opts.auto,
        stylesInUse: [...styles].map(([name, builtInKey]) => ({ name, builtInKey })),
      };
      this.set({ result, running: false, activeIssueId: null });
      return result;
    } catch (e) {
      this.set({
        running: false,
        notice: { intent: "error", text: msg("checkFailed", { error: (e as Error).message }) },
      });
      return null;
    } finally {
      if (this.rerunRequested) {
        this.rerunRequested = false;
        void this.runCheck({ auto: true });
      }
    }
  }

  async navigate(issueId: string): Promise<NavResult> {
    const issue = this.state.result?.issues.find((i) => i.id === issueId);
    if (!issue) return { status: "error", message: msg("navUnknownIssue") };
    this.set({ activeIssueId: issueId });
    const res = await navigateTo(issue.target, this.state.caps);
    if (res.status === "moved" && res.index !== undefined && this.state.result) {
      // Remember the new position so the next click is fast.
      issue.target = { ...issue.target, paragraphIndex: res.index };
    }
    const notice: Notice | null =
      res.status === "ok"
        ? null
        : {
            intent: res.status === "moved" || res.status === "edited" ? "warning" : "error",
            text: res.message ?? res.status,
          };
    this.set({ notice });
    return res;
  }

  dismissNotice(): void {
    this.set({ notice: null });
  }

  /* -------------------------------------------------------------- ignores */

  async setIgnored(issue: Issue, ignored: boolean): Promise<void> {
    const set = new Set(this.state.ignored);
    if (ignored) set.add(issue.id);
    else set.delete(issue.id);
    this.set({ ignored: [...set] });
    await saveIgnored([...set]).catch(() => undefined);
  }

  async clearIgnored(): Promise<void> {
    this.set({ ignored: [] });
    await saveIgnored([]).catch(() => undefined);
  }

  /* --------------------------------------------------------------- config */

  updateConfig(config: LinterConfig): void {
    const autoChanged = config.autoRecheck !== this.state.config.autoRecheck;
    this.set({ config, saveState: "saving" });
    if (autoChanged) void this.watcher.setActive(config.autoRecheck);
    if (this.saveTimer) clearTimeout(this.saveTimer);
    this.saveTimer = setTimeout(() => {
      saveConfig(this.state.config)
        .then(() => this.set({ saveState: "saved", configFromDocument: true }))
        .catch(() => this.set({ saveState: "error" }));
    }, 600);
  }

  async resetConfig(): Promise<void> {
    const config = defaultConfig(ALL_RULES);
    await this.watcher.setActive(false);
    this.set({ config, configFromDocument: false });
    await clearConfig().catch(() => undefined);
  }

  exportConfigJson(): string {
    return exportConfig(this.state.config);
  }

  importConfigJson(json: string): void {
    const cfg = importConfig(json, ALL_RULES);
    if (!this.state.caps.paragraphEvents) cfg.autoRecheck = false;
    this.updateConfig(cfg);
    this.set({ notice: { intent: "success", text: msg("configImported") } });
  }

  /** Style choices for pickers: document styles (WordApi 1.5) + styles seen in the last check. */
  styleOptions(): StyleOption[] {
    const out = new Map<string, StyleOption>();
    for (const s of this.state.result?.stylesInUse ?? []) {
      const value = s.builtInKey ? `builtin:${s.builtInKey}` : s.name;
      out.set(s.name.toLowerCase(), { value, label: s.name, inUse: true });
    }
    for (const s of this.state.docStyles ?? []) {
      if (s.type !== "Paragraph" && s.type !== "paragraph") continue;
      const k = s.name.toLowerCase();
      if (!out.has(k)) out.set(k, { value: s.name, label: s.name, inUse: s.inUse });
    }
    return [...out.values()].sort(
      (a, b) => Number(b.inUse) - Number(a.inUse) || a.label.localeCompare(b.label)
    );
  }
}
