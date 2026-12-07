import * as React from "react";
import {
  Accordion,
  AccordionHeader,
  AccordionItem,
  AccordionPanel,
  Button,
  Caption1,
  Divider,
  Dropdown,
  Field,
  makeStyles,
  Option,
  Subtitle2,
  Switch,
  Text,
  Textarea,
  tokens,
} from "@fluentui/react-components";
import { ArrowDownload16Regular, ArrowCounterclockwise16Regular, ArrowUpload16Regular, Copy16Regular } from "@fluentui/react-icons";
import { CONVENTION_DEFS, LinterConfig } from "../../core/config";
import { ALL_RULES } from "../../core/rules";
import { RuleCategory, Severity } from "../../core/types";
import { DICTS, LangPref, LANGS, Msg, MsgError } from "../../i18n";
import { LinterController, LinterState } from "../controller";
import { useI18n } from "../i18n";
import { OptionField } from "./OptionField";

const useStyles = makeStyles({
  root: { display: "flex", flexDirection: "column", gap: "12px", paddingBottom: "24px" },
  section: { display: "flex", flexDirection: "column", gap: "8px" },
  rule: {
    display: "flex",
    flexDirection: "column",
    gap: "4px",
    padding: "8px",
    border: `1px solid ${tokens.colorNeutralStroke2}`,
    borderRadius: tokens.borderRadiusMedium,
  },
  ruleTop: { display: "flex", alignItems: "center", gap: "6px", justifyContent: "space-between" },
  desc: { color: tokens.colorNeutralForeground3 },
  options: { display: "flex", flexDirection: "column", gap: "8px", paddingTop: "4px" },
  row: { display: "flex", gap: "6px", flexWrap: "wrap" },
  status: { color: tokens.colorNeutralForeground3, fontSize: tokens.fontSizeBase200 },
  hidden: { display: "none" },
});

/** Feedback of the export/import buttons: a fixed text, or an import error. */
type ShareMsg = { text: "imported" | "downloadHint" | "copied" | "copyFailed" } | { error: Msg | string };

function copyText(text: string): Promise<void> {
  if (navigator.clipboard?.writeText) return navigator.clipboard.writeText(text).catch(() => legacyCopy(text));
  return legacyCopy(text);
}

function legacyCopy(text: string): Promise<void> {
  const ta = document.createElement("textarea");
  ta.value = text;
  document.body.appendChild(ta);
  ta.select();
  const ok = document.execCommand("copy");
  ta.remove();
  return ok ? Promise.resolve() : Promise.reject(new Error("copy failed"));
}

interface Props {
  controller: LinterController;
  state: LinterState;
}

export function SettingsTab({ controller, state }: Props) {
  const s = useStyles();
  const { t, m, rule: ruleText, option } = useI18n();
  const { ui } = t;
  const { config, caps } = state;
  const styleOptions = React.useMemo(() => controller.styleOptions(), [controller, state.result, state.docStyles]);
  const fileInput = React.useRef<HTMLInputElement>(null);
  const [pasted, setPasted] = React.useState("");
  const [showJson, setShowJson] = React.useState(false);
  const [shareMsg, setShareMsg] = React.useState<ShareMsg | null>(null);

  const update = (fn: (c: LinterConfig) => void) => {
    const next: LinterConfig = JSON.parse(JSON.stringify(config));
    fn(next);
    controller.updateConfig(next);
  };

  const doImport = (json: string) => {
    try {
      controller.importConfigJson(json);
      setShareMsg({ text: "imported" });
      setPasted("");
    } catch (e) {
      setShareMsg({ error: e instanceof MsgError ? e.msg : (e as Error).message });
    }
  };

  const download = () => {
    const blob = new Blob([controller.exportConfigJson()], { type: "application/json" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = "tidycheck-config.json";
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 5000);
    setShareMsg({ text: "downloadHint" });
  };

  const categories: RuleCategory[] = ["headings", "captions", "styles"];
  const langLabel = (pref: LangPref) =>
    pref === "auto" ? ui.languageAuto(DICTS[state.autoLang].langName) : DICTS[pref].langName;

  return (
    <div className={s.root}>
      <div className={s.section}>
        <Subtitle2>{ui.general}</Subtitle2>
        <Field label={ui.language} hint={ui.languageHint} size="small">
          <Dropdown
            size="small"
            value={langLabel(state.langPref)}
            selectedOptions={[state.langPref]}
            onOptionSelect={(_, d) => d.optionValue && controller.setLanguage(d.optionValue as LangPref)}
            data-testid="language"
          >
            {(["auto", ...LANGS] as LangPref[]).map((pref) => (
              <Option key={pref} value={pref}>
                {langLabel(pref)}
              </Option>
            ))}
          </Dropdown>
        </Field>
        <Switch
          checked={config.autoRecheck}
          disabled={!caps.paragraphEvents}
          label={ui.autoRecheck}
          onChange={(_, d) => update((c) => (c.autoRecheck = d.checked))}
        />
        {!caps.paragraphEvents && (
          <Caption1 className={s.desc}>{ui.autoRecheckUnavailable}</Caption1>
        )}
        <span className={s.status}>
          {state.saveState === "saving"
            ? ui.saving
            : state.saveState === "error"
              ? ui.saveError
              : ui.savedInDocument}
        </span>
      </div>

      <Divider />
      <div className={s.section}>
        <Subtitle2>{ui.documentConventions}</Subtitle2>
        {CONVENTION_DEFS.map((def) => (
          <OptionField
            key={def.key}
            def={def}
            text={option(null, def.key)}
            value={(config.conventions as unknown as Record<string, unknown>)[def.key]}
            styleOptions={styleOptions}
            onChange={(v) => update((c) => ((c.conventions as unknown as Record<string, unknown>)[def.key] = v))}
          />
        ))}
      </div>

      {categories.map((cat) => (
        <div className={s.section} key={cat}>
          <Divider />
          <Subtitle2>{t.categories[cat]}</Subtitle2>
          {ALL_RULES.filter((r) => r.category === cat).map((rule) => {
            const rc = config.rules[rule.id];
            const text = ruleText(rule.id);
            return (
              <div className={s.rule} key={rule.id} data-testid={`rule-${rule.id}`}>
                <div className={s.ruleTop}>
                  <Switch
                    checked={rc.enabled}
                    label={<Text weight="semibold">{text.name}</Text>}
                    onChange={(_, d) => update((c) => (c.rules[rule.id].enabled = d.checked))}
                  />
                  <Dropdown
                    size="small"
                    style={{ minWidth: "96px" }}
                    aria-label={ui.severityFor(text.name)}
                    value={t.severity[rc.severity]}
                    selectedOptions={[rc.severity]}
                    disabled={!rc.enabled}
                    onOptionSelect={(_, d) => d.optionValue && update((c) => (c.rules[rule.id].severity = d.optionValue as Severity))}
                  >
                    {(["error", "warning", "info"] as Severity[]).map((sev) => (
                      <Option key={sev} value={sev}>
                        {t.severity[sev]}
                      </Option>
                    ))}
                  </Dropdown>
                </div>
                <Caption1 className={s.desc}>{text.description}</Caption1>
                {rule.optionDefs.length > 0 && rc.enabled && (
                  <Accordion collapsible>
                    <AccordionItem value="o">
                      <AccordionHeader size="small">{ui.options}</AccordionHeader>
                      <AccordionPanel>
                        <div className={s.options}>
                          {rule.optionDefs.map((def) => (
                            <OptionField
                              key={def.key}
                              def={def}
                              text={option(rule.id, def.key)}
                              value={rc.options[def.key] ?? rule.defaultOptions[def.key]}
                              styleOptions={styleOptions}
                              onChange={(v) => update((c) => (c.rules[rule.id].options[def.key] = v))}
                            />
                          ))}
                        </div>
                      </AccordionPanel>
                    </AccordionItem>
                  </Accordion>
                )}
              </div>
            );
          })}
        </div>
      ))}

      <Divider />
      <div className={s.section}>
        <Subtitle2>{ui.reuse}</Subtitle2>
        <Caption1 className={s.desc}>{ui.reuseHint}</Caption1>
        <div className={s.row}>
          <Button size="small" icon={<ArrowDownload16Regular />} onClick={download}>
            {ui.export}
          </Button>
          <Button
            size="small"
            icon={<Copy16Regular />}
            onClick={() =>
              copyText(controller.exportConfigJson())
                .then(() => setShareMsg({ text: "copied" }))
                .catch(() => {
                  setShowJson(true);
                  setShareMsg({ text: "copyFailed" });
                })
            }
          >
            {ui.copy}
          </Button>
          <Button size="small" icon={<ArrowUpload16Regular />} onClick={() => fileInput.current?.click()}>
            {ui.importFile}
          </Button>
          <input
            ref={fileInput}
            className={s.hidden}
            type="file"
            accept=".json,application/json"
            onChange={(e) => {
              const f = e.target.files?.[0];
              if (f) void f.text().then(doImport);
              e.target.value = "";
            }}
          />
          <Button size="small" appearance="subtle" onClick={() => setShowJson(!showJson)}>
            {showJson ? ui.hideText : ui.showText}
          </Button>
        </div>
        {showJson && (
          <>
            <Textarea readOnly value={controller.exportConfigJson()} resize="vertical" rows={6} />
            <Textarea
              placeholder={ui.pastePlaceholder}
              value={pasted}
              onChange={(_, d) => setPasted(d.value)}
              rows={4}
            />
            <Button size="small" disabled={!pasted.trim()} onClick={() => doImport(pasted)}>
              {ui.importPasted}
            </Button>
          </>
        )}
        {shareMsg && <Caption1>{"text" in shareMsg ? ui[shareMsg.text] : m(shareMsg.error)}</Caption1>}
        <div className={s.row}>
          <Button size="small" appearance="subtle" icon={<ArrowCounterclockwise16Regular />} onClick={() => void controller.resetConfig()}>
            {ui.resetDefaults}
          </Button>
        </div>
      </div>

      <Caption1 className={s.desc}>
        {ui.capabilities({
          host: caps.host,
          styles: caps.styles,
          ids: caps.uniqueLocalId,
          events: caps.paragraphEvents,
          file: caps.docxFile,
        })}
      </Caption1>
    </div>
  );
}
