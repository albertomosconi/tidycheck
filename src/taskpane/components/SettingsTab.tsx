import * as React from "react";
import {
  Accordion,
  AccordionHeader,
  AccordionItem,
  AccordionPanel,
  Button,
  Caption1,
  Dialog,
  DialogActions,
  DialogBody,
  DialogContent,
  DialogSurface,
  DialogTitle,
  DialogTrigger,
  Divider,
  Dropdown,
  Field,
  makeStyles,
  MessageBar,
  MessageBarBody,
  MessageBarIntent,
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
  root: {
    flex: 1,
    minHeight: 0,
    overflowY: "auto",
    display: "flex",
    flexDirection: "column",
    gap: "12px",
    padding: "10px 12px 24px",
  },
  /** A failed save is shown at the top whatever the scroll position. */
  saveError: { position: "sticky", top: 0, zIndex: 2 },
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
type ShareText = "imported" | "downloadHint" | "copied" | "copyFailed";
type ShareMsg = { text: ShareText } | { error: Msg | string };

const SHARE_INTENT: Record<ShareText, MessageBarIntent> = {
  imported: "success",
  downloadHint: "info",
  copied: "success",
  copyFailed: "warning",
};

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
  const configText = React.useRef<HTMLTextAreaElement>(null);

  // Copying failed: the text is shown and selected, ready for Ctrl+C.
  React.useEffect(() => {
    if (shareMsg && "text" in shareMsg && shareMsg.text === "copyFailed") {
      configText.current?.focus();
      configText.current?.select();
    }
  }, [shareMsg]);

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
      {state.saveState === "error" && (
        <MessageBar intent="error" className={s.saveError}>
          <MessageBarBody>{ui.saveError}</MessageBarBody>
        </MessageBar>
      )}
      <div className={s.section}>
        <Subtitle2 as="h2">{ui.general}</Subtitle2>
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
        <Field hint={caps.paragraphEvents ? undefined : ui.autoRecheckUnavailable} size="small">
          <Switch
            checked={config.autoRecheck}
            disabled={!caps.paragraphEvents}
            label={ui.autoRecheck}
            onChange={(_, d) => update((c) => (c.autoRecheck = d.checked))}
          />
        </Field>
        <span className={s.status}>{state.saveState === "saving" ? ui.saving : ui.savedInDocument}</span>
      </div>

      <Divider />
      <div className={s.section}>
        <Subtitle2 as="h2">{ui.documentConventions}</Subtitle2>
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
          <Subtitle2 as="h2">{t.categories[cat]}</Subtitle2>
          {ALL_RULES.filter((r) => r.category === cat).map((rule) => {
            const rc = config.rules[rule.id];
            const text = ruleText(rule.id);
            const nameId = `rule-${rule.id}-name`;
            const descId = `rule-${rule.id}-desc`;
            return (
              <div
                className={s.rule}
                key={rule.id}
                role="group"
                aria-labelledby={nameId}
                data-testid={`rule-${rule.id}`}
              >
                <div className={s.ruleTop}>
                  <Switch
                    checked={rc.enabled}
                    label={
                      <Text weight="semibold" id={nameId}>
                        {text.name}
                      </Text>
                    }
                    aria-describedby={descId}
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
                <Caption1 className={s.desc} id={descId}>
                  {text.description}
                </Caption1>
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
        <Subtitle2 as="h2">{ui.reuse}</Subtitle2>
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
            <Field label={ui.configText} size="small">
              <Textarea ref={configText} readOnly value={controller.exportConfigJson()} resize="vertical" rows={6} />
            </Field>
            <Field label={ui.pasteLabel} size="small">
              <Textarea
                placeholder={ui.pastePlaceholder}
                value={pasted}
                onChange={(_, d) => setPasted(d.value)}
                rows={4}
              />
            </Field>
            <div className={s.row}>
              <Button size="small" disabled={!pasted.trim()} onClick={() => doImport(pasted)}>
                {ui.importPasted}
              </Button>
            </div>
          </>
        )}
        {shareMsg && (
          <MessageBar intent={"text" in shareMsg ? SHARE_INTENT[shareMsg.text] : "error"}>
            <MessageBarBody>{"text" in shareMsg ? ui[shareMsg.text] : m(shareMsg.error)}</MessageBarBody>
          </MessageBar>
        )}
        <div className={s.row}>
          <Dialog modalType="alert">
            <DialogTrigger disableButtonEnhancement>
              <Button size="small" appearance="subtle" icon={<ArrowCounterclockwise16Regular />}>
                {ui.resetDefaults}
              </Button>
            </DialogTrigger>
            <DialogSurface>
              <DialogBody>
                <DialogTitle>{ui.resetConfirmTitle}</DialogTitle>
                <DialogContent>{ui.resetConfirmBody}</DialogContent>
                <DialogActions>
                  {/* Cancel first: it is the button focused when the dialog opens. */}
                  <DialogTrigger disableButtonEnhancement>
                    <Button appearance="secondary">{ui.cancel}</Button>
                  </DialogTrigger>
                  <DialogTrigger disableButtonEnhancement>
                    <Button appearance="primary" onClick={() => void controller.resetConfig()}>
                      {ui.reset}
                    </Button>
                  </DialogTrigger>
                </DialogActions>
              </DialogBody>
            </DialogSurface>
          </Dialog>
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
