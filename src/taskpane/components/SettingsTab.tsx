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
import { CATEGORY_LABELS, RuleCategory, Severity } from "../../core/types";
import { LinterController, LinterState } from "../controller";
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

const SEVERITY_TEXT: Record<Severity, string> = { error: "Error", warning: "Warning", info: "Info" };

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
  const { config, caps } = state;
  const styleOptions = React.useMemo(() => controller.styleOptions(), [controller, state.result, state.docStyles]);
  const fileInput = React.useRef<HTMLInputElement>(null);
  const [pasted, setPasted] = React.useState("");
  const [showJson, setShowJson] = React.useState(false);
  const [shareMsg, setShareMsg] = React.useState<string | null>(null);

  const update = (fn: (c: LinterConfig) => void) => {
    const next: LinterConfig = JSON.parse(JSON.stringify(config));
    fn(next);
    controller.updateConfig(next);
  };

  const doImport = (json: string) => {
    try {
      controller.importConfigJson(json);
      setShareMsg("Imported.");
      setPasted("");
    } catch (e) {
      setShareMsg((e as Error).message);
    }
  };

  const download = () => {
    const blob = new Blob([controller.exportConfigJson()], { type: "application/json" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = "thesis-linter-config.json";
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 5000);
    setShareMsg("If no download appeared, use “Copy” and paste the text into a file named thesis-linter-config.json.");
  };

  const categories: RuleCategory[] = ["headings", "captions", "styles"];

  return (
    <div className={s.root}>
      <div className={s.section}>
        <Subtitle2>General</Subtitle2>
        <Switch
          checked={config.autoRecheck}
          disabled={!caps.paragraphEvents}
          label="Re-check automatically when the document changes"
          onChange={(_, d) => update((c) => (c.autoRecheck = d.checked))}
        />
        {!caps.paragraphEvents && (
          <Caption1 className={s.desc}>Not available in this version of Word (needs Word API 1.6).</Caption1>
        )}
        <span className={s.status}>
          {state.saveState === "saving"
            ? "Saving…"
            : state.saveState === "error"
              ? "Could not save settings in the document."
              : "Settings are stored inside this document (saved with the file)."}
        </span>
      </div>

      <Divider />
      <div className={s.section}>
        <Subtitle2>Document conventions</Subtitle2>
        {CONVENTION_DEFS.map((def) => (
          <OptionField
            key={def.key}
            def={def}
            value={(config.conventions as unknown as Record<string, unknown>)[def.key]}
            styleOptions={styleOptions}
            onChange={(v) => update((c) => ((c.conventions as unknown as Record<string, unknown>)[def.key] = v))}
          />
        ))}
      </div>

      {categories.map((cat) => (
        <div className={s.section} key={cat}>
          <Divider />
          <Subtitle2>{CATEGORY_LABELS[cat]}</Subtitle2>
          {ALL_RULES.filter((r) => r.category === cat).map((rule) => {
            const rc = config.rules[rule.id];
            return (
              <div className={s.rule} key={rule.id} data-testid={`rule-${rule.id}`}>
                <div className={s.ruleTop}>
                  <Switch
                    checked={rc.enabled}
                    label={<Text weight="semibold">{rule.name}</Text>}
                    onChange={(_, d) => update((c) => (c.rules[rule.id].enabled = d.checked))}
                  />
                  <Dropdown
                    size="small"
                    style={{ minWidth: "96px" }}
                    aria-label={`Severity for ${rule.name}`}
                    value={SEVERITY_TEXT[rc.severity]}
                    selectedOptions={[rc.severity]}
                    disabled={!rc.enabled}
                    onOptionSelect={(_, d) => d.optionValue && update((c) => (c.rules[rule.id].severity = d.optionValue as Severity))}
                  >
                    {(["error", "warning", "info"] as Severity[]).map((sev) => (
                      <Option key={sev} value={sev}>
                        {SEVERITY_TEXT[sev]}
                      </Option>
                    ))}
                  </Dropdown>
                </div>
                <Caption1 className={s.desc}>{rule.description}</Caption1>
                {rule.optionDefs.length > 0 && rc.enabled && (
                  <Accordion collapsible>
                    <AccordionItem value="o">
                      <AccordionHeader size="small">Options</AccordionHeader>
                      <AccordionPanel>
                        <div className={s.options}>
                          {rule.optionDefs.map((def) => (
                            <OptionField
                              key={def.key}
                              def={def}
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
        <Subtitle2>Reuse this configuration</Subtitle2>
        <Caption1 className={s.desc}>
          Export the settings to a file and import them into another document.
        </Caption1>
        <div className={s.row}>
          <Button size="small" icon={<ArrowDownload16Regular />} onClick={download}>
            Export
          </Button>
          <Button
            size="small"
            icon={<Copy16Regular />}
            onClick={() =>
              copyText(controller.exportConfigJson())
                .then(() => setShareMsg("Configuration copied to the clipboard."))
                .catch(() => {
                  setShowJson(true);
                  setShareMsg("Copy failed – select the text below and press Ctrl+C.");
                })
            }
          >
            Copy
          </Button>
          <Button size="small" icon={<ArrowUpload16Regular />} onClick={() => fileInput.current?.click()}>
            Import file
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
            {showJson ? "Hide text" : "Show / paste text"}
          </Button>
        </div>
        {showJson && (
          <>
            <Textarea readOnly value={controller.exportConfigJson()} resize="vertical" rows={6} />
            <Textarea
              placeholder="Paste a configuration here…"
              value={pasted}
              onChange={(_, d) => setPasted(d.value)}
              rows={4}
            />
            <Button size="small" disabled={!pasted.trim()} onClick={() => doImport(pasted)}>
              Import pasted text
            </Button>
          </>
        )}
        {shareMsg && <Caption1>{shareMsg}</Caption1>}
        <div className={s.row}>
          <Button size="small" appearance="subtle" icon={<ArrowCounterclockwise16Regular />} onClick={() => void controller.resetConfig()}>
            Reset to defaults
          </Button>
        </div>
      </div>

      <Caption1 className={s.desc}>
        Word: {caps.host} · optional features: styles list {caps.styles ? "yes" : "no"}, stable paragraph ids{" "}
        {caps.uniqueLocalId ? "yes" : "no"}, change events {caps.paragraphEvents ? "yes" : "no"}, fast file reading{" "}
        {caps.docxFile ? "yes" : "no"}
      </Caption1>
    </div>
  );
}
