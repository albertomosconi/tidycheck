import * as React from "react";
import {
  Button,
  Checkbox,
  Combobox,
  Dropdown,
  Field,
  Input,
  makeStyles,
  Option,
  SpinButton,
  Switch,
  tokens,
} from "@fluentui/react-components";
import { OptionDef } from "../../core/types";
import { StyleOption } from "../controller";

const useStyles = makeStyles({
  list: {
    maxHeight: "220px",
    overflowY: "auto",
    border: `1px solid ${tokens.colorNeutralStroke2}`,
    borderRadius: tokens.borderRadiusMedium,
    padding: "2px 4px",
    display: "flex",
    flexDirection: "column",
  },
  inUse: { color: tokens.colorNeutralForeground3, fontSize: tokens.fontSizeBase100, marginLeft: "4px" },
  row: { display: "flex", gap: "6px", marginTop: "6px" },
});

/** "Heading1" -> "Heading 1", "ListParagraph" -> "List Paragraph". */
export function prettyBuiltInKey(key: string): string {
  return key.replace(/([a-z])([A-Z0-9])/g, "$1 $2");
}

/** Label for a style reference ("builtin:Caption" or a name). */
export function styleRefToLabel(ref: string, options: StyleOption[]): string {
  const opt = options.find((o) => o.value === ref);
  if (opt) return opt.label;
  return ref.startsWith("builtin:") ? prettyBuiltInKey(ref.slice(8)) : ref;
}

/** Merges configured style refs that aren't in the document's style list into the options. */
function withConfigured(options: StyleOption[], refs: string[]): StyleOption[] {
  const out = [...options];
  for (const ref of refs) {
    if (out.some((o) => o.value === ref)) continue;
    const label = ref.startsWith("builtin:") ? prettyBuiltInKey(ref.slice(8)) : ref;
    const same = out.findIndex((o) => o.label.toLowerCase() === label.toLowerCase());
    if (same >= 0) out[same] = { ...out[same], value: ref };
    else out.push({ value: ref, label, inUse: false });
  }
  return out;
}

interface Props {
  def: OptionDef;
  value: unknown;
  onChange: (v: unknown) => void;
  styleOptions: StyleOption[];
}

export function OptionField({ def, value, onChange, styleOptions }: Props) {
  const s = useStyles();
  const [draft, setDraft] = React.useState<string | null>(null);
  const [newStyle, setNewStyle] = React.useState("");

  switch (def.type) {
    case "boolean":
      return (
        <Switch
          checked={value === true}
          label={def.label}
          onChange={(_, d) => onChange(d.checked)}
          title={def.help}
        />
      );
    case "number":
      return (
        <Field label={def.label} hint={def.help} size="small">
          <SpinButton
            size="small"
            value={typeof value === "number" ? value : null}
            min={def.min}
            max={def.max}
            step={def.step ?? 1}
            onChange={(_, d) => {
              const v = d.value ?? (d.displayValue !== undefined ? parseFloat(d.displayValue) : NaN);
              if (typeof v === "number" && isFinite(v)) onChange(v);
            }}
          />
        </Field>
      );
    case "select": {
      const current = def.choices.find((c) => c.value === value);
      return (
        <Field label={def.label} hint={def.help} size="small">
          <Dropdown
            size="small"
            value={current?.label ?? ""}
            selectedOptions={[String(value)]}
            onOptionSelect={(_, d) => d.optionValue && onChange(d.optionValue)}
          >
            {def.choices.map((c) => (
              <Option key={c.value} value={c.value}>
                {c.label}
              </Option>
            ))}
          </Dropdown>
        </Field>
      );
    }
    case "text":
    case "textList": {
      const text = def.type === "textList" ? (Array.isArray(value) ? value.join(", ") : "") : String(value ?? "");
      return (
        <Field label={def.label} hint={def.help} size="small">
          <Input
            size="small"
            value={draft ?? text}
            onChange={(_, d) => setDraft(d.value)}
            onBlur={() => {
              if (draft === null) return;
              onChange(def.type === "textList" ? draft.split(",").map((x) => x.trim()).filter(Boolean) : draft);
              setDraft(null);
            }}
          />
        </Field>
      );
    }
    case "style": {
      const ref = String(value ?? "");
      const options = withConfigured(styleOptions, ref ? [ref] : []);
      return (
        <Field label={def.label} hint={def.help} size="small">
          <Combobox
            size="small"
            freeform
            value={draft ?? styleRefToLabel(ref, options)}
            selectedOptions={[ref]}
            onChange={(e) => setDraft((e.target as HTMLInputElement).value)}
            onBlur={() => {
              if (draft === null) return;
              const opt = options.find((o) => o.label.toLowerCase() === draft.trim().toLowerCase());
              onChange(opt ? opt.value : draft.trim());
              setDraft(null);
            }}
            onOptionSelect={(_, d) => {
              if (d.optionValue) onChange(d.optionValue);
              setDraft(null);
            }}
          >
            {options.map((o) => (
              <Option key={o.value} value={o.value} text={o.label}>
                {o.label}
                {o.inUse && <span className={s.inUse}>in use</span>}
              </Option>
            ))}
          </Combobox>
        </Field>
      );
    }
    case "styleList": {
      const refs = Array.isArray(value) ? (value as string[]) : [];
      const options = withConfigured(styleOptions, refs);
      const toggle = (v: string, on: boolean) => onChange(on ? [...refs, v] : refs.filter((r) => r !== v));
      return (
        <Field label={def.label} hint={def.help ?? "Run a check first to see the styles used in this document."} size="small">
          <div className={s.list}>
            {options.map((o) => (
              <Checkbox
                key={o.value}
                size="medium"
                checked={refs.includes(o.value)}
                onChange={(_, d) => toggle(o.value, d.checked === true)}
                label={
                  <>
                    {o.label}
                    {o.inUse && <span className={s.inUse}>in use</span>}
                  </>
                }
              />
            ))}
          </div>
          <div className={s.row}>
            <Input
              size="small"
              placeholder="Add a style name…"
              value={newStyle}
              onChange={(_, d) => setNewStyle(d.value)}
            />
            <Button
              size="small"
              disabled={!newStyle.trim()}
              onClick={() => {
                if (newStyle.trim() && !refs.includes(newStyle.trim())) onChange([...refs, newStyle.trim()]);
                setNewStyle("");
              }}
            >
              Add
            </Button>
          </div>
        </Field>
      );
    }
    default:
      return null;
  }
}
