import * as React from "react";
import {
  Accordion,
  AccordionHeader,
  AccordionItem,
  AccordionPanel,
  Button,
  CounterBadge,
  makeStyles,
  MessageBar,
  MessageBarBody,
  Spinner,
  Text,
  ToggleButton,
  tokens,
  Tooltip,
} from "@fluentui/react-components";
import {
  ArrowClockwise16Regular,
  ErrorCircle16Filled,
  Eye16Regular,
  EyeOff16Regular,
  Info16Filled,
  Play16Filled,
  Warning16Filled,
} from "@fluentui/react-icons";
import { ALL_RULES } from "../../core/rules";
import { Issue, Severity } from "../../core/types";
import { LinterController, LinterState } from "../controller";
import { useI18n } from "../i18n";

const PAGE = 50;

const useStyles = makeStyles({
  root: { display: "flex", flexDirection: "column", gap: "10px" },
  toolbar: { display: "flex", alignItems: "center", gap: "8px", flexWrap: "wrap" },
  meta: { color: tokens.colorNeutralForeground3, fontSize: tokens.fontSizeBase200 },
  filters: { display: "flex", gap: "6px", flexWrap: "wrap" },
  issue: {
    display: "flex",
    alignItems: "flex-start",
    gap: "6px",
    padding: "6px 4px 6px 6px",
    borderRadius: tokens.borderRadiusMedium,
    cursor: "pointer",
    ":hover": { backgroundColor: tokens.colorNeutralBackground1Hover },
    ":focus-visible": { outline: `2px solid ${tokens.colorStrokeFocus2}` },
  },
  active: { backgroundColor: tokens.colorBrandBackground2 },
  ignored: { opacity: 0.55 },
  issueBody: { flex: 1, minWidth: 0 },
  message: { display: "block", fontSize: tokens.fontSizeBase200, lineHeight: tokens.lineHeightBase200 },
  snippet: {
    display: "block",
    color: tokens.colorNeutralForeground3,
    fontSize: tokens.fontSizeBase200,
    fontStyle: "italic",
    overflow: "hidden",
    textOverflow: "ellipsis",
    whiteSpace: "nowrap",
  },
  icon: { flexShrink: 0, marginTop: "2px" },
  header: { display: "flex", alignItems: "center", gap: "6px", width: "100%" },
  headerName: { flex: 1 },
  empty: { padding: "16px 4px", color: tokens.colorNeutralForeground3 },
});

export function SeverityIcon({ severity }: { severity: Severity }) {
  if (severity === "error") return <ErrorCircle16Filled primaryFill={tokens.colorPaletteRedForeground1} />;
  if (severity === "warning") return <Warning16Filled primaryFill={tokens.colorPaletteDarkOrangeForeground1} />;
  return <Info16Filled primaryFill={tokens.colorBrandForeground1} />;
}

interface Props {
  controller: LinterController;
  state: LinterState;
}

export function IssuesTab({ controller, state }: Props) {
  const s = useStyles();
  const { t, m, rule: ruleText } = useI18n();
  const { ui } = t;
  const [filter, setFilter] = React.useState<Record<Severity, boolean>>({ error: true, warning: true, info: true });
  const [showIgnored, setShowIgnored] = React.useState(false);
  const [limits, setLimits] = React.useState<Record<string, number>>({});
  const { result, running, ignored, notice, activeIssueId } = state;
  const ignoredSet = React.useMemo(() => new Set(ignored), [ignored]);

  const visible = React.useMemo(
    () => (result?.issues ?? []).filter((i) => filter[i.severity] && (showIgnored || !ignoredSet.has(i.id))),
    [result, filter, showIgnored, ignoredSet]
  );
  const counts = React.useMemo(() => {
    const c: Record<Severity, number> = { error: 0, warning: 0, info: 0 };
    for (const i of result?.issues ?? []) if (!ignoredSet.has(i.id)) c[i.severity]++;
    return c;
  }, [result, ignoredSet]);
  const ignoredCount = (result?.issues ?? []).filter((i) => ignoredSet.has(i.id)).length;

  const groups = React.useMemo(() => {
    const byRule = new Map<string, Issue[]>();
    for (const i of visible) {
      const list = byRule.get(i.ruleId) ?? [];
      list.push(i);
      byRule.set(i.ruleId, list);
    }
    return ALL_RULES.filter((r) => byRule.has(r.id)).map((r) => ({ rule: r, issues: byRule.get(r.id) as Issue[] }));
  }, [visible]);

  const openItems = React.useMemo(() => groups.map((g) => g.rule.id), [groups]);
  const [collapsed, setCollapsed] = React.useState<string[]>([]);

  const onKey = (e: React.KeyboardEvent, id: string) => {
    if (e.key === "Enter" || e.key === " ") {
      e.preventDefault();
      void controller.navigate(id);
    }
  };

  return (
    <div className={s.root}>
      <div className={s.toolbar}>
        <Button
          appearance="primary"
          icon={result ? <ArrowClockwise16Regular /> : <Play16Filled />}
          disabled={running || !state.caps.wordApi13}
          onClick={() => void controller.runCheck()}
          data-testid="run-check"
        >
          {result ? ui.runAgain : ui.runCheck}
        </Button>
        {running && <Spinner size="tiny" label={ui.checking} />}
        {!running && result && (
          <span className={s.meta}>
            {ui.resultMeta({ paragraphs: result.paragraphCount, seconds: result.totalMs / 1000, auto: result.auto })}
          </span>
        )}
      </div>

      {notice && (
        <MessageBar intent={notice.intent}>
          <MessageBarBody>{m(notice.text)}</MessageBarBody>
          <Button size="small" appearance="transparent" onClick={() => controller.dismissNotice()}>
            {ui.dismiss}
          </Button>
        </MessageBar>
      )}

      {result && (
        <>
          <div className={s.filters} role="group" aria-label={ui.filterBySeverity}>
            {(["error", "warning", "info"] as Severity[]).map((sev) => (
              <ToggleButton
                key={sev}
                size="small"
                checked={filter[sev]}
                icon={<SeverityIcon severity={sev} />}
                onClick={() => setFilter({ ...filter, [sev]: !filter[sev] })}
                data-testid={`filter-${sev}`}
              >
                {ui.severityCount(sev, counts[sev])}
              </ToggleButton>
            ))}
            {ignoredCount > 0 && (
              <ToggleButton
                size="small"
                checked={showIgnored}
                icon={<EyeOff16Regular />}
                onClick={() => setShowIgnored(!showIgnored)}
              >
                {ui.ignoredCount(ignoredCount)}
              </ToggleButton>
            )}
          </div>

          {result.notes.map((n, i) => (
            <MessageBar key={i} intent="warning">
              <MessageBarBody>{m(n)}</MessageBarBody>
            </MessageBar>
          ))}
          {result.skipped.length > 0 && (
            <MessageBar intent="warning">
              <MessageBarBody>{ui.skippedChecks(result.skipped.length)}</MessageBarBody>
            </MessageBar>
          )}

          {groups.length === 0 ? (
            <div className={s.empty}>
              {result.issues.length === 0 ? ui.noProblems : ui.noMatch}
            </div>
          ) : (
            <Accordion
              multiple
              collapsible
              openItems={openItems.filter((id) => !collapsed.includes(id))}
              onToggle={(_, d) =>
                setCollapsed(collapsed.includes(String(d.value)) ? collapsed.filter((c) => c !== d.value) : [...collapsed, String(d.value)])
              }
            >
              {groups.map(({ rule, issues }) => {
                const limit = limits[rule.id] ?? PAGE;
                return (
                  <AccordionItem key={rule.id} value={rule.id}>
                    <AccordionHeader size="small">
                      <span className={s.header}>
                        <SeverityIcon severity={state.config.rules[rule.id]?.severity ?? rule.defaultSeverity} />
                        <Text weight="semibold" className={s.headerName}>
                          {ruleText(rule.id).name}
                        </Text>
                        <CounterBadge count={issues.length} overflowCount={9999} size="small" appearance="ghost" />
                      </span>
                    </AccordionHeader>
                    <AccordionPanel>
                      {issues.slice(0, limit).map((issue) => {
                        const isIgnored = ignoredSet.has(issue.id);
                        return (
                          <div
                            key={issue.id}
                            role="button"
                            tabIndex={0}
                            className={`${s.issue} ${issue.id === activeIssueId ? s.active : ""} ${isIgnored ? s.ignored : ""}`}
                            onClick={() => void controller.navigate(issue.id)}
                            onKeyDown={(e) => onKey(e, issue.id)}
                            title={ui.issueTitle}
                            data-testid="issue"
                          >
                            <span className={s.icon}>
                              <SeverityIcon severity={issue.severity} />
                            </span>
                            <span className={s.issueBody}>
                              <span className={s.message}>{m(issue.message)}</span>
                              <span className={s.snippet}>{m(issue.snippet)}</span>
                            </span>
                            <Tooltip content={isIgnored ? ui.unignore : ui.ignore} relationship="label">
                              <Button
                                size="small"
                                appearance="subtle"
                                icon={isIgnored ? <Eye16Regular /> : <EyeOff16Regular />}
                                onClick={(e) => {
                                  e.stopPropagation();
                                  void controller.setIgnored(issue, !isIgnored);
                                }}
                              />
                            </Tooltip>
                          </div>
                        );
                      })}
                      {issues.length > limit && (
                        <Button size="small" appearance="transparent" onClick={() => setLimits({ ...limits, [rule.id]: limit + PAGE * 4 })}>
                          {ui.showMore(Math.min(PAGE * 4, issues.length - limit), issues.length - limit)}
                        </Button>
                      )}
                    </AccordionPanel>
                  </AccordionItem>
                );
              })}
            </Accordion>
          )}
          {ignoredCount > 0 && showIgnored && (
            <Button size="small" appearance="secondary" onClick={() => void controller.clearIgnored()}>
              {ui.unignoreAll}
            </Button>
          )}
        </>
      )}

      {!result && !running && (
        <div className={s.empty}>
          {ui.introBefore}
          <b>{ui.runCheck}</b>
          {ui.introAfter}
        </div>
      )}
    </div>
  );
}
