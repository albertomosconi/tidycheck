import * as React from "react";
import {
  Accordion,
  AccordionHeader,
  AccordionItem,
  AccordionPanel,
  Button,
  CounterBadge,
  makeStyles,
  mergeClasses,
  MessageBar,
  MessageBarActions,
  MessageBarBody,
  Spinner,
  Text,
  ToggleButton,
  tokens,
  Tooltip,
  useAnnounce,
  useArrowNavigationGroup,
} from "@fluentui/react-components";
import {
  ArrowClockwise16Regular,
  CheckmarkCircle20Filled,
  Dismiss16Regular,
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
const SEVERITIES: Severity[] = ["error", "warning", "info"];
/** A pane too small (or zoomed in too far) to keep the toolbar fixed above the list. */
const SMALL = "@media (max-width: 239px), (max-height: 399px)";

const useStyles = makeStyles({
  root: {
    display: "flex",
    flexDirection: "column",
    flex: 1,
    minHeight: 0,
    [SMALL]: { overflowY: "auto" },
  },
  /** Run button, notices and filters: always visible, the list scrolls below them. */
  top: {
    flexShrink: 0,
    display: "flex",
    flexDirection: "column",
    gap: "8px",
    padding: "10px 12px 8px",
  },
  topWithList: { borderBottom: `1px solid ${tokens.colorNeutralStroke2}` },
  toolbar: { display: "flex", alignItems: "center", gap: "8px", flexWrap: "wrap" },
  meta: { color: tokens.colorNeutralForeground3, fontSize: tokens.fontSizeBase200 },
  filters: { display: "flex", gap: "6px", flexWrap: "wrap" },
  filterOff: {
    color: tokens.colorNeutralForeground3,
    borderTopStyle: "dashed",
    borderRightStyle: "dashed",
    borderBottomStyle: "dashed",
    borderLeftStyle: "dashed",
    "& .fui-Button__icon": { opacity: 0.45 },
  },
  list: {
    flex: 1,
    minHeight: 0,
    overflowY: "auto",
    padding: "8px 12px 16px",
    display: "flex",
    flexDirection: "column",
    gap: "8px",
    // Keeps a focused issue clear of its group's sticky header.
    scrollPaddingTop: "56px",
    [SMALL]: { flex: "none", minHeight: "auto", overflowY: "visible" },
  },
  hint: { color: tokens.colorNeutralForeground3, fontSize: tokens.fontSizeBase200 },
  /** Stays at the top while its issues scroll, so the check's name and severity stay in view. */
  groupHeader: {
    position: "sticky",
    // Sticks to the top edge of the list, over its padding.
    top: "-8px",
    [SMALL]: { top: 0 },
    zIndex: 1,
    margin: 0,
    backgroundColor: tokens.colorNeutralBackground1,
  },
  header: { display: "flex", alignItems: "center", gap: "6px", width: "100%" },
  headerName: { flex: 1 },
  issues: {
    listStyleType: "none",
    margin: 0,
    padding: 0,
    display: "flex",
    flexDirection: "column",
    gap: "2px",
  },
  issue: {
    display: "flex",
    alignItems: "flex-start",
    borderRadius: tokens.borderRadiusMedium,
    ":hover": { backgroundColor: tokens.colorNeutralBackground1Hover },
  },
  active: {
    backgroundColor: tokens.colorBrandBackground2,
    ":hover": { backgroundColor: tokens.colorBrandBackground2Hover },
    "@media (forced-colors: active)": { outline: "2px solid Highlight", outlineOffset: "-2px" },
  },
  go: {
    flex: 1,
    minWidth: 0,
    display: "block",
    margin: 0,
    padding: "6px 4px 6px 8px",
    border: "none",
    borderRadius: tokens.borderRadiusMedium,
    backgroundColor: "transparent",
    color: "inherit",
    font: "inherit",
    textAlign: "start",
    cursor: "pointer",
    ":focus-visible": { outline: `2px solid ${tokens.colorStrokeFocus2}`, outlineOffset: "-2px" },
  },
  message: {
    display: "block",
    fontSize: tokens.fontSizeBase300,
    lineHeight: tokens.lineHeightBase300,
  },
  ignoredMessage: { color: tokens.colorNeutralForeground3 },
  snippet: {
    display: "block",
    color: tokens.colorNeutralForeground3,
    fontSize: tokens.fontSizeBase200,
    lineHeight: tokens.lineHeightBase200,
    fontStyle: "italic",
    overflow: "hidden",
    textOverflow: "ellipsis",
    whiteSpace: "nowrap",
  },
  ignoredTag: { fontStyle: "normal", fontWeight: tokens.fontWeightSemibold },
  ignoreButton: { flexShrink: 0, marginTop: "4px" },
  empty: {
    padding: "12px 4px",
    color: tokens.colorNeutralForeground3,
    display: "flex",
    flexDirection: "column",
    alignItems: "flex-start",
    gap: "8px",
  },
  allClear: {
    display: "flex",
    alignItems: "center",
    gap: "8px",
    color: tokens.colorNeutralForeground1,
  },
});

/** Severity icon (shape and color differ). Decorative: the severity is always said in text too. */
export function SeverityIcon({ severity }: { severity: Severity }) {
  if (severity === "error")
    return <ErrorCircle16Filled primaryFill={tokens.colorPaletteRedForeground1} />;
  if (severity === "warning")
    return <Warning16Filled primaryFill={tokens.colorPaletteDarkOrangeForeground1} />;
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
  const { announce } = useAnnounce();
  const arrowKeys = useArrowNavigationGroup({ axis: "grid", memorizeCurrent: true });
  const [filter, setFilter] = React.useState<Record<Severity, boolean>>({
    error: true,
    warning: true,
    info: true,
  });
  const [showIgnored, setShowIgnored] = React.useState(false);
  const [limits, setLimits] = React.useState<Record<string, number>>({});
  const [collapsed, setCollapsed] = React.useState<string[]>([]);
  /** Last ignored issue, offered for undo. */
  const [undo, setUndo] = React.useState<Issue | null>(null);
  /** Issue to focus after the next render (keeps the keyboard position when a row disappears). */
  const focusNext = React.useRef<string | null>(null);
  const listRef = React.useRef<HTMLDivElement>(null);
  const { result, running, ignored, notice, activeIssueId } = state;
  const ignoredSet = React.useMemo(() => new Set(ignored), [ignored]);

  const visible = React.useMemo(
    () =>
      (result?.issues ?? []).filter(
        (i) => filter[i.severity] && (showIgnored || !ignoredSet.has(i.id))
      ),
    [result, filter, showIgnored, ignoredSet]
  );
  const counts = React.useMemo(() => {
    const c: Record<Severity, number> = { error: 0, warning: 0, info: 0 };
    for (const i of result?.issues ?? []) if (!ignoredSet.has(i.id)) c[i.severity]++;
    return c;
  }, [result, ignoredSet]);
  const activeCount = counts.error + counts.warning + counts.info;
  const ignoredCount = (result?.issues ?? []).filter((i) => ignoredSet.has(i.id)).length;

  const groups = React.useMemo(() => {
    const byRule = new Map<string, Issue[]>();
    for (const i of visible) {
      const list = byRule.get(i.ruleId) ?? [];
      list.push(i);
      byRule.set(i.ruleId, list);
    }
    return ALL_RULES.filter((r) => byRule.has(r.id)).map((r) => ({
      rule: r,
      issues: byRule.get(r.id) as Issue[],
    }));
  }, [visible]);
  const openItems = groups.map((g) => g.rule.id).filter((id) => !collapsed.includes(id));

  // Screen readers hear the outcome of a check the user started (not of automatic re-checks while typing).
  const announcedAt = React.useRef<number | null>(null);
  React.useEffect(() => {
    if (!result || result.auto || announcedAt.current === result.finishedAt) return;
    announcedAt.current = result.finishedAt;
    const parts = SEVERITIES.filter((sev) => counts[sev] > 0).map((sev) =>
      ui.severityCount(sev, counts[sev])
    );
    announce(parts.length ? ui.checkDone(parts.join(", ")) : ui.checkDoneNone, { polite: true });
  }, [result?.finishedAt]);

  // A new check makes the undo offer meaningless.
  React.useEffect(() => setUndo(null), [result?.finishedAt]);

  React.useLayoutEffect(() => {
    if (!focusNext.current) return;
    const id = focusNext.current;
    focusNext.current = null;
    const target = [...(listRef.current?.querySelectorAll<HTMLElement>("[data-issue]") ?? [])].find(
      (el) => el.dataset.issue === id
    );
    target?.focus();
  });

  const go = (issue: Issue) => {
    setUndo(null);
    void controller.navigate(issue.id);
  };

  const toggleIgnored = (issue: Issue, isIgnored: boolean) => {
    if (!isIgnored && !showIgnored) {
      // The row is about to disappear: keep the keyboard on the next one (or the previous one).
      const at = visible.findIndex((i) => i.id === issue.id);
      focusNext.current = (visible[at + 1] ?? visible[at - 1])?.id ?? null;
    }
    setUndo(isIgnored ? null : issue);
    void controller.setIgnored(issue, !isIgnored);
  };

  const undoIgnore = () => {
    if (!undo) return;
    focusNext.current = undo.id;
    void controller.setIgnored(undo, false);
    setUndo(null);
  };

  const showAll = () => {
    setFilter({ error: true, warning: true, info: true });
    if (activeCount === 0) setShowIgnored(true);
  };

  return (
    <div className={s.root}>
      <div className={mergeClasses(s.top, result ? s.topWithList : undefined)}>
        <div className={s.toolbar}>
          <Button
            appearance="primary"
            icon={result ? <ArrowClockwise16Regular /> : <Play16Filled />}
            disabled={!state.caps.wordApi13}
            disabledFocusable={running}
            onClick={() => void controller.runCheck()}
            data-testid="run-check"
          >
            {result ? ui.runAgain : ui.runCheck}
          </Button>
          {running && <Spinner size="tiny" label={ui.checking} />}
          {!running && result && (
            <span className={s.meta}>
              {ui.resultMeta({
                paragraphs: result.paragraphCount,
                seconds: result.totalMs / 1000,
                auto: result.auto,
              })}
            </span>
          )}
        </div>

        {notice && (
          <MessageBar intent={notice.intent} data-testid="notice">
            <MessageBarBody>{m(notice.text)}</MessageBarBody>
            <MessageBarActions
              containerAction={
                <Button
                  appearance="transparent"
                  size="small"
                  aria-label={ui.dismiss}
                  icon={<Dismiss16Regular />}
                  onClick={() => controller.dismissNotice()}
                />
              }
            />
          </MessageBar>
        )}

        {undo && (
          <MessageBar intent="info">
            <MessageBarBody>{ui.issueIgnored}</MessageBarBody>
            <MessageBarActions
              containerAction={
                <Button
                  appearance="transparent"
                  size="small"
                  aria-label={ui.dismiss}
                  icon={<Dismiss16Regular />}
                  onClick={() => setUndo(null)}
                />
              }
            >
              <Button size="small" onClick={undoIgnore}>
                {ui.undo}
              </Button>
            </MessageBarActions>
          </MessageBar>
        )}

        {result && result.issues.length > 0 && (
          <div className={s.filters} role="group" aria-label={ui.filterBySeverity}>
            {SEVERITIES.map((sev) => (
              <ToggleButton
                key={sev}
                size="small"
                checked={filter[sev]}
                className={filter[sev] ? undefined : s.filterOff}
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
                className={showIgnored ? undefined : s.filterOff}
                icon={<EyeOff16Regular />}
                onClick={() => setShowIgnored(!showIgnored)}
              >
                {ui.ignoredCount(ignoredCount)}
              </ToggleButton>
            )}
          </div>
        )}
      </div>

      <div className={s.list} ref={listRef}>
        {result && (
          <>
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
              activeCount === 0 && !showIgnored ? (
                <div className={s.empty}>
                  <span className={s.allClear}>
                    <CheckmarkCircle20Filled primaryFill={tokens.colorPaletteGreenForeground1} />
                    {ui.noProblems}
                  </span>
                </div>
              ) : (
                <div className={s.empty}>
                  {ui.noMatch}
                  <Button size="small" onClick={showAll}>
                    {ui.showAll}
                  </Button>
                </div>
              )
            ) : (
              <>
                <span className={s.hint}>{ui.listHint}</span>
                <Accordion
                  multiple
                  collapsible
                  openItems={openItems}
                  onToggle={(_, d) => {
                    const id = String(d.value);
                    setCollapsed(
                      collapsed.includes(id)
                        ? collapsed.filter((c) => c !== id)
                        : [...collapsed, id]
                    );
                  }}
                >
                  {groups.map(({ rule, issues }) => {
                    const limit = limits[rule.id] ?? PAGE;
                    const severity = state.config.rules[rule.id]?.severity ?? rule.defaultSeverity;
                    const name = ruleText(rule.id).name;
                    return (
                      <AccordionItem key={rule.id} value={rule.id}>
                        <AccordionHeader
                          as="h2"
                          size="small"
                          className={s.groupHeader}
                          button={{
                            "aria-label": `${name}, ${t.severity[severity]}, ${ui.issueCount(issues.length)}`,
                          }}
                        >
                          <span className={s.header}>
                            <SeverityIcon severity={severity} />
                            <Text weight="semibold" className={s.headerName}>
                              {name}
                            </Text>
                            <CounterBadge
                              aria-hidden
                              count={issues.length}
                              overflowCount={9999}
                              size="small"
                              appearance="ghost"
                              color="informative"
                            />
                          </span>
                        </AccordionHeader>
                        <AccordionPanel>
                          <ul className={s.issues} {...arrowKeys}>
                            {issues.slice(0, limit).map((issue) => {
                              const isIgnored = ignoredSet.has(issue.id);
                              const isActive = issue.id === activeIssueId;
                              return (
                                <li
                                  key={issue.id}
                                  className={mergeClasses(s.issue, isActive && s.active)}
                                >
                                  <button
                                    type="button"
                                    className={s.go}
                                    aria-current={isActive || undefined}
                                    onClick={() => go(issue)}
                                    data-issue={issue.id}
                                    data-testid="issue"
                                  >
                                    <span
                                      className={mergeClasses(
                                        s.message,
                                        isIgnored && s.ignoredMessage
                                      )}
                                    >
                                      {m(issue.message)}
                                    </span>
                                    <span className={s.snippet}>
                                      {isIgnored && (
                                        <span className={s.ignoredTag}>{ui.ignoredTag} · </span>
                                      )}
                                      {m(issue.snippet)}
                                    </span>
                                  </button>
                                  <Tooltip
                                    content={isIgnored ? ui.unignore : ui.ignore}
                                    relationship="label"
                                  >
                                    <Button
                                      size="small"
                                      appearance="subtle"
                                      className={s.ignoreButton}
                                      icon={isIgnored ? <Eye16Regular /> : <EyeOff16Regular />}
                                      onClick={() => toggleIgnored(issue, isIgnored)}
                                    />
                                  </Tooltip>
                                </li>
                              );
                            })}
                          </ul>
                          {issues.length > limit && (
                            <Button
                              size="small"
                              appearance="transparent"
                              onClick={() => setLimits({ ...limits, [rule.id]: limit + PAGE * 4 })}
                            >
                              {ui.showMore(
                                Math.min(PAGE * 4, issues.length - limit),
                                issues.length - limit
                              )}
                            </Button>
                          )}
                        </AccordionPanel>
                      </AccordionItem>
                    );
                  })}
                </Accordion>
              </>
            )}
            {ignoredCount > 0 && showIgnored && (
              <Button
                size="small"
                appearance="secondary"
                onClick={() => void controller.clearIgnored()}
              >
                {ui.unignoreAll}
              </Button>
            )}
          </>
        )}

        {!result && !running && (
          <div className={s.empty}>
            <span>
              {ui.introBefore}
              <b>{ui.runCheck}</b>
              {ui.introAfter}
            </span>
          </div>
        )}
      </div>
    </div>
  );
}
