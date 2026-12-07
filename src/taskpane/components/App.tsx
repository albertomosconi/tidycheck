/* global document */
import * as React from "react";
import { CounterBadge, makeStyles, Tab, TabList, tokens } from "@fluentui/react-components";
import { LinterController } from "../controller";
import { I18nProvider, makeI18n } from "../i18n";
import { IssuesTab } from "./IssuesTab";
import { SettingsTab } from "./SettingsTab";

type TabId = "issues" | "settings";

const useStyles = makeStyles({
  root: {
    display: "flex",
    flexDirection: "column",
    height: "100vh",
    backgroundColor: tokens.colorNeutralBackground1,
    color: tokens.colorNeutralForeground1,
  },
  tabs: {
    borderBottom: `1px solid ${tokens.colorNeutralStroke2}`,
    paddingLeft: "4px",
    flexShrink: 0,
  },
  tabCount: { marginLeft: "6px" },
  /** Both panels stay mounted (filters, open groups and scroll position survive switching tabs). */
  panel: { flex: 1, minHeight: 0, display: "flex", flexDirection: "column" },
  hidden: { display: "none" },
  footer: {
    flexShrink: 0,
    padding: "4px 12px",
    borderTop: `1px solid ${tokens.colorNeutralStroke2}`,
    textAlign: "center",
    fontSize: tokens.fontSizeBase200,
    color: tokens.colorNeutralForeground3,
  },
});

export default function App({ controller }: { controller: LinterController }) {
  const s = useStyles();
  const state = React.useSyncExternalStore(controller.subscribe, controller.getState);
  const [tab, setTab] = React.useState<TabId>("issues");
  const i18n = React.useMemo(() => makeI18n(state.lang), [state.lang]);
  const { ui } = i18n.t;
  const ignored = React.useMemo(() => new Set(state.ignored), [state.ignored]);
  const openIssues = state.result
    ? state.result.issues.filter((i) => !ignored.has(i.id)).length
    : 0;

  React.useEffect(() => {
    document.documentElement.lang = state.lang;
  }, [state.lang]);

  const panel = (id: TabId, content: React.ReactNode) => (
    <div
      role="tabpanel"
      id={`panel-${id}`}
      aria-labelledby={`tab-${id}`}
      hidden={tab !== id}
      className={tab === id ? s.panel : s.hidden}
    >
      {content}
    </div>
  );

  return (
    <I18nProvider value={i18n}>
      <div className={s.root}>
        <TabList
          className={s.tabs}
          selectedValue={tab}
          onTabSelect={(_, d) => setTab(d.value as TabId)}
          size="small"
        >
          <Tab value="issues" id="tab-issues" aria-controls="panel-issues" data-testid="tab-issues">
            {ui.tabIssues}
            {openIssues > 0 && (
              <CounterBadge
                className={s.tabCount}
                count={openIssues}
                overflowCount={999}
                size="small"
                color="informative"
              />
            )}
          </Tab>
          <Tab
            value="settings"
            id="tab-settings"
            aria-controls="panel-settings"
            data-testid="tab-settings"
          >
            {ui.tabSettings}
          </Tab>
        </TabList>
        {panel("issues", <IssuesTab controller={controller} state={state} />)}
        {panel("settings", <SettingsTab controller={controller} state={state} />)}
        <footer className={s.footer}>{ui.dedication}</footer>
      </div>
    </I18nProvider>
  );
}
