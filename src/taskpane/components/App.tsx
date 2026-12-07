/* global document */
import * as React from "react";
import { makeStyles, Tab, TabList, tokens } from "@fluentui/react-components";
import { LinterController } from "../controller";
import { I18nProvider, makeI18n } from "../i18n";
import { IssuesTab } from "./IssuesTab";
import { SettingsTab } from "./SettingsTab";

const useStyles = makeStyles({
  root: {
    display: "flex",
    flexDirection: "column",
    height: "100vh",
    backgroundColor: tokens.colorNeutralBackground1,
    color: tokens.colorNeutralForeground1,
  },
  tabs: { borderBottom: `1px solid ${tokens.colorNeutralStroke2}`, paddingLeft: "4px", flexShrink: 0 },
  content: { flex: 1, overflowY: "auto", padding: "10px 12px" },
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
  const [tab, setTab] = React.useState<"issues" | "settings">("issues");
  const i18n = React.useMemo(() => makeI18n(state.lang), [state.lang]);
  const { ui } = i18n.t;

  React.useEffect(() => {
    document.documentElement.lang = state.lang;
  }, [state.lang]);

  return (
    <I18nProvider value={i18n}>
      <div className={s.root}>
        <TabList
          className={s.tabs}
          selectedValue={tab}
          onTabSelect={(_, d) => setTab(d.value as "issues" | "settings")}
          size="small"
        >
          <Tab value="issues" data-testid="tab-issues">
            {ui.tabIssues}
          </Tab>
          <Tab value="settings" data-testid="tab-settings">
            {ui.tabSettings}
          </Tab>
        </TabList>
        <div className={s.content}>
          {tab === "issues" ? (
            <IssuesTab controller={controller} state={state} />
          ) : (
            <SettingsTab controller={controller} state={state} />
          )}
        </div>
        <footer className={s.footer}>{ui.dedication}</footer>
      </div>
    </I18nProvider>
  );
}
