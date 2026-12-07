import * as React from "react";
import { makeStyles, Tab, TabList, tokens } from "@fluentui/react-components";
import { LinterController } from "../controller";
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
});

export default function App({ controller }: { controller: LinterController }) {
  const s = useStyles();
  const state = React.useSyncExternalStore(controller.subscribe, controller.getState);
  const [tab, setTab] = React.useState<"issues" | "settings">("issues");

  return (
    <div className={s.root}>
      <TabList
        className={s.tabs}
        selectedValue={tab}
        onTabSelect={(_, d) => setTab(d.value as "issues" | "settings")}
        size="small"
      >
        <Tab value="issues" data-testid="tab-issues">
          Issues
        </Tab>
        <Tab value="settings" data-testid="tab-settings">
          Settings
        </Tab>
      </TabList>
      <div className={s.content}>
        {tab === "issues" ? (
          <IssuesTab controller={controller} state={state} />
        ) : (
          <SettingsTab controller={controller} state={state} />
        )}
      </div>
    </div>
  );
}
