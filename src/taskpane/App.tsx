import * as React from "react";
import { FluentProvider, Tab, TabList, makeStyles, tokens } from "@fluentui/react-components";
import { ShieldCheckmarkRegular } from "@fluentui/react-icons";
import BackendStatus from "./BackendStatus";
import AiTools, { DEFAULT_OPTIONS, ToolOptions, ToolTab } from "./AiTools";
import { useAutoMode } from "./autoMode";
import ComposeReply from "./ComposeReply";
import MessagePanel from "./MessagePanel";
import QuotesTab, { useQuotesAccess } from "./QuotesTab";
import ResponderPanel from "./ResponderPanel";
import { strings } from "./strings";
import { stopLearning } from "./styleLearner";
import { useOfficeTheme } from "./theme";

type View = ToolTab | "auto" | "quotes";

const useStyles = makeStyles({
  root: {
    minHeight: "100vh",
    width: "100%",
    maxWidth: "100%",
    boxSizing: "border-box",
    overflowX: "hidden", // safety net only: nothing inside should exceed the pane
    overflowWrap: "anywhere",
    display: "flex",
    flexDirection: "column",
    fontSize: tokens.fontSizeBase300,
  },
  // Visually hidden, still read by screen readers: the title is not drawn (user decision 2026-11-02, no duplicated name).
  hidden: {
    position: "absolute",
    width: "1px",
    height: "1px",
    overflow: "hidden",
    clip: "rect(0 0 0 0)",
    whiteSpace: "nowrap",
  },
  main: {
    flex: 1,
    minWidth: 0,
    width: "100%",
    boxSizing: "border-box",
    padding: "0 12px",
    maxWidth: "640px",
  },
  panel: {
    display: "flex",
    flexDirection: "column",
    gap: "12px",
    minWidth: 0,
    paddingTop: "8px",
    paddingBottom: "12px",
    "& > *": { minWidth: 0, maxWidth: "100%" },
    "&[hidden]": { display: "none" },
  },
  row: { display: "flex", flexWrap: "wrap", alignItems: "center", gap: "8px", minWidth: 0 },
  icon: { display: "flex", fontSize: "20px", flex: "none" },
  secondary: { color: tokens.colorNeutralForeground3, fontSize: tokens.fontSizeBase200 },
  disclaimer: {
    margin: "0 0 8px",
    color: tokens.colorNeutralForeground3,
    fontSize: tokens.fontSizeBase200,
  },
  footer: {
    padding: "8px 12px 12px",
    minWidth: 0,
    boxSizing: "border-box",
    borderTop: `1px solid ${tokens.colorNeutralStroke2}`,
  },
});

const App: React.FC = () => {
  const s = useStyles();
  const auto = useAutoMode();
  const [options, setOptions] = React.useState<ToolOptions>(DEFAULT_OPTIONS);
  const { theme } = useOfficeTheme();
  const [noticeHost, setNoticeHost] = React.useState<HTMLElement | null>(null);
  const quotes = useQuotesAccess(); // F-014: flag and server allow-list
  React.useEffect(() => stopLearning, []); // F-016: the background run ends with the pane (not with an item change)
  const [view, setView] = React.useState<View>("summary");
  const [compose, setCompose] = React.useState(false); // F-010: a draft is open, only the reply card is shown
  const shown: View = compose ? "reply" : view;
  const toolsHidden = shown === "auto" || shown === "quotes";
  return (
    <FluentProvider theme={theme} className={s.root}>
      <h1 className={s.hidden}>{strings.appName}</h1>
      <main className={s.main}>
        {!compose && (
          <TabList
            size="small"
            selectedValue={view}
            onTabSelect={(_, d) => setView(d.value as View)}
            aria-label={strings.tabsLabel}
          >
            <Tab value="summary" id="tab-summary" aria-controls="panel-tools">
              {strings.tabSummary}
            </Tab>
            <Tab value="reply" id="tab-reply" aria-controls="panel-tools">
              {strings.tabReply}
            </Tab>
            <Tab value="translate" id="tab-translate" aria-controls="panel-tools">
              {strings.tabTranslate}
            </Tab>
            <Tab value="auto" id="tab-auto" aria-controls="panel-auto">
              {strings.tabAuto}
            </Tab>
            {quotes && (
              <Tab value="quotes" id="tab-quotes" aria-controls="panel-quotes">
                {strings.tabQuotes}
              </Tab>
            )}
          </TabList>
        )}
        <div ref={setNoticeHost} />
        {/* Message context, the three cards and the Lista panel stay mounted so state survives tab switches. */}
        <div
          role={compose ? undefined : "tabpanel"}
          id="panel-tools"
          aria-labelledby={
            compose ? undefined : `tab-${view === "auto" || view === "quotes" ? "summary" : view}`
          }
          className={s.panel}
          hidden={toolsHidden}
          style={toolsHidden ? { display: "none" } : undefined}
        >
          <MessagePanel
            onCompose={setCompose}
            renderCompose={(key) => (
              <ComposeReply key={key} options={options} onOptions={setOptions} />
            )}
            renderBelow={(ctx) =>
              ctx && (
                <AiTools
                  key={ctx.itemKey}
                  view={ctx.view}
                  itemKey={ctx.itemKey}
                  tab={view === "quotes" ? "auto" : view}
                  options={options}
                  onOptions={setOptions}
                  auto={auto}
                />
              )
            }
          />
          <div className={s.row}>
            <span className={s.icon} aria-hidden="true">
              <ShieldCheckmarkRegular />
            </span>
            <span className={s.secondary}>{strings.assurance}</span>
          </div>
        </div>
        <div
          role="tabpanel"
          id="panel-auto"
          aria-labelledby="tab-auto"
          className={s.panel}
          hidden={shown !== "auto"}
          style={shown !== "auto" ? { display: "none" } : undefined}
        >
          <ResponderPanel active={shown === "auto"} />
        </div>
        {quotes && (
          <div
            role="tabpanel"
            id="panel-quotes"
            aria-labelledby="tab-quotes"
            className={s.panel}
            hidden={shown !== "quotes"}
            style={shown !== "quotes" ? { display: "none" } : undefined}
          >
            <QuotesTab active={shown === "quotes"} />
          </div>
        )}
      </main>
      <footer className={s.footer}>
        <p className={s.disclaimer}>{strings.aiFooter}</p>
        <BackendStatus noticeHost={noticeHost} />
      </footer>
    </FluentProvider>
  );
};

export default App;
