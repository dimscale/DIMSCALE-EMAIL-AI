/* global navigator, AbortController */
// F-014 "Consultas" tab: list candidate emails, tick, extract quote rows with AI, copy to Excel.
// State is in memory only. Nothing is stored except one ISO timestamp in roamingSettings (Q-11).
import * as React from "react";
import {
  Button,
  Card,
  Checkbox,
  Input,
  Spinner,
  Textarea,
  makeStyles,
  tokens,
} from "@fluentui/react-components";
import { getTokenSilent } from "./auth";
import { callWhoami } from "./backend";
import { QUOTES_AVAILABLE, QUOTES_LIMITS as L } from "./config";
import { getGraphTokenSilent, QUOTES_MAIL_SCOPES, requestGraphConsent } from "./graph";
import { readQuotesLastRun, saveQuotesLastRun } from "./prefs";
import { Candidate, listCandidates, SkipReason } from "./quotesGraph";
import { buildTsv, cells, formatNumber, HEADERS, needsCheck, QuoteRow } from "./quotesRows";
import { EmailStatus, runExtraction, RunStop } from "./quotesRun";
import { strings } from "./strings";

/* Tab visible only when the flag is on and the server allow-list says so (whoami.quotes). */
export function useQuotesAccess(): boolean {
  const [ok, setOk] = React.useState(false);
  React.useEffect(() => {
    if (!QUOTES_AVAILABLE) return undefined;
    let alive = true;
    void (async () => {
      const t = await getTokenSilent();
      if (t.kind !== "token") return;
      const r = await callWhoami(t.token);
      if (alive && r.kind === "ok" && r.quotes === true) setOk(true);
    })();
    return () => {
      alive = false;
    };
  }, []);
  return QUOTES_AVAILABLE && ok;
}

const useStyles = makeStyles({
  root: {
    display: "flex",
    flexDirection: "column",
    gap: "8px",
    minWidth: 0,
    maxWidth: "100%",
    padding: "12px",
    boxSizing: "border-box",
  },
  title: { margin: 0, fontSize: tokens.fontSizeBase300, fontWeight: tokens.fontWeightSemibold },
  note: {
    margin: 0,
    overflowWrap: "anywhere",
    color: tokens.colorNeutralForeground3,
    fontSize: tokens.fontSizeBase200,
    lineHeight: "18px",
  },
  row: { display: "flex", flexWrap: "wrap", alignItems: "center", gap: "8px", minWidth: 0 },
  field: { flex: "1 1 120px", minWidth: 0, display: "flex", flexDirection: "column" },
  line: { margin: 0, overflowWrap: "anywhere" },
  list: { margin: 0, paddingLeft: "20px", overflowWrap: "anywhere", fontSize: tokens.fontSizeBase200 },
  // Wide tables scroll inside this box only, never the page (320 px).
  scroll: {
    overflowX: "auto",
    maxWidth: "100%",
    ":focus-visible": { outline: `2px solid ${tokens.colorStrokeFocus2}` },
  },
  table: { borderCollapse: "collapse", fontSize: tokens.fontSizeBase200, textAlign: "left" },
  cell: {
    padding: "2px 6px",
    border: `1px solid ${tokens.colorNeutralStroke2}`,
    verticalAlign: "top",
    minWidth: "96px",
    overflowWrap: "anywhere",
  },
  head: { fontWeight: tokens.fontWeightSemibold, backgroundColor: tokens.colorNeutralBackground3 },
  narrow: { minWidth: "40px" },
});

const dateInput = (d: Date) => {
  const p = (n: number) => String(n).padStart(2, "0");
  return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}`;
};
// Default start: the later of the last successful run and 7 days ago.
const defaultFrom = () => {
  const week = new Date(Date.now() - L.defaultRangeDays * 24 * 60 * 60 * 1000);
  const last = readQuotesLastRun();
  return dateInput(last && last > week ? last : week);
};
const parseDay = (v: string, end: boolean) =>
  /^\d{4}-\d{2}-\d{2}$/.test(v) ? new Date(`${v}T${end ? "23:59:59.999" : "00:00:00.000"}`) : null;

const SKIP_TEXT: Record<SkipReason, string> = {
  tooLarge: strings.quotesSkipTooLarge,
  type: strings.quotesSkipType,
  limit: strings.quotesSkipLimit,
  read: strings.quotesSkipRead,
};
const FAIL_TEXT: Record<string, string> = {
  payload: strings.quotesErrPayload,
  unavailable: strings.quotesErrUnavailable,
  invalid: strings.quotesErrInvalid,
};
const STOP_TEXT: Record<RunStop, string> = {
  noAccess: strings.quotesNoAccess,
  unauthorized: strings.quotesErrUnauthorized,
  cap: strings.quotesErrCap,
  disabled: strings.quotesErrDisabled,
  not_configured: strings.quotesErrNotConfigured,
  not_allowed: strings.quotesErrNotAllowed,
};

const statusText = (s: EmailStatus): string => {
  switch (s.kind) {
    case "quote":
      return strings.quotesStatusQuote;
    case "notQuote":
      return strings.quotesStatusNotQuote;
    case "noContent":
      return strings.quotesStatusNoContent;
    case "repeat":
      return strings.quotesStatusRepeat;
    case "readFailed":
      return strings.quotesStatusReadFailed;
    default:
      return strings.quotesStatusExtractFailed(FAIL_TEXT[s.code] ?? strings.quotesErrOther);
  }
};
const skippedOf = (s: EmailStatus) => ("skipped" in s ? s.skipped : []);

type Phase = "idle" | "listing" | "listed" | "running";

const QuotesTab: React.FC<{ active?: boolean }> = ({ active = true }) => {
  const s = useStyles();
  const [from, setFrom] = React.useState(defaultFrom);
  const [to, setTo] = React.useState(() => dateInput(new Date()));
  const [includeAll, setIncludeAll] = React.useState(false);
  const [phase, setPhase] = React.useState<Phase>("idle");
  const [candidates, setCandidates] = React.useState<Candidate[]>([]);
  const [ticked, setTicked] = React.useState<Set<string>>(new Set());
  const [line, setLine] = React.useState("");
  const [needAuth, setNeedAuth] = React.useState(false);
  const [authBusy, setAuthBusy] = React.useState(false);
  const [emails, setEmails] = React.useState<{ c: Candidate; status: EmailStatus }[]>([]);
  const [rows, setRows] = React.useState<QuoteRow[]>([]);
  const [copied, setCopied] = React.useState<"ok" | "failed" | null>(null);
  const ctl = React.useRef<AbortController | null>(null);
  const runId = React.useRef(0);
  const processed = React.useRef(new Set<string>()); // internetMessageIds extracted in this pane session
  const mounted = React.useRef(true);

  // Cancelar, leaving the tab, another message and unmount all abort every in-flight request.
  const abortAll = React.useCallback(() => {
    ctl.current?.abort();
    ctl.current = null;
    runId.current++; // late responses are ignored
  }, []);
  React.useEffect(() => {
    mounted.current = true;
    return () => {
      mounted.current = false;
      abortAll();
    };
  }, [abortAll]);
  const cancelled = React.useCallback(() => {
    setPhase((p) => (p === "idle" ? p : "listed"));
    setLine(strings.quotesCancelled);
  }, []);
  React.useEffect(() => {
    if (!active && ctl.current) {
      abortAll();
      cancelled();
    }
  }, [active, abortAll, cancelled]);
  // Graph Mail.Read token: silent only. Consent is asked only by the "Autorizar" click.
  const graphToken = async (): Promise<string | null> => {
    const t = await getGraphTokenSilent(QUOTES_MAIL_SCOPES);
    if (t.kind === "token") return t.token;
    if (t.kind === "needConsent") {
      setNeedAuth(true);
      setLine(strings.quotesNoAccess);
    } else setLine(strings.quotesListErr.other);
    return null;
  };

  const search = async () => {
    abortAll();
    const f = parseDay(from, false);
    const t = parseDay(to, true);
    if (!f || !t || Number.isNaN(f.getTime()) || Number.isNaN(t.getTime()) || f > t) {
      setLine(strings.quotesRangeInvalid);
      return;
    }
    const c = new AbortController();
    ctl.current = c;
    setPhase("listing");
    setNeedAuth(false);
    setCopied(null);
    setCandidates([]);
    setLine("");
    const token = await graphToken();
    const r = token ? await listCandidates(token, { from: f, to: t }, includeAll, c.signal) : null;
    if (!mounted.current || c.signal.aborted) return;
    ctl.current = null;
    if (!r || r.kind === "failed" || r.kind === "noAccess") {
      setPhase("idle");
      if (r?.kind === "noAccess") {
        setNeedAuth(true);
        setLine(strings.quotesNoAccess);
      } else if (r) setLine(strings.quotesListErr[r.reason] ?? strings.quotesListErr.other);
      return;
    }
    if (r.kind !== "ok") return;
    setCandidates(r.candidates);
    setTicked(new Set(r.candidates.map((x) => x.id))); // all ticked by default
    setPhase("listed");
    setLine(
      [
        r.candidates.length ? strings.quotesFound(r.candidates.length) : strings.quotesNone,
        r.clamped ? strings.quotesClamped : "",
        r.capped ? strings.quotesCapped(L.maxEmails) : "",
      ]
        .filter(Boolean)
        .join(" ")
    );
  };

  const authorize = async () => {
    setAuthBusy(true);
    const r = await requestGraphConsent(QUOTES_MAIL_SCOPES); // popup: only from this click
    if (!mounted.current) return;
    setAuthBusy(false);
    if (r.kind === "token") {
      setNeedAuth(false);
      setLine(strings.quotesRetryAfterAuth); // starts nothing
    } else setLine(strings.quotesAuthFailed);
  };

  const extract = async () => {
    const chosen = candidates.filter((x) => ticked.has(x.id));
    if (chosen.length === 0 || phase === "running") return;
    abortAll();
    const c = new AbortController();
    ctl.current = c;
    const id = runId.current;
    const live = () => mounted.current && runId.current === id && !c.signal.aborted;
    setPhase("running");
    setEmails([]);
    setCopied(null);
    setNeedAuth(false);
    setLine(strings.quotesProgress(1, chosen.length));
    const startedAt = new Date();
    const token = await graphToken();
    if (!live()) return;
    if (!token) {
      setPhase("listed");
      ctl.current = null;
      return;
    }
    let emailsWithRows = 0;
    let rowsAdded = 0;
    let extracted = 0; // emails answered by the AI, as a quote or as "não é cotação"
    try {
      const res = await runExtraction(
        // fresh token per email (MSAL caches it); no popup here, null ends the run with "Autorizar"
        async () => {
          const t = await getGraphTokenSilent(QUOTES_MAIL_SCOPES);
          return t.kind === "token" ? t.token : null;
        },
        chosen,
        processed.current,
        {
          onStart: (n, total) => {
            if (live()) setLine(strings.quotesProgress(n, total));
          },
          onEmail: (cand, status, newRows) => {
            if (!live()) return;
            setEmails((e) => [...e, { c: cand, status }]);
            if (status.kind === "quote" || status.kind === "notQuote") extracted++;
            if (newRows.length) {
              emailsWithRows++;
              rowsAdded += newRows.length;
              setRows((r) => [...r, ...newRows]);
            }
          },
        },
        c.signal
      );
      if (!live()) return; // cancelled: the cancel path already updated the screen
      if (res.stopped) {
        if (res.stopped === "noAccess") setNeedAuth(true);
        setLine(STOP_TEXT[res.stopped]);
        return;
      }
      setLine(strings.quotesDone(rowsAdded, emailsWithRows));
      if (extracted > 0) void saveQuotesLastRun(startedAt);
    } catch {
      if (live()) setLine(strings.quotesListErr.other);
    } finally {
      if (live()) {
        ctl.current = null;
        setPhase("listed"); // never stays stuck in "running"
      }
    }
  };

  const cancel = () => {
    abortAll();
    setPhase(candidates.length ? "listed" : "idle");
    setLine(strings.quotesCancelled);
  };

  const copyAll = async () => {
    try {
      await navigator.clipboard.writeText(buildTsv(rows));
      setCopied("ok");
    } catch {
      setCopied("failed"); // clipboard missing or blocked in this webview: the text is shown below
    }
  };

  const busy = phase === "running" || phase === "listing";
  const toggle = (id: string) =>
    setTicked((t) => {
      const n = new Set(t);
      if (n.has(id)) n.delete(id);
      else n.add(id);
      return n;
    });

  return (
    <Card className={s.root}>
      <h2 className={s.title}>{strings.quotesTitle}</h2>
      <p className={s.note}>{strings.quotesNotice}</p>
      <div className={s.row}>
        <label className={s.field}>
          <span className={s.note}>{strings.quotesFrom}</span>
          <Input type="date" value={from} disabled={busy} onChange={(_, d) => setFrom(d.value)} />
        </label>
        <label className={s.field}>
          <span className={s.note}>{strings.quotesTo}</span>
          <Input type="date" value={to} disabled={busy} onChange={(_, d) => setTo(d.value)} />
        </label>
      </div>
      <Checkbox
        checked={includeAll}
        disabled={busy}
        label={strings.quotesIncludeAll}
        onChange={(_, d) => {
          setIncludeAll(d.checked === true);
          setCandidates([]); // the widened list needs a new search
          setPhase("idle");
        }}
      />
      <div className={s.row}>
        <Button
          appearance="primary"
          disabled={busy}
          icon={phase === "listing" ? <Spinner size="tiny" /> : undefined}
          onClick={() => void search()}
        >
          {phase === "listing" ? strings.quotesSearching : strings.quotesSearch}
        </Button>
        {busy && <Button onClick={cancel}>{strings.quotesCancel}</Button>}
        {needAuth && (
          <Button appearance="primary" disabled={authBusy} onClick={() => void authorize()}>
            {strings.quotesAuthorize}
          </Button>
        )}
      </div>
      <p className={s.line} role="status">
        {line}
      </p>

      {candidates.length > 0 && (
        <>
          <div
            className={s.scroll}
            role="region"
            aria-label={strings.quotesCandidatesLabel}
            tabIndex={0}
          >
            <table className={s.table}>
              <thead>
                <tr>
                  <th scope="col" className={`${s.cell} ${s.head} ${s.narrow}`} />
                  {[
                    strings.quotesColDate,
                    strings.quotesColFrom,
                    strings.quotesColSubject,
                    strings.quotesColFiles,
                  ].map((h) => (
                    <th key={h} scope="col" className={`${s.cell} ${s.head}`}>
                      {h}
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {candidates.map((x) => (
                  <tr key={x.id}>
                    <td className={`${s.cell} ${s.narrow}`}>
                      <Checkbox
                        checked={ticked.has(x.id)}
                        disabled={busy}
                        onChange={() => toggle(x.id)}
                        aria-label={strings.quotesPick(x.subject)}
                      />
                    </td>
                    <td className={s.cell}>{x.receivedDate}</td>
                    <td className={s.cell} dir="auto">
                      {x.fromName ? `${x.fromName} (${x.fromDomain})` : x.fromDomain}
                    </td>
                    <td className={s.cell} dir="auto">
                      {x.subject}
                    </td>
                    <td className={s.cell}>
                      {x.hasAttachments ? strings.quotesYes : strings.quotesNo}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          <div className={s.row}>
            <Button
              appearance="primary"
              disabled={busy || ticked.size === 0}
              onClick={() => void extract()}
            >
              {strings.quotesExtract}
            </Button>
          </div>
        </>
      )}

      {emails.length > 0 && (
        <ul className={s.list}>
          {emails.map(({ c, status }) => (
            <li key={c.id} dir="auto">
              {c.subject}: {statusText(status)}
              {status.kind === "quote" && status.truncated && <div>{strings.quotesTruncated}</div>}
              {status.kind === "quote" && status.dropped > 0 && (
                <div>{strings.quotesDropped(status.dropped)}</div>
              )}
              {skippedOf(status).map((k, i) => (
                <div key={i}>{strings.quotesFileSkipped(k.name, SKIP_TEXT[k.reason])}</div>
              ))}
            </li>
          ))}
        </ul>
      )}

      {rows.length > 0 && (
        <>
          <div className={s.scroll} role="region" aria-label={strings.quotesTableLabel} tabIndex={0}>
            <table className={s.table}>
              <thead>
                <tr>
                  {HEADERS.map((h) => (
                    <th key={h} scope="col" className={`${s.cell} ${s.head}`}>
                      {h}
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {rows.map((r, i) => (
                  <tr key={i}>
                    {cells(r).map((v, j) => (
                      <td key={j} className={s.cell} dir="auto">
                        {v === null ? (j === 17 ? strings.quotesNoMessageId : "") : typeof v === "number" ? formatNumber(v) : v}
                        {j === 16 && needsCheck(r) ? ` · ${strings.quotesVerify}` : ""}
                      </td>
                    ))}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          <div className={s.row}>
            <Button onClick={() => void copyAll()}>{strings.quotesCopy}</Button>
          </div>
          {copied === "ok" && (
            <p className={s.note} role="status">
              {strings.aiCopied}
            </p>
          )}
          {copied === "failed" && (
            <>
              <p className={s.note} role="status">
                {strings.aiCopyFailed}
              </p>
              <Textarea readOnly value={buildTsv(rows)} aria-label={strings.quotesManualCopy} />
            </>
          )}
        </>
      )}
    </Card>
  );
};

export default QuotesTab;
