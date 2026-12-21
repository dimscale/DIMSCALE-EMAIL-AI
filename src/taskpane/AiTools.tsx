import * as React from "react";
import {
  Badge,
  Button,
  Field,
  MessageBar,
  MessageBarActions,
  MessageBarBody,
  Select,
  Spinner,
  Textarea,
  makeStyles,
  tokens,
} from "@fluentui/react-components";
import {
  analyze,
  AnalyzeAction,
  AnalyzeErrorCode,
  AnalyzePayload,
  RETRYABLE,
  ReplyLanguage,
  ReplyTone,
  Summary,
  TargetLanguage,
  Translation,
} from "./analyzeClient";
import { AutoMode, AUTO_DEBOUNCE_MS } from "./autoMode";
import AutoSwitch from "./AutoSwitch";
import { getTokenSilent } from "./auth";
import { MessageView, toReplyHtml, translatePayload } from "./messageView";
import { isNoReplyLocalPart } from "./noReply";
import { readActiveStyle } from "./prefs";
import { openReplyForm } from "./replyForm";
import { strings } from "./strings";
import StyleCard from "./StyleCard";
import { maybeLearn } from "./styleLearner";
import ToolCard from "./ToolCard";

/* global Office, navigator */

export type ToolTab = "summary" | "reply" | "translate";
export type ToolOptions = { language: ReplyLanguage; tone: ReplyTone; target: TargetLanguage };
export const DEFAULT_OPTIONS: ToolOptions = { language: "match", tone: "none", target: "auto" };

const useStyles = makeStyles({
  root: { display: "flex", flexDirection: "column", gap: "8px", minWidth: 0, maxWidth: "100%" },
  row: { display: "flex", flexWrap: "wrap", alignItems: "center", gap: "8px", minWidth: 0 },
  field: { flex: "1 1 120px", minWidth: 0 },
  note: {
    margin: 0,
    overflowWrap: "anywhere",
    color: tokens.colorNeutralForeground3,
    fontSize: tokens.fontSizeBase200,
    lineHeight: "18px",
  },
  code: { color: tokens.colorNeutralForeground3, fontSize: tokens.fontSizeBase200 },
  list: { margin: 0, paddingLeft: "20px", overflowWrap: "anywhere" },
  text: { margin: 0, overflowWrap: "anywhere" },
  refine: { display: "flex", flexWrap: "wrap", gap: "4px", alignItems: "flex-end", minWidth: 0 },
  pre: { margin: 0, whiteSpace: "pre-wrap", overflowWrap: "anywhere", userSelect: "text" },
});

export const errorText: Record<AnalyzeErrorCode, string> = {
  unauthorized: strings.aiErrUnauthorized,
  payload: strings.aiErrPayload,
  cap: strings.aiErrCap,
  disabled: strings.aiErrDisabled,
  not_configured: strings.aiErrNotConfigured,
  unavailable: strings.aiErrUnavailable,
  rejected: strings.aiErrRejected,
  invalid: strings.aiErrInvalid,
  other: strings.aiErrOther,
};
// An auto request ending in one of these pauses all auto mode for the pane session (F-003 AC-68).
const PAUSE_CODES: AnalyzeErrorCode[] = [
  "cap",
  "unauthorized",
  "disabled",
  "not_configured",
  "rejected",
];

type Err = { action: AnalyzeAction; text: string; code?: string; retry?: boolean };
type CopyState = { which: AnalyzeAction; ok: boolean } | null;

export const MAX_INSTRUCTION = 2000; // F-003 (m): multi-line refine box; matches the function (2,000)
export const MAX_DRAFT = 2000;
export const MAX_HISTORY = 5;
// Blank after trim and after removing format chars (zero-width space, BOM...) counts as empty.
export const isBlank = (v: string) => v.replace(/\p{Cf}/gu, "").trim() === "";

export const LANGUAGES: [ReplyLanguage, string][] = [
  ["match", strings.replyLanguageMatch],
  ["pt", strings.replyLanguagePt],
  ["en", strings.replyLanguageEn],
];
export const TONES: [ReplyTone, string][] = [
  ["none", strings.replyToneNone],
  ["professional", strings.replyToneProfessional],
  ["concise", strings.replyToneConcise],
  ["detailed", strings.replyToneDetailed],
  ["formal", strings.replyToneFormal],
  ["friendly", strings.replyToneFriendly],
  ["carnegie", strings.replyToneCarnegie],
];
const TARGETS: [TargetLanguage, string][] = [
  ["auto", strings.translateAuto],
  ["pt", strings.translatePt],
  ["en", strings.translateEn],
];

// Own-property lookup: an unknown enum value (or "__proto__") yields no Badge.
const label = (map: Record<string, string>, k: string) =>
  Object.prototype.hasOwnProperty.call(map, k) ? map[k] : null;

type Props = {
  view: MessageView;
  itemKey: number;
  tab: ToolTab | "auto";
  options: ToolOptions;
  onOptions: (o: ToolOptions) => void;
  auto: AutoMode;
};

const TAB_ACTION: Record<ToolTab, AnalyzeAction> = {
  summary: "summarize",
  reply: "reply",
  translate: "translate",
};

const AiTools: React.FC<Props> = ({ view, itemKey, tab, options, onOptions, auto }) => {
  const s = useStyles();
  const [pending, setPending] = React.useState<AnalyzeAction | null>(null);
  const id = view.itemId || `k${itemKey}`;
  const prior = auto.kept.get(id); // results kept while the pane was open (memory only)
  const [summary, setSummary] = React.useState<Summary | null>(prior?.summary ?? null);
  const [reply, setReply] = React.useState<string | null>(prior?.reply?.text ?? null);
  const [translation, setTranslation] = React.useState<Translation | null>(
    prior?.translate?.translation ?? null
  );
  const [error, setError] = React.useState<Err | null>(null);
  const [copy, setCopy] = React.useState<CopyState>(null);
  const [openFailed, setOpenFailed] = React.useState(false);
  const [instruction, setInstruction] = React.useState("");
  const [history, setHistory] = React.useState<string[]>([]); // previous suggestions, memory only
  const [revised, setRevised] = React.useState(false); // announces a successful revision
  const inputRef = React.useRef<HTMLTextAreaElement>(null);
  const busy = React.useRef(false);
  const mounted = React.useRef(true);
  const runCtl = React.useRef<AbortController | null>(null); // any run (manual or auto)
  const autoCtl = React.useRef<{ ctl: AbortController; action: AnalyzeAction } | null>(null); // auto run only
  const optionsRef = React.useRef(options); // auto reads the options current when its timer fires
  optionsRef.current = options;
  const empty = view.aiText.trim() === "";

  // The pane remounts this component (new key) on ItemChanged, so results and late responses never cross emails.
  React.useEffect(() => {
    // A kept result is shown as is; the Idioma/Tom/target the user picked stay unchanged (review 2026-11-03).
    mounted.current = true;
    return () => {
      mounted.current = false;
      runCtl.current?.abort(); // item changed: abort the in-flight request, manual or auto
    };
  }, []);

  const run = async (action: AnalyzeAction, isAuto = false, refine?: string) => {
    if (busy.current || empty) return;
    if (
      refine !== undefined &&
      (reply === null ||
        reply.length > MAX_DRAFT ||
        isBlank(refine) ||
        refine.length > MAX_INSTRUCTION)
    )
      return;
    busy.current = true;
    if (refine === undefined) auto.attempted.add(`${action}:${id}`);
    const ctl = new AbortController();
    runCtl.current = ctl;
    autoCtl.current = isAuto ? { ctl, action } : null;
    const opts = optionsRef.current;
    setPending(action);
    setError(null);
    setCopy(null);
    setOpenFailed(false);
    setRevised(false);
    try {
      const token = await getTokenSilent();
      if (!mounted.current) return;
      if (token.kind !== "token") {
        setError({ action, text: strings.aiNeedSignIn });
        return;
      }
      const base = {
        subject: view.aiSubject,
        fromName: view.aiFromName,
        fromDomain: view.fromDomain,
        body: view.aiText,
      };
      const style = action === "reply" ? readActiveStyle() : undefined; // summarize and translate never carry it
      const payload: AnalyzePayload =
        action === "summarize"
          ? { action, output: "classified", ...base }
          : action === "reply"
            ? {
                action,
                ...base,
                language: opts.language,
                tone: opts.tone,
                ...(refine !== undefined ? { instruction: refine, draft: reply as string } : {}),
                ...(style ? { style } : {}),
              }
            : translatePayload(view, opts.target);
      const request = analyze(token.token, payload, undefined, ctl.signal); // the fetch is issued here
      if (action === "reply" && !isAuto) void maybeLearn(); // F-016: background, never awaited, after the request
      const res = await request;
      if (!mounted.current || res.kind === "aborted") return;
      if (res.kind === "summary") {
        setSummary(res.summary);
        auto.kept.set(id, { summary: res.summary });
      } else if (res.kind === "reply") {
        if (refine !== undefined && reply !== null) {
          setHistory((h) => [...h, reply].slice(-MAX_HISTORY));
          setInstruction("");
          setRevised(true);
        } else setHistory([]);
        setReply(res.reply);
        auto.kept.set(id, { reply: { text: res.reply, language: opts.language, tone: opts.tone } });
      } else if (res.kind === "translation") {
        setTranslation(res.translation);
        auto.kept.set(id, { translate: { translation: res.translation, target: opts.target } });
      } else if (res.kind === "error") {
        let text =
          refine !== undefined && res.code === "invalid"
            ? strings.aiRefineInvalid
            : errorText[res.code];
        if (isAuto && PAUSE_CODES.includes(res.code)) {
          text = res.code === "cap" ? strings.autoPausedCap : `${text} ${strings.autoPausedSuffix}`;
          auto.pause(res.code, action);
        }
        // res.why is a fixed code validated in analyzeClient (never server text); shown for every action.
        setError({
          action,
          text,
          code: res.why,
          retry: refine === undefined && RETRYABLE.includes(res.code),
        });
      }
    } finally {
      busy.current = false;
      if (runCtl.current === ctl) runCtl.current = null;
      if (autoCtl.current?.ctl === ctl) autoCtl.current = null;
      if (mounted.current) {
        setPending(null);
        if (refine !== undefined) inputRef.current?.focus(); // the clicked button was disabled while pending
      }
    }
  };

  // Switching a tab's auto mode off aborts that action's in-flight auto request at once.
  React.useEffect(() => {
    const cur = autoCtl.current;
    if (cur && !auto.on[cur.action]) cur.ctl.abort();
  }, [auto.on.summarize, auto.on.reply, auto.on.translate]); // eslint-disable-line react-hooks/exhaustive-deps

  // Auto mode: only the visible tab's action, one request per email per tab per pane session, 800 ms after
  // the last trigger. The deps re-arm it when a pending request ends (wait, not skip). Auto reply and
  // translate skip no-reply senders (no request, no cap slot).
  const autoAction = tab === "auto" ? null : TAB_ACTION[tab];
  const skipSender = autoAction !== "summarize" && isNoReplyLocalPart(view.senderEmail);
  React.useEffect(() => {
    if (
      !autoAction ||
      !auto.active(autoAction) ||
      empty ||
      skipSender ||
      pending !== null ||
      auto.attempted.has(`${autoAction}:${id}`) ||
      auto.kept.has(autoAction, id)
    )
      return undefined;
    const t = setTimeout(() => void run(autoAction, true), AUTO_DEBOUNCE_MS);
    return () => clearTimeout(t);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [autoAction, autoAction && auto.on[autoAction], auto.paused, empty, skipSender, id, pending]);

  const copyText = async (which: AnalyzeAction, text: string) => {
    let ok = false;
    try {
      await navigator.clipboard.writeText(text);
      ok = true;
    } catch {
      ok = false; // clipboard missing or blocked in this webview
    }
    if (mounted.current) setCopy({ which, ok });
  };

  const openReply = async () => {
    if (reply === null) return;
    setOpenFailed(false);
    const item = Office.context.mailbox?.item as Office.MessageRead | undefined | null;
    const ok = await openReplyForm(item, toReplyHtml(reply));
    if (mounted.current && !ok) setOpenFailed(true);
  };

  const trimmed = instruction.trim();
  const blank = isBlank(instruction) || trimmed.length > MAX_INSTRUCTION;
  const tooLong = reply !== null && reply.length > MAX_DRAFT;
  const sendRefine = () => {
    if (!blank && pending === null && !tooLong) void run("reply", false, trimmed);
  };
  const prevVersion = () => {
    if (history.length === 0 || pending !== null) return;
    if (history.length === 1) inputRef.current?.focus(); // the button disappears with the last step
    const prev = history[history.length - 1];
    setReply(prev);
    const k = auto.kept.get(id)?.reply;
    if (k) auto.kept.set(id, { reply: { ...k, text: prev } }); // kept = the version shown
    setHistory(history.slice(0, -1));
    setCopy(null);
  };

  const after = (which: AnalyzeAction, extra?: React.ReactNode) => (
    <>
      <p className={s.note}>{strings.aiAdvisory}</p>
      {extra}
      {copy?.which === which && (
        <span className={s.note} role="status">
          {copy.ok ? strings.aiCopied : strings.aiCopyFailed}
        </span>
      )}
    </>
  );

  const button = (action: AnalyzeAction, text: string, busyText: string, primary: boolean) => (
    <Button
      appearance={primary ? "primary" : "secondary"}
      disabled={empty || pending !== null}
      aria-busy={pending === action}
      icon={pending === action ? <Spinner size="tiny" /> : undefined}
      onClick={() => void run(action)}
    >
      {pending === action ? busyText : text}
    </Button>
  );

  const errorBar = (action: AnalyzeAction) => (
    <>
      {empty && <p className={s.note}>{strings.aiNoText}</p>}
      {error?.action === action && (
        <MessageBar intent="error" role="alert">
          <MessageBarBody>
            {error.text}
            {error.code && <span className={s.code}> {strings.aiErrCode(error.code)}</span>}
          </MessageBarBody>
          {error.retry && (
            <MessageBarActions>
              <Button onClick={() => void run(action)} disabled={pending !== null}>
                {strings.retry}
              </Button>
            </MessageBarActions>
          )}
        </MessageBar>
      )}
    </>
  );

  // F-007: category, priority and confidence only choose label strings and the notice; never an action.
  const cls = summary?.classification;
  const typeLabel = summary && !cls && label(strings.aiTypeLabels, summary.type);
  const categoryLabel = cls && label(strings.aiCategoryLabels, cls.category);
  const confidenceLabel = cls && label(strings.aiConfidenceLabels, cls.confidence);
  const uncertain = !!cls && (cls.confidence === "low" || cls.category === "other");
  const priorityLabel = summary && label(strings.aiPriorityLabels, summary.priority);
  const toneLabel = summary && label(strings.aiToneLabels, summary.tone);

  const select = <T extends string>(
    name: string,
    value: T,
    items: [T, string][],
    onChange: (v: T) => void
  ) => (
    <Field label={name} className={s.field}>
      <Select value={value} onChange={(_, d) => onChange(d.value as T)}>
        {items.map(([v, text]) => (
          <option key={v} value={v}>
            {text}
          </option>
        ))}
      </Select>
    </Field>
  );

  // All three cards stay mounted (results, options and pending state survive tab switches); only one is shown.
  const show = (t: ToolTab) => (tab === t ? undefined : { display: "none" });
  return (
    <div className={s.root}>
      <div hidden={tab !== "summary"} style={show("summary")}>
        <ToolCard
          title={strings.aiSummaryTitle}
          options={
            auto.available ? (
              <AutoSwitch
                auto={auto}
                action="summarize"
                alertShown={error?.action === "summarize"}
              />
            ) : undefined
          }
          action={button("summarize", strings.aiSummarize, strings.aiSummarizing, true)}
          error={errorBar("summarize")}
          result={
            summary && (
              <>
                <ul className={s.list}>
                  {summary.points.map((p, i) => (
                    <li key={i} dir="auto">
                      {p}
                    </li>
                  ))}
                </ul>
                <div className={s.row}>
                  {typeLabel && <Badge appearance="outline">{typeLabel}</Badge>}
                  {categoryLabel && <Badge appearance="outline">{categoryLabel}</Badge>}
                  {priorityLabel && <Badge appearance="outline">{priorityLabel}</Badge>}
                  {toneLabel && <Badge appearance="outline">{toneLabel}</Badge>}
                </div>
                {cls && (
                  <>
                    <p className={s.text} dir="auto">
                      {strings.aiReason(cls.reason)}
                    </p>
                    {confidenceLabel && (
                      <p className={s.text}>{strings.aiConfidence(confidenceLabel)}</p>
                    )}
                  </>
                )}
                {summary.deadline && (
                  <p className={s.text} dir="auto">
                    {strings.aiDeadline(summary.deadline)}
                  </p>
                )}
                {summary.requestedAction && (
                  <p className={s.text} dir="auto">
                    {strings.aiRequestedAction(summary.requestedAction)}
                  </p>
                )}
                {cls && (
                  <>
                    <p className={s.note}>{strings.aiClassNotice}</p>
                    {uncertain && <p className={s.note}>{strings.aiClassUncertain}</p>}
                    {view.aiTruncated && <p className={s.note}>{strings.aiClassTruncated}</p>}
                  </>
                )}
              </>
            )
          }
          onCopy={() =>
            summary && void copyText("summarize", summary.points.map((p) => `• ${p}`).join("\n"))
          }
          after={after("summarize")}
        />
      </div>
      <div hidden={tab !== "reply"} style={show("reply")}>
        <ToolCard
          title={strings.aiReplyTitle}
          options={
            <>
              {auto.available && (
                <AutoSwitch auto={auto} action="reply" alertShown={error?.action === "reply"} />
              )}
              <div className={s.row}>
                {select(strings.replyLanguageLabel, options.language, LANGUAGES, (language) =>
                  onOptions({ ...options, language })
                )}
                {select(strings.replyToneLabel, options.tone, TONES, (tone) =>
                  onOptions({ ...options, tone })
                )}
              </div>
            </>
          }
          action={button("reply", strings.aiSuggestReply, strings.aiReplying, reply === null)}
          error={errorBar("reply")}
          result={
            reply !== null ? (
              <p className={s.pre} dir="auto">
                {reply}
              </p>
            ) : null
          }
          onCopy={() => reply !== null && void copyText("reply", reply)}
          after={after(
            "reply",
            <>
              {tooLong ? (
                <p className={s.note} role="status">
                  {strings.aiRefineTooLong}
                </p>
              ) : (
                <Field label={strings.aiRefineLabel} hint={strings.aiRefineHint}>
                  <div className={s.refine}>
                    <Textarea
                      ref={inputRef}
                      style={{ flex: "1 1 100%", minWidth: 0 }}
                      rows={5}
                      resize="vertical"
                      value={instruction}
                      maxLength={MAX_INSTRUCTION}
                      placeholder={strings.aiRefinePlaceholder}
                      readOnly={pending !== null}
                      aria-disabled={pending !== null}
                      onChange={(_, d) => setInstruction(d.value)}
                      onKeyDown={(e) => {
                        // Enter inserts a newline; Ctrl+Enter (Cmd+Enter on Mac) sends.
                        if (
                          e.key === "Enter" &&
                          (e.ctrlKey || e.metaKey) &&
                          !e.nativeEvent.isComposing
                        ) {
                          e.preventDefault();
                          sendRefine();
                        }
                      }}
                    />
                    <Button
                      appearance="secondary"
                      disabled={blank || pending !== null}
                      onClick={sendRefine}
                    >
                      {strings.aiRefineSend}
                    </Button>
                  </div>
                </Field>
              )}
              <span className={s.note} role="status">
                {revised ? strings.aiRefineDone : ""}
              </span>
              {history.length > 0 && (
                <Button disabled={pending !== null} onClick={prevVersion}>
                  {strings.aiPrevVersion}
                </Button>
              )}
              <Button appearance="primary" onClick={() => void openReply()}>
                {strings.aiOpenReply}
              </Button>
              {openFailed && (
                <p className={s.note} role="status">
                  {strings.aiOpenReplyFailed}
                </p>
              )}
            </>
          )}
        />
        <StyleCard visible={tab === "reply"} />
      </div>
      <div hidden={tab !== "translate"} style={show("translate")}>
        <ToolCard
          title={strings.aiTranslationTitle}
          options={
            <>
              {auto.available && (
                <AutoSwitch
                  auto={auto}
                  action="translate"
                  alertShown={error?.action === "translate"}
                />
              )}
              {select(strings.translateTargetLabel, options.target, TARGETS, (target) =>
                onOptions({ ...options, target })
              )}
            </>
          }
          action={button("translate", strings.aiTranslate, strings.aiTranslating, true)}
          error={errorBar("translate")}
          result={
            translation && (
              <>
                {translation.subject.trim() !== "" && (
                  <p className={s.text} dir="auto">
                    {strings.aiTranslatedSubject(translation.subject)}
                  </p>
                )}
                <p className={s.pre} dir="auto">
                  {translation.body}
                </p>
              </>
            )
          }
          onCopy={() =>
            translation &&
            void copyText(
              "translate",
              translation.subject.trim() !== ""
                ? `${translation.subject}\n\n${translation.body}`
                : translation.body
            )
          }
          after={after("translate")}
        />
      </div>
      <p className={s.note}>{strings.aiPrivacyNotice}</p>
    </div>
  );
};

export default AiTools;
