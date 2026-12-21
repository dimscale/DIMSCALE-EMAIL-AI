import * as React from "react";
import {
  Button,
  Card,
  Field,
  Switch,
  Textarea,
  makeStyles,
  tokens,
} from "@fluentui/react-components";
import { STYLE_AVAILABLE, STYLE_LIMITS } from "./config";
import { isValidStyleText, normalizeStyleText, readStyle, ReplyStyle, saveStyle } from "./prefs";
import { strings } from "./strings";
import { allowRelearn, subscribeStyle } from "./styleLearner";

const useStyles = makeStyles({
  card: {
    display: "flex",
    flexDirection: "column",
    gap: "8px",
    padding: "12px",
    minWidth: 0,
    maxWidth: "100%",
    boxSizing: "border-box",
  },
  title: {
    margin: 0,
    overflowWrap: "anywhere",
    fontSize: tokens.fontSizeBase300,
    fontWeight: tokens.fontWeightSemibold,
  },
  row: { display: "flex", flexWrap: "wrap", alignItems: "center", gap: "8px", minWidth: 0 },
  note: {
    margin: 0,
    overflowWrap: "anywhere",
    color: tokens.colorNeutralForeground3,
    fontSize: tokens.fontSizeBase200,
    lineHeight: "18px",
  },
});

/* F-016: view, edit, switch off or delete the learned style. Plain text only; nothing here learns by itself.
   The one-time line is shown here, once, when this card is visible and a learned style is not yet marked notified. */
const StyleCardInner: React.FC<{ visible: boolean }> = ({ visible }) => {
  const s = useStyles();
  const [st, setSt] = React.useState<ReplyStyle>(readStyle);
  const [draft, setDraft] = React.useState(st.text ?? "");
  const [msg, setMsg] = React.useState("");
  const [confirming, setConfirming] = React.useState(false);
  const [line, setLine] = React.useState(false);
  const shown = React.useRef(false); // the one-time line appears once per pane session at most (QA D-3)
  const switchRef = React.useRef<HTMLInputElement>(null);
  React.useEffect(
    () =>
      subscribeStyle(() => {
        const cur = readStyle();
        setSt(cur);
        setDraft(cur.text ?? "");
      }),
    []
  );
  React.useEffect(() => {
    if (shown.current || !visible || !st.text || !st.on || st.notified) return;
    shown.current = true;
    setLine(true); // shown once; a failed save only means it may show again later
    void saveStyle({ ...readStyle(), notified: true });
  }, [visible, st.text, st.on, st.notified]);

  // Re-reads the stored value before merging, so a learned save made meanwhile is not overwritten.
  const persist = async (change: (cur: ReplyStyle) => ReplyStyle, ok: string) => {
    const next = change(readStyle());
    if (await saveStyle(next)) {
      setSt(next);
      setDraft(next.text ?? "");
      setMsg(ok);
    } else setMsg(strings.styleSaveFailed);
  };
  const changed = draft !== (st.text ?? "");
  const valid = isValidStyleText(draft);
  const toggle = (on: boolean) => {
    setConfirming(false);
    if (on) {
      allowRelearn(); // a new run may start on the next reply click
      void persist(({ lastTry: _drop, ...rest }) => ({ ...rest, on: true }), "");
    } else void persist((cur) => ({ ...cur, on: false }), "");
  };
  const del = async () => {
    setConfirming(false);
    await persist(
      (cur) => ({ on: false, edited: false, notified: cur.notified }),
      strings.styleDeleted
    );
    switchRef.current?.focus();
  };
  return (
    <>
      <span className={s.note} role="status">
        {msg || (line ? strings.styleFirstLearned : "")}
      </span>
      {!(!st.text && st.on) && (
        <Card className={s.card} role="group" aria-label={strings.styleTitle}>
          <h2 className={s.title}>{strings.styleTitle}</h2>
          <p className={s.note}>{strings.styleIntro}</p>
          <p className={s.note}>{strings.styleNotice}</p>
          <Switch
            ref={switchRef}
            label={strings.styleToggle}
            checked={st.on}
            onChange={(_, d) => toggle(d.checked)}
          />
          {st.text !== undefined && (
            <>
              <Field
                label={strings.styleTextLabel}
                hint={strings.styleCount(draft.length, STYLE_LIMITS.maxText)}
                validationState={changed && !valid ? "error" : "none"}
                validationMessage={changed && !valid ? strings.styleInvalid : undefined}
              >
                <Textarea
                  rows={6}
                  resize="vertical"
                  value={draft}
                  maxLength={STYLE_LIMITS.maxText}
                  onChange={(_, d) => {
                    setDraft(d.value);
                    setMsg("");
                    setLine(false);
                  }}
                />
              </Field>
              {st.learnedAt && (
                <p className={s.note}>
                  {strings.styleLearnedOn(new Date(st.learnedAt).toLocaleDateString("pt-PT"))}
                </p>
              )}
              <div className={s.row}>
                <Button
                  appearance="primary"
                  disabled={!changed || !valid}
                  onClick={() =>
                    void persist(
                      (cur) => ({ ...cur, text: normalizeStyleText(draft), edited: true }),
                      strings.styleSaved
                    )
                  }
                >
                  {strings.styleSave}
                </Button>
                <Button disabled={!changed} onClick={() => setDraft(st.text ?? "")}>
                  {strings.styleCancel}
                </Button>
                <Button onClick={() => setConfirming(true)}>{strings.styleDelete}</Button>
              </div>
              {confirming && (
                <div className={s.row} role="group" aria-label={strings.styleDelete}>
                  <p className={s.note}>{strings.styleConfirmDelete}</p>
                  <Button appearance="primary" onClick={() => void del()}>
                    {strings.styleConfirm}
                  </Button>
                  <Button onClick={() => setConfirming(false)}>{strings.styleCancel}</Button>
                </div>
              )}
            </>
          )}
        </Card>
      )}
    </>
  );
};

// With the flag off nothing is read from roamingSettings.
const StyleCard: React.FC<{ visible: boolean }> = ({ visible }) =>
  STYLE_AVAILABLE ? <StyleCardInner visible={visible} /> : null;

export default StyleCard;
