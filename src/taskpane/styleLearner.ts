/* global AbortController */
// F-016: silent background learning of "O meu estilo". Started only after the user's own reply request was issued.
// Never a popup (getGraphTokenSilent only), never awaited by a reply, every failure silent, nothing logged.
import { STYLE_AVAILABLE, STYLE_LIMITS as L } from "./config";
import { getTokenSilent } from "./auth";
import { getGraphTokenSilent, QUOTES_MAIL_SCOPES } from "./graph";
import { readStyle, ReplyStyle, saveStyle } from "./prefs";
import { collectSamples } from "./sentGraph";
import { learnStyle } from "./styleClient";

let started = false; // one run per pane session
let ctl: AbortController | null = null;
const listeners = new Set<() => void>();
export const subscribeStyle = (fn: () => void) => {
  listeners.add(fn);
  return () => void listeners.delete(fn);
};
const emit = () => listeners.forEach((f) => f());
export const stopLearning = () => ctl?.abort(); // pane unmount only; an item change does not call it
export const allowRelearn = () => {
  if (!ctl || ctl.signal.aborted) started = false; // the user turned the switch on again; never while a run is in flight
};
// Test only: a new pane session.
export const resetStyleSession = () => {
  started = false;
  ctl = null;
  listeners.clear();
};

// Absent, unparsable or future time counts as old.
const older = (v: string | undefined, ms: number, now: Date) => {
  const t = Date.parse(v ?? "");
  return Number.isNaN(t) || t > now.getTime() || now.getTime() - t > ms;
};
const same = (a: ReplyStyle, b: ReplyStyle) =>
  a.text === b.text && a.on === b.on && a.edited === b.edited && a.learnedAt === b.learnedAt;

export async function maybeLearn(now: Date = new Date()): Promise<void> {
  let c: AbortController | null = null;
  try {
    if (!STYLE_AVAILABLE || started) return;
    const st = readStyle();
    const retry = older(st.lastTry, L.retryHours * 3600000, now);
    const need = st.text
      ? !st.edited && older(st.learnedAt, L.refreshDays * 86400000, now) && retry
      : retry;
    if (!st.on || !need) return;
    started = true;
    c = new AbortController();
    ctl = c;
    const sig = c.signal;
    // lastTry is saved when the run starts, not when it succeeds.
    const base: ReplyStyle = { ...st, lastTry: now.toISOString() };
    if (!(await saveStyle(base))) return; // no stored lastTry means no once-a-day guard: read nothing (QA D-2)
    const graph = await getGraphTokenSilent(QUOTES_MAIL_SCOPES);
    if (graph.kind !== "token" || sig.aborted) return;
    const samples = await collectSamples(graph.token, sig, now);
    if (!samples || samples.length < L.minSamples || sig.aborted) return;
    const backend = await getTokenSilent();
    if (backend.kind !== "token" || sig.aborted) return;
    const text = await learnStyle(backend.token, samples, sig);
    if (!text || sig.aborted) return;
    // Race check: discard if the user deleted, switched off or edited meanwhile.
    const cur = readStyle();
    if (!cur.on || !same(cur, base)) return;
    // notified stays as it is: only a card that really shows the line stores notified:true.
    const ok = await saveStyle({
      ...cur,
      text,
      on: true,
      learnedAt: now.toISOString(),
      edited: false,
    });
    if (ok) emit();
  } catch {
    // silent by design
  } finally {
    if (c && ctl === c) ctl = null;
  }
}
