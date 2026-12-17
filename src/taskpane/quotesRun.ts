/* global AbortController, AbortSignal */
// F-014: one extraction run over the ticked candidates. Max 2 emails in flight, one backend call per email.
import { QUOTES_LIMITS as L } from "./config";
import { cut } from "./messageView";
import { extractQuotes, ExtractErrorCode, ExtractPayload } from "./quotesClient";
import { Candidate, ReadResult, readEmail, mapLimit, RunBudget, SkipReason } from "./quotesGraph";
import { QuoteRow, withMessageId } from "./quotesRows";

export type Skip = { name: string; reason: SkipReason };
export type EmailStatus =
  | { kind: "quote"; rows: number; skipped: Skip[]; truncated: boolean; dropped: number }
  | { kind: "notQuote"; skipped: Skip[] }
  | { kind: "noContent"; skipped: Skip[] }
  | { kind: "repeat" }
  | { kind: "readFailed" }
  | { kind: "extractFailed"; code: ExtractErrorCode };

// These end the whole run with one line; rows already extracted stay on screen.
export type RunStop =
  "noAccess" | "unauthorized" | "cap" | "disabled" | "not_configured" | "not_allowed";
const STOPPING: ExtractErrorCode[] = [
  "unauthorized",
  "cap",
  "disabled",
  "not_configured",
  "not_allowed",
];

/* Exactly the fields of the frozen contract: no Graph id, no internetMessageId, no address, no recipients. */
export function buildPayload(c: Candidate, r: Extract<ReadResult, { kind: "ok" }>): ExtractPayload {
  return {
    subject: cut(c.subject, L.subjectChars),
    fromName: cut(c.fromName, L.fromNameChars),
    fromDomain: cut(c.fromDomain, L.fromDomainChars),
    receivedDate: c.receivedDate,
    body: cut(r.body, L.bodyChars),
    files: r.files.map((f) => ({
      name: cut(f.name, L.fileNameChars),
      mime: f.mime,
      dataBase64: f.dataBase64,
    })),
  };
}

export type RunHooks = {
  onStart: (started: number, total: number) => void;
  onEmail: (c: Candidate, status: EmailStatus, rows: QuoteRow[]) => void;
};
export type RunResult = { stopped: RunStop | null; cancelled: boolean };

export async function runExtraction(
  graphToken: string | (() => Promise<string | null>), // a function gets a fresh (MSAL-cached) token per email
  candidates: Candidate[],
  processed: Set<string>, // internetMessageIds already extracted in this pane session
  hooks: RunHooks,
  signal: AbortSignal
): Promise<RunResult> {
  const inner = new AbortController(); // aborted by the caller's signal or by a run-ending error
  const onAbort = () => inner.abort();
  signal.addEventListener("abort", onAbort);
  if (signal.aborted) inner.abort();
  const budget: RunBudget = { usedBase64: 0 };
  let stopped: RunStop | null = null;
  let started = 0;
  const stop = (why: RunStop) => {
    stopped ??= why;
    inner.abort();
  };
  const live = () => !inner.signal.aborted; // late responses after Cancelar or a stop are ignored

  const one = async (c: Candidate) => {
    if (!live()) return;
    const id = c.internetMessageId;
    started++;
    hooks.onStart(started, candidates.length);
    if (id && processed.has(id)) {
      hooks.onEmail(c, { kind: "repeat" }, []);
      return;
    }
    if (id) processed.add(id); // reserved before any await: a duplicate in this run is caught
    const release = () => {
      if (id) processed.delete(id);
    };
    try {
      await extractOne(c, id, release);
    } catch {
      release(); // an unexpected error ends this email only
      if (live()) hooks.onEmail(c, { kind: "readFailed" }, []);
    }
  };

  const extractOne = async (c: Candidate, id: string | null, release: () => void) => {
    const token = typeof graphToken === "string" ? graphToken : await graphToken();
    if (!live()) {
      release();
      return;
    }
    if (token === null) {
      release();
      stop("noAccess"); // token failure: consent missing or revoked
      return;
    }
    const read = await readEmail(token, c.id, budget, inner.signal);
    if (!live() || read.kind === "aborted") {
      release();
      return;
    }
    if (read.kind === "failed") {
      release();
      hooks.onEmail(c, { kind: "readFailed" }, []);
      return;
    }
    if (read.body === "" && read.files.length === 0) {
      release();
      hooks.onEmail(c, { kind: "noContent", skipped: read.skipped }, []);
      return;
    }

    const res = await extractQuotes(buildPayload(c, read), inner.signal);
    if (!live() || res.kind === "aborted") {
      release();
      return;
    }
    if (res.kind === "error") {
      release();
      if (STOPPING.includes(res.code)) stop(res.code as RunStop);
      else hooks.onEmail(c, { kind: "extractFailed", code: res.code }, []);
      return;
    }
    if (!res.isSupplierQuote) {
      hooks.onEmail(c, { kind: "notQuote", skipped: read.skipped }, []);
      return;
    }
    const rows = withMessageId(res.rows, id);
    hooks.onEmail(
      c,
      {
        kind: "quote",
        rows: rows.length,
        skipped: read.skipped,
        truncated: res.truncated,
        dropped: res.dropped,
      },
      rows
    );
  };

  try {
    await mapLimit(candidates, L.emailsInFlight, one, inner.signal);
  } finally {
    signal.removeEventListener("abort", onAbort);
  }
  return { stopped, cancelled: signal.aborted && stopped === null };
}
