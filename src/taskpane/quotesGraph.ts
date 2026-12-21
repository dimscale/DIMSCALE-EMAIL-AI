/* global fetch, AbortController, AbortSignal, setTimeout, clearTimeout, URL */
// F-014: read-only Microsoft Graph access for the Consultas tab. GET only, in this whole module (AC-10).
// Nothing here logs, stores or forwards the Graph token; it only goes to graph.microsoft.com.
import { QUOTE_SUBJECT_KEYWORDS, QUOTES_LIMITS as L, TENANT_DOMAINS } from "./config";
import { cut, fromDomain } from "./messageView";
import { isNoReplyLocalPart } from "./noReply";

const GRAPH = "https://graph.microsoft.com/v1.0";
export const PDF_MIME = "application/pdf";
export const XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
export type FileMime = typeof PDF_MIME | typeof XLSX_MIME;

export type GraphFailure = "throttled" | "server" | "network" | "timeout" | "badbody" | "other";
type Failed = { kind: "failed"; reason: GraphFailure; status?: number };
type NoAccess = { kind: "noAccess" }; // 401 or 403: consent missing or revoked
type Aborted = { kind: "aborted" };
type Got = { kind: "ok"; json: any } | NoAccess | Failed | Aborted;

export type Candidate = {
  id: string; // Graph id: only used to read this message, never sent to the backend
  internetMessageId: string | null;
  receivedDate: string; // YYYY-MM-DD (UTC)
  subject: string;
  fromName: string;
  fromDomain: string; // the address itself is not kept
  hasAttachments: boolean;
};
export type ListResult =
  | { kind: "ok"; candidates: Candidate[]; clamped: boolean; capped: boolean }
  | NoAccess
  | Failed
  | Aborted;

export type SkipReason = "tooLarge" | "type" | "limit" | "read";
export type ReadFile = { name: string; mime: FileMime; dataBase64: string };
export type ReadResult =
  | { kind: "ok"; body: string; files: ReadFile[]; skipped: { name: string; reason: SkipReason }[] }
  | Failed
  | Aborted;
export type RunBudget = { usedBase64: number }; // shared by all emails of one run (40 MB cap)

// Control and format characters become a space: subjects and names are third-party text.
export const clean = (t: string) => t.replace(/[\p{Cc}\p{Cf}\u2028\u2029]/gu, " ");

export async function graphGet(
  url: string,
  token: string,
  signal?: AbortSignal,
  headers: Record<string, string> = {},
  timeoutMs = 10000
): Promise<Got> {
  if (signal?.aborted) return { kind: "aborted" };
  const ctrl = new AbortController();
  let timedOut = false;
  const onAbort = () => ctrl.abort();
  signal?.addEventListener("abort", onAbort);
  const timer = setTimeout(() => {
    timedOut = true;
    ctrl.abort();
  }, timeoutMs);
  const failure = (): Failed | Aborted =>
    signal?.aborted
      ? { kind: "aborted" }
      : { kind: "failed", reason: timedOut ? "timeout" : "network" };
  try {
    const res = await fetch(url, {
      method: "GET",
      headers: { Authorization: `Bearer ${token}`, ...headers },
      signal: ctrl.signal,
    });
    if (res.status === 401 || res.status === 403) return { kind: "noAccess" };
    if (res.status === 429) return { kind: "failed", reason: "throttled", status: 429 };
    if (res.status >= 500) return { kind: "failed", reason: "server", status: res.status };
    if (!res.ok) return { kind: "failed", reason: "other", status: res.status };
    try {
      return { kind: "ok", json: await res.json() };
    } catch {
      return signal?.aborted || timedOut ? failure() : { kind: "failed", reason: "badbody" };
    }
  } catch {
    return failure();
  } finally {
    signal?.removeEventListener("abort", onAbort);
    clearTimeout(timer);
  }
}

// ---- Candidate listing -------------------------------------------------------------------------

const DAY = 24 * 60 * 60 * 1000;
export function clampRange(from: Date, to: Date): { from: Date; to: Date; clamped: boolean } {
  const max = L.maxRangeDays * DAY;
  return to.getTime() - from.getTime() > max
    ? { from: new Date(to.getTime() - max), to, clamped: true }
    : { from, to, clamped: false };
}

const fold = (t: string) => t.normalize("NFD").replace(/[̀-ͯ]/g, "").toLowerCase();
const subjectMatches = (subject: string) => {
  const s = fold(subject);
  return QUOTE_SUBJECT_KEYWORDS.some((k) => s.includes(fold(k)));
};
const isTenant = (domain: string) =>
  TENANT_DOMAINS.some((d) => domain === d || domain.endsWith(`.${d}`));

// Pane-side rules (spec decision 2). includeAll widens only the attachment/keyword rule.
function toCandidate(m: any, includeAll: boolean): Candidate | null {
  if (!m || typeof m.id !== "string" || m.isDraft === true) return null;
  const address: string = m.from?.emailAddress?.address;
  if (typeof address !== "string" || address.indexOf("@") <= 0) return null;
  if (isNoReplyLocalPart(address)) return null;
  const domain = fromDomain(address);
  if (!domain || !/^[^\s@<>]+$/.test(domain) || isTenant(domain)) return null;
  const received = typeof m.receivedDateTime === "string" ? m.receivedDateTime.slice(0, 10) : "";
  if (!/^\d{4}-\d{2}-\d{2}$/.test(received)) return null;
  const subject = cut(clean(typeof m.subject === "string" ? m.subject : "").trim(), L.subjectChars);
  const hasAttachments = m.hasAttachments === true;
  if (!includeAll && !hasAttachments && !subjectMatches(subject)) return null;
  const rawName = typeof m.from?.emailAddress?.name === "string" ? m.from.emailAddress.name : "";
  const name = clean(rawName).trim();
  return {
    id: m.id,
    internetMessageId:
      typeof m.internetMessageId === "string" && m.internetMessageId ? m.internetMessageId : null,
    receivedDate: received,
    subject,
    // a display name holding an "@" is probably the address: not kept
    fromName: name.includes("@") ? "" : cut(name, L.fromNameChars),
    fromDomain: cut(domain, L.fromDomainChars),
    hasAttachments,
  };
}

export function safeNextLink(v: unknown): string | undefined {
  if (typeof v !== "string") return undefined;
  try {
    const u = new URL(v);
    return u.protocol === "https:" && u.hostname.toLowerCase() === "graph.microsoft.com"
      ? v
      : undefined;
  } catch {
    return undefined;
  }
}

export async function listCandidates(
  token: string,
  range: { from: Date; to: Date },
  includeAll: boolean,
  signal?: AbortSignal
): Promise<ListResult> {
  if (Number.isNaN(range.from.getTime()) || Number.isNaN(range.to.getTime()))
    return { kind: "failed", reason: "other" };
  const c = clampRange(range.from, range.to);
  // Dates come from Date objects only, so no input text can reach the query.
  const filter = `receivedDateTime ge ${c.from.toISOString()} and receivedDateTime le ${c.to.toISOString()}`;
  let url: string | undefined =
    `${GRAPH}/me/mailFolders/inbox/messages` +
    `?$select=${encodeURIComponent("id,internetMessageId,receivedDateTime,subject,from,hasAttachments,isDraft,conversationId")}` +
    `&$filter=${encodeURIComponent(filter)}` +
    `&$orderby=${encodeURIComponent("receivedDateTime desc")}&$top=${L.pageSize}`;
  const out: Candidate[] = [];
  let capped = false;
  for (let page = 0; url && page < L.maxPages && out.length < L.maxEmails; page++) {
    const r = await graphGet(url, token, signal);
    if (r.kind !== "ok") return r;
    const items: unknown[] = Array.isArray(r.json?.value) ? r.json.value : [];
    for (const m of items) {
      const cand = toCandidate(m, includeAll);
      if (!cand) continue;
      if (out.length < L.maxEmails) out.push(cand);
      else capped = true; // a 51st candidate exists
    }
    url = safeNextLink(r.json?.["@odata.nextLink"]);
  }
  if (out.length >= L.maxEmails && url) capped = true; // more pages remain
  return { kind: "ok", candidates: out, clamped: c.clamped, capped };
}

// ---- Reading one email -------------------------------------------------------------------------

const enc = encodeURIComponent;
const base64Len = (bytes: number) => 4 * Math.ceil(bytes / 3);

async function readBody(token: string, id: string, signal?: AbortSignal) {
  const r = await graphGet(
    `${GRAPH}/me/messages/${enc(id)}?$select=uniqueBody,subject`,
    token,
    signal,
    { Prefer: 'outlook.body-content-type="text"' }
  );
  if (r.kind !== "ok") return r;
  const ub = r.json?.uniqueBody;
  // Never HTML: anything but an explicit text body gives an empty body.
  const text =
    typeof ub?.content === "string" && String(ub.contentType).toLowerCase() === "text"
      ? cut(ub.content, L.bodyChars)
      : "";
  return { kind: "ok" as const, text };
}

async function listAttachments(token: string, id: string, signal?: AbortSignal) {
  const base = `${GRAPH}/me/messages/${enc(id)}/attachments`;
  let r = await graphGet(
    `${base}?$select=${enc("id,name,contentType,size,isInline")}`,
    token,
    signal
  );
  // O-2: if $select is rejected, retry the plain list; contentBytes of that list is never used.
  // Only on HTTP 400: the plain list downloads every contentBytes, so no other error may trigger it.
  if (r.kind === "failed" && r.status === 400) r = await graphGet(base, token, signal);
  return r;
}

function mimeOf(a: any): FileMime | null {
  const type = typeof a.contentType === "string" ? a.contentType.toLowerCase() : "";
  const name = typeof a.name === "string" ? a.name.toLowerCase() : "";
  if (type === PDF_MIME || name.endsWith(".pdf")) return PDF_MIME;
  if (type === XLSX_MIME || name.endsWith(".xlsx")) return XLSX_MIME;
  return null;
}

export async function readEmail(
  token: string,
  id: string,
  budget: RunBudget,
  signal?: AbortSignal
): Promise<ReadResult> {
  // 2 requests at once per email; the limiter keeps 2 emails in flight, so at most 4 Graph requests.
  const [body, list] = await Promise.all([
    readBody(token, id, signal),
    listAttachments(token, id, signal),
  ]);
  for (const r of [body, list]) if (r.kind === "aborted") return r;
  // A 401/403 on one message is that email's failure; noAccess belongs to the listing and token failures only.
  const failed: Failed = { kind: "failed", reason: "other" };
  if (body.kind === "noAccess") return failed;
  if (body.kind !== "ok") return body;
  const skipped: { name: string; reason: SkipReason }[] = [];
  let items: any[] = [];
  if (list.kind === "noAccess") return failed;
  if (list.kind === "ok") items = Array.isArray(list.json?.value) ? list.json.value : [];
  else if (list.kind === "failed" && list.reason === "other")
    skipped.push({ name: "anexos", reason: "read" }); // 4xx, no fallback
  else return list;

  const eligible: { att: any; name: string; mime: FileMime; size: number }[] = [];
  for (const a of items) {
    if (!a || a.isInline === true) continue; // signature logos and the like: not reported
    const name = cut(clean(typeof a.name === "string" ? a.name : "").trim(), L.fileNameChars);
    const mime = mimeOf(a);
    if (
      a["@odata.type"] !== "#microsoft.graph.fileAttachment" ||
      !mime ||
      typeof a.id !== "string"
    ) {
      skipped.push({ name, reason: "type" });
    } else if (typeof a.size !== "number" || !(a.size >= 0) || a.size > L.fileBytes) {
      skipped.push({ name, reason: "tooLarge" }); // judged by the listed size, before any download
    } else eligible.push({ att: a, name, mime, size: a.size });
  }
  eligible.sort((x, y) => x.size - y.size); // smallest first
  const kept: typeof eligible = [];
  let requestTotal = 0;
  for (const e of eligible) {
    const b64 = base64Len(e.size);
    if (
      kept.length >= L.filesPerEmail ||
      requestTotal + b64 > L.requestBase64 ||
      budget.usedBase64 + b64 > L.runBase64
    ) {
      skipped.push({ name: e.name, reason: "limit" });
      continue;
    }
    requestTotal += b64;
    budget.usedBase64 += b64; // reserved before any await: concurrent emails see it
    kept.push(e);
  }

  const files: ReadFile[] = [];
  for (const e of kept) {
    const r = await graphGet(
      `${GRAPH}/me/messages/${enc(id)}/attachments/${enc(e.att.id)}`,
      token,
      signal,
      {},
      30000
    );
    if (r.kind === "aborted") return r;
    const data = r.kind === "ok" ? r.json?.contentBytes : undefined;
    if (typeof data !== "string" || data === "") skipped.push({ name: e.name, reason: "read" });
    else if (data.length > base64Len(L.fileBytes))
      skipped.push({ name: e.name, reason: "tooLarge" });
    else files.push({ name: e.name || "anexo", mime: e.mime, dataBase64: data }); // contentBytes as-is
  }
  return { kind: "ok", body: body.text, files, skipped };
}

/* Runs fn over items with at most `limit` in flight; stops starting new ones once the signal aborts. */
export async function mapLimit<T>(
  items: T[],
  limit: number,
  fn: (item: T, index: number) => Promise<void>,
  signal?: AbortSignal
): Promise<void> {
  let next = 0;
  const worker = async () => {
    while (next < items.length && !signal?.aborted) {
      const i = next++;
      await fn(items[i], i);
    }
  };
  await Promise.all(Array.from({ length: Math.min(limit, items.length) }, worker));
}
