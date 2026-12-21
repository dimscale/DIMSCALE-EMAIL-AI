/* global AbortSignal */
// F-016: read-only Graph access to the user's own sent replies. GET only (via graphGet). The token goes only to graph.microsoft.com.
import { STYLE_AUTOREPLY_MARKERS, STYLE_LIMITS as L, STYLE_SUBJECT_PREFIXES } from "./config";
import { cut } from "./messageView";
import { graphGet, mapLimit, safeNextLink } from "./quotesGraph";

const GRAPH = "https://graph.microsoft.com/v1.0";
const fold = (t: string) =>
  t
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toLowerCase()
    .trim();

// Reply or forward: a known prefix before a colon. Automatic replies are never candidates.
export function isReplyCandidate(m: any): boolean {
  if (!m || typeof m.id !== "string" || m.isDraft === true || typeof m.subject !== "string")
    return false;
  const s = fold(m.subject);
  if (STYLE_AUTOREPLY_MARKERS.some((k) => s.includes(k))) return false;
  const p = /^([a-z]+)\s*:/.exec(s);
  return !!p && STYLE_SUBJECT_PREFIXES.includes(p[1]);
}

const STOP_LINE =
  /^\s*(?:(?:de|from|enviado|sent|para|to|cc|assunto|subject)\s*:|-{3,}\s*(?:original message|mensagem original)\s*-{3,}\s*$|_{8,}\s*$)/i;
// Own new text only: cut at the first quoted header or separator, mask addresses, links and long digit runs (phones, IBANs).
export function minimizeSample(text: string): string {
  const lines = text.split(/\r?\n/);
  const stop = lines.findIndex((l) => STOP_LINE.test(l));
  return (stop < 0 ? lines : lines.slice(0, stop))
    .join("\n")
    .replace(/\b(?:https?:\/\/|www\.)\S+/gi, "[…]")
    .replace(/[^\s@<>()]+@[^\s@<>()]+\.[^\s@<>()]+/g, "[…]")
    .replace(/\d(?:[\s.-]?\d){5,}/g, "[…]")
    .trim();
}

/* Returns up to 10 samples (own new text, 40..1,000 characters each), newest first, or null on any failure. */
export async function collectSamples(
  token: string,
  signal?: AbortSignal,
  now: Date = new Date()
): Promise<string[] | null> {
  // The date comes from a Date object only, so no input text can reach the query.
  const since = new Date(now.getTime() - L.lookbackDays * 86400000).toISOString();
  let url: string | undefined =
    `${GRAPH}/me/mailFolders/sentitems/messages` +
    `?$select=${encodeURIComponent("id,subject,sentDateTime,isDraft")}` +
    `&$filter=${encodeURIComponent(`sentDateTime ge ${since}`)}` +
    `&$orderby=${encodeURIComponent("sentDateTime desc")}&$top=${L.pageSize}`;
  const ids: string[] = [];
  for (let page = 0; url && page < L.maxPages && ids.length < L.maxReads; page++) {
    const r = await graphGet(url, token, signal);
    if (r.kind !== "ok") return null;
    for (const m of Array.isArray(r.json?.value) ? r.json.value : [])
      if (isReplyCandidate(m) && ids.length < L.maxReads) ids.push(m.id);
    url = safeNextLink(r.json?.["@odata.nextLink"]);
  }
  const found: (string | null)[] = ids.map(() => null);
  let count = 0;
  await mapLimit(
    ids,
    L.inFlight,
    async (id, i) => {
      if (count >= L.maxSamples) return;
      const r = await graphGet(
        `${GRAPH}/me/messages/${encodeURIComponent(id)}?$select=uniqueBody`,
        token,
        signal,
        { Prefer: 'outlook.body-content-type="text"' }
      );
      const ub = r.kind === "ok" ? r.json?.uniqueBody : undefined;
      if (typeof ub?.content !== "string" || String(ub.contentType).toLowerCase() !== "text")
        return;
      const t = minimizeSample(ub.content);
      if (t.length < L.minChars) return;
      found[i] = cut(t, L.sampleChars);
      count++;
    },
    signal
  );
  if (signal?.aborted) return null;
  return found.filter((x): x is string => x !== null).slice(0, L.maxSamples);
}
