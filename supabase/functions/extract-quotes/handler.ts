import type { JWTVerifyGetKey } from "jose";
import { type AiConfig, type AiFail, buildInput, requestResponses } from "../_shared/ai.ts";
import { oidAllowed } from "../_shared/allowlist.ts";
import type { Db } from "../_shared/db.ts";
import type { Config } from "../_shared/entra.ts";
import { log } from "../_shared/log.ts";
import { sha256Hex } from "../_shared/safe.ts";
import { validateStateful } from "../_shared/stateful.ts";
import { DEFAULT_DAILY_CAP, LIMITS, MAX_DAILY_CAP, MAX_OUTPUT_TOKENS, MAX_RAW, TIMEOUT_MS } from "./contract.ts";
import { INSTRUCTIONS, SCHEMA } from "./schema.ts";
import { buildMessages, parseOutput, parseRequest } from "./validate.ts";

const FN = "extract-quotes";
const GLOBAL_CAP = 1_000_000; // an_take's global total also counts analyze rows and cannot be separated without a migration (see contract.ts)

/** Body as text, or null when over `max` bytes: Content-Length is checked first, then a byte counter stops an unlabelled stream. */
async function readCapped(req: Request, max: number): Promise<string | null> {
  if (Number(req.headers.get("Content-Length") ?? 0) > max) return null;
  const reader = req.body?.getReader(), dec = new TextDecoder();
  let text = "", total = 0;
  while (reader) {
    const { done, value } = await reader.read();
    if (done) break;
    total += value.byteLength;
    if (total > max) {
      await reader.cancel();
      return null;
    }
    text += dec.decode(value, { stream: true });
  }
  return text + dec.decode();
}

const posInt = (raw: string | undefined, dflt: number) => (raw !== undefined && /^\d+$/.test(raw.trim()) && Number(raw) > 0 && Number(raw) <= MAX_DAILY_CAP ? Number(raw) : dflt);

export async function handle(
  req: Request, cfg: Config | null, keySet: JWTVerifyGetKey | null, db: Db | null,
  env: (k: string) => string | undefined = () => undefined, fetchFn: typeof fetch = fetch,
): Promise<Response> {
  const t0 = Date.now(), id = crypto.randomUUID();
  let reason = "ok", rt: number | undefined, files: number | undefined, rows: number | undefined;
  const origin = req.headers.get("Origin");
  const cors: Record<string, string> = { Vary: "Origin" };
  if (cfg && origin && cfg.allowedOrigins.includes(origin)) cors["Access-Control-Allow-Origin"] = origin;
  const json = (body: unknown, status: number) => new Response(JSON.stringify(body), { status, headers: { ...cors, "Content-Type": "application/json" } });
  const aiFail = (r: AiFail) => {
    const why = r.why ? { why: r.why } : {};
    if (r.reason === "ai_unavailable") {
      reason = r.why ? `ai_unavailable_${r.why}` : r.reason; // fixed vocabulary, never content
      return json({ ok: false, error: "ai_unavailable", retryable: r.retryable, ...why }, 503);
    }
    reason = r.why ? `ai_output_${r.why}` : r.reason;
    return json({ ok: false, error: "ai_output_invalid", ...why }, 502);
  };

  const res = await (async (): Promise<Response> => {
    if (!cfg || !keySet || !db) {
      reason = "not_configured";
      return json({ ok: false, error: "server_error" }, 500);
    }
    if (req.method === "OPTIONS") {
      reason = "preflight";
      return new Response(null, { status: 204, headers: { ...cors, "Access-Control-Allow-Headers": "authorization, content-type", "Access-Control-Allow-Methods": "POST, OPTIONS", ...(cors["Access-Control-Allow-Origin"] ? { "Access-Control-Max-Age": "7200" } : {}) } });
    }
    if (req.method !== "POST") {
      reason = "method";
      return json({ ok: false, error: "method_not_allowed" }, 405);
    }
    const m = /^Bearer ([^\s]+)$/.exec(req.headers.get("Authorization") ?? "");
    const auth = m ? await validateStateful(m[1], keySet, cfg) : "no_bearer";
    if (typeof auth === "string") {
      reason = auth;
      return json({ ok: false, error: "unauthorized" }, 401);
    }
    if ("unavailable" in auth) {
      reason = "jwks_unavailable";
      return json({ ok: false, error: "server_error" }, 503);
    }
    if (!oidAllowed(env("EXTRACT_ALLOWED_OIDS"), auth.oid)) {
      reason = "not_allowed";
      return json({ ok: false, error: "not_allowed" }, 403);
    }
    let text: string | null = null;
    try {
      text = await readCapped(req, MAX_RAW);
    } catch {
      text = ""; // unreadable body: fails JSON parsing below (422)
    }
    if (text === null) {
      reason = "payload_too_large";
      return json({ ok: false, error: "payload_too_large" }, 413);
    }
    let payload: ReturnType<typeof parseRequest> = null;
    try {
      payload = parseRequest(JSON.parse(text));
    } catch { /* invalid JSON */ }
    if (!payload) {
      reason = "payload_invalid";
      return json({ ok: false, error: "payload_invalid" }, 422);
    }
    files = payload.files.length;
    if (env("EXTRACT_DISABLED")?.trim() === "true") {
      reason = "disabled";
      return json({ ok: false, error: "disabled" }, 503);
    }
    const apiKey = env("OPENAI_API_KEY")?.trim() ?? "", model = env("OPENAI_MODEL")?.trim() ?? "";
    if (!apiKey || !model) {
      reason = "ai_not_configured";
      return json({ ok: false, error: "ai_not_configured" }, 503);
    }
    let slot: boolean;
    try {
      slot = await db.analyzeTake(await sha256Hex(`extract:${auth.oid}`), posInt(env("EXTRACT_DAILY_CAP_PER_USER"), DEFAULT_DAILY_CAP), GLOBAL_CAP);
    } catch {
      reason = "db_error";
      return json({ ok: false, error: "server_error" }, 503);
    }
    if (!slot) {
      reason = "cap_reached";
      return json({ ok: false, error: "cap_reached" }, 429);
    }
    const ai: AiConfig = {
      apiKey, model, maxOutputTokens: MAX_OUTPUT_TOKENS, reasoningEffort: "low",
      ...(env("OPENAI_SERVICE_TIER")?.trim() === "fast" ? { serviceTier: "fast" as const } : {}),
      onReasoningTokens: (n) => { rt = n; },
    };
    const input = buildMessages(buildInput({ subject: payload.subject, fromName: payload.fromName, fromDomain: payload.fromDomain, body: payload.body }, LIMITS.body), payload.files);
    const r = await requestResponses(input, ai, INSTRUCTIONS, "supplier_quotes", SCHEMA, fetchFn, true, TIMEOUT_MS);
    if (!r.ok) return aiFail(r);
    const out = parseOutput(r.json, payload);
    if (!out.ok) return aiFail({ ok: false, reason: "ai_output_invalid", retryable: false, why: out.why });
    rows = out.rows.length;
    return json({ ok: true, isSupplierQuote: out.isSupplierQuote, confidence: out.confidence, rows: out.rows, truncated: out.truncated, dropped: out.dropped }, 200);
  })();
  log({ fn: FN, id, method: req.method, status: res.status, reason, ms: Date.now() - t0, files, rows, rt });
  return res;
}
